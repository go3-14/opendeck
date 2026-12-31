// src/renderer/render-chart.js
// Draws a ChartModel (see parse-chart.js) inside a slide shape's box.
//
// export function drawChart(ctx, shape, scale)
// export function formatValue(n, formatCode)

const FONT = 'Calibri, Arial, sans-serif';
const TEXT = '#595959';
const TITLE = '#262626';
const GRID = '#d9d9d9';
const AXIS = '#bfbfbf';

const MAX_TICKS = 50;

/**
 * "Nice" axis limits and step covering [min, max] with about `target` ticks.
 * Always returns finite numbers with min < max and a step that stays within
 * MAX_TICKS, whatever the chart part says.
 */
function niceScale(min, max, target = 5) {
  if (!Number.isFinite(min) || !Number.isFinite(max)) { min = 0; max = 1; }
  if (min > max) [min, max] = [max, min];
  // A range too small to divide at this magnitude (equal, or closer than the
  // float step) gets widened, as an empty range always was.
  if (!(max - min > Math.max(Math.abs(min), Math.abs(max)) * 1e-12)) max = min + Math.max(1, Math.abs(min) * 1e-6);
  let rough = (max - min) / target;
  if (!Number.isFinite(rough)) rough = max / target - min / target; // max - min overflowed
  const pow = 10 ** Math.floor(Math.log10(rough));
  const frac = rough / pow;
  const step = (frac <= 1 ? 1 : frac <= 2 ? 2 : frac <= 5 ? 5 : 10) * pow;
  const lo = Math.floor(min / step) * step;
  const hi = Math.ceil(max / step) * step;
  if (![step, lo, hi].every(Number.isFinite) || !(step > 0) || !(hi > lo)) return { min, max, step: max / 2 - min / 2 };
  return { min: lo, max: hi, step };
}

/** Tick values from scale.min to scale.max; never more than MAX_TICKS + 1. */
function tickValues(scale) {
  const count = Math.min(MAX_TICKS, Math.round(scale.max / scale.step - scale.min / scale.step));
  const ticks = [];
  for (let i = 0; i <= count; i++) ticks.push(+(scale.min + i * scale.step).toFixed(10));
  return ticks;
}

function formatNumber(n) {
  if (Number.isInteger(n)) return n.toLocaleString('en-US');
  return String(+n.toFixed(2));
}

// ─── Number formats ───────────────────────────────────────────────────────────

const MAX_DECIMALS = 20;
const MAX_FORMAT = 255; // Excel's own limit for a format code
const isDigit = (ch) => ch === '0' || ch === '#' || ch === '?';

/**
 * One section of a format code ("0.0%", "#,##0,\"K\"") compiled in a single pass:
 * the literal text around the digits, and how to lay the digits out. Returns
 * { general } for General, { date } for dates and times, { parts: [] } when empty.
 */
function compileSection(src) {
  const parts = []; // strings, plus one null where the digits go
  let pattern = '';
  let digitsAt = -1;
  let percent = 0;
  let scientific = false;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    const inPattern = digitsAt >= 0 && digitsAt === parts.length - 1;
    if (ch === '"') {
      const end = src.indexOf('"', i + 1);
      const stop = end < 0 ? src.length : end;
      parts.push(src.slice(i + 1, stop));
      i = stop;
    } else if (ch === '\\') { parts.push(src[i + 1] ?? ''); i++; }
    else if (ch === '_') { parts.push(' '); i++; }
    else if (ch === '*') i++;
    else if (ch === '[') {
      const end = src.indexOf(']', i);
      const stop = end < 0 ? src.length : end;
      const inner = src.slice(i + 1, stop);
      if (inner.startsWith('$')) parts.push(inner.slice(1).split('-')[0]); // [$€-407]: the symbol
      i = stop; // colours, conditions and locales are ignored
    } else if (isDigit(ch) || ch === '.' || ch === ',') {
      if (digitsAt < 0) { digitsAt = parts.push(null) - 1; pattern = ch; }
      else if (inPattern) pattern += ch;
      else if (ch === ',') pattern += ch; // a scaling comma after text: 0" "," still scales
      else parts.push(ch);
    } else if ((ch === 'E' || ch === 'e') && digitsAt >= 0 && (src[i + 1] === '+' || src[i + 1] === '-')) {
      scientific = true;
      i++;
      while (isDigit(src[i + 1] ?? '')) i++;
    } else if (/[gG]/.test(ch) && /^general/i.test(src.slice(i, i + 7))) return { general: true };
    else if (/[dmyhs]/i.test(ch)) return { date: true };
    else if (ch === '%') { percent++; parts.push('%'); }
    else if (ch === '@') parts.push(null); // the text section: shows the value as General
    else parts.push(ch);
  }
  if (digitsAt < 0) return { parts, digitsAt };

  // Commas: between digit placeholders they group thousands; a run right before the
  // point or at the end of the pattern divides by a thousand each. One pass, no regex.
  let int = '';
  let frac = '';
  let seenDot = false;
  let thousands = false;
  let scale = 0;
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === ',') {
      let j = i;
      while (pattern[j] === ',') j++;
      const next = pattern[j];
      if (next === undefined || next === '.') scale += j - i;
      else if (!seenDot && int) thousands = true;
      i = j - 1;
    } else if (ch === '.') {
      if (seenDot) continue;
      seenDot = true;
    } else if (seenDot) frac += ch;
    else int += ch;
  }
  let minInt = 0;
  for (const ch of int) if (ch === '0') minInt++;
  let minDecimals = 0;
  for (const ch of frac) if (ch === '0') minDecimals++;
  return {
    parts, digitsAt, thousands, scientific, hasDot: seenDot,
    minInt: Math.min(minInt, MAX_FORMAT),
    decimals: Math.min(frac.length, MAX_DECIMALS),
    minDecimals: Math.min(minDecimals, MAX_DECIMALS),
    multiplier: 100 ** Math.min(percent, 4) / 1000 ** Math.min(scale, 4),
  };
}

/** Splits a format code into sections at ';' outside quotes and escapes, and compiles each. */
function compileFormat(code) {
  const sections = [];
  let start = 0;
  for (let i = 0; i <= code.length; i++) {
    const ch = code[i];
    if (ch === '"') { const end = code.indexOf('"', i + 1); i = end < 0 ? code.length : end; }
    else if (ch === '\\') i++;
    else if (ch === ';' || i >= code.length) { sections.push(compileSection(code.slice(start, i))); start = i + 1; }
  }
  // An unterminated quote or a trailing backslash ran past the end.
  if (start <= code.length) sections.push(compileSection(code.slice(start)));
  return sections;
}

// Compiled codes, so a chart with thousands of labels parses its format once.
const compiled = new Map();
function getFormat(code) {
  let f = compiled.get(code);
  if (!f) {
    f = compileFormat(code);
    if (compiled.size >= 64) compiled.delete(compiled.keys().next().value);
    compiled.set(code, f);
  }
  return f;
}

/** Digits of x (already scaled, not negative) laid out by a compiled section. */
function layoutDigits(x, f) {
  let exponent = '';
  if (f.scientific) {
    const [m, e] = x.toExponential(f.decimals).split('e');
    x = Number(m);
    exponent = `E${e[0] === '-' ? '-' : '+'}${e.replace(/^[+-]/, '').padStart(2, '0')}`;
  }
  const text = x.toFixed(f.decimals);
  if (text.includes('e')) return String(x); // 1e21 and above: toFixed gives up too
  let [whole, part = ''] = text.split('.');
  let keep = part.length;
  while (keep > f.minDecimals && part[keep - 1] === '0') keep--;
  part = part.slice(0, keep);
  if (whole === '0' && f.minInt === 0) whole = '';
  whole = whole.padStart(f.minInt, '0');
  if (f.thousands) {
    let grouped = '';
    for (let i = 0; i < whole.length; i++) grouped += (i && (whole.length - i) % 3 === 0 ? ',' : '') + whole[i];
    whole = grouped;
  }
  return whole + (part ? `.${part}` : '') + exponent;
}

/**
 * A value as an Excel number format shows it, for the common codes charts use:
 * "0", "0.0", "#,##0.00", "0%", "0.0%", "$#,##0", "0.00E+00", "#,##0,\"K\"",
 * quoted text, [$€-407] currency, and positive;negative;zero sections (an empty
 * section shows nothing). Dates and anything unrecognised fall back to General.
 */
export function formatValue(n, code) {
  if (typeof n !== 'number' || !Number.isFinite(n)) return String(n ?? '');
  if (!code || code.length > MAX_FORMAT) return formatNumber(n);
  const sections = getFormat(code);
  let f = sections[0];
  let sign = n < 0 ? '-' : '';
  if (n < 0 && sections.length > 1) { f = sections[1]; sign = ''; }
  else if (n === 0 && sections.length > 2) f = sections[2];
  if (f.general || f.date) return formatNumber(n);
  const general = formatNumber(n);
  if (f.digitsAt < 0) return f.parts.map((p) => p ?? general).join('');

  const x = Math.abs(n) * f.multiplier;
  if (!Number.isFinite(x)) return general;
  const digits = layoutDigits(x, f);
  if (!/[1-9]/.test(digits)) sign = ''; // rounds to zero: no "-0"
  return sign + f.parts.map((p, i) => (i === f.digitsAt ? digits : p ?? general)).join('');
}

const font = (px, bold = false) => `${bold ? '700 ' : ''}${px}px ${FONT}`;

/**
 * Stacked line or area series: for each series, each point's [bottom, top] once
 * the series before it are added (a missing value counts as 0, as in Excel).
 * percentStacked divides by the category's total, so the top series reaches 1.
 */
function stackLines(g, n) {
  const percent = g.grouping === 'percentStacked';
  const totals = new Array(n).fill(0);
  if (percent) for (const s of g.series) for (let i = 0; i < n; i++) totals[i] += Math.abs(s.values[i] ?? 0);
  const running = new Array(n).fill(0);
  return g.series.map((s) => {
    const out = [];
    for (let i = 0; i < n; i++) {
      const v = s.values[i] ?? 0;
      const share = percent ? (totals[i] ? v / totals[i] : 0) : v;
      out.push([running[i], running[i] + share]);
      running[i] += share;
    }
    return out;
  });
}

const isStacked = (g) => g.grouping === 'stacked' || g.grouping === 'percentStacked';

/**
 * Draws a smooth curve through the points as cubic beziers. Tangents are monotone
 * (Fritsch-Butland), so the curve never overshoots its neighbouring points.
 * `a` is the index of the category axis in each [x, y] point (0: x, 1: y).
 */
function smoothPath(ctx, P, a) {
  const o = 1 - a;
  const n = P.length;
  ctx.moveTo(P[0][0], P[0][1]);
  if (n < 2) return;
  const h = [];
  const d = [];
  for (let k = 0; k < n - 1; k++) {
    h.push(P[k + 1][a] - P[k][a]);
    d.push(h[k] ? (P[k + 1][o] - P[k][o]) / h[k] : 0);
  }
  const m = new Array(n).fill(0);
  m[0] = d[0];
  m[n - 1] = d[n - 2];
  for (let k = 1; k < n - 1; k++) {
    if (d[k - 1] * d[k] <= 0) continue; // a peak or a flat: the curve turns here
    const w1 = 2 * Math.abs(h[k]) + Math.abs(h[k - 1]);
    const w2 = Math.abs(h[k]) + 2 * Math.abs(h[k - 1]);
    m[k] = (w1 + w2) / (w1 / d[k - 1] + w2 / d[k]);
  }
  for (let k = 0; k < n - 1; k++) {
    const [p0, p1] = [P[k], P[k + 1]];
    const third = h[k] / 3;
    const c1 = [0, 0];
    const c2 = [0, 0];
    c1[a] = p0[a] + third;
    c1[o] = p0[o] + m[k] * third;
    c2[a] = p1[a] - third;
    c2[o] = p1[o] - m[k + 1] * third;
    ctx.bezierCurveTo(c1[0], c1[1], c2[0], c2[1], p1[0], p1[1]);
  }
}

/** Value range across all cartesian groups, honouring stacking. */
function valueRange(groups, chart) {
  let lo = 0;
  let hi = 0;
  let seenAny = false;
  for (const g of groups) {
    const n = Math.max(...g.series.map((s) => s.values.length), 0);
    if (isStacked(g) && g.kind !== 'bar') {
      // Lines and areas add signed values, so the range is that of the running sums.
      for (const pts of stackLines(g, n)) {
        for (const [, top] of pts) {
          hi = Math.max(hi, top);
          lo = Math.min(lo, top);
          seenAny = true;
        }
      }
    } else if (g.grouping === 'percentStacked') {
      lo = Math.min(lo, 0);
      hi = Math.max(hi, 1);
      seenAny = true;
    } else if (g.grouping === 'stacked') {
      for (let i = 0; i < n; i++) {
        let pos = 0;
        let neg = 0;
        for (const s of g.series) {
          const v = s.values[i];
          if (v == null) continue;
          if (v >= 0) pos += v; else neg += v;
        }
        hi = Math.max(hi, pos);
        lo = Math.min(lo, neg);
        seenAny = true;
      }
    } else {
      for (const s of g.series) {
        for (const v of s.values) {
          if (v == null) continue;
          hi = Math.max(hi, v);
          lo = Math.min(lo, v);
          seenAny = true;
        }
      }
    }
  }
  if (!seenAny) hi = 1;
  return {
    min: chart.valueMin ?? lo,
    max: chart.valueMax ?? hi,
  };
}

// ─── Pie / doughnut ───────────────────────────────────────────────────────────

function drawPie(ctx, chart, group, area, fs) {
  const series = group.series[0];
  const values = series.values.map((v) => (v != null && v > 0 ? v : 0));
  const total = values.reduce((a, b) => a + b, 0);
  if (total <= 0) return;

  const cx = area.x + area.w / 2;
  const cy = area.y + area.h / 2;
  const radius = Math.max(1, Math.min(area.w, area.h) / 2 * 0.92);
  const hole = group.kind === 'doughnut' ? radius * (group.holeSize / 100) : 0;
  let angle = ((group.firstAngle - 90) * Math.PI) / 180;

  values.forEach((v, i) => {
    if (v <= 0) return;
    const sweep = (v / total) * Math.PI * 2;
    ctx.beginPath();
    ctx.moveTo(cx + Math.cos(angle) * hole, cy + Math.sin(angle) * hole);
    ctx.arc(cx, cy, radius, angle, angle + sweep);
    if (hole) ctx.arc(cx, cy, hole, angle + sweep, angle, true);
    else ctx.lineTo(cx, cy);
    ctx.closePath();
    ctx.fillStyle = series.pointColors[i] || chart.palette[i % chart.palette.length];
    ctx.fill();
    ctx.strokeStyle = '#ffffff';
    ctx.lineWidth = Math.max(1, fs / 8);
    ctx.stroke();

    const labels = series.labels;
    if (labels) {
      const parts = [];
      if (labels.category && series.categories[i] != null) parts.push(series.categories[i]);
      if (labels.value) parts.push(formatValue(v, labels.format && !labels.format.linked ? labels.format.code : series.formatCode));
      if (labels.percent) parts.push(`${Math.round((v / total) * 100)}%`);
      if (parts.length && sweep > 0.15) {
        const mid = angle + sweep / 2;
        const r = hole ? (radius + hole) / 2 : radius * 0.65;
        ctx.fillStyle = '#ffffff';
        ctx.font = font(fs, true);
        ctx.textAlign = 'center';
        ctx.fillText(parts.join(' '), cx + Math.cos(mid) * r, cy + Math.sin(mid) * r);
      }
    }
    angle += sweep;
  });
}

// ─── Bar / line / area ────────────────────────────────────────────────────────

function drawCartesian(ctx, chart, groups, area, fs) {
  const categories = groups.flatMap((g) => g.series.map((s) => s.categories)).reduce((a, b) => (b.length > a.length ? b : a), []);
  const n = Math.max(categories.length, ...groups.flatMap((g) => g.series.map((s) => s.values.length)));
  if (!n) return;

  const horizontal = groups.some((g) => g.kind === 'bar' && g.barDir === 'bar');
  const range = valueRange(groups, chart);
  const scale = niceScale(range.min, range.max);
  // Explicit axis limits are used as given only when they make a usable range.
  const fixedMin = Number.isFinite(chart.valueMin) ? chart.valueMin : null;
  const fixedMax = Number.isFinite(chart.valueMax) ? chart.valueMax : null;
  const usable = (a, b) => b - a > Math.max(Math.abs(a), Math.abs(b)) * 1e-12;
  const lo = fixedMin != null && usable(fixedMin, fixedMax ?? scale.max) ? fixedMin : scale.min;
  const hi = fixedMax != null && usable(lo, fixedMax) ? fixedMax : scale.max;
  const ticks = tickValues(scale);

  // The axis uses its own number format, or else follows the first series' data;
  // a percent-stacked axis shows shares, so its default is "0%".
  const percentAxis = groups.some((g) => g.grouping === 'percentStacked');
  const ownCode = chart.valueFormat && !chart.valueFormat.linked ? chart.valueFormat.code : null;
  const axisCode = ownCode
    ?? (percentAxis ? '0%' : chart.valueFormat?.linked === false ? null : groups.flatMap((g) => g.series).find((s) => s.formatCode)?.formatCode);
  const fmt = (v) => formatValue(v, axisCode);
  /** A data label: the label's own format, or else the series' data format. */
  const labelText = (s, v) => formatValue(v, s.labels?.format && !s.labels.format.linked ? s.labels.format.code : s.formatCode);

  // Reserve room for axis labels.
  ctx.font = font(fs);
  const valueLabelW = chart.showValueAxis ? Math.max(...ticks.map((t) => ctx.measureText(fmt(t)).width)) + fs * 0.8 : 0;
  const catLabelH = chart.showCategoryAxis ? fs * 1.9 : 0;
  const catLabelW = chart.showCategoryAxis ? Math.min(area.w * 0.3, Math.max(...categories.map((c) => ctx.measureText(String(c ?? '')).width), 0) + fs * 0.8) : 0;

  const plot = horizontal
    ? { x: area.x + catLabelW, y: area.y, w: area.w - catLabelW, h: area.h - (chart.showValueAxis ? fs * 1.9 : 0) }
    : { x: area.x + valueLabelW, y: area.y, w: area.w - valueLabelW, h: area.h - catLabelH };
  if (plot.w <= 0 || plot.h <= 0) return;

  const valueToPx = (v) => (horizontal
    ? plot.x + ((v - lo) / (hi - lo)) * plot.w
    : plot.y + plot.h - ((v - lo) / (hi - lo)) * plot.h);
  const slot = (horizontal ? plot.h : plot.w) / n;
  const catCenter = (i) => (horizontal ? plot.y + plot.h - (i + 0.5) * slot : plot.x + (i + 0.5) * slot);

  // Grid lines and value labels
  ctx.lineWidth = 1;
  ctx.textBaseline = 'middle';
  for (const t of ticks) {
    if (t < lo - 1e-9 || t > hi + 1e-9) continue;
    const p = valueToPx(t);
    ctx.strokeStyle = GRID;
    ctx.beginPath();
    if (horizontal) { ctx.moveTo(p, plot.y); ctx.lineTo(p, plot.y + plot.h); }
    else { ctx.moveTo(plot.x, p); ctx.lineTo(plot.x + plot.w, p); }
    ctx.stroke();
    if (chart.showValueAxis) {
      ctx.fillStyle = TEXT;
      ctx.font = font(fs);
      if (horizontal) { ctx.textAlign = 'center'; ctx.fillText(fmt(t), p, plot.y + plot.h + fs * 1.1); }
      else { ctx.textAlign = 'right'; ctx.fillText(fmt(t), plot.x - fs * 0.4, p); }
    }
  }

  // Category axis line and labels
  const baseline = valueToPx(Math.max(lo, Math.min(0, hi)));
  ctx.strokeStyle = AXIS;
  ctx.beginPath();
  if (horizontal) { ctx.moveTo(baseline, plot.y); ctx.lineTo(baseline, plot.y + plot.h); }
  else { ctx.moveTo(plot.x, baseline); ctx.lineTo(plot.x + plot.w, baseline); }
  ctx.stroke();
  if (chart.showCategoryAxis) {
    ctx.fillStyle = TEXT;
    ctx.font = font(fs);
    // Crowded dates are thinned out and stay level (rotated, they would be cut off);
    // crowded text labels are all kept, rotated.
    let every = 1;
    if (chart.dateCategories && !horizontal) {
      const widest = categories.reduce((w, c) => Math.max(w, ctx.measureText(String(c ?? '')).width), 0);
      every = Math.max(1, Math.ceil((widest + fs * 0.6) / slot));
    }
    const crowded = !horizontal && !chart.dateCategories && categories.some((c) => ctx.measureText(String(c ?? '')).width > slot * 0.95);
    categories.forEach((c, i) => {
      if (i % every) return;
      const label = String(c ?? '');
      if (horizontal) {
        ctx.textAlign = 'right';
        ctx.fillText(label, plot.x - fs * 0.4, catCenter(i));
      } else if (crowded) {
        ctx.save();
        ctx.translate(catCenter(i), plot.y + plot.h + fs * 0.6);
        ctx.rotate(-Math.PI / 6);
        ctx.textAlign = 'right';
        ctx.fillText(label, 0, fs * 0.5);
        ctx.restore();
      } else {
        ctx.textAlign = 'center';
        ctx.fillText(label, catCenter(i), plot.y + plot.h + fs * 1.1);
      }
    });
  }

  // Series
  const barGroups = groups.filter((g) => g.kind === 'bar');
  const barSeriesCount = barGroups.reduce((a, g) => a + (g.grouping === 'clustered' || g.grouping === 'standard' ? g.series.length : 1), 0) || 1;
  let barIndex = 0;

  for (const g of groups) {
    const stacked = g.grouping === 'stacked' || g.grouping === 'percentStacked';
    const gap = g.gapWidth / 100;
    const cluster = slot / (1 + gap);

    if (g.kind === 'bar') {
      const barW = cluster / barSeriesCount;
      g.series.forEach((s, si) => {
        // Stacked groups share one position in the cluster; clustered ones take one per series.
        const k = stacked ? barIndex : barIndex + si;
        for (let i = 0; i < n; i++) {
          const v = s.values[i];
          if (v == null) continue;

          let start = 0;
          let end = v;
          if (stacked) {
            let before = 0;
            let total = 0;
            g.series.forEach((other, oi) => {
              const ov = other.values[i] ?? 0;
              total += Math.abs(ov);
              if (oi < si) before += ov;
            });
            if (g.grouping === 'percentStacked' && total) { start = before / total; end = (before + v) / total; }
            else { start = before; end = before + v; }
          }
          const a = valueToPx(start);
          const b = valueToPx(end);
          const centre = catCenter(i);

          ctx.fillStyle = s.pointColors[i] || (g.varyColors && g.series.length === 1 ? chart.palette[i % chart.palette.length] : s.color);
          if (horizontal) {
            const bottom = centre + cluster / 2 - k * barW; // first series sits lowest
            ctx.fillRect(Math.min(a, b), bottom - barW, Math.abs(b - a), barW);
            if (s.labels?.value) {
              ctx.fillStyle = TEXT;
              ctx.font = font(fs);
              ctx.textAlign = 'left';
              ctx.fillText(labelText(s, v), Math.max(a, b) + fs * 0.3, bottom - barW / 2);
            }
          } else {
            const left = centre - cluster / 2 + k * barW;
            ctx.fillRect(left, Math.min(a, b), barW, Math.abs(b - a));
            if (s.labels?.value) {
              ctx.fillStyle = TEXT;
              ctx.font = font(fs);
              ctx.textAlign = 'center';
              ctx.fillText(labelText(s, v), left + barW / 2, Math.min(a, b) - fs * 0.7);
            }
          }
        }
      });
      barIndex += stacked ? 1 : g.series.length;
    } else {
      // line / area. Stacked series start where the series before them end; a
      // stacked area fills down to the one below it instead of to the axis.
      const stack = stacked ? stackLines(g, n) : null;
      g.series.forEach((s, si) => {
        const pts = [];
        const floor = [];
        for (let i = 0; i < n; i++) {
          const v = s.values[i];
          if (stack) {
            const [bottom, top] = stack[si][i];
            if (v != null || g.kind === 'area') pts.push([catCenter(i), valueToPx(top), v]);
            if (g.kind === 'area') floor.push([catCenter(i), valueToPx(bottom)]);
          } else if (v != null) pts.push([catCenter(i), valueToPx(v), v]);
        }
        if (!pts.length) return;
        const at = (p) => (horizontal ? [p[1], p[0]] : [p[0], p[1]]);
        if (g.kind === 'area') {
          ctx.beginPath();
          if (stack) {
            pts.forEach((p, i) => (i ? ctx.lineTo(...at(p)) : ctx.moveTo(...at(p))));
            for (let i = floor.length - 1; i >= 0; i--) ctx.lineTo(...at(floor[i]));
          } else {
            ctx.moveTo(at([pts[0][0], baseline])[0], at([pts[0][0], baseline])[1]);
            for (const p of pts) ctx.lineTo(...at(p));
            ctx.lineTo(...at([pts[pts.length - 1][0], baseline]));
          }
          ctx.closePath();
          ctx.globalAlpha = 0.65;
          ctx.fillStyle = s.color;
          ctx.fill();
          ctx.globalAlpha = 1;
        }
        ctx.beginPath();
        if (s.smooth) smoothPath(ctx, pts.map(at), horizontal ? 1 : 0);
        else pts.forEach((p, i) => (i ? ctx.lineTo(...at(p)) : ctx.moveTo(...at(p))));
        ctx.strokeStyle = s.color;
        ctx.lineWidth = Math.max(1.5, fs / 5);
        ctx.lineJoin = 'round';
        ctx.stroke();
        if (g.kind === 'line' && s.marker) {
          ctx.fillStyle = s.color;
          for (const p of pts) {
            ctx.beginPath();
            ctx.arc(...at(p), Math.max(2, fs / 4), 0, Math.PI * 2);
            ctx.fill();
          }
        }
        if (s.labels?.value) {
          ctx.fillStyle = TEXT;
          ctx.font = font(fs);
          ctx.textAlign = 'center';
          for (const p of pts) if (p[2] != null) ctx.fillText(labelText(s, p[2]), at(p)[0], at(p)[1] - fs * 0.8);
        }
      });
    }
  }
}

// ─── Entry point ──────────────────────────────────────────────────────────────

export function drawChart(ctx, shape, K) {
  const { chart } = shape;
  const x = shape.x * K;
  const y = shape.y * K;
  const w = shape.w * K;
  const h = shape.h * K;
  if (w <= 0 || h <= 0) return;

  const fs = Math.max(6 * K, Math.min(chart.fontPt * K, h / 12));
  const pad = fs * 0.6;
  const area = { x: x + pad, y: y + pad, w: w - 2 * pad, h: h - 2 * pad };

  ctx.save();
  ctx.beginPath();
  ctx.rect(x, y, w, h);
  ctx.clip();
  ctx.textBaseline = 'middle';

  // Title
  if (chart.title) {
    ctx.font = font(fs * 1.4);
    ctx.fillStyle = TITLE;
    ctx.textAlign = 'center';
    ctx.fillText(chart.title, x + w / 2, area.y + fs * 0.9, w - 2 * pad);
    area.y += fs * 2.2;
    area.h -= fs * 2.2;
  }

  const pie = chart.groups.find((g) => g.kind === 'pie' || g.kind === 'doughnut');

  // Legend: series names, or slice names for pie charts
  if (chart.legend) {
    const entries = pie
      ? pie.series[0].categories.map((c, i) => ({ label: String(c ?? ''), color: pie.series[0].pointColors[i] || chart.palette[i % chart.palette.length] }))
      : chart.groups.flatMap((g) => g.series).map((s) => ({ label: s.name, color: s.color }));
    ctx.font = font(fs);
    const swatch = fs * 0.9;
    const rowH = fs * 1.5;
    const textW = Math.max(0, ...entries.map((e) => ctx.measureText(e.label).width));
    const drawEntry = (e, ex, ey) => {
      ctx.fillStyle = e.color;
      ctx.fillRect(ex, ey - swatch / 2, swatch, swatch);
      ctx.fillStyle = TEXT;
      ctx.textAlign = 'left';
      ctx.fillText(e.label, ex + swatch + fs * 0.4, ey);
    };
    if (chart.legend === 'r' || chart.legend === 'l') {
      const boxW = swatch + fs * 0.4 + textW + fs;
      const lx = chart.legend === 'r' ? area.x + area.w - boxW : area.x;
      const top = area.y + (area.h - entries.length * rowH) / 2;
      entries.forEach((e, i) => drawEntry(e, lx, top + i * rowH + rowH / 2));
      if (chart.legend === 'r') area.w -= boxW + fs * 0.5;
      else { area.x += boxW + fs * 0.5; area.w -= boxW + fs * 0.5; }
    } else {
      const widths = entries.map((e) => swatch + fs * 0.4 + ctx.measureText(e.label).width + fs);
      const rowW = widths.reduce((a, b) => a + b, 0);
      let lx = area.x + (area.w - rowW) / 2;
      const ly = chart.legend === 'b' ? area.y + area.h - rowH / 2 : area.y + rowH / 2;
      entries.forEach((e, i) => { drawEntry(e, lx, ly); lx += widths[i]; });
      if (chart.legend === 'b') area.h -= rowH + fs * 0.3;
      else { area.y += rowH + fs * 0.3; area.h -= rowH + fs * 0.3; }
    }
  }

  if (pie) drawPie(ctx, chart, pie, area, fs);
  else drawCartesian(ctx, chart, chart.groups.filter((g) => g.kind === 'bar' || g.kind === 'line' || g.kind === 'area'), area, fs);

  ctx.restore();
}
