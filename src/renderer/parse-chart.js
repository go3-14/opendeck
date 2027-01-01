// src/renderer/parse-chart.js
// Reads a DrawingML chart part (ppt/charts/chartN.xml) into a small model that
// render-chart.js can draw. Values come from the cached data stored in the
// chart itself, so the embedded workbook is never needed.
//
// Supported: clustered/stacked/percent bar and column, line, area, pie and
// doughnut charts (several of these can be combined on one set of axes).
//
// ChartModel = {
//   palette: string[] (accent colours, for pie slices),
//   title: string|null, legend: 'r'|'b'|'t'|'l'|null, fontPt: number,
//   valueMin: number|null, valueMax: number|null, showValueAxis, showCategoryAxis,
//   valueFormat: { code: string|null, linked: boolean } (the value axis's number format),
//   groups: [{ kind, barDir, grouping, gapWidth, overlap, holeSize, firstAngle,
//              series: [{ name, color, pointColors, categories, values, formatCode,
//                         labels: { value, percent, category, format }|null, marker, smooth }] }]
// }
//
// Categories that are dates (stored as serial numbers) are already formatted as text,
// and `dateCategories` is set.
//
// formatCode is an Excel number format ("0%", "#,##0.00", "$#,##0"); null means General.
// A label's or axis's own format is used unless it is linked to the source data,
// in which case the series' cached format (formatCode) applies.

import { resolveColorEl } from './color.js';
import { child, children, findFirst, intAttr, parseXml } from './xml.js';

const KINDS = {
  barChart: 'bar', bar3DChart: 'bar',
  lineChart: 'line', line3DChart: 'line',
  areaChart: 'area', area3DChart: 'area',
  pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie',
  doughnutChart: 'doughnut',
};

const valAttr = (el, fallback = null) => el?.getAttribute('val') ?? fallback;
const isOn = (el) => el != null && ['1', 'true'].includes(el.getAttribute('val') ?? '1');

/** Text of a <c:tx> / <c:title>: all <a:t> runs joined, or the cached string. */
function textOf(el) {
  if (!el) return '';
  const runs = [];
  for (const t of el.getElementsByTagName('*')) if (t.localName === 't') runs.push(t.textContent);
  if (runs.length) return runs.join('');
  return findFirst(el, 'v')?.textContent ?? '';
}

// Points per series that are read. Excel's own limit for 2-D charts was 32,000;
// a part claiming more (ptCount="1000000000") would otherwise allocate that many.
const MAX_POINTS = 32000;
// Excel's own limit for a number format code.
const MAX_FORMAT = 255;

/** A format code as stored (null when absent, empty, "General" or too long to be real). */
function formatCode(raw) {
  if (raw == null) return null;
  const code = String(raw).trim();
  if (!code || code.length > MAX_FORMAT || /^general$/i.test(code)) return null;
  return code;
}

/**
 * A <c:numFmt> as { code, linked }: linked when it is absent or follows the
 * source data (sourceLinked="1"), so the series' cached format applies.
 */
function numFmt(el) {
  if (!el || ['1', 'true'].includes(el.getAttribute('sourceLinked') ?? '0')) return { code: null, linked: true };
  return { code: formatCode(el.getAttribute('formatCode')), linked: false };
}

/** The cached format of a <c:val> (<c:numCache><c:formatCode>). */
function cachedFormat(refEl) {
  const cache = findFirst(refEl, 'numCache') || findFirst(refEl, 'numLit');
  return formatCode(child(cache, 'formatCode')?.textContent);
}

/** Cached points of a <c:cat> / <c:val> as an array (null for missing points). */
function cachedPoints(refEl, numeric) {
  const cache = ['numCache', 'strCache', 'numLit', 'strLit'].map((t) => findFirst(refEl, t)).find(Boolean);
  if (!cache) return [];
  const count = Math.max(0, Math.min(MAX_POINTS, intAttr(child(cache, 'ptCount'), 'val', 0)));
  const out = new Array(count).fill(null);
  for (const pt of children(cache, 'pt')) {
    const idx = intAttr(pt, 'idx', -1);
    const raw = child(pt, 'v')?.textContent ?? '';
    if (idx < 0 || idx >= MAX_POINTS) continue;
    if (idx >= out.length) out.length = idx + 1;
    out[idx] = numeric ? (Number.isFinite(parseFloat(raw)) ? parseFloat(raw) : null) : raw;
  }
  return out;
}

// ─── Date categories ──────────────────────────────────────────────────────────
// Dates are stored as serial numbers (days since the start of 1900 or 1904).

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const SHORT_DATE = 'm/d/yyyy'; // for a date axis whose dates have no format
const LAST_SERIAL = 2958465; // 31 December 9999

/**
 * A date or time format code as a list of tokens ({ date: 'mm' } or literal text),
 * or null when the code is not one. Only the first section is used.
 */
function dateTokens(code) {
  if (!code) return null;
  const tokens = [];
  let isDate = false;
  for (let i = 0; i < code.length && code[i] !== ';'; i++) {
    const ch = code[i];
    if (ch === '"') {
      const end = code.indexOf('"', i + 1);
      const stop = end < 0 ? code.length : end;
      tokens.push(code.slice(i + 1, stop));
      i = stop;
    } else if (ch === '\\') tokens.push(code[++i] ?? '');
    else if (ch === '_') { tokens.push(' '); i++; }
    else if (ch === '*') i++;
    else if (ch === '[') { // colours and locales
      const end = code.indexOf(']', i);
      i = end < 0 ? code.length : end;
    } else if (/^(am\/pm|a\/p)/i.test(code.slice(i, i + 5))) {
      const long = code[i + 1].toLowerCase() === 'm';
      tokens.push({ date: long ? 'AM/PM' : 'A/P' });
      i += long ? 4 : 2;
    } else if (/[ymdhs]/i.test(ch)) {
      let j = i + 1;
      while (code[j]?.toLowerCase() === ch.toLowerCase()) j++;
      tokens.push({ date: code.slice(i, j).toLowerCase() });
      isDate = true;
      i = j - 1;
    } else if (ch === '#' || ch === '?' || (ch === '0' && !isDate)) return null; // a number format
    else tokens.push(ch);
  }
  return isDate ? tokens : null;
}

/** A serial number laid out by dateTokens; null when it is not a date Excel can hold. */
function formatDate(serial, tokens, date1904) {
  if (!(serial >= 0 && serial <= LAST_SERIAL)) return null;
  const seconds = Math.round(serial * 86400);
  const days = Math.floor(seconds / 86400);
  const time = seconds % 86400;
  // The 1900 system counts a 29 February 1900 that never was (serial 60).
  const leapBug = !date1904 && days === 60;
  const at = date1904
    ? new Date(Date.UTC(1904, 0, 1 + days))
    : new Date(Date.UTC(1899, 11, 30 + days + (days < 60 ? 1 : 0)));
  const year = at.getUTCFullYear();
  const month = leapBug ? 1 : at.getUTCMonth();
  const day = leapBug ? 29 : at.getUTCDate();
  const weekday = leapBug ? 3 : at.getUTCDay();
  const hours = Math.floor(time / 3600);
  const clock12 = tokens.some((t) => t.date === 'AM/PM' || t.date === 'A/P');
  const pad = (n, width) => String(n).padStart(width, '0');
  const letters = tokens.filter((t) => t.date && !t.date.includes('/'));

  return tokens.map((t) => {
    if (typeof t === 'string') return t;
    const code = t.date;
    const n = Math.min(code.length, 2);
    switch (code[0]) {
      case 'y': return code.length > 2 ? String(year) : pad(year % 100, 2);
      case 'd':
        if (code.length < 3) return pad(day, n);
        return code.length === 3 ? DAYS[weekday].slice(0, 3) : DAYS[weekday];
      case 'h': return pad(clock12 ? hours % 12 || 12 : hours, n);
      case 's': return pad(time % 60, n);
      case 'm': {
        // Minutes right after hours or right before seconds, otherwise the month.
        const k = letters.indexOf(t);
        if (code.length < 3 && (letters[k - 1]?.date[0] === 'h' || letters[k + 1]?.date[0] === 's')) return pad(Math.floor(time / 60) % 60, n);
        if (code.length < 3) return pad(month + 1, n);
        if (code.length === 3) return MONTHS[month].slice(0, 3);
        return code.length === 5 ? MONTHS[month][0] : MONTHS[month];
      }
      default: { // AM/PM, A/P
        const half = hours < 12 ? 'AM' : 'PM';
        return code === 'A/P' ? half[0] : half;
      }
    }
  }).join('');
}

/**
 * Replaces numeric categories that are dates with their text: those on a date
 * axis, or whose format is a date. The axis's own format wins over the cached one.
 * Returns whether anything was a date.
 */
function formatDateCategories(groups, axisFormat, dateAxis, date1904) {
  let found = false;
  for (const s of groups.flatMap((g) => g.series)) {
    const cached = s.categoryFormat; // undefined: the categories are text
    delete s.categoryFormat;
    if (cached === undefined) continue;
    const code = (!axisFormat.linked && axisFormat.code) || cached;
    const tokens = dateTokens(code || (dateAxis ? SHORT_DATE : null));
    if (!tokens) continue;
    s.categories = s.categories.map((c) => (c == null || c === '' ? c : formatDate(Number(c), tokens, date1904) ?? c));
    found = true;
  }
  return found;
}

/** First solid colour of a <c:spPr>: the fill, or the line when `useLine`. */
function spPrColor(spPr, theme, useLine) {
  if (!spPr) return null;
  const holder = useLine ? child(spPr, 'ln') : spPr;
  const fill = child(holder, 'solidFill');
  return fill ? resolveColorEl(fill.firstElementChild, theme) : null;
}

function labelFlags(dLbls) {
  if (!dLbls) return null;
  const flags = {
    value: isOn(child(dLbls, 'showVal')),
    percent: isOn(child(dLbls, 'showPercent')),
    category: isOn(child(dLbls, 'showCatName')),
  };
  if (!(flags.value || flags.percent || flags.category)) return null;
  flags.format = numFmt(child(dLbls, 'numFmt'));
  return flags;
}

function parseGroup(el, kind, theme, firstSeriesIndex) {
  const group = {
    kind,
    barDir: valAttr(child(el, 'barDir'), 'col'),
    grouping: valAttr(child(el, 'grouping'), kind === 'bar' ? 'clustered' : 'standard'),
    gapWidth: intAttr(child(el, 'gapWidth'), 'val', 150),
    overlap: intAttr(child(el, 'overlap'), 'val', 0),
    holeSize: intAttr(child(el, 'holeSize'), 'val', 50),
    firstAngle: intAttr(child(el, 'firstSliceAng'), 'val', 0),
    varyColors: isOn(child(el, 'varyColors')),
    series: [],
  };
  const groupLabels = labelFlags(child(el, 'dLbls'));

  children(el, 'ser').forEach((ser, i) => {
    const spPr = child(ser, 'spPr');
    const accent = theme.resolveColor(`accent${((firstSeriesIndex + i) % 6) + 1}`);
    const color = spPrColor(spPr, theme, kind === 'line') || accent;

    const pointColors = {};
    for (const dPt of children(ser, 'dPt')) {
      const c = spPrColor(child(dPt, 'spPr'), theme, false);
      if (c) pointColors[intAttr(child(dPt, 'idx'), 'val', -1)] = c;
    }

    const marker = valAttr(child(child(ser, 'marker'), 'symbol'), 'circle') !== 'none';
    const cat = child(ser, 'cat');
    const numericCat = findFirst(cat, 'numCache') || findFirst(cat, 'numLit');
    group.series.push({
      name: textOf(child(ser, 'tx')),
      color,
      pointColors,
      categories: cachedPoints(cat, false),
      categoryFormat: numericCat ? cachedFormat(cat) : undefined, // until formatDateCategories
      values: cachedPoints(child(ser, 'val'), true),
      formatCode: cachedFormat(child(ser, 'val')),
      labels: labelFlags(child(ser, 'dLbls')) || groupLabels,
      marker,
      // Only line series can be smoothed. A <c:smooth> without val means on; no element means off.
      smooth: kind === 'line' && child(ser, 'smooth') != null && isOn(child(ser, 'smooth')),
    });
  });
  return group;
}

/**
 * @param {string} chartXml
 * @param {ThemeContext} theme
 * @returns {ChartModel|null}  null when there is nothing we can draw
 */
export function parseChart(chartXml, theme) {
  const doc = parseXml(chartXml);
  const chartEl = findFirst(doc, 'chart');
  const plot = child(chartEl, 'plotArea');
  if (!plot) return null;

  const groups = [];
  let seriesIndex = 0;
  for (const el of plot.children) {
    const kind = KINDS[el.localName];
    if (!kind) continue;
    const group = parseGroup(el, kind, theme, seriesIndex);
    seriesIndex += group.series.length;
    if (group.series.length) groups.push(group);
  }
  if (!groups.length) return null;

  // A <c:title> without text of its own shows the series name for single-series charts.
  let title = null;
  const titleEl = child(chartEl, 'title');
  if (titleEl && !isOn(child(chartEl, 'autoTitleDeleted'))) {
    title = textOf(child(titleEl, 'tx')) || (groups.length === 1 && groups[0].series.length === 1 ? groups[0].series[0].name : null);
  } else if (titleEl) {
    title = textOf(child(titleEl, 'tx')) || null;
  }

  const valAx = child(plot, 'valAx');
  const scaling = child(valAx, 'scaling');
  const num = (el) => {
    const v = el ? parseFloat(valAttr(el)) : NaN;
    return Number.isFinite(v) ? v : null; // "1e999", "NaN" or garbage: no explicit limit
  };

  const dateAx = child(plot, 'dateAx');
  const catAx = dateAx || child(plot, 'catAx');
  const dateCategories = formatDateCategories(
    groups, numFmt(child(catAx, 'numFmt')), dateAx != null, isOn(child(doc.documentElement, 'date1904')),
  );

  const defRPr = findFirst(child(doc.documentElement, 'txPr'), 'defRPr');
  return {
    title: title || null,
    legend: child(chartEl, 'legend') ? valAttr(child(child(chartEl, 'legend'), 'legendPos'), 'r') : null,
    fontPt: defRPr?.hasAttribute('sz') ? intAttr(defRPr, 'sz', 1000) / 100 : 10,
    valueMin: num(child(scaling, 'min')),
    valueMax: num(child(scaling, 'max')),
    valueFormat: numFmt(child(valAx, 'numFmt')),
    showValueAxis: !isOn(child(valAx, 'delete')),
    showCategoryAxis: !isOn(child(catAx, 'delete')),
    dateCategories,
    palette: [1, 2, 3, 4, 5, 6].map((i) => theme.resolveColor(`accent${i}`)),
    groups,
  };
}
