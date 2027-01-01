// src/renderer/render-canvas.js
// Draws a SlideModel (from parse-slide.js) onto an HTML <canvas>.
//
// export async function renderSlide(slideModel, canvas, scale, dpr, options) → boolean
// export async function preloadSlideImages(slideModel) → void
// export function animationStepCount(slideModel) → number
//
// `scale` is CSS pixels per point. All model coordinates are in points.

import { drawFallbackBadge } from './fallback-notice.js';
import { drawChart } from './render-chart.js';
import { wrapContext } from './dark.js';
import { drawPdfOffscreen, fitDpr } from './render-pdf.js';

const LINE_HEIGHT = 1.2; // line box = font size × 1.2 (typical for Calibri/Arial)
const DESCENT = 0.25; // baseline sits this many em above the line box bottom
const SCRIPT_SCALE = 0.65; // super/subscript size

// ─── Fills ────────────────────────────────────────────────────────────────────

/** Returns a canvas fillStyle for solid/gradient fills, or null (none/image). */
function fillStyleFor(ctx, fill, x, y, w, h) {
  if (!fill) return null;
  if (fill.type === 'solid') return fill.color;
  if (fill.type !== 'gradient' || !fill.stops?.length) return null;

  const cx = x + w / 2;
  const cy = y + h / 2;
  let grd;
  if (fill.radial) {
    grd = ctx.createRadialGradient(cx, cy, 0, cx, cy, Math.max(w, h) / 2 || 1);
  } else {
    const a = ((fill.angle || 0) * Math.PI) / 180;
    const dx = Math.cos(a);
    const dy = Math.sin(a);
    const half = (Math.abs(w * dx) + Math.abs(h * dy)) / 2;
    grd = ctx.createLinearGradient(cx - dx * half, cy - dy * half, cx + dx * half, cy + dy * half);
  }
  for (const stop of fill.stops) {
    grd.addColorStop(Math.max(0, Math.min(1, stop.pos)), stop.color);
  }
  return grd;
}

const naturalSize = (img) => [img.naturalWidth ?? img.width, img.naturalHeight ?? img.height];

// ─── Images ───────────────────────────────────────────────────────────────────
//
// Images are decoded *before* a slide is drawn (see preloadSlideImages), so the
// draw phase is fully synchronous and a slide can be painted in one step.

// Memory budgets. Decoded pictures cost 4 bytes per pixel, so the image cache is limited
// by bytes rather than by count (a deck of large photos would otherwise hold gigabytes),
// and finished slides by pixels. A picture or slide that is being drawn is never dropped,
// so a single slide may exceed the budget while it is drawn.
const limits = {
  imageBytes: 512 * 1024 * 1024, // decoded pictures kept; the least recently used go first
  imagePixels: 100e6, // a bigger picture is decoded at a reduced size
  imageTimeoutMs: 30000, // never hang a render on a broken image
  renderPixels: 72e6, // finished slides kept (about eight full-screen slides on a 2× display)
};

// loadBlob function → { key, promise, img, retry, bytes, pins }; insertion order doubles as LRU order
const imageCache = new Map();
let imageBytes = 0;

/** Frees a decoded picture once nothing needs it any more. */
function release(entry) {
  if (entry.pins > 0 || imageCache.get(entry.key) === entry) return;
  entry.img?.close?.(); // ImageBitmap: free the pixels now rather than at garbage collection
  entry.img = null;
}

function dropImage(entry) {
  if (imageCache.get(entry.key) !== entry) return;
  imageCache.delete(entry.key);
  imageBytes -= entry.bytes;
  release(entry);
}

/** Drops the least recently used pictures, other than those being drawn, until under budget. */
function trimImages() {
  for (const entry of [...imageCache.values()]) {
    if (imageBytes <= limits.imageBytes) break;
    if (entry.pins === 0 && entry.bytes > 0) dropImage(entry);
  }
}

function touch(loadBlob, entry) {
  imageCache.delete(loadBlob);
  imageCache.set(loadBlob, entry);
}

/** Pixel size from an image file's header, or null if the format is not recognised. */
async function imageDimensions(blob) {
  const b = new Uint8Array(await blob.slice(0, 512 * 1024).arrayBuffer());
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const ascii = (at, n) => String.fromCharCode(...b.subarray(at, at + n));
  if (b.length >= 24 && b[0] === 0x89 && ascii(1, 3) === 'PNG') return [v.getUint32(16), v.getUint32(20)];
  if (b.length >= 10 && ascii(0, 3) === 'GIF') return [v.getUint16(6, true), v.getUint16(8, true)];
  if (b.length >= 26 && ascii(0, 2) === 'BM') return [Math.abs(v.getInt32(18, true)), Math.abs(v.getInt32(22, true))];
  if (b.length >= 30 && ascii(0, 4) === 'RIFF' && ascii(8, 4) === 'WEBP') {
    const chunk = ascii(12, 4);
    if (chunk === 'VP8 ') return [v.getUint16(26, true) & 0x3fff, v.getUint16(28, true) & 0x3fff];
    if (chunk === 'VP8L') return [1 + (((b[22] & 0x3f) << 8) | b[21]), 1 + (((b[24] & 0xf) << 10) | (b[23] << 2) | ((b[22] & 0xc0) >> 6))];
    if (chunk === 'VP8X') return [1 + (b[24] | (b[25] << 8) | (b[26] << 16)), 1 + (b[27] | (b[28] << 8) | (b[29] << 16))];
    return null;
  }
  if (b.length >= 4 && b[0] === 0xff && b[1] === 0xd8) {
    // JPEG: walk the segments to the start-of-frame marker.
    let at = 2;
    while (at + 9 < b.length) {
      if (b[at] !== 0xff) return null;
      const marker = b[at + 1];
      if (marker === 0xff) { at++; continue; }
      if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
        return [v.getUint16(at + 7), v.getUint16(at + 5)];
      }
      if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) { at += 2; continue; }
      at += 2 + v.getUint16(at + 2);
    }
  }
  return null;
}

/** Size [w, h] that keeps a w×h picture's aspect ratio within `limits.imagePixels`, or null if it fits. */
function reducedSize(w, h) {
  if (!(w > 0 && h > 0) || w * h <= limits.imagePixels) return null;
  const k = Math.sqrt(limits.imagePixels / (w * h));
  return [Math.max(1, Math.floor(w * k)), Math.max(1, Math.floor(h * k))];
}

/** Browsers cannot decode TIFF: tiff.js does, and is loaded only when one is met. */
async function decodeTiffBlob(blob) {
  const { decodeTiff } = await import('./tiff.js');
  const { width, height, data } = await decodeTiff(new Uint8Array(await blob.arrayBuffer()), limits.imagePixels);
  return createImageBitmap(new ImageData(data, width, height));
}

/**
 * Decodes a Blob, preferring createImageBitmap (off the main thread). A picture larger
 * than `limits.imagePixels` (size read from its header) is decoded straight to a reduced
 * size with the same aspect ratio; crops are fractions, so they still draw correctly.
 */
async function decodeBlob(blob) {
  if (blob.type === 'image/tiff') return decodeTiffBlob(blob);
  const size = await imageDimensions(blob).catch(() => null);
  const reduced = size && reducedSize(size[0], size[1]);
  if (typeof createImageBitmap === 'function' && blob.type !== 'image/svg+xml') {
    try {
      if (!reduced) return await createImageBitmap(blob);
      return await createImageBitmap(blob, { resizeWidth: reduced[0], resizeHeight: reduced[1], resizeQuality: 'high' });
    } catch (err) {
      // An <img> would decode an oversized picture at full size: give up instead.
      if (reduced) throw new Error(`picture too large to decode (${size[0]}×${size[1]} pixels): ${err}`);
      // otherwise fall through to <img>, which handles more formats
    }
  }
  const url = URL.createObjectURL(blob);
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    // Size unknown until decoded (no recognised header): reduce it now if it is too large.
    const late = typeof createImageBitmap === 'function' && reducedSize(img.naturalWidth, img.naturalHeight);
    if (late) return await createImageBitmap(img, { resizeWidth: late[0], resizeHeight: late[1], resizeQuality: 'high' });
    return img;
  } finally {
    URL.revokeObjectURL(url);
  }
}

/**
 * The cache entry for a lazy media loader, starting the decode if needed.
 * `entry.promise` resolves to the image, or to null on failure; `entry.retry` is then
 * true if the failure may be temporary (it timed out), and such entries are dropped so
 * the next render tries again. Any other failure is kept: unzip.js keeps a failed read's
 * rejected promise, and undecodable bytes stay undecodable, so retrying cannot help.
 */
function imageEntry(loadBlob) {
  const cached = imageCache.get(loadBlob);
  if (cached) {
    touch(loadBlob, cached);
    return cached;
  }

  const entry = { key: loadBlob, img: null, retry: false, promise: null, bytes: 0, pins: 0 };
  let timer;
  let timedOut = false;
  const timeout = new Promise((_, reject) => {
    timer = setTimeout(() => {
      timedOut = true;
      reject(new Error(`timed out after ${limits.imageTimeoutMs / 1000}s`));
    }, limits.imageTimeoutMs);
  });
  const decode = Promise.resolve().then(loadBlob).then(decodeBlob);
  decode.then((img) => { if (timedOut) img?.close?.(); }, () => {}); // a late picture nobody will draw
  entry.promise = Promise.race([decode, timeout])
    .then((img) => {
      entry.img = img;
      if (imageCache.get(loadBlob) === entry) {
        const [w, h] = naturalSize(img);
        entry.bytes = Math.max(1, w * h * 4);
        imageBytes += entry.bytes;
        trimImages();
      } else {
        release(entry); // dropped (cleared) while it was decoding
      }
      return entry.img;
    })
    .catch((err) => {
      console.warn('[Opendeck] Image failed to load:', err);
      entry.retry = timedOut;
      if (entry.retry) dropImage(entry);
      return null;
    })
    .finally(() => clearTimeout(timer));
  touch(loadBlob, entry);
  return entry;
}

/** Decodes the image behind a lazy media loader. Resolves to null on failure. */
export function loadImage(loadBlob) {
  return loadBlob ? imageEntry(loadBlob).promise : Promise.resolve(null);
}

// The images of the slide being drawn, decoded for that draw (loader → image or null).
// Set only for the duration of one (synchronous) slide draw, so a picture that another
// render evicted from the cache meanwhile is still drawn.
let imagesNow = null;

/** The decoded image for a loader, or null (not loaded or failed). */
function loadedImage(loadBlob) {
  if (!loadBlob) return null;
  if (imagesNow?.has(loadBlob)) return imagesNow.get(loadBlob);
  return imageCache.get(loadBlob)?.img || null;
}

/** Every image loader a slide needs: background, shapes, fills, group children. */
function collectImageLoaders(slide) {
  const loaders = new Set();
  const visit = (shape) => {
    if (!shape) return;
    if (shape.type === 'image' && shape.loadBlob) loaders.add(shape.loadBlob);
    if (shape.fill?.type === 'image' && shape.fill.loadBlob) loaders.add(shape.fill.loadBlob);
    for (const child of shape.shapes || []) visit(child);
  };
  if (slide.background?.type === 'image' && slide.background.loadBlob) loaders.add(slide.background.loadBlob);
  for (const shape of slide.shapes || []) visit(shape);
  return [...loaders];
}

/** Starts decoding every image of a slide in parallel; resolves when all are ready. */
export async function preloadSlideImages(slide) {
  await Promise.all(collectImageLoaders(slide).map(loadImage));
}

/**
 * Decodes every image of a slide for one draw and keeps them from being evicted until
 * `done()` is called. `final` is false if a failure may be temporary, in which case the
 * drawn slide must not be cached.
 */
async function slideImages(slide) {
  const entries = collectImageLoaders(slide).map(imageEntry);
  for (const e of entries) e.pins++;
  const done = () => {
    for (const e of entries) {
      e.pins--;
      release(e);
    }
    trimImages();
  };
  try {
    await Promise.all(entries.map((e) => e.promise));
  } catch (err) {
    done();
    throw err;
  }
  return {
    images: new Map(entries.map((e) => [e.key, e.img])),
    final: entries.every((e) => e.img || !e.retry),
    done,
  };
}


/** Draws an image into (x, y, w, h), optionally cropping with fractions {l,t,r,b}. */
function blit(ctx, img, crop, x, y, w, h) {
  if (!crop) {
    ctx.drawImage(img, x, y, w, h);
    return;
  }
  const [iw, ih] = naturalSize(img);
  const sw = iw * (1 - crop.l - crop.r);
  const sh = ih * (1 - crop.t - crop.b);
  if (sw > 0 && sh > 0) ctx.drawImage(img, crop.l * iw, crop.t * ih, sw, sh, x, y, w, h);
}

// ─── Picture fills ────────────────────────────────────────────────────────────

const DUOTONE_PIXELS = 4e6; // a recoloured picture is kept at most this large
const recoloured = new WeakMap(); // decoded picture → { key, canvas }

const rgbOf = (css) => (css.startsWith('#')
  ? [1, 3, 5].map((i) => parseInt(css.slice(i, i + 2), 16))
  : css.match(/[\d.]+/g).slice(0, 3).map(Number));

/** `img` with its brightness mapped from the first colour (black) to the second (white). */
function duotoned(img, colors) {
  const key = colors.join();
  const hit = recoloured.get(img);
  if (hit?.key === key) return hit.canvas;
  const [iw, ih] = naturalSize(img);
  const k = Math.min(1, Math.sqrt(DUOTONE_PIXELS / (iw * ih)));
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(iw * k));
  canvas.height = Math.max(1, Math.round(ih * k));
  const g = canvas.getContext('2d', { willReadFrequently: true });
  g.drawImage(img, 0, 0, canvas.width, canvas.height);
  const data = g.getImageData(0, 0, canvas.width, canvas.height);
  const d = data.data;
  const [dark, light] = colors.map(rgbOf);
  for (let i = 0; i < d.length; i += 4) {
    const l = (0.2126 * d[i] + 0.7152 * d[i + 1] + 0.0722 * d[i + 2]) / 255;
    for (let c = 0; c < 3; c++) d[i + c] = dark[c] + (light[c] - dark[c]) * l;
  }
  g.putImageData(data, 0, 0);
  recoloured.set(img, { key, canvas });
  return canvas;
}

const TILE_PIXELS = 4e6; // largest tile built for a cropped or mirrored picture

/** The picture one repeat of a tiled fill shows: cropped, and doubled where it mirrors. */
function tileSource(img, crop, flipX, flipY) {
  if (!crop && !flipX && !flipY) return img;
  const [iw, ih] = naturalSize(img);
  const cw = iw * (1 - (crop?.l ?? 0) - (crop?.r ?? 0));
  const ch = ih * (1 - (crop?.t ?? 0) - (crop?.b ?? 0));
  if (!(cw > 0 && ch > 0)) return null;
  const [nx, ny] = [flipX ? 2 : 1, flipY ? 2 : 1];
  const k = Math.min(1, Math.sqrt(TILE_PIXELS / (cw * ch * nx * ny)));
  const w = Math.max(1, Math.round(cw * k));
  const h = Math.max(1, Math.round(ch * k));
  const canvas = document.createElement('canvas');
  canvas.width = w * nx;
  canvas.height = h * ny;
  const g = canvas.getContext('2d');
  for (let i = 0; i < nx; i++) {
    for (let j = 0; j < ny; j++) {
      g.save();
      g.translate(i ? 2 * w : 0, j ? 2 * h : 0);
      g.scale(i ? -1 : 1, j ? -1 : 1);
      blit(g, img, crop, 0, 0, w, h);
      g.restore();
    }
  }
  return canvas;
}

/**
 * Draws a picture fill over the box (x, y, w, h). A stretched picture is cut to the
 * current clip by the caller; a tiled one fills the current path. K: pixels per point.
 */
function drawImageFill(ctx, fill, img, x, y, w, h, K) {
  const picture = fill.duotone ? duotoned(img, fill.duotone) : img;
  const { tile, crop } = fill;
  if (!tile) {
    blit(ctx, picture, crop, x, y, w, h);
    return;
  }
  // A tile is the picture's printed size (pixels at its own resolution), scaled.
  const [iw, ih] = naturalSize(img);
  const [dpiX, dpiY] = fill.loadBlob.dpi ?? [96, 96];
  const size = (pixels, cut, dpi, scale) => Math.max(0.5, (pixels * (1 - cut) * 72 * scale * K) / dpi);
  const tw = size(iw, (crop?.l ?? 0) + (crop?.r ?? 0), dpiX, tile.sx);
  const th = size(ih, (crop?.t ?? 0) + (crop?.b ?? 0), dpiY, tile.sy);
  const source = tileSource(picture, crop, tile.flipX, tile.flipY);
  if (!source) return;
  const [sw, sh] = naturalSize(source);
  // A pattern costs the same however many tiles fit, unlike drawing them one by one.
  const pattern = ctx.createPattern(source, 'repeat');
  if (!pattern) return;
  pattern.setTransform(new DOMMatrix([
    (tw * (tile.flipX ? 2 : 1)) / sw, 0, 0, (th * (tile.flipY ? 2 : 1)) / sh,
    x + (w - tw) * tile.ax + tile.tx * K, y + (h - th) * tile.ay + tile.ty * K,
  ]));
  ctx.save();
  ctx.globalAlpha *= fill.alpha ?? 1;
  ctx.fillStyle = pattern;
  ctx.fill();
  ctx.restore();
}

// ─── Geometry ─────────────────────────────────────────────────────────────────

function regularPolygon(ctx, sides, x, y, w, h, startAngle) {
  for (let i = 0; i < sides; i++) {
    const a = startAngle + (i * 2 * Math.PI) / sides;
    const px = x + w / 2 + (w / 2) * Math.cos(a);
    const py = y + h / 2 + (h / 2) * Math.sin(a);
    if (i === 0) ctx.moveTo(px, py);
    else ctx.lineTo(px, py);
  }
  ctx.closePath();
}

function polygon(ctx, points) {
  points.forEach(([px, py], i) => (i === 0 ? ctx.moveTo(px, py) : ctx.lineTo(px, py)));
  ctx.closePath();
}

/** Builds a freeform (<a:custGeom>) path scaled into the box (x, y, w, h). */
function buildCustomPath(ctx, paths, x, y, w, h) {
  ctx.beginPath();
  let anyFill = false;
  for (const p of paths) {
    const sx = p.w ? w / p.w : 1;
    const sy = p.h ? h / p.h : 1;
    let cx = 0; // current point, in the path's own units
    let cy = 0;
    let startX = 0;
    let startY = 0;
    for (const cmd of p.cmds) {
      switch (cmd[0]) {
        case 'M':
          ctx.moveTo(x + cmd[1] * sx, y + cmd[2] * sy);
          [, cx, cy] = cmd;
          [startX, startY] = [cx, cy];
          break;
        case 'L':
          ctx.lineTo(x + cmd[1] * sx, y + cmd[2] * sy);
          [, cx, cy] = cmd;
          break;
        case 'C':
          ctx.bezierCurveTo(x + cmd[1] * sx, y + cmd[2] * sy, x + cmd[3] * sx, y + cmd[4] * sy, x + cmd[5] * sx, y + cmd[6] * sy);
          [cx, cy] = [cmd[5], cmd[6]];
          break;
        case 'Q':
          ctx.quadraticCurveTo(x + cmd[1] * sx, y + cmd[2] * sy, x + cmd[3] * sx, y + cmd[4] * sy);
          [cx, cy] = [cmd[3], cmd[4]];
          break;
        case 'A': {
          // Arc continuing from the current point: it starts at angle stAng on an ellipse (wR, hR).
          const [, wR, hR, st, sw] = cmd;
          const start = (st * Math.PI) / 180;
          const end = start + (sw * Math.PI) / 180;
          const centerX = cx - wR * Math.cos(start);
          const centerY = cy - hR * Math.sin(start);
          ctx.ellipse(x + centerX * sx, y + centerY * sy, Math.abs(wR * sx), Math.abs(hR * sy), 0, start, end, sw < 0);
          cx = centerX + wR * Math.cos(end);
          cy = centerY + hR * Math.sin(end);
          break;
        }
        case 'Z':
          ctx.closePath();
          [cx, cy] = [startX, startY];
          break;
        default: break;
      }
    }
    if (p.fill) anyFill = true;
  }
  return { open: !anyFill };
}

/**
 * Builds the path for a preset geometry.
 * @returns {{ open: boolean, points?: number[][] }}  open = line-like (no fill);
 *          points = polyline used to orient arrowheads.
 */
function buildPath(ctx, geometry, x, y, w, h, adj, custom) {
  if (geometry === 'custom' && custom) return buildCustomPath(ctx, custom, x, y, w, h);
  ctx.beginPath();
  switch (geometry) {
    case 'line':
    case 'straightConnector1': {
      const points = [[x, y], [x + w, y + h]];
      ctx.moveTo(...points[0]);
      ctx.lineTo(...points[1]);
      return { open: true, points };
    }
    case 'bentConnector2': {
      const points = [[x, y], [x + w, y], [x + w, y + h]];
      points.forEach(([px, py], i) => (i ? ctx.lineTo(px, py) : ctx.moveTo(px, py)));
      return { open: true, points };
    }
    case 'bentConnector3':
    case 'bentConnector4':
    case 'bentConnector5': {
      const mid = x + w * (adj ?? 0.5);
      const points = [[x, y], [mid, y], [mid, y + h], [x + w, y + h]];
      points.forEach(([px, py], i) => (i ? ctx.lineTo(px, py) : ctx.moveTo(px, py)));
      return { open: true, points };
    }
    case 'curvedConnector2':
    case 'curvedConnector3':
    case 'curvedConnector4':
    case 'curvedConnector5': {
      ctx.moveTo(x, y);
      ctx.bezierCurveTo(x + w / 2, y, x + w / 2, y + h, x + w, y + h);
      return { open: true, points: [[x, y], [x + w, y + h]] };
    }

    case 'ellipse':
    case 'oval':
      ctx.ellipse(x + w / 2, y + h / 2, Math.abs(w / 2), Math.abs(h / 2), 0, 0, Math.PI * 2);
      break;

    case 'roundRect':
    case 'flowChartAlternateProcess': {
      const r = Math.min(Math.abs(w), Math.abs(h)) * Math.min(0.5, adj ?? 0.16667);
      ctx.roundRect(x, y, w, h, r);
      break;
    }
    case 'flowChartTerminator':
      ctx.roundRect(x, y, w, h, Math.min(Math.abs(w), Math.abs(h)) / 2);
      break;

    case 'triangle':
    case 'isosTriangle':
      polygon(ctx, [[x + w * (adj ?? 0.5), y], [x + w, y + h], [x, y + h]]);
      break;
    case 'rtTriangle':
      polygon(ctx, [[x, y], [x + w, y + h], [x, y + h]]);
      break;
    case 'parallelogram': {
      const skew = w * Math.min(0.5, adj ?? 0.25);
      polygon(ctx, [[x + skew, y], [x + w, y], [x + w - skew, y + h], [x, y + h]]);
      break;
    }
    case 'trapezoid': {
      const inset = Math.min(w, h) * Math.min(0.5, adj ?? 0.25);
      polygon(ctx, [[x + inset, y], [x + w - inset, y], [x + w, y + h], [x, y + h]]);
      break;
    }
    case 'diamond':
    case 'flowChartDecision':
      polygon(ctx, [[x + w / 2, y], [x + w, y + h / 2], [x + w / 2, y + h], [x, y + h / 2]]);
      break;
    case 'pentagon':
      regularPolygon(ctx, 5, x, y, w, h, -Math.PI / 2);
      break;
    case 'hexagon': {
      const inset = w * Math.min(0.5, adj ?? 0.25);
      polygon(ctx, [[x + inset, y], [x + w - inset, y], [x + w, y + h / 2], [x + w - inset, y + h], [x + inset, y + h], [x, y + h / 2]]);
      break;
    }
    case 'octagon': {
      const c = Math.min(w, h) * Math.min(0.5, adj ?? 0.29289);
      polygon(ctx, [[x + c, y], [x + w - c, y], [x + w, y + c], [x + w, y + h - c], [x + w - c, y + h], [x + c, y + h], [x, y + h - c], [x, y + c]]);
      break;
    }
    case 'homePlate': {
      const tip = Math.min(w, h) * (adj ?? 0.5);
      polygon(ctx, [[x, y], [x + w - tip, y], [x + w, y + h / 2], [x + w - tip, y + h], [x, y + h]]);
      break;
    }
    case 'chevron': {
      const tip = Math.min(w, h) * (adj ?? 0.5);
      polygon(ctx, [[x, y], [x + w - tip, y], [x + w, y + h / 2], [x + w - tip, y + h], [x, y + h], [x + tip, y + h / 2]]);
      break;
    }
    case 'rightArrow':
    case 'leftArrow': {
      const body = (adj ?? 0.5) * h; // shaft thickness
      const head = Math.min(h, w) * 0.5;
      const top = y + (h - body) / 2;
      const pts = [[x, top], [x + w - head, top], [x + w - head, y], [x + w, y + h / 2], [x + w - head, y + h], [x + w - head, top + body], [x, top + body]];
      polygon(ctx, geometry === 'leftArrow' ? pts.map(([px, py]) => [x + w - (px - x), py]) : pts);
      break;
    }
    case 'upArrow':
    case 'downArrow': {
      const body = (adj ?? 0.5) * w;
      const head = Math.min(h, w) * 0.5;
      const left = x + (w - body) / 2;
      const pts = [[left, y + h], [left, y + head], [x, y + head], [x + w / 2, y], [x + w, y + head], [left + body, y + head], [left + body, y + h]];
      polygon(ctx, geometry === 'downArrow' ? pts.map(([px, py]) => [px, y + h - (py - y)]) : pts);
      break;
    }
    case 'plus': {
      const c = Math.min(w, h) * (adj ?? 0.25);
      polygon(ctx, [[x + c, y], [x + w - c, y], [x + w - c, y + c], [x + w, y + c], [x + w, y + h - c], [x + w - c, y + h - c], [x + w - c, y + h], [x + c, y + h], [x + c, y + h - c], [x, y + h - c], [x, y + c], [x + c, y + c]]);
      break;
    }
    case 'star4': case 'star5': case 'star6': case 'star8': case 'star10': case 'star12': {
      const points = parseInt(geometry.replace('star', ''), 10);
      const outer = Math.min(w, h) / 2;
      const inner = outer * (points === 4 ? 0.38 : 0.45);
      for (let i = 0; i < points * 2; i++) {
        const a = (i * Math.PI) / points - Math.PI / 2;
        const r = i % 2 === 0 ? outer : inner;
        const px = x + w / 2 + r * Math.cos(a);
        const py = y + h / 2 + r * Math.sin(a);
        if (i === 0) ctx.moveTo(px, py);
        else ctx.lineTo(px, py);
      }
      ctx.closePath();
      break;
    }
    default:
      // rect and any geometry we don't know → rectangle
      ctx.rect(x, y, w, h);
  }
  return { open: false };
}

const DASHES = {
  dash: [4, 3], sysDash: [3, 1], dot: [1, 2], sysDot: [1, 1], lgDash: [8, 3],
  dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3], sysDashDot: [3, 1, 1, 1],
  lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

/** Strokes the current path with a model Line and draws arrowheads. */
function strokeLine(ctx, line, points, K) {
  const lw = Math.max(0.5, line.width * K);
  ctx.strokeStyle = line.color;
  ctx.lineWidth = lw;
  ctx.setLineDash((DASHES[line.dash] || []).map((d) => d * Math.max(lw, 1)));
  ctx.stroke();
  ctx.setLineDash([]);

  if (!points || points.length < 2) return;
  const sizeOf = (v) => ({ sm: 2, med: 3, lg: 5 }[v] || 3) * Math.max(lw, 1.5);
  const arrow = (end, from, to) => {
    if (!end) return;
    const len = sizeOf(end.len);
    const wid = sizeOf(end.w);
    const angle = Math.atan2(to[1] - from[1], to[0] - from[0]);
    ctx.save();
    ctx.translate(to[0], to[1]);
    ctx.rotate(angle);
    ctx.fillStyle = line.color;
    ctx.beginPath();
    if (end.type === 'oval') {
      ctx.ellipse(0, 0, len / 2, wid / 2, 0, 0, Math.PI * 2);
    } else if (end.type === 'diamond') {
      ctx.moveTo(len / 2, 0); ctx.lineTo(0, wid / 2); ctx.lineTo(-len / 2, 0); ctx.lineTo(0, -wid / 2); ctx.closePath();
    } else {
      ctx.moveTo(0, 0); ctx.lineTo(-len, wid / 2); ctx.lineTo(-len, -wid / 2); ctx.closePath();
    }
    ctx.fill();
    ctx.restore();
  };
  const n = points.length;
  arrow(line.head, points[1], points[0]);
  arrow(line.tail, points[n - 2], points[n - 1]);
}

// ─── Text layout ──────────────────────────────────────────────────────────────

function fontString(sizePx, bold, italic, family) {
  return `${italic ? 'italic ' : ''}${bold ? '700' : '400'} ${sizePx}px "${family || 'Calibri'}", Calibri, Arial, sans-serif`;
}

const ROMAN = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];

function formatAutoNumber(n, type) {
  const alpha = (v) => {
    let s = '';
    for (let k = v; k > 0; k = Math.floor((k - 1) / 26)) s = String.fromCharCode(97 + ((k - 1) % 26)) + s;
    return s;
  };
  const roman = (v) => {
    let s = '';
    for (const [val, sym] of ROMAN) while (v >= val) { s += sym; v -= val; }
    return s;
  };
  const t = type || 'arabicPeriod';
  let body;
  if (t.startsWith('alphaUc')) body = alpha(n).toUpperCase();
  else if (t.startsWith('alphaLc')) body = alpha(n);
  else if (t.startsWith('romanUc')) body = roman(n).toUpperCase();
  else if (t.startsWith('romanLc')) body = roman(n);
  else body = String(n);
  if (t.endsWith('ParenBoth')) return `(${body})`;
  if (t.endsWith('ParenR')) return `${body})`;
  if (t.endsWith('Plain')) return body;
  return `${body}.`;
}

// Chinese and Japanese text: ideographs, kana and full-width punctuation.
const CJK = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u3000-\u303f\u30fc\uff00-\uffef]/u;
// Line-breaking rules (kinsoku): characters that may not start a line…
const NO_START = /^[)\]}>,.:;!?%、。，．：；！？）］｝〉》」』】〕〗〙〟’”｣､・ーゝゞヽヾ々〻ぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶㇰ-ㇿ‐゠–〜～…‥]/u;
// …and characters that may not end one.
const NO_END = /[([{<（［｛〈《「『【〔〖〘〝‘“｢]$/u;

const segmenter = (granularity) => (typeof Intl !== 'undefined' && Intl.Segmenter ? new Intl.Segmenter('ja', { granularity }) : null);
const wordSegmenter = segmenter('word');
const graphemeSegmenter = segmenter('grapheme');

function graphemes(str) {
  return graphemeSegmenter ? Array.from(graphemeSegmenter.segment(str), (s) => s.segment) : Array.from(str);
}

/**
 * Offsets in a Chinese/Japanese paragraph's text where a line may break without a space:
 * word boundaries next to a CJK character, unless the next character is closing punctuation
 * (or the previous one opening punctuation). Latin words inside the paragraph stay whole.
 */
function cjkBreaks(str) {
  const bounds = wordSegmenter
    ? Array.from(wordSegmenter.segment(str), (s) => s.index)
    : Array.from(str).reduce((acc, ch) => (acc.push(acc[acc.length - 1] + ch.length), acc), [0]);
  const breaks = new Set();
  for (const i of bounds) {
    if (i <= 0 || i >= str.length) continue;
    const before = graphemes(str.slice(Math.max(0, i - 2), i)).pop();
    const after = String.fromCodePoint(str.codePointAt(i));
    if (/\s/.test(before) || /\s/.test(after)) continue;
    if (!CJK.test(before) && !CJK.test(after)) continue;
    if (NO_START.test(after) || NO_END.test(before)) continue;
    breaks.add(i);
  }
  return breaks;
}

/**
 * Lays out the paragraphs of a text block.
 * Returns lines positioned relative to the top of the text area.
 */
function layoutText(ctx, text, innerW, K, fontScale, lnReduction) {
  const lines = [];
  const counters = [];
  let y = 0;

  const spacingPx = (spc, sizePx) => {
    if (!spc) return 0;
    return spc.pts != null ? spc.pts * K : spc.pct * sizePx * LINE_HEIGHT;
  };

  text.paragraphs.forEach((p, pi) => {
    const marL = p.marL * K;
    const indent = p.indent * K;
    const visible = p.runs.some((r) => r.text.trim() !== '');

    // Auto-number bookkeeping: deeper levels restart after a shallower paragraph.
    for (let l = p.level + 1; l < counters.length; l++) counters[l] = undefined;
    let bulletLabel = null;
    if (p.bullet && visible) {
      if (p.bullet.kind === 'auto') {
        counters[p.level] = (counters[p.level] ?? (p.bullet.start || 1) - 1) + 1;
        bulletLabel = formatAutoNumber(counters[p.level], p.bullet.type);
      } else {
        counters[p.level] = undefined;
        bulletLabel = p.bullet.char;
      }
    } else {
      counters[p.level] = undefined;
    }

    // Tokenize runs into words / spaces / forced breaks.
    // Chinese and Japanese have no spaces: such paragraphs also break between words
    // (Intl.Segmenter), and `glue` marks a token that may not start a line.
    const cjk = p.runs.some((r) => CJK.test(r.text));
    const breaks = cjk ? cjkBreaks(p.runs.map((r) => r.text).join('')) : null;
    const tokens = [];
    let offset = 0; // position of the current run in the paragraph text
    for (const run of p.runs) {
      const scripted = run.baseline !== 0;
      const sizePx = run.size * fontScale * K * (scripted ? SCRIPT_SCALE : 1);
      const font = fontString(sizePx, run.bold, run.italic, run.font);
      ctx.font = font;
      const push = (str, space, glue) => tokens.push({
        str, space, w: ctx.measureText(str).width, glue,
        font, size: sizePx, color: run.color, underline: run.underline, strike: run.strike, link: run.link,
        dy: scripted ? -run.baseline * run.size * fontScale * K : 0,
      });
      let at = offset;
      run.text.split('\n').forEach((part, i) => {
        if (i > 0) {
          tokens.push({ br: true, size: sizePx });
          at += 1;
        }
        for (const piece of part.split(/(\s+)/)) {
          if (!piece) continue;
          const space = /^\s+$/.test(piece);
          if (!breaks || space) {
            // A word continued from the previous run (formatting changed mid-word) is glued
            // to it, so the line never breaks inside the word.
            const prev = tokens[tokens.length - 1];
            push(piece, space, !space && !!prev && !prev.br && !prev.space);
          } else {
            // Split the word at break opportunities; the first piece is glued to a
            // preceding non-space token unless a break is allowed there.
            let from = 0;
            for (let k = 1; k <= piece.length; k++) {
              if (k < piece.length && !breaks.has(at + k)) continue;
              const start = at + from;
              push(piece.slice(from, k), false, start > 0 && !breaks.has(start));
              from = k;
            }
          }
          at += piece.length;
        }
      });
      offset += run.text.length;
    }

    const firstSize = (tokens.find((t) => !t.br) || { size: p.endSize * fontScale * K }).size;
    const bulletW = bulletLabel ? firstSize * 0.9 : 0;
    const bulletX = marL + indent;
    const textStartFirst = bulletLabel ? Math.max(marL, bulletX + bulletW) : marL + indent;

    if (pi > 0) y += spacingPx(p.spcBef, firstSize);

    const paraLines = [];
    const newLine = () => ({ tokens: [], w: 0, size: 0, hasWord: false });
    let cur = newLine();
    const availFor = (isFirst) => Math.max(1, innerW - (isFirst ? textStartFirst : marL));
    const wraps = text.bodyPr.wrap !== false;
    const breakLine = () => {
      while (cur.tokens.length && cur.tokens[cur.tokens.length - 1].space) cur.w -= cur.tokens.pop().w;
      paraLines.push(cur);
      cur = newLine();
    };
    const add = (tok) => {
      cur.tokens.push(tok);
      cur.w += tok.w;
      cur.hasWord = true;
      cur.size = Math.max(cur.size, tok.size);
    };
    for (let i = 0; i < tokens.length; i++) {
      const tok = tokens[i];
      if (tok.br) {
        cur.size = Math.max(cur.size, tok.size);
        paraLines.push(cur);
        cur = newLine();
        continue;
      }
      if (tok.space) {
        if (cur.hasWord || paraLines.length === 0) {
          cur.tokens.push(tok);
          cur.w += tok.w;
        }
        continue;
      }
      // A word and the tokens glued to it (the rest of a word split across runs, or in
      // Chinese/Japanese text the pieces that may not start a line) move as one.
      let end = i + 1;
      let clusterW = tok.w;
      while (end < tokens.length && tokens[end].glue && !tokens[end].br && !tokens[end].space) clusterW += tokens[end++].w;
      if (wraps && cur.hasWord && cur.w + clusterW > availFor(paraLines.length === 0)) breakLine();
      const cluster = tokens.slice(i, end);
      i = end - 1;
      if (!(cjk && wraps && clusterW > availFor(paraLines.length === 0))) {
        cluster.forEach(add);
        continue;
      }
      // Wider than a whole line: split between characters. Closing punctuation that
      // does not fit takes the character before it to the next line; if there is none,
      // it hangs past the edge rather than start a line.
      for (const t of cluster) {
        ctx.font = t.font;
        const emit = (gs) => {
          if (!gs.length) return;
          const str = gs.join('');
          add({ ...t, str, w: ctx.measureText(str).width });
        };
        // The piece's width and where its trailing run of line-start punctuation begins are
        // kept up to date as characters are added, so a long run of such punctuation (which
        // can never be broken) costs linear, not quadratic, time. Adding a character adds
        // its width plus the kerning with the previous one.
        const width = (s) => ctx.measureText(s).width;
        let piece = [];
        let pieceW = 0;
        let tail = 0; // piece[tail..] are all characters that may not start a line
        const append = (g) => {
          const prev = piece[piece.length - 1];
          pieceW += prev === undefined ? width(g) : width(prev + g) - width(prev);
          if (!NO_START.test(g)) tail = piece.length + 1;
          piece.push(g);
        };
        const reset = (gs) => {
          piece = [];
          pieceW = 0;
          tail = 0;
          gs.forEach(append);
        };
        for (const g of graphemes(t.str)) {
          const prev = piece[piece.length - 1];
          const nextW = pieceW + (prev === undefined ? width(g) : width(prev + g) - width(prev));
          const fits = cur.w + nextW <= availFor(paraLines.length === 0);
          if (fits || (!piece.length && !cur.hasWord)) {
            append(g);
            continue;
          }
          // Break before g, or, if g may not start a line, before the character that
          // precedes the run of such characters ending the piece.
          let k = piece.length;
          if (NO_START.test(g)) k = piece.length ? Math.max(0, tail - 1) : -1;
          if (k > 0 || (k === 0 && cur.hasWord && !NO_START.test(piece[0] ?? g))) {
            emit(piece.slice(0, k));
            breakLine();
            reset([...piece.slice(k), g]);
          } else {
            append(g);
          }
        }
        emit(piece);
      }
    }
    paraLines.push(cur);

    paraLines.forEach((line, li) => {
      const size = line.size || p.endSize * fontScale * K;
      let box;
      if (p.lnSpc?.pts != null) box = p.lnSpc.pts * K;
      else box = size * LINE_HEIGHT * Math.max(0.3, (p.lnSpc?.pct ?? 1) - lnReduction);
      const isFirst = li === 0;
      lines.push({
        tokens: line.tokens, w: line.w, size, top: y, box,
        baseline: y + box - size * DESCENT,
        x0: isFirst ? textStartFirst : marL,
        avail: availFor(isFirst),
        align: p.align,
        last: li === paraLines.length - 1,
        para: pi,
        bullet: isFirst && bulletLabel ? { label: bulletLabel, x: bulletX, def: p.bullet, run: p.runs[0], size: firstSize } : null,
      });
      y += box;
    });
    y += spacingPx(p.spcAft, firstSize);
  });

  return { lines, height: y };
}

/**
 * While a slide is drawn for the viewer, every word that is painted is also recorded here
 * (position, font and the canvas transform), so the viewer can lay selectable text over the canvas.
 */
let textSink = null;
let textLineId = 0;

/** Height (current-transform pixels) a text block needs in a box `w` wide, insets included. */
function textBlockHeight(ctx, text, w, K) {
  if (!text?.paragraphs?.length || w <= 0) return 0;
  const { l, t, r, b } = text.bodyPr;
  const innerW = Math.max(1, w - (l + r) * K);
  return layoutText(ctx, text, innerW, K, 1, 0).height + (t + b) * K;
}

/**
 * Draws a text block inside the box (x, y, w, h) in current-transform pixels.
 * Paragraphs whose index is in `hiddenParas` (a build step not yet played) keep their
 * place in the layout but are not painted, so revealing them never moves the others.
 */
function drawTextBlock(ctx, text, x, y, w, h, K, hiddenParas = null) {
  if (!text?.paragraphs?.length || w <= 0) return;
  const { l, t, r, b, anchor, autofit, fontScale: given, lnSpcReduction } = text.bodyPr;
  const innerW = Math.max(1, w - (l + r) * K);
  const innerH = h - (t + b) * K;

  let layout;
  if (autofit === 'norm' && given == null) {
    // No stored scale: shrink until the text fits (down to 50%).
    let scale = 1;
    layout = layoutText(ctx, text, innerW, K, scale, 0);
    while (layout.height > innerH && scale > 0.5) {
      scale -= 0.1;
      layout = layoutText(ctx, text, innerW, K, scale, scale < 0.9 ? 0.1 : 0);
    }
  } else {
    layout = layoutText(ctx, text, innerW, K, autofit === 'norm' ? given : 1, autofit === 'norm' ? lnSpcReduction : 0);
  }

  const offsetY = anchor === 'ctr' ? (innerH - layout.height) / 2 : anchor === 'b' ? innerH - layout.height : 0;
  const left = x + l * K;
  const top = y + t * K + offsetY;

  ctx.save();
  ctx.textBaseline = 'alphabetic';
  ctx.textAlign = 'left';
  // Inside a flipped group the transform is a mirror image: flip the text back around the
  // middle of its box, so it stays readable (a vertical flip then shows it upside down,
  // as PowerPoint does).
  const m = ctx.getTransform();
  if (m.a * m.d - m.b * m.c < 0) {
    ctx.translate(x + w / 2, 0);
    ctx.scale(-1, 1);
    ctx.translate(-(x + w / 2), 0);
  }

  for (const line of layout.lines) {
    if (hiddenParas?.has(line.para)) continue;
    const base = top + line.baseline;
    const lineId = textLineId++;

    if (line.bullet) {
      const { run, def, label, size } = line.bullet;
      const bSize = size * (def.size || 1);
      ctx.font = fontString(bSize, false, false, def.kind === 'auto' ? run?.font : 'Arial');
      ctx.fillStyle = def.color || run?.color || '#000000';
      ctx.fillText(label, left + line.bullet.x, base);
    }
    if (!line.tokens.length) continue;

    const spaces = line.tokens.filter((tk) => tk.space).length;
    const justify = (line.align === 'just' || line.align === 'dist') && !line.last && spaces > 0;
    const extra = justify ? Math.max(0, (line.avail - line.w) / spaces) : 0;

    let cx = left + line.x0;
    if (line.align === 'ctr') cx += (line.avail - line.w) / 2;
    else if (line.align === 'r') cx += line.avail - line.w;

    for (const tok of line.tokens) {
      if (tok.space && textSink && textSink.length && textSink[textSink.length - 1].line === lineId) {
        textSink[textSink.length - 1].sp = true; // a space follows this word (copy keeps it)
      }
      if (!tok.space) {
        ctx.font = tok.font;
        ctx.fillStyle = tok.color;
        ctx.fillText(tok.str, cx, base + tok.dy);
        if (textSink) {
          const m = ctx.getTransform();
          const box = {
            str: tok.str, x: cx, y: base + tok.dy, w: tok.w, size: tok.size, font: tok.font,
            m: [m.a, m.b, m.c, m.d, m.e, m.f], line: lineId, sp: false,
          };
          if (tok.link) box.link = tok.link; // a safe URL (parse-slide.js), made clickable by the text layer
          textSink.push(box);
        }
        if (tok.underline || tok.strike) {
          ctx.strokeStyle = tok.color;
          ctx.lineWidth = Math.max(0.5, tok.size / 18);
          const ly = tok.underline ? base + tok.dy + tok.size * 0.1 : base + tok.dy - tok.size * 0.3;
          ctx.beginPath();
          ctx.moveTo(cx, ly);
          ctx.lineTo(cx + tok.w, ly);
          ctx.stroke();
        }
      }
      cx += tok.w + (tok.space ? extra : 0);
    }
  }
  ctx.restore();
}

// ─── Shapes ───────────────────────────────────────────────────────────────────

/** Sets canvas shadow state from a model shadow (restored by the caller's ctx.restore()). */
function applyShadow(ctx, shadow, K, hasContent) {
  if (!shadow || !hasContent) return;
  ctx.shadowColor = shadow.color;
  ctx.shadowBlur = shadow.blur * K;
  ctx.shadowOffsetX = shadow.dx * K;
  ctx.shadowOffsetY = shadow.dy * K;
}

function drawShape(ctx, s, K) {
  const w = s.w * K;
  const h = s.h * K;
  ctx.save();
  ctx.translate(s.x * K + w / 2, s.y * K + h / 2);
  if (s.rot) ctx.rotate((s.rot * Math.PI) / 180);

  // Geometry is flipped; text is not (PowerPoint doesn't mirror text on flipH).
  ctx.save();
  if (s.flipH) ctx.scale(-1, 1);
  if (s.flipV) ctx.scale(1, -1);

  const path = buildPath(ctx, s.geometry, -w / 2, -h / 2, w, h, s.adj, s.custom);
  applyShadow(ctx, s.shadow, K, (!path.open && s.fill?.type !== 'none') || !!s.line);
  if (!path.open) {
    const style = fillStyleFor(ctx, s.fill, -w / 2, -h / 2, w, h);
    if (style) {
      ctx.fillStyle = style;
      ctx.fill();
    } else if (s.fill?.type === 'image') {
      const img = loadedImage(s.fill.loadBlob);
      if (img) {
        ctx.save();
        if (!s.fill.tile) ctx.clip();
        drawImageFill(ctx, s.fill, img, -w / 2, -h / 2, w, h, K);
        ctx.restore();
        buildPath(ctx, s.geometry, -w / 2, -h / 2, w, h, s.adj, s.custom);
      }
    }
  }
  if (s.line) strokeLine(ctx, s.line, path.points, K);
  ctx.restore();

  if (s.text) drawTextBlock(ctx, s.text, -w / 2, -h / 2, w, h, K, s.id != null ? hiddenNow?.paras.get(s.id) : null);
  ctx.restore();
}

function drawImageShape(ctx, s, K) {
  const w = s.w * K;
  const h = s.h * K;
  const img = loadedImage(s.loadBlob);
  if (!img) return;

  ctx.save();
  ctx.translate(s.x * K + w / 2, s.y * K + h / 2);
  if (s.rot) ctx.rotate((s.rot * Math.PI) / 180);
  if (s.flipH) ctx.scale(-1, 1);
  if (s.flipV) ctx.scale(1, -1);

  if (s.geometry && s.geometry !== 'rect') {
    buildPath(ctx, s.geometry, -w / 2, -h / 2, w, h, s.adj);
    ctx.clip();
  }
  applyShadow(ctx, s.shadow, K, true);
  blit(ctx, img, s.crop, -w / 2, -h / 2, w, h);
  ctx.shadowColor = 'transparent'; // the outline should not cast its own shadow

  if (s.line) {
    buildPath(ctx, s.geometry || 'rect', -w / 2, -h / 2, w, h, s.adj);
    strokeLine(ctx, s.line, null, K);
  }
  ctx.restore();
}

function drawTable(ctx, s, K) {
  const { rows, colWidths } = s;
  const total = colWidths.reduce((a, b) => a + b, 0);
  const colScale = total > 0 && s.w > 0 ? s.w / total : 1;
  const colW = colWidths.map((cw) => cw * colScale * K);
  const rowH = rows.map((r) => r.h * K);
  const sum = (arr, from, count) => arr.slice(from, from + count).reduce((a, b) => a + b, 0);

  // Like PowerPoint, a row grows to fit its text (the stored height is a minimum), which
  // pushes the rows below it down. Cells spanning several rows grow the last row they cover.
  const spans = [];
  rows.forEach((row, ri) => {
    row.cells.forEach((cell, ci) => {
      if (cell.hMerge || cell.vMerge) return;
      const need = textBlockHeight(ctx, cell.text, sum(colW, ci, cell.gridSpan), K);
      const span = Math.max(1, Math.min(cell.rowSpan || 1, rows.length - ri));
      if (span === 1) rowH[ri] = Math.max(rowH[ri], need);
      else spans.push({ ri, span, need });
    });
  });
  for (const { ri, span, need } of spans) {
    const have = sum(rowH, ri, span);
    if (need > have) rowH[ri + span - 1] += need - have;
  }

  let rowY = s.y * K;
  rows.forEach((row, ri) => {
    let colX = s.x * K;
    row.cells.forEach((cell, ci) => {
      const cw = sum(colW, ci, cell.gridSpan);
      const ch = sum(rowH, ri, cell.rowSpan);
      if (!cell.hMerge && !cell.vMerge) {
        const style = fillStyleFor(ctx, cell.fill, colX, rowY, cw, ch);
        if (style) {
          ctx.fillStyle = style;
          ctx.fillRect(colX, rowY, cw, ch);
        }

        if (cell.borders) {
          const sides = {
            l: [colX, rowY, colX, rowY + ch], r: [colX + cw, rowY, colX + cw, rowY + ch],
            t: [colX, rowY, colX + cw, rowY], b: [colX, rowY + ch, colX + cw, rowY + ch],
          };
          for (const [side, [x1, y1, x2, y2]] of Object.entries(sides)) {
            const line = cell.borders[side];
            if (!line) continue;
            ctx.beginPath();
            ctx.moveTo(x1, y1);
            ctx.lineTo(x2, y2);
            strokeLine(ctx, line, null, K);
          }
        } else {
          ctx.strokeStyle = '#d0d0d0';
          ctx.lineWidth = 0.5;
          ctx.strokeRect(colX, rowY, cw, ch);
        }

        drawTextBlock(ctx, cell.text, colX, rowY, cw, ch, K);
      }
      colX += colW[ci] || 0;
    });
    rowY += rowH[ri];
  });
}

function drawGroup(ctx, s, K) {
  ctx.save();
  const cx = (s.x + s.w / 2) * K;
  const cy = (s.y + s.h / 2) * K;
  ctx.translate(cx, cy);
  if (s.rot) ctx.rotate((s.rot * Math.PI) / 180);
  if (s.flipH) ctx.scale(-1, 1);
  if (s.flipV) ctx.scale(1, -1);
  ctx.translate(-cx, -cy);
  for (const child of s.shapes || []) drawShapeDispatch(ctx, child, K);
  ctx.restore();
}

// What the build step being drawn hides (see hiddenFor). Set only for the duration of
// one (synchronous) slide draw.
let hiddenNow = null;

function drawShapeDispatch(ctx, s, K) {
  if (!s) return;
  if (s.id != null && hiddenNow?.shapes.has(s.id)) return;
  try {
    switch (s.type) {
      case 'shape': drawShape(ctx, s, K); break;
      case 'image': drawImageShape(ctx, s, K); break;
      case 'table': drawTable(ctx, s, K); break;
      case 'chart': drawChart(ctx, s, K); break;
      case 'group': drawGroup(ctx, s, K); break;
      case 'unsupported':
        drawFallbackBadge(ctx, s.x * K, s.y * K, s.w * K, s.h * K, s.label || 'Unknown');
        break;
      default: break;
    }
  } catch (err) {
    // One bad shape must never take down the whole slide.
    console.warn('[Opendeck] Shape render error:', err, s);
  }
}

/**
 * Drawn instead of a slide the loader could not read (`slide.error`, set by
 * lib/pptx.ts), so one broken slide shows as such while the rest of the deck works.
 */
function drawErrorPlaceholder(ctx, w, h, message) {
  const m = Math.min(w, h);
  const inset = m * 0.05;
  ctx.save();
  ctx.fillStyle = '#f4f4f5';
  ctx.fillRect(0, 0, w, h);
  ctx.strokeStyle = '#a1a1aa';
  ctx.lineWidth = Math.max(1, m * 0.004);
  ctx.setLineDash([m * 0.02, m * 0.012]);
  ctx.strokeRect(inset, inset, w - 2 * inset, h - 2 * inset);
  ctx.setLineDash([]);
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = '#52525b';
  ctx.font = `600 ${m * 0.065}px Inter, system-ui, sans-serif`;
  ctx.fillText('This slide could not be displayed', w / 2, h / 2 - m * 0.04, w - 4 * inset);
  if (message) {
    const detail = message.length > 120 ? `${message.slice(0, 117)}…` : message;
    ctx.fillStyle = '#71717a';
    ctx.font = `${m * 0.035}px Inter, system-ui, sans-serif`;
    ctx.fillText(detail, w / 2, h / 2 + m * 0.05, w - 4 * inset);
  }
  ctx.restore();
}

// ─── Public API ───────────────────────────────────────────────────────────────

/** Number of clicks needed to play all of a slide's builds (0 = not animated). */
export function animationStepCount(slide) {
  return slide.animation?.clickSteps.length ?? 0;
}

/**
 * What is hidden after `step` clicks (0 = slide just appeared): `shapes`, the ids of
 * hidden shapes, and `paras`, shape id → indexes of its hidden paragraphs (builds by
 * paragraph). `step` undefined means "no animation": everything is shown, as in a
 * static view, print, export and thumbnails.
 */
function hiddenFor(slide, step) {
  const anim = slide.animation;
  if (!anim || step === undefined) return null;
  const shapes = new Set();
  const paras = new Map();
  const set = ({ id, para }, hide) => {
    if (para === undefined) {
      if (hide) shapes.add(id);
      else shapes.delete(id);
      return;
    }
    let ofShape = paras.get(id);
    if (!ofShape) paras.set(id, (ofShape = new Set()));
    if (hide) ofShape.add(para);
    else ofShape.delete(para);
  };
  for (const target of anim.initialHidden) set(target, true);
  for (const effects of anim.clickSteps.slice(0, step)) {
    for (const effect of effects) set(effect, !effect.show);
  }
  return { shapes, paras };
}

const renderCache = new Map(); // key → finished off-screen canvas (insertion order = LRU)
let renderPixels = 0;
const slideIds = new WeakMap();
let nextSlideId = 1;

const canvasPixels = (c) => c.width * c.height;

function dropRender(key) {
  const off = renderCache.get(key);
  renderCache.delete(key);
  renderPixels -= canvasPixels(off);
  off.width = 0; // free the backing store now
  off.height = 0;
}

/** Keeps a finished slide, dropping the least recently used others to stay within budget. */
function keepRender(key, off) {
  if (renderCache.has(key)) dropRender(key);
  renderCache.set(key, off);
  renderPixels += canvasPixels(off);
  for (const k of [...renderCache.keys()]) {
    if (renderPixels <= limits.renderPixels || k === key) break;
    dropRender(k);
  }
}

/**
 * Empties the image and render caches and frees their pictures (pictures a render in
 * progress still needs are freed when it finishes). Call when another file is opened.
 */
export function clearCaches() {
  for (const entry of [...imageCache.values()]) dropImage(entry);
  for (const key of [...renderCache.keys()]) dropRender(key);
}

/**
 * Changes the limits: `imageBytes` (decoded pictures), `imagePixels` (largest picture
 * decoded at full size), `renderPixels` (finished slides) and `imageTimeoutMs` (how long
 * a picture may take to load). Applies from now on.
 */
export function configureCaches(next) {
  for (const k of Object.keys(limits)) if (Number.isFinite(next?.[k]) && next[k] > 0) limits[k] = next[k];
  trimImages();
}

/** What the caches hold now: decoded picture bytes and count, finished slide pixels and count. */
export function cacheStats() {
  return { imageBytes, images: imageCache.size, renderPixels, renders: renderCache.size };
}

function cacheKey(slide, scale, dpr, step, invert) {
  if (!slideIds.has(slide)) slideIds.set(slide, nextSlideId++);
  return `${slideIds.get(slide)}|${scale}|${dpr}|${step ?? 'all'}|${invert ? 'dark' : 'light'}`;
}

/** Draws a whole slide into a new off-screen canvas. Synchronous: `images` holds its decoded pictures. */
function drawSlideOffscreen(slide, scale, dpr, step, invert, images) {
  const { width, height } = slide;
  const cssW = width * scale;
  const cssH = height * scale;
  dpr = fitDpr(cssW, cssH, dpr); // an oversized slide is drawn at a lower resolution

  const off = document.createElement('canvas');
  off.width = Math.max(1, Math.round(cssW * dpr));
  off.height = Math.max(1, Math.round(cssH * dpr));
  const raw = off.getContext('2d');
  if (!raw) throw new Error('2D canvas context is unavailable');
  raw.scale(dpr, dpr); // all drawing below is in CSS pixels
  const ctx = invert ? wrapContext(raw) : raw; // dark mode: colours are inverted as they are set

  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, cssW, cssH);
  if (slide.error != null) {
    drawErrorPlaceholder(ctx, cssW, cssH, slide.error);
    off.textBoxes = [];
    return off;
  }
  imagesNow = images;
  hiddenNow = hiddenFor(slide, step);
  textSink = [];
  textLineId = 0;
  try {
    const { background, shapes } = slide;
    const bgStyle = fillStyleFor(ctx, background, 0, 0, cssW, cssH);
    if (bgStyle) {
      ctx.fillStyle = bgStyle;
      ctx.fillRect(0, 0, cssW, cssH);
    } else if (background?.type === 'image') {
      const img = loadedImage(background.loadBlob);
      if (img) {
        ctx.beginPath();
        ctx.rect(0, 0, cssW, cssH);
        drawImageFill(ctx, background, img, 0, 0, cssW, cssH, scale);
      }
    }
    for (const shape of shapes || []) drawShapeDispatch(ctx, shape, scale); // z-order = array order
    // The canvas was scaled by dpr: express the transforms in CSS pixels at this render scale.
    off.textBoxes = textSink.map((b) => ({ ...b, m: b.m.map((v) => v / dpr) }));
  } finally {
    imagesNow = null;
    hiddenNow = null;
    textSink = null;
  }
  return off;
}

/** Copies a finished off-screen slide onto the visible canvas in one step. */
function commit(canvas, off, scale, slide) {
  canvas.width = off.width; // resizing clears the canvas, but we redraw in the same task,
  canvas.height = off.height; // so the browser never paints the blank state
  canvas.style.width = `${slide.width * scale}px`;
  canvas.style.height = `${slide.height * scale}px`;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('2D canvas context is unavailable');
  ctx.drawImage(off, 0, 0);
}

/**
 * Renders a SlideModel onto a canvas at the given scale and device pixel ratio.
 *
 * The slide is only ever shown complete: all images are decoded first, the slide
 * is drawn off-screen, and the result replaces the canvas contents in one step.
 * Until then the canvas keeps showing whatever it showed before.
 *
 * @param {SlideModel} slideModel
 * @param {HTMLCanvasElement} canvas
 * @param {number} scale  CSS pixels per point (1 = 1pt = 1px)
 * @param {number} [dpr]  defaults to window.devicePixelRatio
 * @param {{ signal?: AbortSignal, cache?: boolean, step?: number, invert?: boolean, onText?: (boxes: any[] | null) => void }} [options]
 *        signal: abandon the render (canvas untouched) if aborted;
 *        cache: keep the finished slide so showing it again is instant;
 *        step: draw the slide after this many animation clicks (0 = as it first
 *        appears); omit to draw every shape, as a static view does;
 *        invert: dark mode, draw with inverted colours (pictures are left alone);
 *        onText: receives the painted words (position, font, transform) after the canvas was updated
 * @returns {Promise<boolean>} true if the canvas was updated, false if aborted
 */
export async function renderSlide(
  slideModel, canvas, scale = 1, dpr = window.devicePixelRatio || 1, { signal, cache = false, step, invert = false, onText } = {},
) {
  const { width, height } = slideModel;
  if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
    throw new Error(`Invalid slide dimensions: ${width}×${height}`);
  }
  if (!Number.isFinite(scale) || scale <= 0 || !Number.isFinite(dpr) || dpr <= 0) {
    throw new Error(`Invalid canvas scale: ${scale} (DPR ${dpr})`);
  }

  const key = cache ? cacheKey(slideModel, scale, dpr, step, invert) : null;
  let off = key ? renderCache.get(key) : null;

  if (!off) {
    if (signal?.aborted) return false;
    let final = true;
    if (slideModel.kind === 'pdf') {
      off = await drawPdfOffscreen(slideModel, scale, dpr, invert, signal);
      if (!off) return false;
    } else {
      const decoded = await slideImages(slideModel);
      try {
        if (signal?.aborted) return false;
        off = drawSlideOffscreen(slideModel, scale, dpr, step, invert, decoded.images);
      } finally {
        decoded.done();
      }
      final = decoded.final; // a picture that may load next time: do not keep this drawing
    }
    if (key && final) keepRender(key, off);
  } else if (key) {
    renderCache.delete(key); // refresh LRU position
    renderCache.set(key, off);
  }

  if (signal?.aborted) return false;
  commit(canvas, off, scale, slideModel);
  onText?.(off.textBoxes ?? null);
  return true;
}
