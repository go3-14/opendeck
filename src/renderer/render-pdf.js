// Draws one PDF page (a pdf.js page proxy) into an off-screen canvas, the same
// way render-canvas.js draws a slide: the result is only ever shown complete.

// Browser canvas limits: each side must stay under 32,767 px, and a large area
// fails to allocate (or exhausts memory) long before Chrome's 268 MP maximum.
export const MAX_CANVAS_SIDE = 32767;
export const MAX_CANVAS_AREA = 8192 * 8192; // 64 MP, 256 MB of pixels

/**
 * Device pixels per CSS pixel for a cssW × cssH canvas: `dpr`, lowered when
 * needed so the canvas stays within MAX_CANVAS_SIDE and MAX_CANVAS_AREA. A
 * canvas over the limits is drawn at a lower resolution instead of allocated.
 */
export function fitDpr(cssW, cssH, dpr) {
  const w = cssW * dpr;
  const h = cssH * dpr;
  const k = Math.min(1, MAX_CANVAS_SIDE / w, MAX_CANVAS_SIDE / h, Math.sqrt(MAX_CANVAS_AREA / (w * h)));
  // Rounding must not push a reduced canvas back over the limits.
  const fitted = k < 1 ? dpr * k * 0.999 : dpr;
  if (!(fitted > 0) || !Number.isFinite(fitted)) {
    throw new Error(`Canvas is too large: ${Math.round(cssW)}×${Math.round(cssH)}px`);
  }
  return fitted;
}

/**
 * @param {{ page: any, width: number, height: number }} pdfPage
 * @param {number} scale  CSS pixels per point
 * @param {number} dpr
 * @param {boolean} invert  dark mode: invert lightness, keep hues
 * @param {AbortSignal} [signal]
 * @returns {Promise<HTMLCanvasElement | null>} null if aborted
 */
export async function drawPdfOffscreen(pdfPage, scale, dpr, invert, signal) {
  const cssW = pdfPage.width * scale;
  const cssH = pdfPage.height * scale;
  const deviceDpr = fitDpr(cssW, cssH, dpr);

  // pdf.js draws on a plain white canvas.
  const page = document.createElement('canvas');
  page.width = Math.max(1, Math.round(cssW * deviceDpr));
  page.height = Math.max(1, Math.round(cssH * deviceDpr));
  const task = pdfPage.page.render({
    canvas: page,
    viewport: pdfPage.page.getViewport({ scale: scale * deviceDpr }),
    background: '#ffffff',
  });
  const onAbort = () => task.cancel();
  signal?.addEventListener('abort', onAbort);
  try {
    await task.promise;
  } catch (err) {
    if (signal?.aborted || err?.name === 'RenderingCancelledException') return null;
    throw err;
  } finally {
    signal?.removeEventListener('abort', onAbort);
  }
  if (signal?.aborted) return null;
  if (!invert) return page;

  // Dark mode: a white page turns near-black and black text near-white; the
  // hue rotation puts colours back close to where they were.
  const out = document.createElement('canvas');
  out.width = page.width;
  out.height = page.height;
  const ctx = out.getContext('2d');
  if (!ctx) throw new Error('2D canvas context is unavailable');
  ctx.filter = 'invert(0.92) hue-rotate(180deg)';
  ctx.drawImage(page, 0, 0);
  return out;
}
