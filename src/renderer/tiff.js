// src/renderer/tiff.js
// A small TIFF reader: browsers cannot decode TIFF, but presentations made on a
// Mac often hold such pictures. render-canvas.js loads this only when it meets one.
//
// export async function decodeTiff(bytes, maxPixels) → { width, height, data }
//
// Read: the first page; both byte orders; strips and tiles; 8-bit grey, RGB, RGBA
// and palette, 1-bit black and white; no compression, PackBits, LZW and Deflate;
// the horizontal predictor; orientation. Anything else throws, as does a damaged
// file. The input is untrusted: every offset and count is checked against the file
// and nothing grows beyond the picture's own size.

const MAX_CHUNKS = 100000; // strips or tiles
const MAX_SAMPLES = 5; // per pixel: RGBA and one more
// The most one compressed byte can unpack to, by compression (LZW and Deflate are
// near 1400 and 1032). A file too short for its picture is refused before the
// picture's memory is taken.
const MAX_RATIO = { 1: 1, 5: 1400, 8: 1040, 32946: 1040, 32773: 64 };

const bad = (why) => new Error(`TIFF not read: ${why}`);

const TAGS = {
  width: 256, height: 257, bits: 258, compression: 259, photometric: 262, fillOrder: 266,
  stripOffsets: 273, orientation: 274, samples: 277, rowsPerStrip: 278, stripCounts: 279,
  planar: 284, predictor: 317, colorMap: 320, tileWidth: 322, tileHeight: 323,
  tileOffsets: 324, tileCounts: 325, extraSamples: 338, sampleFormat: 339,
};

/** The first image directory as { name: () => number[] } for the tags above. */
function readDirectory(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const order = bytes.length >= 8 ? String.fromCharCode(bytes[0], bytes[1]) : '';
  if (order !== 'II' && order !== 'MM') throw bad('not a TIFF file');
  const little = order === 'II';
  const u16 = (at) => view.getUint16(at, little);
  const u32 = (at) => view.getUint32(at, little);
  if (u16(2) !== 42) throw bad('unknown version'); // 43 is BigTIFF
  const start = u32(4);
  if (start < 8 || start + 2 > bytes.length) throw bad('directory outside the file');
  const count = u16(start);
  if (start + 2 + count * 12 > bytes.length) throw bad('directory is cut off');

  const entries = new Map();
  for (let i = 0; i < count; i++) {
    const at = start + 2 + i * 12;
    entries.set(u16(at), { type: u16(at + 2), count: u32(at + 4), at: at + 8 });
  }

  /** A tag's numbers (BYTE, SHORT or LONG), or null when absent. At most `max` of them. */
  return (name, max = 1) => {
    const e = entries.get(TAGS[name]);
    if (!e) return null;
    const size = { 1: 1, 3: 2, 4: 4 }[e.type];
    if (!size || e.count < 1) throw bad(`unreadable ${name}`);
    const at = e.count * size > 4 ? u32(e.at) : e.at;
    if (at + e.count * size > bytes.length) throw bad(`${name} outside the file`);
    const n = Math.min(e.count, max);
    const out = new Array(n);
    for (let i = 0; i < n; i++) out[i] = size === 1 ? bytes[at + i] : size === 2 ? u16(at + i * 2) : u32(at + i * 4);
    return out;
  };
}

// ─── Decompression ────────────────────────────────────────────────────────────
// Each fills `out` from `input` and returns how many bytes it wrote.

function unpackBits(input, out) {
  let i = 0;
  let o = 0;
  while (i < input.length && o < out.length) {
    const n = input[i++];
    if (n < 128) {
      const run = input.subarray(i, i + Math.min(n + 1, out.length - o));
      out.set(run, o);
      o += run.length;
      i += n + 1;
    } else if (n > 128) {
      if (i >= input.length) break;
      const end = Math.min(out.length, o + 257 - n);
      out.fill(input[i++], o, end);
      o = end;
    }
  }
  return o;
}

/** TIFF's LZW: most significant bit first, codes widen one early. */
function unlzw(input, out) {
  if (input.length > 1 && input[0] === 0 && input[1] & 1) throw bad('old-style LZW');
  const prefix = new Uint16Array(4096);
  const last = new Uint8Array(4096);
  const first = new Uint8Array(4096);
  const length = new Uint16Array(4096);
  for (let i = 0; i < 256; i++) { last[i] = i; first[i] = i; length[i] = 1; }

  let next = 258;
  let width = 9;
  let previous = -1;
  let buffer = 0;
  let held = 0;
  let i = 0;
  let o = 0;
  while (o < out.length) {
    while (held < width && i < input.length) {
      buffer = ((buffer << 8) | input[i++]) & 0xffffff;
      held += 8;
    }
    if (held < width) break;
    held -= width;
    const code = (buffer >> held) & ((1 << width) - 1);
    if (code === 257) break; // end of data
    if (code === 256) { next = 258; width = 9; previous = -1; continue; }
    if (previous < 0) {
      if (code > 255) throw bad('damaged LZW data');
    } else {
      if (code > next) throw bad('damaged LZW data');
      if (next < 4096) {
        prefix[next] = previous;
        first[next] = first[previous];
        length[next] = length[previous] + 1;
        last[next] = code === next ? first[previous] : first[code];
        next++;
        if (next === (1 << width) - 1 && width < 12) width++;
      }
    }
    // The string is stored back to front.
    let c = code;
    for (let at = o + length[code] - 1; at >= o; at--) {
      if (at < out.length) out[at] = last[c];
      c = prefix[c];
    }
    o += length[code];
    previous = code;
  }
  return Math.min(o, out.length);
}

/** zlib data; reading stops as soon as `out` is full. */
async function inflate(input, out) {
  if (typeof DecompressionStream !== 'function') throw bad('no Deflate support');
  const reader = new Blob([input]).stream().pipeThrough(new DecompressionStream('deflate')).getReader();
  let o = 0;
  try {
    while (o < out.length) {
      const { done, value } = await reader.read();
      if (done) break;
      const part = value.subarray(0, out.length - o);
      out.set(part, o);
      o += part.length;
    }
  } finally {
    reader.cancel().catch(() => {});
  }
  return o;
}

// ─── Pixels ───────────────────────────────────────────────────────────────────

/** Turns the picture the way its orientation tag (2 to 8) says it is to be seen. */
function orient({ width: w, height: h, data }, orientation) {
  const turned = orientation >= 5;
  const width = turned ? h : w;
  const height = turned ? w : h;
  const from = new Uint32Array(data.buffer);
  const to = new Uint32Array(w * h);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      let sx;
      let sy;
      switch (orientation) {
        case 2: sx = w - 1 - x; sy = y; break;
        case 3: sx = w - 1 - x; sy = h - 1 - y; break;
        case 4: sx = x; sy = h - 1 - y; break;
        case 5: sx = y; sy = x; break;
        case 6: sx = y; sy = h - 1 - x; break;
        case 7: sx = w - 1 - y; sy = h - 1 - x; break;
        default: sx = w - 1 - y; sy = x; // 8
      }
      to[y * width + x] = from[sy * w + sx];
    }
  }
  return { width, height, data: new Uint8ClampedArray(to.buffer) };
}

/**
 * @param {Uint8Array} bytes   the whole file
 * @param {number} maxPixels   a larger picture is refused
 * @returns {Promise<{width: number, height: number, data: Uint8ClampedArray}>} RGBA, not premultiplied
 */
export async function decodeTiff(bytes, maxPixels) {
  const tag = readDirectory(bytes);
  const one = (name, fallback) => tag(name)?.[0] ?? fallback;

  const width = one('width', 0);
  const height = one('height', 0);
  if (!(width > 0 && height > 0)) throw bad('no size');
  if (width * height > maxPixels) throw bad(`too large (${width}×${height} pixels)`);

  const samples = one('samples', 1);
  if (samples < 1 || samples > MAX_SAMPLES) throw bad(`${samples} samples per pixel`);
  const allBits = tag('bits', samples) ?? [1];
  const bits = allBits[0];
  const photometric = one('photometric', -1);
  const colours = photometric === 2 ? 3 : 1;
  if (![0, 1, 2, 3].includes(photometric) || samples < colours) throw bad('unsupported colours');
  if (allBits.some((b) => b !== bits) || (bits !== 8 && !(bits === 1 && samples === 1 && photometric !== 2))) {
    throw bad(`${allBits.join(',')} bits per sample`);
  }
  if ((tag('sampleFormat', samples) ?? []).some((f) => f !== 1)) throw bad('samples are not unsigned integers');
  if (samples > 1 && one('planar', 1) !== 1) throw bad('separate colour planes');
  if (one('fillOrder', 1) !== 1) throw bad('reversed bit order');
  const compression = one('compression', 1);
  if (!MAX_RATIO[compression]) throw bad(`compression ${compression}`);
  const predictor = one('predictor', 1);
  if (predictor !== 1 && !(predictor === 2 && bits === 8)) throw bad(`predictor ${predictor}`);

  let palette = null;
  if (photometric === 3) {
    const size = 1 << bits;
    const map = tag('colorMap', 3 * size);
    if (map?.length !== 3 * size) throw bad('no palette');
    // Entries are 16-bit; some writers store 8-bit values anyway.
    const shift = map.some((v) => v > 255) ? 8 : 0;
    // Reds, then greens, then blues.
    palette = Uint8Array.from(map, (v) => v >> shift);
  }

  // Strips are tiles as wide as the picture.
  const tiled = tag('tileWidth') != null;
  const chunkW = tiled ? one('tileWidth', 0) : width;
  const chunkH = tiled ? one('tileHeight', 0) : Math.min(one('rowsPerStrip', height), height);
  if (!(chunkW > 0 && chunkH > 0) || chunkW * chunkH > Math.min(maxPixels, Math.max(4 * width * height, 1 << 20))) {
    throw bad('bad strip or tile size');
  }
  const across = Math.ceil(width / chunkW);
  const down = Math.ceil(height / chunkH);
  const chunks = across * down;
  if (chunks > MAX_CHUNKS) throw bad('too many strips or tiles');
  const offsets = tag(tiled ? 'tileOffsets' : 'stripOffsets', chunks);
  const counts = tag(tiled ? 'tileCounts' : 'stripCounts', chunks);
  if (offsets?.length !== chunks || counts?.length !== chunks) throw bad('strips or tiles are missing');

  const rowBytes = Math.ceil((chunkW * samples * bits) / 8);
  let packed = 0;
  for (let i = 0; i < chunks; i++) {
    if (offsets[i] + counts[i] > bytes.length) throw bad('data outside the file');
    packed += counts[i];
  }
  // Strips that share data could make a small file take for ever to read.
  if (packed > 2 * bytes.length) throw bad('strips or tiles overlap');
  if (packed * MAX_RATIO[compression] < Math.ceil((width * samples * bits) / 8) * height) throw bad('the data is cut off');

  // A fourth (or second) sample is transparency only when the file says so.
  const extra = samples > colours ? one('extraSamples', 0) : 0;
  const alpha = extra === 1 || extra === 2;
  const data = new Uint8ClampedArray(width * height * 4);
  const chunk = new Uint8Array(rowBytes * chunkH);

  for (let n = 0; n < chunks; n++) {
    const x0 = (n % across) * chunkW;
    const y0 = Math.floor(n / across) * chunkH;
    // The last strip holds only the rows that are left; tiles are always whole.
    const rows = tiled ? chunkH : Math.min(chunkH, height - y0);
    const want = chunk.subarray(0, rowBytes * rows);
    const input = bytes.subarray(offsets[n], offsets[n] + counts[n]);
    let got;
    if (compression === 1) {
      got = Math.min(input.length, want.length);
      want.set(input.subarray(0, got));
    } else if (compression === 5) got = unlzw(input, want);
    else if (compression === 32773) got = unpackBits(input, want);
    else got = await inflate(input, want);
    if (got < want.length) throw bad('a strip or tile is cut off');

    const visible = Math.min(chunkW, width - x0);
    for (let y = 0; y < rows && y0 + y < height; y++) {
      const row = want.subarray(y * rowBytes, (y + 1) * rowBytes);
      if (predictor === 2) for (let i = samples; i < row.length; i++) row[i] += row[i - samples];
      let o = ((y0 + y) * width + x0) * 4;
      for (let x = 0; x < visible; x++, o += 4) {
        const at = x * samples;
        let r;
        let g;
        let b;
        const v = bits === 1 ? (row[x >> 3] >> (7 - (x & 7))) & 1 : row[at];
        if (photometric === 2) { r = v; g = row[at + 1]; b = row[at + 2]; }
        else if (palette) {
          const third = palette.length / 3;
          r = palette[v];
          g = palette[third + v];
          b = palette[2 * third + v];
        }
        else {
          const grey = bits === 1 ? v * 255 : v;
          r = g = b = photometric === 0 ? 255 - grey : grey;
        }
        let a = 255;
        if (alpha) {
          a = row[at + colours];
          // Associated alpha: the colours are already multiplied by it.
          if (extra === 1 && a > 0 && a < 255) {
            r = (r * 255) / a;
            g = (g * 255) / a;
            b = (b * 255) / a;
          }
        }
        data[o] = r;
        data[o + 1] = g;
        data[o + 2] = b;
        data[o + 3] = a;
      }
    }
  }

  const image = { width, height, data };
  const orientation = one('orientation', 1);
  return orientation >= 2 && orientation <= 8 ? orient(image, orientation) : image;
}
