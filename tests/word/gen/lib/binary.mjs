// Binary parts: PNG (zlib + CRC32), minimal xlsx for chart data, font obfuscation.
import { deflateSync } from 'node:zlib';

import { zipSync, strToU8 } from 'fflate'
import { MTIME, XML_HEAD, esc } from './ooxml.mjs';

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();
export function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const typeBuf = Buffer.from(type, 'ascii');
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])));
  return Buffer.concat([len, typeBuf, data, crc]);
}

/** Solid-colour-gradient PNG. pixel(x,y) -> [r,g,b]. */
export function makePng(w, h, pixel) {
  const raw = Buffer.alloc((w * 3 + 1) * h);
  let o = 0;
  for (let y = 0; y < h; y++) {
    raw[o++] = 0; // filter: none
    for (let x = 0; x < w; x++) {
      const [r, g, b] = pixel(x, y);
      raw[o++] = r; raw[o++] = g; raw[o++] = b;
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8; ihdr[9] = 2; ihdr[10] = 0; ihdr[11] = 0; ihdr[12] = 0;
  return new Uint8Array(Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(raw, { level: 9 })),
    chunk('IEND', Buffer.alloc(0)),
  ]));
}

/** A few distinct small PNGs, deterministic. kind: 'bars' | 'rings' | 'stripes' | 'logo' */
export function samplePng(kind, w = 120, h = 80) {
  const palettes = [[46, 116, 181], [197, 90, 17], [112, 173, 71], [191, 144, 0], [112, 48, 160]];
  const [r0, g0, b0] = palettes[kind.length % palettes.length];
  return makePng(w, h, (x, y) => {
    if (kind === 'rings') {
      const d = Math.hypot(x - w / 2, y - h / 2) / (Math.min(w, h) / 2);
      const k = Math.floor(d * 4) % 2;
      return k ? [r0, g0, b0] : [240, 240, 240];
    }
    if (kind === 'stripes') return (x + y) % 16 < 8 ? [r0, g0, b0] : [255, 255, 255];
    if (kind === 'logo') return x < 20 || y < 10 ? [40, 40, 40] : [r0 * (x / w), g0, b0 * (y / h)].map(Math.round);
    return (x * 3 + y) % 40 < 20 ? [r0, g0, b0] : [60 + y, 60 + y, 60 + y]; // bars
  });
}

// ---- minimal xlsx (inline strings, no sharedStrings) ----
export function makeXlsx(rows) {
  const colName = (i) => String.fromCharCode(65 + i);
  const sheetRows = rows.map((row, ri) => `<row r="${ri + 1}">${row.map((v, ci) => {
    const ref = `${colName(ci)}${ri + 1}`;
    return typeof v === 'number'
      ? `<c r="${ref}"><v>${v}</v></c>`
      : `<c r="${ref}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`;
  }).join('')}</row>`).join('');
  const files = {
    '[Content_Types].xml': `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`,
    '_rels/.rels': `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `${XML_HEAD}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml': `${XML_HEAD}<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `${XML_HEAD}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${sheetRows}</sheetData></worksheet>`,
  };
  const obj = {};
  for (const k of Object.keys(files)) obj[k] = strToU8(files[k]);
  return zipSync(obj, { mtime: MTIME, level: 6 });
}

/**
 * ODTTF obfuscation (ECMA-376 Part 2 / 'font embedding'): XOR the first 32 bytes
 * with the GUID key, where the key is the GUID's 16 bytes read from the end.
 */
export function obfuscateFont(data, guid) {
  const hex = guid.replace(/[{}-]/g, '');
  const key = [];
  for (let i = 0; i < 16; i++) key.push(parseInt(hex.substr(30 - 2 * i, 2), 16));
  const out = new Uint8Array(data);
  for (let i = 0; i < 32 && i < out.length; i++) out[i] ^= key[i % 16];
  return out;
}

export function fakeBytes(tag, n) {
  const out = new Uint8Array(n);
  const t = strToU8(tag);
  for (let i = 0; i < n; i++) out[i] = t[i % t.length] ^ ((i * 37) & 0xff);
  return out;
}
