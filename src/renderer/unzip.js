// src/renderer/unzip.js
// Extracts the parts of a PPTX (a ZIP of XML + media) that the renderer needs,
// and resolves the relationships between them.
//
// export async function unzipPptx(arrayBuffer) → see the @returns below

import JSZip from 'jszip';
import { parseXml } from './xml.js';

// Only pictures the renderer can decode. PPTX files commonly contain
// large video/audio parts under ppt/media that must never be read.
const MIME_BY_EXT = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  tif: 'image/tiff', tiff: 'image/tiff', // decoded by tiff.js
};

/** [x, y] dots per inch of a PNG or JPEG, as its header states them; 96 when it does not. */
function pictureDpi(b) {
  const view = new DataView(b.buffer, b.byteOffset, b.byteLength);
  let dpi = null;
  if (b.length > 24 && view.getUint32(0) === 0x89504e47) {
    // PNG: chunks of length, type, data and checksum. pHYs comes before the picture data.
    for (let at = 8; at + 17 <= b.length; at += 12 + view.getUint32(at)) {
      const type = view.getUint32(at + 4);
      if (type === 0x49444154) break; // IDAT
      if (type === 0x70485973 && b[at + 16] === 1) dpi = [view.getUint32(at + 8) * 0.0254, view.getUint32(at + 12) * 0.0254];
    }
  } else if (b.length > 18 && view.getUint32(0) === 0xffd8ffe0 && view.getUint32(6) === 0x4a464946) {
    // JPEG with a JFIF header: units 1 = per inch, 2 = per centimetre.
    const k = b[13] === 1 ? 1 : b[13] === 2 ? 2.54 : 0;
    dpi = [view.getUint16(14) * k, view.getUint16(16) * k];
  }
  return dpi?.every((v) => v >= 1 && v <= 10000) ? dpi : [96, 96];
}

/** Sorts names by their trailing number: slide2.xml < slide10.xml. */
function sortByIndex(names) {
  const num = (s) => parseInt(s.match(/(\d+)\.xml$/)?.[1] ?? '0', 10);
  return [...names].sort((a, b) => num(a) - num(b));
}

// ─── Size limits ──────────────────────────────────────────────────────────────
// A ZIP can claim anything, and a small file can unpack to gigabytes (a "zip bomb").
// Parts are inflated through readLimited, which counts the bytes as they come out and
// stops at these limits, so a hostile file fails with a clear error instead of
// exhausting the tab. They are far above what real decks use.

const MB = 1024 * 1024;
const ZIP_LIMITS = {
  entries: 50000, // parts in the archive (a 1500-slide deck has about 5000)
  xmlPart: 64 * MB, // one XML part, unpacked (slides are rarely above 1 MB)
  mediaPart: 256 * MB, // one picture, unpacked
  total: 1024 * MB, // everything this file unpacks, pictures included
};

const tooLarge = (what) => new Error(`The file is too large to open safely: ${what}.`);

/**
 * Number of entries the archive's end-of-central-directory record declares (ZIP64
 * included), or null if it cannot be read here (then the count JSZip lists decides).
 * Read before JSZip lists them all.
 */
function declaredEntries(arrayBuffer) {
  if (!(arrayBuffer instanceof ArrayBuffer)) return null;
  const view = new DataView(arrayBuffer);
  const len = view.byteLength;
  for (let i = len - 22; i >= Math.max(0, len - 22 - 0xffff); i--) {
    if (view.getUint32(i, true) !== 0x06054b50) continue;
    const count = view.getUint16(i + 10, true);
    if (count !== 0xffff) return count;
    // 0xffff means "see the ZIP64 record". Its offset counts from the start of the archive,
    // which is not the start of the file when bytes come before it: then leave it to JSZip.
    if (i < 20 || view.getUint32(i - 20, true) !== 0x07064b50) return null;
    const at = Number(view.getBigUint64(i - 12, true));
    if (at + 56 > len || view.getUint32(at, true) !== 0x06064b50) return null;
    return Number(view.getBigUint64(at + 32, true));
  }
  return null;
}

/** Byte budget shared by every part of one archive. */
const budgets = new WeakMap();

/** Inflates one entry, failing as soon as it passes `max` bytes or the archive's total budget. */
function readLimited(zip, entry, max) {
  const budget = budgets.get(zip) ?? { used: 0 };
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    let failed = false;
    const stream = entry.internalStream('uint8array');
    stream
      .on('data', (chunk) => {
        if (failed) return;
        size += chunk.length;
        budget.used += chunk.length;
        if (size > max || budget.used > ZIP_LIMITS.total) {
          failed = true;
          stream.pause();
          chunks.length = 0;
          reject(tooLarge(size > max
            ? `${entry.name} unpacks to more than ${max / MB} MB`
            : `it unpacks to more than ${ZIP_LIMITS.total / MB} MB`));
          return;
        }
        chunks.push(chunk);
      })
      .on('error', (err) => { if (!failed) reject(err); })
      .on('end', () => {
        if (failed) return;
        const out = new Uint8Array(size);
        let at = 0;
        for (const c of chunks) { out.set(c, at); at += c.length; }
        resolve(out);
      })
      .resume();
  });
}

const utf8 = new TextDecoder('utf-8');
const readText = async (zip, entry) => utf8.decode(await readLimited(zip, entry, ZIP_LIMITS.xmlPart));

/**
 * Lists an archive's parts within the size limits, without unpacking any of them.
 * Read parts with readZipText, which counts them against the same limits.
 */
export async function openZip(arrayBuffer) {
  const declared = declaredEntries(arrayBuffer);
  if (declared != null && declared > ZIP_LIMITS.entries) throw tooLarge(`it has ${declared} parts`);
  const zip = await JSZip.loadAsync(arrayBuffer);
  const count = Object.keys(zip.files).length;
  if (count > ZIP_LIMITS.entries) throw tooLarge(`it has ${count} parts`);
  budgets.set(zip, { used: 0 });
  return zip;
}

/** The text of one part of an archive from openZip, or null if it has no such part. */
export async function readZipText(zip, path) {
  const entry = zip.file(path);
  return entry ? readText(zip, entry) : null;
}

/** Resolves a relationship Target against the part that owns it. */
function resolveTarget(partPath, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = partPath.split('/').slice(0, -1);
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg !== '.' && seg !== '') parts.push(seg);
  }
  return parts.join('/');
}

/** "ppt/slides/slide1.xml" → "ppt/slides/_rels/slide1.xml.rels" */
function relsPathFor(partPath) {
  const i = partPath.lastIndexOf('/');
  return `${partPath.slice(0, i)}/_rels/${partPath.slice(i + 1)}.rels`;
}

/**
 * Reads a part's relationships as [{ id, type, target }] with resolved targets.
 * External relationships are left out unless `external` is a list: they are
 * added to it instead, as [{ id, type, target }] with the target as written.
 * Returns [] when the part has no .rels file.
 */
async function readRels(zip, partPath, external = null) {
  const entry = zip.file(relsPathFor(partPath));
  if (!entry) return [];
  const doc = parseXml(await readText(zip, entry));
  const out = [];
  for (const rel of doc.getElementsByTagName('*')) {
    if (rel.localName !== 'Relationship') continue;
    const id = rel.getAttribute('Id');
    const type = rel.getAttribute('Type') || '';
    if (rel.getAttribute('TargetMode') === 'External') {
      external?.push({ id, type, target: rel.getAttribute('Target') || '' });
      continue;
    }
    out.push({ id, type, target: resolveTarget(partPath, rel.getAttribute('Target') || '') });
  }
  return out;
}

// A preview drawing is a few hundred bytes per object; a far larger one is not read.
const VML_CHARS = 4 * MB;

/**
 * The pictures of a VML drawing as shape id → relationship id. VML is often not
 * well-formed XML, so it is scanned, in one pass, rather than parsed.
 */
function vmlPictures(vml) {
  const out = new Map();
  const attr = (tag, name) => new RegExp(`\\s${name}\\s*=\\s*(["'])([^"'<>]*)\\1`).exec(tag)?.[2];
  const tagAt = (text, at) => text.slice(at, text.indexOf('>', at) + 1);
  for (const shape of vml.split(/<v:shape(?=\s)/).slice(1)) {
    const tag = tagAt(shape, 0);
    const at = shape.indexOf('<v:imagedata');
    const rId = at >= 0 ? attr(tagAt(shape, at), 'o:relid') : null;
    // PowerPoint names a shape in o:spid when its id is a name rather than _x0000_sNNN.
    const id = attr(tag, 'o:spid') ?? attr(tag, 'id');
    if (id && rId) out.set(id, rId);
  }
  return out;
}

/** Slide paths in presentation order (<p:sldIdLst>), or null if unavailable. */
async function orderedSlidePaths(zip, existingSlidePaths) {
  const presEntry = zip.file('ppt/presentation.xml');
  if (!presEntry) return null;

  const rels = await readRels(zip, 'ppt/presentation.xml');
  const targets = new Map(rels.filter((r) => r.type.endsWith('/slide')).map((r) => [r.id, r.target]));
  const existing = new Set(existingSlidePaths);

  const presDoc = parseXml(await readText(zip, presEntry));
  const ordered = [];
  for (const el of presDoc.getElementsByTagName('*')) {
    if (el.localName !== 'sldId') continue;
    const rId = el.getAttribute('r:id') ||
      el.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    const path = targets.get(rId);
    if (path && existing.has(path)) ordered.push(path);
  }
  return ordered.length ? ordered : null;
}

/**
 * Main entry point.
 *
 * @param {ArrayBuffer} arrayBuffer raw PPTX bytes
 * @returns {Promise<{
 *   slideXmls: string[],
 *   layoutXmls: string[],
 *   masterXmls: string[],
 *   themeXml: string|null,
 *   themeXmls: Map<string, string>,
 *   themePath: string|null,
 *   themePaths: Map<string, string>,
 *   media: Map<string, () => Promise<Blob>>,
 *   slideRels: Map<string, {layoutPath: string, masterPath: string}>,
 *   imageRels: Map<string, Map<string, string>>,
 *   vmlImages: Map<string, Map<string, string>>,
 *   diagrams: Map<string, Map<string, {xml: string, images: Map<string, string>, links: Map<string, string>}>>,
 *   charts: Map<string, Map<string, string>>,
 *   links: Map<string, Map<string, string>>,
 *   notes: Map<string, string>,
 *   tableStylesXml: string|null,
 *   presentationXml: string|null,
 *   slidePaths: string[],
 *   layoutPaths: string[],
 *   masterPaths: string[]
 * }>}
 *   - themeXml: first theme (fallback); themeXmls: theme of each master, by master path
 *   - themePath, themePaths: where those themes are, to look them up in imageRels
 *   - media: lazy loaders keyed by zip path; each reads and caches its Blob on first call
 *   - imageRels: rId → media path for every slide, layout, master and theme
 *   - vmlImages: by part, VML shape id → media path of an embedded object's preview
 *   - diagrams: per slide, the SmartArt data-model rId → the pre-drawn fallback
 *     drawing PowerPoint stores next to it (what we render instead of the badge):
 *     its XML, and its own image (rId → media path) and hyperlink relationships
 *   - notes: slide path → speaker notes as plain text (paragraphs separated by newlines)
 *   - charts: per slide, chart relationship rId → chart part XML
 *   - links: per slide, layout and master, external hyperlink rId → target URL as
 *     written in the file (untrusted: parse-slide.js decides which ones are safe)
 *   - tableStylesXml: ppt/tableStyles.xml, if present
 */
export async function unzipPptx(arrayBuffer) {
  const zip = await openZip(arrayBuffer);
  const allFiles = Object.keys(zip.files);
  const select = (re) => sortByIndex(allFiles.filter((p) => re.test(p)));

  const fileSortedSlides = select(/^ppt\/slides\/slide\d+\.xml$/);
  const slidePaths = (await orderedSlidePaths(zip, fileSortedSlides)) || fileSortedSlides;
  const layoutPaths = select(/^ppt\/slideLayouts\/slideLayout\d+\.xml$/);
  const masterPaths = select(/^ppt\/slideMasters\/slideMaster\d+\.xml$/);
  const themePath = allFiles.find((p) => /^ppt\/theme\/theme\d+\.xml$/.test(p)) || null;

  const text = (p) => readText(zip, zip.file(p));
  const [slideXmls, layoutXmls, masterXmls, themeXml, presentationXml] = await Promise.all([
    Promise.all(slidePaths.map(text)),
    Promise.all(layoutPaths.map(text)),
    Promise.all(masterPaths.map(text)),
    themePath ? text(themePath) : null,
    zip.file('ppt/presentation.xml') ? text('ppt/presentation.xml') : null,
  ]);

  // ── Relationships ─────────────────────────────────────────────────────────
  const relsByPart = new Map();
  const links = new Map();
  await Promise.all(
    [...slidePaths, ...layoutPaths, ...masterPaths].map(async (p) => {
      const external = [];
      relsByPart.set(p, await readRels(zip, p, external));
      const hyperlinks = external.filter((r) => r.type.endsWith('/hyperlink') && r.id && r.target);
      if (hyperlinks.length) links.set(p, new Map(hyperlinks.map((r) => [r.id, r.target])));
    }),
  );
  const firstTarget = (part, typeSuffix) =>
    relsByPart.get(part)?.find((r) => r.type.endsWith(typeSuffix))?.target || null;

  const slideRels = new Map();
  for (const slidePath of slidePaths) {
    const layoutPath = firstTarget(slidePath, '/slideLayout');
    const masterPath = layoutPath ? firstTarget(layoutPath, '/slideMaster') : null;
    slideRels.set(slidePath, { layoutPath, masterPath });
  }

  const themeXmls = new Map();
  const themePaths = new Map(); // master path → theme path
  for (const masterPath of masterPaths) {
    const themeTarget = firstTarget(masterPath, '/theme');
    if (!themeTarget || !zip.file(themeTarget)) continue;
    themeXmls.set(masterPath, await text(themeTarget));
    themePaths.set(masterPath, themeTarget);
  }
  // A theme's fill styles can be pictures, named by the theme's own relationships.
  for (const part of new Set([themePath, ...themePaths.values()])) {
    if (part) relsByPart.set(part, await readRels(zip, part));
  }

  const imageRels = new Map();
  for (const [part, rels] of relsByPart) {
    const images = new Map();
    for (const rel of rels) {
      if (rel.type.endsWith('/image')) images.set(rel.id, rel.target);
    }
    imageRels.set(part, images);
  }

  // ── OLE previews kept as VML: the picture of each embedded object ──────────
  const vmlImages = new Map(); // part → Map(shape id → media path)
  for (const [part, rels] of relsByPart) {
    const images = new Map();
    for (const rel of rels) {
      if (!rel.type.endsWith('/vmlDrawing') || !zip.file(rel.target)) continue;
      const vml = await text(rel.target);
      if (vml.length > VML_CHARS) continue;
      const targets = new Map((await readRels(zip, rel.target)).filter((r) => r.type.endsWith('/image')).map((r) => [r.id, r.target]));
      for (const [id, rId] of vmlPictures(vml)) {
        if (targets.has(rId)) images.set(id, targets.get(rId));
      }
    }
    if (images.size) vmlImages.set(part, images);
  }

  // ── SmartArt: PowerPoint saves a pre-rendered drawing for every diagram ─────
  const diagrams = new Map();
  for (const slidePath of slidePaths) {
    const rels = relsByPart.get(slidePath) || [];
    const byDataModel = new Map();
    for (const dm of rels.filter((r) => r.type.endsWith('/diagramData'))) {
      if (!zip.file(dm.target)) continue;
      // The data model names the slide relationship that holds its drawing.
      const link = (await text(dm.target)).match(/dataModelExt[^>]*relId="([^"]+)"/);
      const drawing = link && rels.find((r) => r.id === link[1] && r.type.endsWith('/diagramDrawing'));
      if (!drawing || !zip.file(drawing.target)) continue;
      // The drawing's pictures and links are relationships of the drawing part, not of the slide.
      const external = [];
      const drawingRels = await readRels(zip, drawing.target, external);
      byDataModel.set(dm.id, {
        xml: await text(drawing.target),
        images: new Map(drawingRels.filter((r) => r.type.endsWith('/image')).map((r) => [r.id, r.target])),
        links: new Map(external.filter((r) => r.type.endsWith('/hyperlink') && r.id && r.target).map((r) => [r.id, r.target])),
      });
    }
    if (byDataModel.size) diagrams.set(slidePath, byDataModel);
  }
  const charts = new Map();
  for (const slidePath of slidePaths) {
    const byRel = new Map();
    for (const rel of (relsByPart.get(slidePath) || []).filter((r) => r.type.endsWith('/chart'))) {
      if (zip.file(rel.target)) byRel.set(rel.id, await text(rel.target));
    }
    if (byRel.size) charts.set(slidePath, byRel);
  }
  // ── Speaker notes ─────────────────────────────────────────────────────────
  const notes = new Map();
  for (const slidePath of slidePaths) {
    const notesPath = relsByPart.get(slidePath)?.find((r) => r.type.endsWith('/notesSlide'))?.target;
    if (!notesPath || !zip.file(notesPath)) continue;
    const doc = parseXml(await text(notesPath));
    const paragraphs = [];
    for (const sp of doc.getElementsByTagName('*')) {
      if (sp.localName !== 'sp') continue;
      const ph = [...sp.getElementsByTagName('*')].find((e) => e.localName === 'ph');
      if (ph?.getAttribute('type') !== 'body') continue; // skip slide image, slide number, header, footer
      for (const p of sp.getElementsByTagName('*')) {
        if (p.localName !== 'p') continue;
        paragraphs.push([...p.getElementsByTagName('*')].filter((e) => e.localName === 't').map((e) => e.textContent).join(''));
      }
    }
    const joined = paragraphs.join('\n').trim();
    if (joined) notes.set(slidePath, joined);
  }
  const tableStylesXml = zip.file('ppt/tableStyles.xml') ? await text('ppt/tableStyles.xml') : null;

  // ── Media: loaded lazily, only when a shape actually draws it ──────────────
  const media = new Map();
  for (const p of allFiles) {
    const ext = p.split('.').pop()?.toLowerCase();
    if (!p.startsWith('ppt/media/') || !MIME_BY_EXT[ext]) continue;
    let pending = null;
    const load = () => {
      pending ??= readLimited(zip, zip.file(p), ZIP_LIMITS.mediaPart).then((buf) => {
        load.dpi = pictureDpi(buf); // tiled fills are sized by it
        return new Blob([buf], { type: MIME_BY_EXT[ext] });
      });
      return pending;
    };
    media.set(p, load);
  }

  return {
    slideXmls, layoutXmls, masterXmls, themeXml, themeXmls, themePath, themePaths, media,
    slideRels, imageRels, vmlImages, diagrams, charts, links, notes, tableStylesXml, presentationXml, slidePaths, layoutPaths, masterPaths,
  };
}
