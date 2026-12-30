// Generates the Word sample documents the tests open, plus markers.json: for each file,
// the marker words that must still be in it after a save. Same bytes on every run.
//
//   node tests/word/make-samples.mjs <folder>
import { mkdirSync, writeFileSync, existsSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import * as A from './gen/samples-a.mjs';
import * as B from './gen/samples-b.mjs';
import * as C from './gen/samples-c.mjs';
import { s26 } from './gen/charts.mjs';
import { s25 } from './gen/long-report.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const outDir = process.argv[2];
if (!outDir) {
  console.error('usage: node tests/word/make-samples.mjs <folder>');
  process.exit(2);
}
mkdirSync(outDir, { recursive: true });

// Page numbers for the long report's table of contents, measured once in LibreOffice.
const pageMapPath = join(here, 'gen', 'toc-pages.json');
const pageMap = existsSync(pageMapPath) ? JSON.parse(readFileSync(pageMapPath, 'utf8')) : {};

const builders = [
  A.s01, A.s02, A.s03, A.s04, A.s05, A.s06, A.s07, A.s08,
  B.s09, B.s10, B.s11, B.s12, B.s13, B.s14, B.s15, B.s16,
  C.s17, C.s18, C.s19, C.s20, C.s21, C.s22, C.s23, C.s24,
  () => s25({ pages: pageMap }),
];

const markers = {};
for (const build of builders) {
  const out = build();
  writeFileSync(join(outDir, out.file), out.bytes);
  markers[out.file] = out.markers;
}
const charts = s26(readFileSync(join(outDir, '13-chart.docx')));
writeFileSync(join(outDir, charts.file), charts.bytes);
markers[charts.file] = charts.markers;
writeFileSync(join(outDir, 'markers.json'), JSON.stringify(markers, null, 2) + '\n');
