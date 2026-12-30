// Writes the blank document Opendeck makes for "New Word document", for two page sizes, so
// LibreOffice or Word can open them by hand.
//
//   node tests/word/make-blank.mjs <folder>
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { blankWord } from '../../src/lib/newWord.ts';

const outDir = process.argv[2];
if (!outDir) {
  console.error('usage: node tests/word/make-blank.mjs <folder>');
  process.exit(2);
}
mkdirSync(outDir, { recursive: true });
for (const locale of ['en-US', 'de-DE']) {
  writeFileSync(join(outDir, `blank-${locale}.docx`), Buffer.from(await blankWord(locale)));
}
console.log(join(outDir, 'blank-en-US.docx'));
