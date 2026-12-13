// tests/smoke.mjs
// End-to-end checks: opens the built viewer (dist/) in a real Chrome, loads the
// generated fixtures, and checks what actually ends up on the screen.
//
//   npm run build
//   npm test                          # every check file in tests/checks/
//   npm test -- path/to/decks         # also open every .pptx/.ppsx in a folder (or single files)
//   npm test -- --only=slideshow,pdf  # only these check files
//
// Each file in tests/checks/ covers one area and exports a default async function
// that records its results with check() from tests/harness.mjs. Files run in name
// order; a new file is picked up without editing this one.
//
// Needs Google Chrome installed (or set CHROME_PATH). Exits non-zero on failure.

import fs from 'node:fs'
import path from 'node:path'
import { pathToFileURL } from 'node:url'

const only = process.argv.find((a) => a.startsWith('--only='))?.slice('--only='.length).split(',').filter(Boolean)

// The harness starts the server and the browser, so load it only once the arguments are read.
const { check, finish, root } = await import('./harness.mjs')

const dir = path.join(root, 'tests', 'checks')
const files = fs.readdirSync(dir).filter((f) => f.endsWith('.mjs')).sort()
for (const name of only ?? []) {
  if (!files.includes(`${name}.mjs`)) check(`--only: tests/checks/${name}.mjs exists`, false)
}

for (const file of files) {
  const area = path.basename(file, '.mjs')
  if (only && !only.includes(area)) continue
  try {
    const { default: run } = await import(pathToFileURL(path.join(dir, file)).href)
    await run()
  } catch (err) {
    check(`${area} checks ran`, false, String(err))
  }
}

await finish()
