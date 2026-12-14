// Renders store/icon.svg to the PNG sizes the extension ships (transparent background),
// and the larger sizes the installable web app (site/app/) needs.
//   node scripts/make-icons.mjs
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { launchChrome } from './chrome.mjs'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const svg = fs.readFileSync(path.join(root, 'store', 'icon.svg'), 'utf8')
const targets = [
  ...[16, 48, 128].map((size) => [size, path.join(root, 'public', 'icons', `icon${size}.png`)]),
  ...[192, 512].map((size) => [size, path.join(root, 'site', 'app', 'public', `icon${size}.png`)]),
]

const browser = await launchChrome()
const page = await browser.newPage()
for (const [size, file] of targets) {
  await page.setViewportSize({ width: size, height: size })
  await page.setContent(
    `<style>html,body{margin:0;background:transparent}svg{display:block;width:${size}px;height:${size}px}</style>${svg}`,
  )
  fs.mkdirSync(path.dirname(file), { recursive: true })
  await page.screenshot({ path: file, omitBackground: true })
  console.log(`wrote ${path.relative(root, file)}`)
}
await browser.close()
