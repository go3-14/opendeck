import { createHash } from 'node:crypto'
import fs from 'node:fs'
import path from 'node:path'
import { defineConfig, type Plugin } from 'vite'
import react from '@vitejs/plugin-react'
import tailwindcss from '@tailwindcss/vite'

// Builds the installable web app (site/app/) into docs/app/, after the marketing site
// (vite.site.config.ts), which empties docs/ first. It is the extension's viewer
// (src/App.tsx) with a web app manifest (file_handlers, so an installed app can open
// .pptx, .ppsx and .pdf files from the file manager) and an offline service worker.
// Its own folder and bundle keep it apart from the marketing pages: the service worker
// controls and caches docs/app/ only.
//   npm run site:app     dev server (no service worker)
//   npm run site:build   writes docs/ and docs/app/

const root = import.meta.dirname
const outDir = path.join(root, 'docs', 'app')

/** Every file under dir, as paths relative to it with forward slashes. */
function listFiles(dir: string, prefix = ''): string[] {
  return fs.readdirSync(dir, { withFileTypes: true }).flatMap((entry) =>
    entry.isDirectory()
      ? listFiles(path.join(dir, entry.name), `${prefix}${entry.name}/`)
      : [`${prefix}${entry.name}`],
  )
}

/**
 * After the bundle is written: copies the data files pdf.js loads at run time (as
 * scripts/copy-pdfjs-assets.mjs does for the extension) and the third-party licence
 * notices, then writes sw.js with every file to keep offline and its SHA-256, and a
 * version that changes whenever any of them does.
 */
function offline(): Plugin {
  return {
    name: 'opendeck-offline',
    apply: 'build',
    closeBundle() {
      const pdfjs = path.join(root, 'node_modules', 'pdfjs-dist')
      for (const dir of ['cmaps', 'standard_fonts', 'wasm', 'iccs']) {
        fs.cpSync(path.join(pdfjs, dir), path.join(outDir, 'pdfjs', dir), { recursive: true })
      }

      fs.copyFileSync(path.join(root, 'public', 'THIRD_PARTY_LICENSES.txt'), path.join(outDir, 'THIRD_PARTY_LICENSES.txt'))

      const files = listFiles(outDir).filter((f) => f !== 'sw.js' && !/(^|\/)LICENSE[^/]*$/.test(f)).sort()
      const sha256 = (data: Buffer | string) => createHash('sha256').update(data).digest('hex')
      const entries = files.map((f) => [f === 'index.html' ? './' : `./${f}`, sha256(fs.readFileSync(path.join(outDir, f)))])
      const version = sha256(JSON.stringify(entries)).slice(0, 16)

      const template = fs.readFileSync(path.join(root, 'site', 'app', 'sw.js'), 'utf8')
      const sw = template.replace("'__VERSION__'", JSON.stringify(version)).replace('__FILES__', JSON.stringify(entries))
      fs.writeFileSync(path.join(outDir, 'sw.js'), sw)
      console.log(`sw.js: ${entries.length} files, version ${version}`)
    },
  }
}

export default defineConfig({
  root: 'site/app',
  base: './',
  plugins: [react(), tailwindcss(), offline()],
  resolve: {
    alias: { '@': path.resolve(root, './src') },
  },
  server: { fs: { allow: ['../..'] } },
  build: {
    outDir,
    emptyOutDir: true,
  },
})
