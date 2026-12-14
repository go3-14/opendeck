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
 * scripts/copy-pdfjs-assets.mjs does for the extension), then writes sw.js with the
 * list of every file to keep offline and a version that changes whenever any of them does.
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

      const files = listFiles(outDir).filter((f) => f !== 'sw.js' && !/(^|\/)LICENSE[^/]*$/.test(f)).sort()
      const hash = createHash('sha256')
      for (const file of files) hash.update(file).update('\0').update(fs.readFileSync(path.join(outDir, file)))
      const version = hash.digest('hex').slice(0, 16)
      const urls = files.map((f) => (f === 'index.html' ? './' : `./${f}`))

      const template = fs.readFileSync(path.join(root, 'site', 'app', 'sw.js'), 'utf8')
      const sw = template.replace("'__VERSION__'", JSON.stringify(version)).replace('__FILES__', JSON.stringify(urls))
      fs.writeFileSync(path.join(outDir, 'sw.js'), sw)
      console.log(`sw.js: ${urls.length} files, version ${version}`)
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
