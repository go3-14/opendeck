import { createHash } from 'node:crypto'
import fs from 'node:fs'
import path from 'node:path'
import { defineConfig, type Plugin } from 'vite'
import react from '@vitejs/plugin-react'
import tailwindcss from '@tailwindcss/vite'

// Builds the installable web app (site/app/) into docs/app/, after the marketing site
// (vite.site.config.ts), which empties docs/ first. It is the extension's viewer
// (src/App.tsx) with a web app manifest (file_handlers, so an installed app can open
// Word, PowerPoint and PDF files from the file manager) and an offline service worker.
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

/** Files that only the Word screen needs, as paths relative to docs/app (set in generateBundle). */
let wordOnly = new Set<string>()

interface BundleChunk {
  type: string
  fileName: string
  isEntry?: boolean
  isDynamicEntry?: boolean
  facadeModuleId?: string | null
  imports?: string[]
  dynamicImports?: string[]
  viteMetadata?: { importedCss?: Set<string>; importedAssets?: Set<string> }
}

/**
 * The files only the Word screen needs: everything reachable from the chunk of
 * src/word/WordView.tsx (its imports, styles, fonts and wasm) that nothing else reaches
 * from the entry or from another dynamic import. Decided from the bundle graph, never
 * from file names, so a file shared with the viewer stays in the install list.
 */
function wordOnlyFiles(bundle: Record<string, { type: string; fileName: string }>): Set<string> {
  const items = Object.values(bundle) as BundleChunk[]
  const byName = new Map(items.map((item) => [item.fileName, item]))
  const edges = (item: BundleChunk): string[] => (item.type !== 'chunk' ? [] : [
    ...(item.imports ?? []),
    ...(item.dynamicImports ?? []),
    ...(item.viteMetadata?.importedCss ?? []),
    ...(item.viteMetadata?.importedAssets ?? []),
  ])
  /** Every file reached from roots; the walk does not go into `stop`. */
  const reach = (roots: string[], stop: string | null): Set<string> => {
    const seen = new Set<string>()
    const stack = [...roots]
    while (stack.length) {
      const name = stack.pop()!
      if (seen.has(name) || name === stop) continue
      seen.add(name)
      const item = byName.get(name)
      if (item) stack.push(...edges(item))
    }
    return seen
  }

  const word = items.find((item) => item.type === 'chunk' && /[\\/]src[\\/]word[\\/]WordView\.tsx$/.test(item.facadeModuleId ?? ''))
  if (!word) throw new Error('opendeck-offline: src/word/WordView.tsx is not in the bundle')
  // What the page needs without the Word screen: the entry and what it imports, dynamic imports
  // included (PDF, new documents), but not the Word chunk, whose own imports are not followed.
  const entries = items.filter((item) => item.type === 'chunk' && item.isEntry).map((item) => item.fileName)
  const needed = reach([word.fileName], null)
  const shared = reach(entries, word.fileName)
  return new Set([...needed].filter((name) => !shared.has(name)))
}

/**
 * After the bundle is written: copies the data files pdf.js loads at run time (as
 * scripts/copy-pdfjs-assets.mjs does for the extension) and the third-party licence
 * notices, then writes sw.js with the two lists of files it keeps offline and their
 * SHA-256: FILES (kept on install) and WORD_FILES (kept when the Word screen is first
 * used), and a version that changes whenever any of them does.
 */
function offline(): Plugin {
  return {
    name: 'opendeck-offline',
    apply: 'build',
    generateBundle(_options, bundle) {
      wordOnly = wordOnlyFiles(bundle)
    },
    closeBundle() {
      const pdfjs = path.join(root, 'node_modules', 'pdfjs-dist')
      for (const dir of ['cmaps', 'standard_fonts', 'wasm', 'iccs']) {
        fs.cpSync(path.join(pdfjs, dir), path.join(outDir, 'pdfjs', dir), { recursive: true })
      }

      // The start screen's sample files: small, and kept on install so they open offline.
      fs.cpSync(path.join(root, 'public', 'samples'), path.join(outDir, 'samples'), { recursive: true })

      fs.copyFileSync(path.join(root, 'public', 'THIRD_PARTY_LICENSES.txt'), path.join(outDir, 'THIRD_PARTY_LICENSES.txt'))

      const all = listFiles(outDir).filter((f) => f !== 'sw.js' && !/(^|\/)LICENSE[^/]*$/.test(f)).sort()
      const sha256 = (data: Buffer | string) => createHash('sha256').update(data).digest('hex')
      const entry = (f: string) => [f === 'index.html' ? './' : `./${f}`, sha256(fs.readFileSync(path.join(outDir, f)))]
      const files = all.filter((f) => !wordOnly.has(f)).map(entry)
      const wordFiles = all.filter((f) => wordOnly.has(f)).map(entry)
      const template = fs.readFileSync(path.join(root, 'site', 'app', 'sw.js'), 'utf8')
      // The worker script counts too: two different workers must never share a cache.
      const version = sha256(JSON.stringify([template, ...files, ...wordFiles])).slice(0, 16)
      const sw = template
        .replace("'__VERSION__'", JSON.stringify(version))
        .replace('__FILES__', JSON.stringify(files))
        .replace('__WORD_FILES__', JSON.stringify(wordFiles))
      fs.writeFileSync(path.join(outDir, 'sw.js'), sw)

      const size = (list: string[][]) => list.reduce((sum, [url]) => {
        const name = url === './' ? 'index.html' : url.slice(2)
        return sum + fs.statSync(path.join(outDir, name)).size
      }, 0)
      const mb = (bytes: number) => `${(bytes / 1e6).toFixed(2)} MB`
      console.log(`sw.js: ${files.length} files kept on install (${mb(size(files))}), ${wordFiles.length} Word files kept on first use (${mb(size(wordFiles))}), version ${version}`)
    },
  }
}

/** The dev server's copy of the sample files, which a build copies from public/ (see offline). */
function devSamples(): Plugin {
  return {
    name: 'opendeck-dev-samples',
    configureServer(server) {
      server.middlewares.use('/samples', (req, res, next) => {
        const file = path.join(root, 'public', 'samples', path.basename((req.url ?? '').split('?')[0]))
        if (fs.existsSync(file) && fs.statSync(file).isFile()) res.end(fs.readFileSync(file))
        else next()
      })
    },
  }
}

export default defineConfig({
  root: 'site/app',
  base: './',
  plugins: [react(), tailwindcss(), devSamples(), offline()],
  resolve: {
    alias: { '@': path.resolve(root, './src') },
  },
  server: { fs: { allow: ['../..'] } },
  build: {
    outDir,
    emptyOutDir: true,
  },
})
