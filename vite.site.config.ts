import fs from 'node:fs'
import path from 'node:path'
import { defineConfig, type Plugin } from 'vite'
import react from '@vitejs/plugin-react'
import tailwindcss from '@tailwindcss/vite'

// Builds the marketing site (site/) into docs/, which GitHub Pages serves.
// It reuses the extension's design tokens and shadcn components from src/, and is
// completely separate from the extension build (vite.config.ts -> dist/).
//   npm run site         dev server
//   npm run site:build   writes docs/
/** Ships the third-party licence notices (the same file the extension ships) with the site. */
function licences(): Plugin {
  return {
    name: 'opendeck-licences',
    apply: 'build',
    closeBundle() {
      const file = 'THIRD_PARTY_LICENSES.txt'
      fs.copyFileSync(path.resolve(import.meta.dirname, 'public', file), path.resolve(import.meta.dirname, 'docs', file))
    },
  }
}

export default defineConfig({
  root: 'site',
  base: './',
  plugins: [react(), tailwindcss(), licences()],
  resolve: {
    alias: { '@': path.resolve(import.meta.dirname, './src') },
  },
  server: { fs: { allow: ['..'] } },
  build: {
    outDir: '../docs',
    emptyOutDir: true,
    rollupOptions: {
      input: {
        main: path.resolve(import.meta.dirname, 'site/index.html'),
        how: path.resolve(import.meta.dirname, 'site/how-it-works/index.html'),
        privacy: path.resolve(import.meta.dirname, 'site/privacy/index.html'),
        'what-works': path.resolve(import.meta.dirname, 'site/what-works/index.html'),
        'edit-word-without-word': path.resolve(import.meta.dirname, 'site/edit-word-without-word/index.html'),
        'open-powerpoint-without-powerpoint': path.resolve(import.meta.dirname, 'site/open-powerpoint-without-powerpoint/index.html'),
        'open-files-on-linux-and-chromebook': path.resolve(import.meta.dirname, 'site/open-files-on-linux-and-chromebook/index.html'),
        404: path.resolve(import.meta.dirname, 'site/404.html'),
      },
    },
  },
})
