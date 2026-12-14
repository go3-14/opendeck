// The installable web app: the extension's viewer (src/App.tsx) served from the site.
// Files are read on the device and never sent anywhere. The service worker keeps a copy
// of the app so it works offline, and opening a file needs no network at all.
import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './app.css'
import App from '@/App'
import { TooltipProvider } from '@/components/ui/tooltip'

import '@/lib/theme' // applies the saved or system light/dark theme before the first render

/** True when the app is shown inside a frame of another page. */
function isFramed() {
  try {
    return window.self !== window.top
  } catch {
    return true // the top window is on another origin
  }
}

// As in the extension, the app only runs as a page of its own, so another site cannot
// show it within its own content.
if (!isFramed()) {
  createRoot(document.getElementById('root')!).render(
    <StrictMode>
      <TooltipProvider>
        <App />
      </TooltipProvider>
    </StrictMode>,
  )
}

// Only in the built app: the dev server's files change on every edit.
if (import.meta.env.PROD && 'serviceWorker' in navigator) {
  navigator.serviceWorker.register('./sw.js').catch((err) => console.error('[Opendeck] Offline copy unavailable:', err))
}
