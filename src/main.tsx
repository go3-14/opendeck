import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './index.css'
import App from './App'
import { TooltipProvider } from '@/components/ui/tooltip'

import '@/lib/theme' // applies the saved or system light/dark theme before the first render

/** True when the viewer is shown inside a frame of another page. */
function isFramed() {
  try {
    return window.self !== window.top
  } catch {
    return true // the top window is on another origin
  }
}

// The viewer only runs as a page of its own: inside a frame it renders nothing,
// so another page cannot show it, or start it on a file, within its own content.
if (!isFramed()) {
  createRoot(document.getElementById('root')!).render(
    <StrictMode>
      <TooltipProvider>
        <App />
      </TooltipProvider>
    </StrictMode>,
  )
}
