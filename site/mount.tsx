import { StrictMode, type ReactNode } from 'react'
import { createRoot } from 'react-dom/client'
import './site.css'
import '@/lib/theme' // applies the saved or system light/dark theme before the first render

/** Renders one page of the site, then scrolls to the section named in the address. */
export function mount(page: ReactNode) {
  createRoot(document.getElementById('root')!).render(<StrictMode>{page}</StrictMode>)
  // The browser looked for the #anchor before React had drawn it.
  if (location.hash) {
    requestAnimationFrame(() => requestAnimationFrame(() => document.getElementById(location.hash.slice(1))?.scrollIntoView()))
  }
}
