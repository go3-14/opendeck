import { useCallback, useEffect, useRef, useState } from 'react'

/** How long the "pop-up blocked" notice stays up. */
const BLOCKED_NOTICE_MS = 6000
/** How often to check whether the window was closed, in case `pagehide` was missed. */
const CLOSED_POLL_MS = 500

/** The open presenter window and the element the speaker view is rendered into. */
export interface PresenterWindow {
  win: Window
  root: HTMLElement
}

/**
 * The separate presenter window (O): a second browser window showing the speaker view, so the
 * slideshow window can go on a projector with only the slide on it.
 *
 * The window is an empty pop-up of this page's origin; the slideshow renders the speaker view
 * into it through a React portal. Both windows therefore share one state (slide, build step,
 * timer) and nothing needs to be sent between them, the file is not parsed a second time, and
 * no script runs in the pop-up, which keeps it within the extension's content security policy.
 *
 * `open` must be called from a user gesture (a key press or a click), or the browser blocks the
 * pop-up; `blocked` is then true for a few seconds. The window goes away, and `presenter`
 * becomes null, when the user closes or reloads it, when the slideshow ends (this hook
 * unmounts), and when this page is closed, reloaded or navigated.
 */
export function usePresenterWindow() {
  const [presenter, setPresenter] = useState<PresenterWindow | null>(null)
  const [blocked, setBlocked] = useState(false)
  const current = useRef<PresenterWindow | null>(null)

  const open = useCallback(() => {
    const existing = current.current
    if (existing && !existing.win.closed) {
      existing.win.focus()
      return
    }
    let win: Window | null = null
    try {
      // A name of its own, so a window left over from another slideshow is never reused.
      const name = `opendeck-speaker-${Math.random().toString(36).slice(2)}`
      const w = Math.min(1280, Math.max(640, Math.round(screen.availWidth * 0.8)))
      const h = Math.min(800, Math.max(480, Math.round(screen.availHeight * 0.8)))
      win = window.open('', name, `popup,width=${w},height=${h}`)
    } catch {
      win = null
    }
    if (!win) {
      setBlocked(true)
      return
    }
    setBlocked(false)
    const next = { win, root: prepare(win) }
    current.current = next
    setPresenter(next)
  }, [])

  // While the window is open: notice when it goes away, and close it when this page goes.
  useEffect(() => {
    if (!presenter) return
    const { win } = presenter
    const gone = () => {
      if (current.current !== presenter) return
      current.current = null
      setPresenter(null)
    }
    // The user closed or reloaded the window (a reload would leave it empty, so close it).
    const onPageHide = () => {
      gone()
      window.setTimeout(() => { if (!win.closed) win.close() }, 0)
    }
    const poll = window.setInterval(() => { if (win.closed) gone() }, CLOSED_POLL_MS)
    const onOwnPageHide = () => win.close()
    win.addEventListener('pagehide', onPageHide)
    window.addEventListener('pagehide', onOwnPageHide)
    return () => {
      window.clearInterval(poll)
      window.removeEventListener('pagehide', onOwnPageHide)
      try {
        win.removeEventListener('pagehide', onPageHide)
      } catch {
        // the window is already gone
      }
    }
  }, [presenter])

  // The slideshow ended (or the document was replaced): close the window with it.
  useEffect(() => () => {
    const p = current.current
    current.current = null
    if (p && !p.win.closed) p.win.close()
  }, [])

  useEffect(() => {
    if (!blocked) return
    const timer = window.setTimeout(() => setBlocked(false), BLOCKED_NOTICE_MS)
    return () => window.clearTimeout(timer)
  }, [blocked])

  return { presenter, blocked, open }
}

/**
 * Sets up the empty pop-up: title, this page's style sheets (so the speaker view looks the same),
 * and an element to render into. Returns that element.
 */
function prepare(win: Window): HTMLElement {
  const doc = win.document
  doc.title = 'Speaker view – Opendeck'
  doc.documentElement.lang = document.documentElement.lang || 'en'
  doc.documentElement.style.colorScheme = 'dark'
  for (const el of document.querySelectorAll('link[rel~="icon"]')) {
    const copy = doc.importNode(el, true) as Element
    // The pop-up has no URL of its own to resolve a relative address against.
    copy.setAttribute('href', (el as HTMLLinkElement).href)
    doc.head.appendChild(copy)
  }
  // The style sheets are copied as text, so the speaker view is styled from its first frame
  // rather than once a copied <link> has loaded again.
  for (const sheet of document.styleSheets) {
    const node = sheet.ownerNode
    let css: string | null = null
    try {
      css = cssText(sheet)
    } catch {
      // rules not readable (another origin): fall back to loading the sheet again
    }
    if (css !== null) {
      const style = doc.createElement('style')
      style.textContent = css
      doc.head.appendChild(style)
    } else if (node instanceof HTMLLinkElement) {
      const link = doc.createElement('link')
      link.rel = 'stylesheet'
      link.href = node.href
      doc.head.appendChild(link)
    }
  }
  doc.body.style.margin = '0'
  doc.body.style.background = '#09090b'
  const root = doc.createElement('div')
  root.dataset.speakerRoot = ''
  doc.body.replaceChildren(root)
  return root
}

/**
 * A style sheet's rules as text, with relative url()s (fonts) made absolute: in the pop-up they
 * would otherwise be resolved against the page rather than the sheet. Throws if the rules
 * cannot be read.
 */
function cssText(sheet: CSSStyleSheet): string {
  const base = sheet.href ?? document.baseURI
  return Array.from(sheet.cssRules, (r) => r.cssText).join('\n').replace(
    /url\(\s*(['"]?)([^'")]+)\1\s*\)/g,
    (whole, _q: string, url: string) => {
      if (/^(data|blob):/i.test(url) || url.startsWith('#')) return whole
      try {
        return `url("${new URL(url, base).href}")`
      } catch {
        return whole
      }
    },
  )
}

/**
 * The event target as an element. Events from the presenter window come from another window,
 * whose elements are not `instanceof Element` here, so this checks for `closest` instead.
 */
export function targetElement(target: EventTarget | null): Element | null {
  return target && typeof (target as Element).closest === 'function' ? (target as Element) : null
}
