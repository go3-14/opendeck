import { Fragment, useEffect, useRef, type KeyboardEvent as ReactKeyboardEvent, type ReactNode } from 'react'
import { WordFormatting as F, useFitSelectionForLink } from '@/word/editor'
import './toolbar.css'

/**
 * The editing row under the header, shown while editing. The controls are the library's own
 * toolbar parts, in our order. Nothing from the library's review, file or menu rows is used.
 */
export function WordToolbar() {
  const fitForLink = useFitSelectionForLink()
  const fit = useRef(fitForLink)
  fit.current = fitForLink
  // Ctrl+K opens the link box from the text. This runs before the editor sees the key.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && !e.altKey && e.key.toLowerCase() === 'k') fit.current()
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  const bar = useRef<HTMLDivElement>(null)
  // The library names the paragraph style after its current value only, and both halves of a
  // colour button "Font Color". Their names are set here once the library has drawn them.
  useEffect(() => {
    const root = bar.current
    if (!root) return
    const label = () => {
      root.querySelectorAll<HTMLElement>('.docx-toolbar__style-trigger').forEach((el) => {
        const want = `Paragraph style: ${el.textContent?.replace('▾', '').trim() ?? ''}`
        if (el.getAttribute('aria-label') !== want) el.setAttribute('aria-label', want)
      })
      root.querySelectorAll<HTMLElement>('.docx-toolbar__colorsplit-caret').forEach((el) => {
        const main = el.previousElementSibling?.getAttribute('aria-label')
        const want = main ? `${main} palette` : 'Colour palette'
        if (el.getAttribute('aria-label') !== want) el.setAttribute('aria-label', want)
      })
    }
    label()
    const observer = new MutationObserver(label)
    observer.observe(root, { subtree: true, childList: true, characterData: true })
    return () => observer.disconnect()
  }, [])

  // A colour palette opens with its first swatch focused, and Escape gives the keyboard back to
  // its button, so a keyboard user knows where they are.
  const caretKey = useRef<HTMLElement | null>(null)
  const onKeys = (e: ReactKeyboardEvent<HTMLDivElement>) => {
    const here = e.target as HTMLElement
    if (here.classList.contains('docx-toolbar__colorsplit-caret') && ['Enter', ' ', 'ArrowDown'].includes(e.key)) {
      caretKey.current = here
      // The palette is drawn after the key press, so wait for its first swatch to appear.
      const root = e.currentTarget
      const focusFirst = (frames: number) => {
        const swatch = root.querySelector<HTMLElement>('.docx-toolbar__swatch-popup button')
        if (swatch) swatch.focus()
        else if (frames > 0) requestAnimationFrame(() => focusFirst(frames - 1))
      }
      requestAnimationFrame(() => focusFirst(30))
      return
    }
    if (e.key === 'Escape' && here.closest('.docx-toolbar__swatch-popup') && caretKey.current) {
      // The palette closes on this key, so the button is focused once it is gone.
      const back = caretKey.current
      requestAnimationFrame(() => back.focus())
      return
    }
    onArrows(e)
  }

  // Arrow keys and Home/End move between the buttons, as in a Word ribbon. Tab still works
  // too, so the bar is reached both ways. Typing in the font size box keeps its arrows.
  const onArrows = (e: ReactKeyboardEvent<HTMLDivElement>) => {
    if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(e.key) || e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return
    const here = e.target as HTMLElement
    if (here.tagName === 'INPUT' || here.closest('[role=listbox], [role=menu], [role=dialog]')) return
    const items = Array.from(e.currentTarget.querySelectorAll<HTMLElement>('button, [role=combobox]'))
      .filter((el) => !el.hasAttribute('disabled') && el.getAttribute('aria-disabled') !== 'true' && !el.closest('[role=listbox], [role=menu], [role=dialog]') && el.offsetParent !== null)
    const at = items.indexOf(here)
    if (at < 0) return
    const n = items.length
    const next = e.key === 'ArrowRight' ? items[(at + 1) % n]
      : e.key === 'ArrowLeft' ? items[(at - 1 + n) % n]
      : e.key === 'Home' ? items[0] : items[n - 1]
    e.preventDefault()
    next.focus()
  }

  const groups: ReactNode[][] = [
    [<F.Undo key="undo" />, <F.Redo key="redo" />],
    [<F.StylePicker key="style" />],
    [<F.FontFamily key="font" />, <F.FontSize key="size" />],
    [<F.Bold key="bold" />, <F.Italic key="italic" />, <F.Underline key="underline" />, <F.FontColor key="color" />, <F.Highlight key="highlight" />],
    [<F.AlignLeft key="left" />, <F.AlignCenter key="centre" />, <F.AlignRight key="right" />, <F.AlignJustify key="justify" />],
    [<F.BulletList key="bullets" />, <F.NumberedList key="numbers" />, <F.Outdent key="outdent" />, <F.Indent key="indent" />],
    [<span key="link" className="contents" onMouseDownCapture={fitForLink} onClickCapture={fitForLink}><F.Link /></span>, <F.ImageInsert key="picture" />, <F.TableInsert key="table" />, <F.TableMergeCells key="merge" />, <F.TableSplitCell key="split" />, <F.Button key="pagebreak" slotId="insert.pageBreak" />],
    [<F.ClearFormatting key="clear" />],
  ]
  return (
    // The description says how to leave the bar; F6 is handled in editor.tsx.
    <div
      ref={bar}
      role="toolbar"
      aria-label="Formatting"
      aria-description="Arrow keys or Tab move between the buttons. F6 goes to the document."
      data-word-region="toolbar"
      className="word-toolbar shrink-0 border-b bg-background"
      onKeyDownCapture={onKeys}
    >
      <F preset={false} overflow={false} className="word-toolbar__row">
        {groups.map((group, i) => (
          <Fragment key={i}>
            {i > 0 && <F.Separator />}
            {group}
          </Fragment>
        ))}
      </F>
    </div>
  )
}
