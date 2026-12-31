import { createContext, useContext, useEffect, useMemo, useState, type ReactNode } from 'react'
import { packagedFonts } from '@docx-editor.dev/fonts'
import {
  DocxEditor, LocaleProvider, useDocumentOutline, useDocumentSearch, useDocxEditor, useEditorEvent, useEditorState, useFonts, useZoom,
  type LocaleProviderProps,
} from '@docx-editor.dev/react'
import '@docx-editor.dev/core/styles/editor.css'

// The only file that imports the editor library (@docx-editor.dev, open packages only:
// never pro, editor-api, docx-to-pdf or telemetry, which need a paid licence).
// The rest of src/word/ uses what is exported here, so an upgrade touches one file.

/** The library's own fonts, served from the extension. Google Fonts are never used. */
const FONTS = packagedFonts()

export type WordEditorInstance = NonNullable<ReturnType<typeof useDocxEditor>>

interface EditorProps {
  bytes: ArrayBuffer
  mode: 'view' | 'edit'
  dark: boolean
  /** The file's name, for the name the document has for screen readers. */
  name?: string
  children: ReactNode
}

// The library's own labels that are not good enough for a screen reader. The page is named
// after its file, so it is not just "Document content".
type LabelCatalog = NonNullable<LocaleProviderProps['i18n']>
const wordLabels = (name?: string): LabelCatalog => ({
  editor: { documentContent: name ? `Document, ${name}` : 'Document' },
} as LabelCatalog)

/** Owns one open Word document. The hooks below work in components rendered inside it. */
export function WordEditor({ bytes, mode, dark, name, children }: EditorProps) {
  const fonts = useFonts(FONTS)
  // The library may keep the array it is given; the viewer's copy must stay as it was opened.
  const document = useMemo(() => new Uint8Array(bytes.slice(0)), [bytes])
  const labels = useMemo(() => wordLabels(name), [name])
  return (
    <LocaleProvider i18n={labels}>
      <WordEditingContext.Provider value={mode === 'edit'}>
        <DocxEditor.Root document={document} fonts={fonts} mode={mode} colorMode={dark ? 'dark' : 'light'} zoomMode="auto" popups={{ contextMenu: false }}>
          {children}
        </DocxEditor.Root>
      </WordEditingContext.Provider>
    </LocaleProvider>
  )
}

// Whether the document is open for editing. Kept beside the editor so menus can read it without
// a prop chain through the header.
const WordEditingContext = createContext(false)
/** True while the document is in editing mode (not reading mode). */
export const useWordEditing = () => useContext(WordEditingContext)

/**
 * In reading mode a click on a link inside the document (a contents entry, a cross-reference)
 * goes to its place. The library only does that for a contents entry when Ctrl is held.
 */
function useWordLinkJump() {
  const editor = useDocxEditor()
  const editing = useWordEditing()
  useEffect(() => {
    if (!editor || editing) return
    const onClick = (e: MouseEvent) => {
      if (e.button !== 0 || e.ctrlKey || e.metaKey || e.shiftKey || e.altKey) return
      // A dialog or menu over the page is not the page: a click there must not look through it.
      if (!(e.target instanceof Element) || !e.target.closest('.opendeck-word-pages')) return
      // The click lands on the page layer, not the link, so the link is found under the pointer.
      const under = document.elementsFromPoint(e.clientX, e.clientY)
      const link = under.find((el) => el.matches('a.docx-hyperlink[data-docx-link]'))
      const surface = editor.surface
      const anchor = link && surface?.hyperlinks.linkById(link.getAttribute('data-docx-link') ?? '')
      if (!anchor || anchor.kind !== 'internal' || !anchor.anchor) return
      e.preventDefault()
      surface?.navigation.goToBookmark(anchor.anchor)
    }
    document.addEventListener('click', onClick, true)
    return () => document.removeEventListener('click', onClick, true)
  }, [editor, editing])
}

/**
 * Keeps Shift+End inside its paragraph. On a paragraph's last line the library also selects
 * the paragraph's end, so typing next joined two paragraphs, and in a table cell the
 * selection grew to the whole cell, so the next letter replaced everything in it.
 */
function useShiftEndInParagraph() {
  const editor = useDocxEditor()
  const editing = useWordEditing()
  useEffect(() => {
    const surface = editor?.surface
    if (!editor || !surface || !editing) return
    const isShiftEnd = (e: KeyboardEvent) =>
      e.shiftKey && !e.ctrlKey && !e.altKey && ((e.key === 'End' && !e.metaKey) || (e.key === 'ArrowRight' && e.metaKey))
    let before: ReturnType<typeof surface.state>['selection'] | null = null
    const onBefore = (e: KeyboardEvent) => { before = isShiftEnd(e) ? surface.state().selection : null }
    // The library has moved the selection by the time the key reaches the window.
    const onAfter = (e: KeyboardEvent) => {
      if (!before || !isShiftEnd(e)) return
      const { anchor, head } = before
      const now = surface.state().selection
      if (!now || (now.head.paragraphId === head.paragraphId && now.anchor.paragraphId === anchor.paragraphId && now.anchor.offset === anchor.offset)) return
      const end = editor.getParagraphText(head.paragraphId)?.text.length
      if (end !== undefined) surface.setSelection({ anchor, head: { paragraphId: head.paragraphId, offset: end } })
    }
    window.addEventListener('keydown', onBefore, true)
    window.addEventListener('keydown', onAfter)
    return () => {
      window.removeEventListener('keydown', onBefore, true)
      window.removeEventListener('keydown', onAfter)
    }
  }, [editor, editing])
}

/**
 * Keeps the table buttons off the text around a table. The library shows a column's buttons
 * just above it, on top of the line that stands there: a click meant for that line selected
 * the column, and typing then removed it. So the buttons show only to a pointer that comes
 * from inside the table.
 */
function useTableButtonsFromTable() {
  const editor = useDocxEditor()
  const editing = useWordEditing()
  useEffect(() => {
    const root = document.documentElement
    if (!editor || !editing) return
    const show = (on: boolean) => { root.dataset.wordTableButtons = on ? 'on' : 'off' }
    show(false)
    // The way from a cell to the buttons can cross the line above, so they go only after a moment there.
    let leaving: ReturnType<typeof setTimeout> | undefined
    const stay = () => { clearTimeout(leaving); leaving = undefined }
    // There is a small gap between a table and its buttons.
    const near = (el: Element, x: number, y: number) => {
      const r = el.getBoundingClientRect()
      return x > r.left - GAP && x < r.right + GAP && y > r.top - GAP && y < r.bottom + GAP
    }
    const onMove = (e: PointerEvent) => {
      if (e.buttons) return // a drag of a column or row goes over other text
      const under = document.elementsFromPoint(e.clientX, e.clientY)
      if (under.some((el) => el.matches('.docx-table-cell'))) {
        stay()
        show(true)
      } else if ([...document.querySelectorAll(TABLE_BUTTONS)].some((el) => near(el, e.clientX, e.clientY))) stay()
      else if (root.dataset.wordTableButtons === 'on' && under.some((el) => el.matches('.opendeck-word-pages .docx-line'))) {
        leaving ??= setTimeout(() => { stay(); show(false) }, 400)
      }
    }
    document.addEventListener('pointermove', onMove, true)
    return () => {
      stay()
      document.removeEventListener('pointermove', onMove, true)
      delete root.dataset.wordTableButtons
    }
  }, [editor, editing])
}
const GAP = 10
const TABLE_BUTTONS = '.docx-table-column-controls, .docx-table-row-controls'

/**
 * F6 moves between the document and the other parts of the screen: the toolbar while editing,
 * otherwise the header. The library has no key that leaves the page, and Tab types a tab in
 * it, so without this a keyboard user could not get out.
 */
function useRegionKey() {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'F6' || e.altKey || e.ctrlKey || e.metaKey || e.shiftKey) return
      const here = document.activeElement
      if (!(here instanceof HTMLElement) || here.closest('[role=dialog], [role=menu]')) return
      if (here.closest('.opendeck-word-pages')) {
        // The toolbar while editing; the header when reading.
        const target = document.querySelector<HTMLElement>('[data-word-region=toolbar] button:not([disabled])')
          ?? document.querySelector<HTMLElement>('[data-word-region=header] button:not([disabled]):not([aria-disabled=true])')
        if (!target) return
        e.preventDefault()
        e.stopPropagation()
        target.focus()
      } else if (here.closest('[data-word-region]')) {
        const page = document.querySelector<HTMLElement>('.opendeck-word-pages [role=textbox]')
        if (!page) return
        e.preventDefault()
        e.stopPropagation()
        page.focus()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])
}

/** The scrolling page area. */
export function WordPages() {
  useWordLinkJump()
  useShiftEndInParagraph()
  useRegionKey()
  useTableButtonsFromTable()
  return (
    <DocxEditor.Viewport className="opendeck-word-pages" style={{ flex: 1, minHeight: 0 }}>
      <DocxEditor.Content />
      {/* The header or footer label while one is open, and the footnote or endnote label. */}
      <DocxEditor.HeaderFooterChrome />
      <DocxEditor.NotesChrome />
      {/* Popovers the library does not mount by itself: the link editor and the row and column menu. */}
      <DocxEditor.HyperLink />
      <DocxEditor.TableMenu />
    </DocxEditor.Viewport>
  )
}

/** Replaces the library's "not shown" boxes of one kind of drawing. Return null to keep the box. */
export type UndrawnElement = Parameters<Parameters<typeof DocxEditor.UnsupportedElement>[0]['children']>[0]['element']
export function UndrawnDrawing({ kind, children }: { kind: string; children: (element: UndrawnElement) => ReactNode }) {
  return (
    <DocxEditor.UnsupportedElement match={(e) => e.graphicKind === kind}>
      {({ element }) => children(element)}
    </DocxEditor.UnsupportedElement>
  )
}

/** The editor object, or null until it has mounted. */
export const useWordEditor = useDocxEditor

export type OpenFailure = 'damaged' | 'not-docx' | 'legacy-format' | 'password-protected' | 'too-large' | 'blocked' | 'unknown'

/** Whether the document is still opening, why it could not open, and the page in view. */
export function useWordStatus() {
  const editor = useDocxEditor()
  const opening = useEditorState((s) => s.isLoading || s.isOpening)
  const refused = useEditorState((s): OpenFailure | null => s.openFailure?.reason ?? null)
  const page = useEditorState((s) => s.page.current)
  const pages = useEditorState((s) => s.page.total)
  // The library shows a main part that is some other XML as an empty document.
  const root = opening || refused ? null : editor?.surface?.session.part().root
  const failure = refused ?? (root && root.localName !== 'document' ? 'not-docx' : null)
  return { opening, failure, page, pages }
}

/** Calls `onChange` for every edit, undo and redo, but not when a document is loaded. */
export function useWordChange(onChange: () => void) {
  useEditorEvent('change', (change) => { if (!change.source) onChange() })
}

export type Refusal = 'broken-file' | 'fixed-part'

/**
 * Why the last thing typed, pasted or dragged in the pages was not done, or null. The library
 * only reports it and shows nothing, so without this the keyboard would seem dead.
 */
export function useWordRefusal() {
  const [refusal, setRefusal] = useState<Refusal | null>(null)
  useEditorEvent('refusal', ({ reason, source }) => {
    // 'package-invariant': the file itself is broken, and the library refuses every edit in it.
    if (source === 'input') setRefusal(reason === 'package-invariant' ? 'broken-file' : 'fixed-part')
  })
  useEditorEvent('change', () => setRefusal(null))
  return { refusal, clearRefusal: () => setRefusal(null) }
}

/** Whether the file asks not to be edited (Word's "Restrict Editing"). */
export function useWordProtected() {
  return useEditorState((s) => s.documentProtection?.enforced === true)
}

/**
 * True while the pages after the first ones are still being laid out, when the page total
 * is not final yet. Use it once per document: the editor reports to one listener.
 */
export function useWordLayingOut() {
  const editor = useDocxEditor()
  const [layingOut, setLayingOut] = useState(false)
  useEffect(() => {
    if (!editor) return
    editor.setOpeningIndicatorHost({
      publish(element) {
        element?.replaceChildren(document.createTextNode('Preparing the other pages…'))
        setLayingOut(element !== null)
      },
    })
    return () => editor.setOpeningIndicatorHost(null)
  }, [editor])
  return layingOut
}

/**
 * Makes the selection fit for a link. Shift+End at the end of a paragraph also selects the
 * paragraph's end, which reaches into the next one, and the library refuses a link over two
 * paragraphs. Returns a function to call before the link box opens.
 */
export function useFitSelectionForLink() {
  const editor = useDocxEditor()
  return () => {
    const surface = editor?.surface
    const selection = surface?.state().selection
    if (!editor || !surface || !selection || /\n./s.test(surface.selectedText())) return
    const { anchor, head } = selection
    if (anchor.paragraphId === head.paragraphId || head.offset !== 0) return
    const length = editor.getParagraphText(anchor.paragraphId)?.text.length ?? 0
    if (length > anchor.offset) surface.setSelection({ anchor, head: { paragraphId: anchor.paragraphId, offset: length } })
  }
}

/** The library's toolbar parts (Bold, FontFamily, ...). WordToolbar arranges them. */
export const WordFormatting = DocxEditor.Toolbar

export { useDocumentOutline as useWordOutline, useDocumentSearch as useWordSearch, useZoom as useWordZoom }
