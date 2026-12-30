import { Fragment, useEffect, useRef, type ReactNode } from 'react'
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
    <div role="toolbar" aria-label="Formatting" className="word-toolbar shrink-0 border-b bg-background">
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
