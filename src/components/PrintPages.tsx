/** One printed page: a slide's image, its number, orientation and (when printing with notes) its notes. */
export interface PrintPage {
  /** A Blob URL of the slide image; the export hook revokes it after printing. */
  src: string
  /** The slide's own number (hidden slides are left out, so pages can skip numbers). */
  number: number
  portrait: boolean
  /** Speaker notes to print under the image; absent when printing slides only or the slide has none. */
  notes?: string
}

/**
 * Every printed slide as an image, one per page, with its notes below it when
 * there are any. Hidden on screen; the print stylesheet (index.css) shows only
 * this and hides the rest of the app. Portrait pages print on portrait sheets
 * and landscape ones on landscape sheets.
 */
export function PrintPages({ pages }: { pages: PrintPage[] }) {
  return (
    <div className="print-pages hidden print:block" aria-hidden>
      {pages.map((p) => (
        <section
          key={p.number}
          data-slide={p.number}
          className={`print-page ${p.portrait ? 'portrait' : 'landscape'}${p.notes ? ' with-notes' : ''}`}
        >
          <img src={p.src} alt={`Slide ${p.number}`} />
          {p.notes && <div className="print-notes">{p.notes}</div>}
        </section>
      ))}
    </div>
  )
}
