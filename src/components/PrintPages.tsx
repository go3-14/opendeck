/** One printed page: a slide's image, its number and orientation. */
export interface PrintPage {
  /** A Blob URL of the slide image; the export hook revokes it after printing. */
  src: string
  /** The slide's own number (hidden slides are left out, so pages can skip numbers). */
  number: number
  portrait: boolean
}

/**
 * Every printed slide as an image, one per page. Hidden on screen; the print
 * stylesheet (index.css) shows only this and hides the rest of the app. Portrait
 * pages print on portrait sheets and landscape ones on landscape sheets.
 */
export function PrintPages({ pages }: { pages: PrintPage[] }) {
  return (
    <div className="print-pages hidden print:block" aria-hidden>
      {pages.map((p) => (
        <section
          key={p.number}
          data-slide={p.number}
          className={`print-page ${p.portrait ? 'portrait' : 'landscape'}`}
        >
          <img src={p.src} alt={`Slide ${p.number}`} />
        </section>
      ))}
    </div>
  )
}
