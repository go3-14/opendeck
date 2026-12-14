const SHORTCUTS: Array<[string, string]> = [
  ['→ ↓ Space Enter Click Wheel down', 'Next build / slide'],
  ['← ↑ Backspace Right-click', 'Previous build / slide'],
  ['Home / End', 'First / last slide'],
  ['Number + Enter', 'Go to slide'],
  ['S', 'Speaker view (notes, next slide, timer)'],
  ['O', 'Presenter window (speaker view on another screen)'],
  ['L', 'Laser pointer'],
  ['D / E', 'Pen / erase drawings'],
  ['G', 'Slide grid'],
  ['B / W', 'Black / white screen'],
  ['?', 'This help'],
  ['Esc', 'Close panel or tool, then exit'],
]

/** The list of slideshow shortcuts (?). Keep it in step with useSlideshowKeys. */
export function HelpOverlay() {
  return (
    <div
      className="absolute right-4 top-4 z-30 cursor-default rounded-md bg-black/80 p-4 text-sm text-white"
      onClick={(e) => e.stopPropagation()}
      role="dialog"
      aria-label="Keyboard shortcuts"
    >
      <dl className="grid grid-cols-[auto_auto] gap-x-6 gap-y-1">
        {SHORTCUTS.map(([keys, what]) => (
          <div key={keys} className="contents">
            <dt className="text-white/60">{keys}</dt>
            <dd>{what}</dd>
          </div>
        ))}
      </dl>
    </div>
  )
}
