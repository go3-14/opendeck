import type { Slide } from '@/lib/pptx'

/**
 * Which slides the slideshow steps through. Slides hidden in PowerPoint are
 * skipped by next/previous, Home and End, and the next-slide preview, but can
 * still be opened on purpose: by starting the show on one, typing its number,
 * or choosing it in the grid.
 *
 * If every slide is hidden, nothing would be left to show, so then all of them are.
 */
export function shownFilter(slides: Slide[]): (index: number) => boolean {
  const allHidden = slides.every((s) => s.hidden)
  return (i) => allHidden || !slides[i]?.hidden
}

/** The first shown slide after `index`, or -1 if there is none. */
export function nextShown(slides: Slide[], index: number): number {
  const shown = shownFilter(slides)
  for (let i = index + 1; i < slides.length; i++) if (shown(i)) return i
  return -1
}

/** The last shown slide before `index`, or -1 if there is none. */
export function prevShown(slides: Slide[], index: number): number {
  const shown = shownFilter(slides)
  for (let i = Math.min(index, slides.length) - 1; i >= 0; i--) if (shown(i)) return i
  return -1
}

/** The first shown slide (Home). */
export const firstShown = (slides: Slide[]): number => Math.max(0, nextShown(slides, -1))

/** The last shown slide (End). */
export const lastShown = (slides: Slide[]): number => Math.max(0, prevShown(slides, slides.length))
