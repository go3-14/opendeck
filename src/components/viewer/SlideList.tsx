import { Thumbnail } from '@/components/SlideCanvas'
import { ScrollArea } from '@/components/ui/scroll-area'
import type { Slide } from '@/lib/pptx'

interface Props {
  slides: Slide[]
  index: number
  /** Slides to mark as search matches. */
  matches: Set<number> | null
  onSelect: (index: number) => void
}

/** The slide list (thumbnails) at the left of the open document. */
export function SlideList({ slides, index, matches, onSelect }: Props) {
  return (
    <aside className="w-44 shrink-0 border-r">
      <ScrollArea className="h-full">
        <div className="flex flex-col gap-1 p-2">
          {slides.map((slide, i) => (
            <Thumbnail key={i} slide={slide} index={i} active={i === index} match={!!matches && matches.has(i)} onSelect={() => onSelect(i)} />
          ))}
        </div>
      </ScrollArea>
    </aside>
  )
}
