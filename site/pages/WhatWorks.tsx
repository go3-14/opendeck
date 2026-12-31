import type { ReactNode } from 'react'
import { CheckIcon } from '@/components/ui/icons'
import { buttonVariants } from '@/components/ui/button'
import { cn } from '@/lib/utils'
import { Reveal } from '../Reveal'
import { Layout, SectionHead, wrap } from '../components/Layout'
import { ArrowIcon } from '../components/icons'
import { REPO } from '../links'

const section = 'py-16 sm:py-20'
const tinted = 'border-y bg-muted/50'

const Code = ({ children }: { children: ReactNode }) => (
  <code className="rounded bg-muted px-1.5 py-0.5 font-mono text-[0.85em] text-foreground">{children}</code>
)

interface Card {
  title: string
  yes: boolean
  wide?: boolean
  items: ReactNode[]
}

interface Area {
  eyebrow: string
  title: string
  sub?: string
  note?: string
  cards: Card[]
}

const areas: Area[] = [
  {
    eyebrow: 'PowerPoint',
    title: 'PowerPoint files',
    note: 'Text metrics depend on the fonts on your computer, so line breaks can differ slightly from PowerPoint.',
    cards: [
      {
        title: 'What is shown',
        yes: true,
        items: [
          <>Slides with text, shapes, pictures, tables and groups</>,
          <>Pictures in PNG, JPEG, GIF, BMP, WebP and SVG, and some TIFF files</>,
          <>Column, bar, line, area, pie and doughnut charts, with their data kept in the file</>,
          <>SmartArt, from the drawing PowerPoint saves in the file</>,
          <>Entrance and exit animations, one click at a time</>,
          <>Fade, push, cover and wipe transitions</>,
          <>Speaker notes, search, copying text, and a slideshow with a speaker view</>,
          <>Export to PDF, to Markdown text with the notes, or to PNG images; printing</>,
        ],
      },
      {
        title: 'What is not shown',
        yes: false,
        items: [
          <>Changes to a presentation: Opendeck views and presents, and does not save edits</>,
          <>Video and audio: they do not play</>,
          <>Glow, reflection and 3D effects, WordArt and text effects</>,
          <>EMF and WMF pictures, an old Windows picture format</>,
          <>Scatter, bubble, radar and stock charts, 3D charts and secondary axes</>,
          <>Emphasis effects, motion paths, animation timing and triggers</>,
          <>Other transitions play as a fade, and there are no sounds</>,
          <>Links to other slides, which are not clickable</>,
          <>SmartArt saved without its drawing</>,
          <>Right-to-left and vertical text</>,
        ],
      },
    ],
  },
  {
    eyebrow: 'PDF',
    title: 'PDF files',
    cards: [
      {
        title: 'What is shown',
        yes: true,
        items: [
          <>Pages with selectable text and search</>,
          <>The slideshow, printing and dark mode</>,
          <>Password-protected files: Opendeck asks for the password</>,
          <><Code>Download original</Code> saves the exact file you opened</>,
          <>Links to <Code>.pdf</Code> addresses open in Opendeck, if that setting is on. It is off by default.</>,
        ],
      },
      {
        title: 'What is not shown',
        yes: false,
        items: [
          <>Forms, annotations and signing</>,
          <>Editing: Opendeck is a viewer for PDF files</>,
        ],
      },
    ],
  },
  {
    eyebrow: 'Word documents',
    title: 'Word documents',
    sub: 'Opendeck reads, edits and saves .docx, .docm, .dotx and .dotm files. Older .doc, .odt and .rtf files do not open.',
    cards: [
      {
        title: 'What you can read',
        yes: true,
        items: [
          <>Text and styles, lists, tables and pictures</>,
          <>Text boxes, tabs, headers and footers, footnotes and endnotes</>,
          <>Contents, fields and sections, and form controls</>,
          <>Column, bar, line, area, pie and doughnut charts, drawn from the data in the file</>,
          <>Find (<Code>Ctrl+F</Code>), the outline, zoom, go to page and printing</>,
        ],
      },
      {
        title: 'What you can edit and save',
        yes: true,
        items: [
          <>Text, styles, lists, tables and pictures</>,
          <><Code>Ctrl+S</Code> saves to the same file in Chrome and Edge. The first save asks where to write.</>,
          <>Firefox cannot save in place. Each save downloads a copy with the same name.</>,
          <>Before a file is written, every part of the original must still be there. If the check fails, nothing is written and your changes stay open.</>,
          <><Code>Download original</Code> saves the file exactly as you opened it.</>,
          <>Unsaved changes are kept on this device, and offered again if the tab closes.</>,
        ],
      },
      {
        title: 'Limits',
        yes: false,
        wide: true,
        items: [
          <>Comments and tracked changes are kept in the file and named in a notice. They cannot be edited, accepted or rejected here.</>,
          <>Macros in <Code>.docm</Code> and <Code>.dotm</Code> files are kept when saving and never run.</>,
          <>A document its author locked against editing in Word can be read, not edited.</>,
          <>If the file refers to something missing that its text still uses, such as a picture, it can be read, searched and printed but not edited. The screen says so.</>,
          <>Page breaks can fall in slightly different places than in Word, so page counts can differ.</>,
          <>Extremely large documents are refused rather than opened halfway.</>,
          <>Hidden text, ink drawings, and embedded audio, video or documents are kept in the file but not shown.</>,
          <>Charts other than the common kinds show a box and are kept as they are.</>,
          <>Fonts that are not packaged with Opendeck are replaced by similar ones.</>,
          <>There is no spelling check.</>,
        ],
      },
    ],
  },
]

function Card({ card }: { card: Card }) {
  return (
    <div className="h-full rounded-xl border bg-card p-6">
      <h3 className="text-lg font-semibold">{card.title}</h3>
      <ul className="mt-4 grid gap-2.5 text-muted-foreground">
        {card.items.map((item, i) => (
          <li key={i} className="flex gap-3">
            {card.yes ? (
              <CheckIcon className="mt-1 size-4 shrink-0 text-primary" />
            ) : (
              <span aria-hidden className="mt-2.5 h-px w-3 shrink-0 bg-muted-foreground" />
            )}
            <span className="min-w-0">{item}</span>
          </li>
        ))}
      </ul>
    </div>
  )
}

export function WhatWorks() {
  return (
    <Layout page="what">
      <div className="backdrop">
        <div className={cn(wrap, 'py-20 text-center')}>
          <p className="text-sm font-semibold text-primary">Support</p>
          <h1 className="mt-3 text-4xl font-semibold tracking-tight text-balance sm:text-5xl">What works</h1>
          <p className="mx-auto mt-4 max-w-2xl text-lg text-muted-foreground text-pretty">
            What Opendeck shows, edits and saves, and what it does not do. Check anything important in the original program before you rely on a copy.
          </p>
          <p className="mt-8 flex flex-wrap justify-center gap-3">
            <a className={cn(buttonVariants(), 'h-11 px-5 text-base')} href="../app/">Open the web app <ArrowIcon className="size-4" /></a>
            <a className={cn(buttonVariants({ variant: 'outline' }), 'h-11 px-5 text-base')} href="../how-it-works/">How Opendeck works</a>
          </p>
        </div>
      </div>

      {areas.map((area, n) => (
        <section key={area.title} className={cn(section, n % 2 === 0 && tinted)}>
          <div className={wrap}>
            <SectionHead eyebrow={area.eyebrow} title={area.title} sub={area.sub} />
            <div className="grid gap-4 sm:grid-cols-2">
              {area.cards.map((card, i) => (
                <Reveal key={card.title} delay={(i % 2) * 70} className={cn(card.wide && 'sm:col-span-2')}>
                  <Card card={card} />
                </Reveal>
              ))}
            </div>
            {area.note && <p className="mt-6 max-w-2xl text-muted-foreground">{area.note}</p>}
          </div>
        </section>
      ))}

      <section className={section}>
        <div className={wrap}>
          <SectionHead eyebrow="How we check" title="Tested on public files" />
          <Reveal className="max-w-2xl">
            <p className="text-lg text-muted-foreground text-pretty">
              Before 2.1 we opened 100 public Word and PowerPoint files, edited and saved the Word files that allow it, and compared the results.
            </p>
            <p className="mt-4 text-muted-foreground">
              Found something wrong? Tell us on the <a className="text-primary underline underline-offset-4" href={`${REPO}/issues`}>GitHub issues page</a>.
            </p>
          </Reveal>
          <p className="mt-10 flex flex-wrap gap-3">
            <a className={cn(buttonVariants({ variant: 'outline' }), 'h-11 px-5 text-base')} href={`${REPO}/issues`}>GitHub issues <ArrowIcon className="size-4" /></a>
            <a className={cn(buttonVariants(), 'h-11 px-5 text-base')} href="../app/">Open the web app</a>
          </p>
        </div>
      </section>
    </Layout>
  )
}
