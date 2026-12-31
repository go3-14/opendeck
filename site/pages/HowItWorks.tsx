import type { ReactNode } from 'react'
import { buttonVariants } from '@/components/ui/button'
import { cn } from '@/lib/utils'
import { Reveal } from '../Reveal'
import { Layout, SectionHead, wrap } from '../components/Layout'
import { Chain } from '../components/diagrams'
import { ArrowIcon } from '../components/icons'
import { REPO } from '../links'

const section = 'py-16 sm:py-20'
const tinted = 'border-y bg-muted/50'

const Code = ({ children }: { children: ReactNode }) => (
  <code className="rounded bg-muted px-1.5 py-0.5 font-mono text-[0.85em] text-foreground">{children}</code>
)

const parts = [
  { name: 'Service worker', file: 'public/background.js', text: 'Runs in the background of the extension. Notices presentation, PDF and Word downloads and right-clicked links, fetches the file and hands it over.' },
  { name: 'Viewer app', file: 'src/', text: 'The page you see: slide list, slide, search, slideshow, settings, printing and export. Built with React. It also holds the Word screen, which edits and saves Word files.' },
  { name: 'Renderer', file: 'src/renderer/', text: 'Turns the bytes of a presentation into slides and draws them on a canvas. Plain JavaScript with no dependency on the interface.' },
]

const journey = [
  { title: 'You ask', text: 'A download starts, or you choose "Open in Opendeck" on a link' },
  { title: 'Fetch', text: 'The service worker requests that one file and checks it really is a PDF or a zip' },
  { title: 'Hand over', text: 'The bytes are stored in the browser under a random one-time key' },
  { title: 'Open', text: 'The viewer reads the file, deletes the stored copy and draws it' },
]

const stages: { title: string; file: string; text: ReactNode }[] = [
  {
    title: 'Unzip',
    file: 'unzip.js',
    text: <>A <Code>.pptx</Code> is a zip of XML parts and media. Slides are read in presentation order, each with its layout, master and theme. A picture’s bytes are read only when a slide that shows it is drawn.</>,
  },
  {
    title: 'Theme',
    file: 'parse-theme.js, color.js',
    text: 'Colour scheme, colour map, fonts and the fill, line and background styles. The colour map is what makes dark layouts come out right.',
  },
  {
    title: 'Slide model',
    file: 'parse-slide.js',
    text: 'Master, layout and slide are merged the way PowerPoint merges them, into shapes, pictures, tables, charts and groups measured in points. Animations are reduced to what appears or disappears on each click.',
  },
  {
    title: 'Charts',
    file: 'parse-chart.js, render-chart.js',
    text: 'Charts carry their data inside the file, so no spreadsheet is needed. Axes are scaled, and series, legend and labels laid out, before drawing.',
  },
  {
    title: 'Draw',
    file: 'render-canvas.js',
    text: 'Pictures are decoded, the whole slide is drawn off screen, then copied to the visible canvas in one step. A small text engine handles wrapping, bullets, spacing, alignment and shrink-to-fit.',
  },
]

const wordSteps = [
  { title: 'Read', text: 'The pages are laid out by an open-source editor library, loaded only for Word files' },
  { title: 'Edit', text: 'Changes are made on the page; unsaved changes are kept on this device' },
  { title: 'Check', text: 'Before a write, every part of the original must still be there, or nothing is written' },
  { title: 'Save', text: 'The file you chose is written and read back to check its size' },
]

const details = [
  ['A slide never appears in pieces', 'If you page on before a slide is finished, the stale drawing is thrown away and the canvas is not touched. Finished slides are cached so paging back is instant.'],
  ['Dark mode without extra drawing code', 'Every colour is flipped in lightness as it is set, keeping hue and transparency. Pictures are drawn as they are. PDF pages use a canvas filter.'],
  ['Selectable text on a picture', 'The renderer reports where it painted each word, and an invisible layer with that text is laid over the canvas. PDF pages use pdf.js’s text layer.'],
  ['Slideshow builds', 'The slideshow tracks a slide and a step. A click reveals the next build; when none are left it moves to the next slide that is not hidden.'],
  ['PDF pages behave like slides', 'PDFs are drawn by pdf.js, loaded only when you open one, and then share the slide list, search, zoom, slideshow and printing.'],
  ['Large decks stay quick', 'Parsing gives the page time to respond, thumbnails are drawn only as they come into view, and neighbouring pictures are decoded ahead.'],
]

const support: [string, string, string][] = [
  ['Text', 'Inherited styles, bullets and numbering, alignment, shrink-to-fit, hyperlinks, Chinese and Japanese line breaking', 'Right-to-left and vertical text, text effects, WordArt'],
  ['Shapes', 'Many presets, freeform paths, groups, rotation, connectors, shadows', 'Glow, reflection, 3D'],
  ['Pictures', 'PNG, JPEG, GIF, BMP, WebP, SVG, with cropping', 'EMF, WMF'],
  ['Tables', 'Table styles, banding, merged cells, borders and fills', ''],
  ['Word documents', 'Text and styles, lists, tables, pictures, text boxes, headers and footers, notes, contents, form controls, common charts; editing and saving', 'Editing comments and tracked changes, spelling check, .doc, .odt, .rtf'],
  ['Charts', 'Column, bar, line, area, pie, doughnut; clustered and stacked', 'Scatter, bubble, radar, stock, 3D, secondary axes'],
  ['SmartArt', 'Drawn from the copy PowerPoint saves in the file', 'Diagrams saved without one'],
  ['Animation', 'Entrance and exit, by shape or paragraph', 'Emphasis, motion paths, timing, triggers'],
  ['Transitions', 'Fade, push, cover, wipe', 'Others play as a fade; no sounds'],
  ['Media', '', 'Video and audio'],
  ['PDF', 'Viewing, text selection, search, slideshow, printing, passwords', 'Forms, annotations, signing'],
]

export function HowItWorks() {
  return (
    <Layout page="how">
      <div className="backdrop">
        <div className={cn(wrap, 'py-20 text-center')}>
          <h1 className="text-4xl font-semibold tracking-tight text-balance sm:text-5xl">How Opendeck works</h1>
          <p className="mx-auto mt-4 max-w-2xl text-lg text-muted-foreground text-pretty">
            There is no conversion server. The browser unpacks the file, works out what each slide should look like and draws it.
          </p>
        </div>
      </div>

      <section className={cn(section, tinted)}>
        <div className={wrap}>
          <SectionHead eyebrow="Architecture" title="Three parts, inside your browser" sub="The service worker passes files to the viewer through the browser’s local storage, and the viewer asks the renderer to draw them." />
          <div className="grid gap-4 lg:grid-cols-3">
            {parts.map((p, i) => (
              <Reveal key={p.name} delay={i * 80}>
                <div className="h-full rounded-xl border bg-card p-6">
                  <h3 className="text-lg font-semibold">{p.name}</h3>
                  <p className="mt-1 font-mono text-xs text-primary">{p.file}</p>
                  <p className="mt-3 text-muted-foreground">{p.text}</p>
                </div>
              </Reveal>
            ))}
          </div>
        </div>
      </section>

      <section className={section}>
        <div className={wrap}>
          <SectionHead eyebrow="The path of a file" title="From a link to a slide" sub="Downloads from the web are never cancelled: the viewer opens a copy, and you keep the file." />
          <Reveal><Chain steps={journey} /></Reveal>
          <p className="mt-6 max-w-2xl text-muted-foreground">
            A file you pick or drop yourself skips the first three steps and goes straight to the viewer. Links to <Code>.pdf</Code> addresses can also be redirected to the viewer, which then fetches the file itself. That option is off unless you turn it on.
          </p>
        </div>
      </section>

      <section className={cn(section, tinted)}>
        <div className={wrap}>
          <SectionHead eyebrow="Rendering" title="Five stages from bytes to pixels" />
          <ol className="max-w-3xl">
            {stages.map((s, i) => (
              <li key={s.title} className="relative flex gap-5 pb-10 last:pb-0">
                {i < stages.length - 1 && <span aria-hidden className="absolute top-10 bottom-0 left-5 w-px bg-border" />}
                <span className="grid size-10 shrink-0 place-items-center rounded-full bg-primary font-semibold text-primary-foreground">{i + 1}</span>
                <Reveal className="min-w-0">
                  <h3 className="text-xl font-semibold">{s.title}</h3>
                  <p className="font-mono text-xs [overflow-wrap:anywhere] text-muted-foreground">{s.file}</p>
                  <p className="mt-2 text-muted-foreground">{s.text}</p>
                </Reveal>
              </li>
            ))}
          </ol>
        </div>
      </section>

      <section className={section}>
        <div className={wrap}>
          <SectionHead eyebrow="Word documents" title="Editing without Office" sub="The editor library is loaded only when a Word file is opened. Nothing is uploaded, and saving checks the file before it is written." />
          <Reveal><Chain steps={wordSteps} /></Reveal>
        </div>
      </section>

      <section className={section}>
        <div className={wrap}>
          <SectionHead eyebrow="Details" title="What makes it feel right" />
          <div className="grid gap-x-10 gap-y-8 sm:grid-cols-2 lg:grid-cols-3">
            {details.map(([title, text], i) => (
              <Reveal key={title} delay={(i % 3) * 70}>
                <h3 className="font-semibold">{title}</h3>
                <p className="mt-2 text-muted-foreground">{text}</p>
              </Reveal>
            ))}
          </div>
        </div>
      </section>

      <section className={cn(section, tinted)}>
        <div className={wrap}>
          <SectionHead eyebrow="Limits" title="What it draws, and what it does not" sub="Text metrics depend on the fonts on your computer, so line breaks can differ slightly from PowerPoint." />
          <div className="overflow-x-auto rounded-xl border bg-card">
            <table className="w-full min-w-150 text-left text-sm">
              <thead className="border-b">
                <tr>
                  <th scope="col" className="p-4">Area</th>
                  <th scope="col" className="p-4">Supported</th>
                  <th scope="col" className="p-4">Not supported</th>
                </tr>
              </thead>
              <tbody>
                {support.map(([area, yes, no]) => (
                  <tr key={area} className="border-b align-top last:border-0">
                    <th scope="row" className="p-4 font-medium">{area}</th>
                    <td className="p-4">{yes}</td>
                    <td className="p-4 text-muted-foreground">{no}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <p className="mt-8 flex flex-wrap gap-3">
            <a className={cn(buttonVariants(), 'h-11 px-5 text-base')} href={`${REPO}#architecture`}>Read the full write-up <ArrowIcon className="size-4" /></a>
            <a className={cn(buttonVariants({ variant: 'outline' }), 'h-11 px-5 text-base')} href="../#demo">Try the demo</a>
            <a className={cn(buttonVariants({ variant: 'outline' }), 'h-11 px-5 text-base')} href="../what-works/">What works</a>
          </p>
        </div>
      </section>
    </Layout>
  )
}
