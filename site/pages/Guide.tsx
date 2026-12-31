import type { ReactNode } from 'react'
import { buttonVariants } from '@/components/ui/button'
import { cn } from '@/lib/utils'
import { Reveal } from '../Reveal'
import { Layout, SectionHead, wrap } from '../components/Layout'
import { ArrowIcon } from '../components/icons'

// One shared page for the visitor guides. Each guide has its own folder under site/ with a
// main.tsx that mounts <Guide id="..." />, and its own index.html with the head tags.

const section = 'py-16 sm:py-20'
const tinted = 'border-y bg-muted/50'

const Code = ({ children }: { children: ReactNode }) => (
  <code className="rounded bg-muted px-1.5 py-0.5 font-mono text-[0.85em] text-foreground">{children}</code>
)

export type GuideId = 'edit-word-without-word' | 'open-powerpoint-without-powerpoint' | 'open-files-on-linux-and-chromebook'

interface GuideContent {
  eyebrow: string
  title: string
  lead: string
  steps: { title: string; text: ReactNode }[]
  limitsTitle: string
  limitsSub: string
  limits: { title: string; text: ReactNode }[]
  faq: [string, ReactNode][]
}

const guides: Record<GuideId, GuideContent> = {
  'edit-word-without-word': {
    eyebrow: 'Word documents',
    title: 'Edit a Word document without Word',
    lead: 'Open a .docx file in your browser, change its text, tables or pictures, and save it back to the same file. Nothing is uploaded, and Word does not need to be installed.',
    steps: [
      { title: 'Open the file', text: <>Open the web app and choose your <Code>.docx</Code> file, or drop it on the page. It opens for reading first.</> },
      { title: 'Choose Edit', text: 'The formatting toolbar appears. Done goes back to reading.' },
      { title: 'Make your changes', text: <>Change text, tables and pictures. <Code>Ctrl+F</Code> finds and replaces text. Unsaved changes are kept on this device.</> },
      { title: 'Save', text: <>Press <Code>Ctrl+S</Code>. In Chrome or Edge, the first save asks where to write. In Firefox, the save downloads a copy with the same name.</> },
    ],
    limitsTitle: 'What it does not do',
    limitsSub: 'Opendeck is for everyday documents: letters, reports, forms and resumes. Check anything important in Word or LibreOffice before you rely on it.',
    limits: [
      { title: 'Only the Word formats', text: <>It opens <Code>.docx</Code>, <Code>.docm</Code>, <Code>.dotx</Code> and <Code>.dotm</Code>. Older <Code>.doc</Code> files, <Code>.odt</Code> and <Code>.rtf</Code> are not opened.</> },
      { title: 'Comments and tracked changes', text: 'They are kept in the file and named in a notice, but you cannot edit them, accept them or reject them here.' },
      { title: 'No spelling check', text: 'Misspelled words are not marked, so read your text once more before you send it.' },
      { title: 'Some charts are not drawn', text: 'Column, bar, line, area, pie and doughnut charts are drawn. Other kinds show a box and are kept as they are.' },
      { title: 'Line breaks can differ', text: 'Text is laid out with the fonts packaged with Opendeck or installed on your computer, so a page can break differently from Word.' },
      { title: 'Protected forms', text: 'A document its author protected for filling in opens read-only.' },
    ],
    faq: [
      ['Is my document uploaded?', 'No. Opening, editing and saving a Word file make no network request. Everything happens in your browser.'],
      ['Can a bad save damage my file?', <>Before anything is written, every part of the original must still be there, except parts your edit removed. If the check fails, nothing is written and your changes stay open. <Code>Download original</Code> saves the file exactly as you opened it.</>],
      ['What if the tab closes before I save?', 'While there are unsaved changes, a recovery copy stays on this device. The next start asks whether to recover it. The copy is removed when you save or discard it, or the first time you open Opendeck after 30 days.'],
      ['Are macros run?', 'No. Macros stay in the file and are never run.'],
      ['Can I start from nothing?', <><Code>New Word document</Code> starts a blank one, with Letter or A4 paper depending on the language of your browser.</>],
    ],
  },
  'open-powerpoint-without-powerpoint': {
    eyebrow: 'PowerPoint files',
    title: 'Open PowerPoint files without PowerPoint',
    lead: 'Opendeck draws .pptx slides in your browser, with speaker notes, animation builds and a full-screen slideshow. It is for viewing and presenting. It does not edit PowerPoint files.',
    steps: [
      { title: 'Open the file', text: <>Open the web app, or use the extension's toolbar button. Choose a <Code>.pptx</Code> or drop it on the page. A <Code>.ppsx</Code> file opens straight into the slideshow.</> },
      { title: 'Read the slides', text: <>The slide list shows every slide, and hidden slides are dimmed. Zoom with <Code>+</Code> and <Code>−</Code>, and press <Code>0</Code> to fit the slide to the window.</> },
      { title: 'Search and copy', text: <><Code>Ctrl+F</Code> searches slide text, table cells and speaker notes. Drag over words and press <Code>Ctrl+C</Code> to copy them.</> },
      { title: 'Present', text: <>Press <Code>F5</Code> to start the slideshow from the current slide. Press <Code>S</Code> for the speaker view with notes and a timer, or <Code>O</Code> to open it in its own window for a second screen.</> },
    ],
    limitsTitle: 'What it draws, and what it does not',
    limitsSub: 'Fonts on your computer decide the line breaks, so a slide can look slightly different from PowerPoint.',
    limits: [
      { title: 'View only', text: <>Opendeck does not save changes to a presentation. To share a copy, export a PDF, a Markdown text of the slides and notes, or a ZIP of PNG images.</> },
      { title: 'Some charts', text: <>Column, bar, line, area, pie and doughnut charts are drawn; 3D charts are drawn flat. Scatter, bubble, radar and stock charts are not. A chart that cannot be drawn is marked as not supported.</> },
      { title: 'Animation', text: 'Entrance and exit effects play one click at a time. Emphasis effects, motion paths and timing settings do not play.' },
      { title: 'Transitions', text: 'Fade, push, cover and wipe are drawn. Other transitions play as a fade. There are no sounds.' },
      { title: 'Effects', text: 'Glow, reflection, 3D, WordArt and text effects are not drawn. EMF and WMF pictures are not shown.' },
      { title: 'Video and audio', text: 'Videos and sounds do not play.' },
      { title: 'Links to other slides', text: 'They are shown, but they are not clickable. Web and email links are.' },
      { title: 'SmartArt', text: 'Drawn from the picture PowerPoint saves inside the file. A diagram saved without that picture is not shown.' },
    ],
    faq: [
      ['Do I need PowerPoint?', 'No. Opendeck draws the slides itself, in the browser.'],
      ['Are my slides uploaded?', 'No. Files are read and drawn on your device. The extension never sends your files, or anything about you, anywhere.'],
      ['Does it work offline?', 'Yes. The web app works offline after your first visit. A file from your computer needs no network at all.'],
      ['Can I present from a laptop and show the slides on another screen?', <>Yes. Press <Code>O</Code> to open the speaker view in its own window. Move that window to your laptop's screen; the slideshow window shows only the slide.</>],
      ['Why does a slide look different from PowerPoint?', 'Fonts and line breaks depend on the fonts installed on your computer. Check the limits above for the effects and charts that are not drawn.'],
    ],
  },
  'open-files-on-linux-and-chromebook': {
    eyebrow: 'Linux and Chromebook',
    title: 'Open presentations, PDFs and Word files on Linux and Chromebook',
    lead: 'Opendeck runs in your browser, so no Office program and no package is needed. Install the web app to open files from your file manager.',
    steps: [
      { title: 'Open the web app', text: <>In Chrome or Edge, go to the <a className="text-primary underline underline-offset-4" href="../app/">web app</a>. No account is needed.</> },
      { title: 'Install it', text: 'Choose Install in the address bar. Opendeck is then added to your apps.' },
      { title: 'Open a file', text: <>In your file manager, choose <Code>Open with</Code> and pick Opendeck for a <Code>.pptx</Code>, <Code>.docx</Code> or <Code>.pdf</Code> file. The list depends on your desktop.</> },
      { title: 'Or without installing', text: 'Choose a file on the start screen, or drop it on the page.' },
    ],
    limitsTitle: 'Limits to know about',
    limitsSub: 'These are the limits of the file routes, not of the viewer itself.',
    limits: [
      { title: '"Open with" needs the installed web app', text: 'Only the installed web app is offered under Open with, and this works in desktop Chromium browsers only. Whether your file manager lists it depends on your system.' },
      { title: 'Not tried on a Chromebook yet', text: 'Opendeck is tested on Linux. It should work in Chrome on a Chromebook, but nobody has checked Open with there yet. Tell us how it goes.' },
      { title: 'The extension cannot take double-clicks', text: 'An extension cannot make itself the app for a file type. Use the web app for Open with.' },
      { title: 'Local file links need a switch', text: <>To catch a <Code>file://</Code> link, Chrome's <em>Allow access to file URLs</em> switch must be on for the extension. Opendeck never turns it on for you.</> },
      { title: 'Private windows', text: 'The extension does not run in private windows.' },
      { title: 'Firefox saves Word files differently', text: 'Firefox cannot save a Word file in place. Each save downloads a copy with the same name.' },
    ],
    faq: [
      ['Do I need to install a package or an Office program?', 'No. Opendeck runs in the browser. Nothing is installed with a package manager, and no Office program is needed.'],
      ['Does it work offline?', 'Yes. After your first visit, the installed web app works offline, and opening a file makes no network request.'],
      ['Are my files uploaded?', 'No. Files are read and drawn on your device.'],
      ['What file types open?', <><Code>.pptx</Code>, <Code>.ppsx</Code>, <Code>.potx</Code> and their macro-enabled forms; <Code>.docx</Code>, <Code>.docm</Code>, <Code>.dotx</Code> and <Code>.dotm</Code>; and <Code>.pdf</Code>.</>],
    ],
  },
}

export function Guide({ id }: { id: GuideId }) {
  const g = guides[id]
  return (
    <Layout page="guide">
      <div className="backdrop">
        <div className={cn(wrap, 'py-20 text-center')}>
          <p className="text-sm font-semibold text-primary">{g.eyebrow}</p>
          <h1 className="mt-3 text-4xl font-semibold tracking-tight text-balance sm:text-5xl">{g.title}</h1>
          <p className="mx-auto mt-4 max-w-2xl text-lg text-muted-foreground text-pretty">{g.lead}</p>
          <p className="mt-8 flex flex-wrap justify-center gap-3">
            <a className={cn(buttonVariants(), 'h-11 px-5 text-base')} href="../app/">Open the web app <ArrowIcon className="size-4" /></a>
            <a className={cn(buttonVariants({ variant: 'outline' }), 'h-11 px-5 text-base')} href="../how-it-works/">How Opendeck works</a>
          </p>
        </div>
      </div>

      <section className={section}>
        <div className={wrap}>
          <SectionHead eyebrow="Steps" title="How to do it" />
          <ol className="max-w-3xl">
            {g.steps.map((s, i) => (
              <li key={s.title} className="relative flex gap-5 pb-10 last:pb-0">
                {i < g.steps.length - 1 && <span aria-hidden className="absolute top-10 bottom-0 left-5 w-px bg-border" />}
                <span className="grid size-10 shrink-0 place-items-center rounded-full bg-primary font-semibold text-primary-foreground">{i + 1}</span>
                <Reveal className="min-w-0">
                  <h3 className="text-xl font-semibold">{s.title}</h3>
                  <p className="mt-2 text-muted-foreground">{s.text}</p>
                </Reveal>
              </li>
            ))}
          </ol>
        </div>
      </section>

      <section className={cn(section, tinted)}>
        <div className={wrap}>
          <SectionHead eyebrow="Limits" title={g.limitsTitle} sub={g.limitsSub} />
          <div className="grid gap-x-10 gap-y-8 sm:grid-cols-2">
            {g.limits.map((l, i) => (
              <Reveal key={l.title} delay={(i % 2) * 70}>
                <h3 className="font-semibold">{l.title}</h3>
                <p className="mt-2 text-muted-foreground">{l.text}</p>
              </Reveal>
            ))}
          </div>
        </div>
      </section>

      <section className={section}>
        <div className={wrap}>
          <SectionHead eyebrow="Questions" title="Common questions" />
          <div className="grid gap-x-10 gap-y-8 sm:grid-cols-2">
            {g.faq.map(([q, a], i) => (
              <Reveal key={q} delay={(i % 2) * 70}>
                <h3 className="font-semibold">{q}</h3>
                <p className="mt-2 text-muted-foreground">{a}</p>
              </Reveal>
            ))}
          </div>
          <p className="mt-12 flex flex-wrap gap-3">
            <a className={cn(buttonVariants(), 'h-11 px-5 text-base')} href="../app/">Open the web app <ArrowIcon className="size-4" /></a>
            <a className={cn(buttonVariants({ variant: 'outline' }), 'h-11 px-5 text-base')} href="../privacy/">Privacy and permissions</a>
          </p>
        </div>
      </section>
    </Layout>
  )
}
