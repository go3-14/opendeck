import type { ComponentType, ReactNode, SVGProps } from 'react'
import { CheckIcon, DownloadIcon } from '@/components/ui/icons'
import { Accordion, AccordionContent, AccordionItem, AccordionTrigger } from '@/components/ui/accordion'
import { buttonVariants } from '@/components/ui/button'
import { useTheme } from '@/lib/theme'
import { cn } from '@/lib/utils'
import { Reveal } from '../Reveal'
import { BrowserFrame, Layout, SectionHead, wrap } from '../components/Layout'
import { ArrowIcon, ChartIcon, CodeIcon, FileIcon, LayersIcon, LockIcon, MoonIcon, OffIcon, UploadIcon, WindowIcon } from '../components/icons'
import { FlowDiagram } from '../components/diagrams'
import { DemoSection } from '../demo/DemoSection'
import { EDGE_URL, FIREFOX_URL, RELEASES, REPO, store } from '../links'

import shotView from '../../store/screenshots/1-view.jpg'
import shotSearch from '../../store/screenshots/2-search.jpg'
import shotMenu from '../../store/screenshots/3-more-menu.jpg'
import shotDark from '../../store/screenshots/4-dark.jpg'
import shotSpeaker from '../../store/screenshots/5-speaker-view.jpg'

const section = 'py-20 sm:py-24'
const tinted = 'border-y bg-muted/50'
const big = 'h-11 px-5 text-base'

type Icon = ComponentType<SVGProps<SVGSVGElement>>

function IconTile({ icon: Icon }: { icon: Icon }) {
  return (
    <span className="mb-4 grid size-10 place-items-center rounded-lg bg-primary/10 text-primary">
      <Icon className="size-5" />
    </span>
  )
}

function Card({ icon, title, children, delay = 0, className }: { icon: Icon; title: string; children: ReactNode; delay?: number; className?: string }) {
  return (
    <Reveal delay={delay} className={className}>
      <div className="h-full rounded-xl border bg-card p-6">
        <IconTile icon={icon} />
        <h3 className="font-semibold">{title}</h3>
        <p className="mt-2 text-muted-foreground">{children}</p>
      </div>
    </Reveal>
  )
}

function Hero() {
  const { dark } = useTheme()
  const enter = 'animate-in fade-in slide-in-from-bottom-3 fill-mode-both duration-700 motion-reduce:animate-none'
  return (
    <div className="backdrop">
      <div className={cn(wrap, 'pt-16 pb-20 text-center sm:pt-24')}>
        <p className={cn(enter, 'mx-auto mb-6 flex w-fit items-center gap-2 rounded-full border bg-background px-3.5 py-1 text-sm')}>
          <LockIcon className="size-4 text-primary" /> Free and open source. Files stay on your device.
        </p>
        <h1 className={cn(enter, 'mx-auto max-w-[18ch] text-4xl leading-[1.08] font-semibold tracking-tight text-balance delay-75 sm:text-6xl')}>
          PowerPoint, Word and PDF files, <span className="text-primary">right in your browser.</span>
        </h1>
        <p className={cn(enter, 'mx-auto mt-5 max-w-2xl text-lg text-muted-foreground text-pretty delay-150')}>
          Open a deck, search it, and present it with animations and speaker notes. Edit an everyday Word document and save it back. No Office to install, no upload, no account.
        </p>
        <div className={cn(enter, 'mt-8 flex flex-wrap justify-center gap-3 delay-200')}>
          {store ? (
            <a className={cn(buttonVariants(), big)} href={store.url}>Add to {store.name}</a>
          ) : (
            <a className={cn(buttonVariants(), big)} href="#install"><DownloadIcon /> Get the extension</a>
          )}
          <a className={cn(buttonVariants({ variant: 'outline' }), big)} href="#demo">Try the demo <ArrowIcon className="size-4" /></a>
        </div>
        <p className={cn(enter, 'mt-4 text-sm text-muted-foreground delay-300')}>For Chrome, Edge, Firefox and Zen.</p>
        <div className={cn(enter, 'mt-14 delay-500')}>
          <BrowserFrame className="mx-auto max-w-5xl">
            <img src={dark ? shotDark : shotView} width={1280} height={800} alt="Opendeck showing a presentation: the slide list on the left and a slide with a chart" className="block w-full" />
          </BrowserFrame>
        </div>
      </div>
    </div>
  )
}

const rows: { title: string; text: string; points: string[]; shot: string; alt: string }[] = [
  {
    title: 'Find the slide you need',
    text: 'Search looks through slide text, table cells and speaker notes, marks matching slides and steps through every match.',
    points: ['Select and copy text from a slide or PDF page', 'Jump to any slide by its number', 'Hidden slides are dimmed and labelled'],
    shot: shotSearch,
    alt: 'Search results highlighted on a slide and in the slide list',
  },
  {
    title: 'Present from any computer',
    text: 'A full-screen slideshow that plays animation builds and transitions, so the deck behaves the way its author meant.',
    points: ['Speaker view with notes, next slide and a timer', 'Presenter window for a second screen', 'Laser pointer, pen, slide grid, black and white screens'],
    shot: shotSpeaker,
    alt: 'Speaker view with notes, the next slide and a timer',
  },
  {
    title: 'Take the content with you',
    text: 'Reading a deck is often the start. Copy out what you need, or turn the whole thing into a format you can send on.',
    points: ['Copy a slide as an image or as text', 'Export as PDF, Markdown or PNG images', 'Print, with or without speaker notes'],
    shot: shotMenu,
    alt: 'The More menu with copy, export and print actions',
  },
]

function Features() {
  return (
    <section id="features" className={section}>
      <div className={wrap}>
        <SectionHead center eyebrow="Features" title="Everything you need to read and present a deck" sub="More than a preview: a viewer you can work in." />
        <div className="grid gap-20">
          {rows.map((r, i) => (
            <Reveal key={r.title}>
              <div className="grid items-center gap-8 lg:grid-cols-[1fr_1.5fr] lg:gap-14">
                <div className={cn(i % 2 && 'lg:order-2')}>
                  <h3 className="text-2xl font-semibold tracking-tight">{r.title}</h3>
                  <p className="mt-3 text-muted-foreground text-pretty">{r.text}</p>
                  <ul className="mt-5 grid gap-2.5">
                    {r.points.map((p) => (
                      <li key={p} className="flex gap-3"><CheckIcon className="mt-1 size-4 shrink-0 text-primary" />{p}</li>
                    ))}
                  </ul>
                </div>
                <BrowserFrame className={cn(i % 2 && 'lg:order-1')}>
                  <img src={r.shot} width={1280} height={800} alt={r.alt} loading="lazy" className="block w-full" />
                </BrowserFrame>
              </div>
            </Reveal>
          ))}
        </div>

        <div className="mt-20 grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
          <Card icon={ChartIcon} title="Draws what is in the file" className="sm:col-span-2">
            Master and layout styles, shapes, pictures, tables with table styles, column, bar, line, area, pie and doughnut charts, and SmartArt. Content it cannot draw is marked on the slide, not silently dropped.
          </Card>
          <Card icon={MoonIcon} title="Dark mode" delay={80}>
            Slide colours are inverted with their hue kept. Photos stay as they are, and copies and prints keep the original colours.
          </Card>
          <Card icon={FileIcon} title="PDF files too">
            The same slide list, search, slideshow and dark mode. Links to .pdf files can open here if you choose.
          </Card>
          <Card icon={LayersIcon} title="Opens your way" delay={80}>
            Toolbar button, drag and drop, recent files, right-click on a link, or automatically when you download.
          </Card>
          <Card icon={WindowIcon} title="Installable web app" delay={160}>
            No extension? The web app works offline and can open files from your file manager in Chrome or Edge.
          </Card>
        </div>
      </div>
    </section>
  )
}

const comparison: [string, string, string, string][] = [
  ['Works without an office suite', 'Yes', 'Yes', 'No'],
  ['Your file stays on your device', 'Yes', 'Usually not', 'Yes'],
  ['No account needed', 'Yes', 'Varies', 'Varies'],
  ['Free and open source', 'Yes', 'Rarely', 'Some are'],
  ['Edits Word documents', 'Yes, everyday files', 'Some do', 'Yes'],
  ['Looks exactly like PowerPoint', 'Close, not exact', 'Varies', 'Varies'],
]

const faq: [string, [string, ReactNode][]][] = [
  ['Using it', [
    ['Does it edit files?', 'Word documents, yes: open, edit and save everyday .docx files. Presentations and PDFs are view only: open, search, present, copy, print and export. Those files are never changed.'],
    ['A slide looks different from PowerPoint.', 'Opendeck draws slides itself, using the fonts on your computer, so line breaks and unusual effects can differ. The How it works page lists what is supported. If something looks wrong, open an issue with a small example.'],
    ['Why did my download not open in the viewer?', 'That option is off until you turn it on. Open the extension’s Settings and choose "Open downloaded presentations and PDFs" (or "Open downloaded Word files" for Word documents). The browser then asks for access to websites, which is used only to fetch that file. The download itself still finishes as usual.'],
  ]],
  ['Files', [
    ['Which files can it open?', '.pptx, .pptm, .ppsx, .ppsm, .potx, .potm, .docx, .docm, .dotx, .dotm and .pdf. The older .ppt and .doc formats, and .odt and .rtf, are not supported.'],
    ['How does saving work?', 'In Chrome and Edge, the first Save asks where to put the file and later saves write to it. Firefox cannot write to files, so each save downloads a copy.'],
    ['Can I double-click a file to open it?', 'With the web app, yes. Open it in Chrome or Edge, choose Install in the address bar, then pick Opendeck under "Open with" in your file manager. An extension cannot register for double-clicks itself.'],
    ['Does it work offline?', 'Yes. The extension needs no network to open a file from your computer, and the web app works offline after your first visit.'],
  ]],
  ['Privacy and cost', [
    ['Is anything uploaded?', 'No. Files are read, drawn, edited and saved inside your browser. There is no server to send them to.'],
    ['Why would it ask for access to websites?', 'Only if you want downloads or links to open in the viewer: the extension has to fetch that one file. It is optional, off at install, and you can remove it at any time.'],
    ['Is it really free?', 'Yes. MIT licensed, with no ads, no accounts and no paid tier.'],
  ]],
]

const installs: { name: string; note: string; steps: ReactNode[]; action: [string, string] }[] = [
  {
    name: 'Firefox and Zen',
    note: 'From Mozilla Add-ons',
    steps: ['Open the Opendeck listing on addons.mozilla.org.', 'Choose "Add to Firefox".', 'Click the toolbar icon and open a file.'],
    action: ['Add to Firefox', FIREFOX_URL],
  },
  {
    name: 'Edge',
    note: 'From Edge Add-ons',
    steps: ['Open the Opendeck listing on Edge Add-ons.', 'Choose "Get".', 'Click the toolbar icon and open a file.'],
    action: ['Add to Edge', EDGE_URL],
  },
  {
    name: 'Chrome',
    note: 'The store listing is not live yet, so load it by hand',
    steps: [
      'Download the zip from GitHub and unzip it into a folder you will keep.',
      <>Open <code className="text-sm">chrome://extensions</code> and turn on Developer mode.</>,
      'Choose "Load unpacked" and pick that folder. Updates are manual.',
    ],
    action: ['Download from GitHub', RELEASES],
  },
  {
    name: 'No extension',
    note: 'The web app, on this site',
    steps: ['Open the web app.', 'In Chrome or Edge, choose Install in the address bar (optional).', 'Choose a file, or drop one on the page.'],
    action: ['Open the web app', './app/'],
  },
]

export function Home() {
  return (
    <Layout page="home">
      <Hero />

      <section className={cn(section, tinted)}>
        <div className={wrap}>
          <SectionHead eyebrow="The problem" title="Opening a slide deck should not be this hard" />
          <div className="grid gap-4 md:grid-cols-3">
            <Card icon={OffIcon} title="No PowerPoint here">A borrowed laptop, a Linux machine or a lab computer often has nothing that opens the file properly.</Card>
            <Card icon={UploadIcon} title="Online viewers want your file" delay={80}>Uploading a draft, a contract or coursework to a stranger’s server just to read it is a poor trade.</Card>
            <Card icon={FileIcon} title="The browser only downloads it" delay={160}>Click a .pptx link and you get another file in your Downloads folder, not the slides.</Card>
          </div>
        </div>
      </section>

      <section id="demo" className={section}>
        <div className={wrap}>
          <SectionHead center eyebrow="Live demo" title="The real renderer, on this page" sub="This is the code the extension uses. Try the sample deck, or drop in one of your own: it never leaves your computer." />
          <div className="mx-auto max-w-4xl"><DemoSection /></div>
        </div>
      </section>

      <Features />

      <section className={cn(section, tinted)}>
        <div className={wrap}>
          <SectionHead center eyebrow="Word documents" title="Read, edit and save everyday Word files" sub="For letters, reports, forms and resumes. It is not a full replacement for Word, and comments and tracked changes stay as they are in the file." />
          <div className="grid gap-4 md:grid-cols-3">
            <Card icon={FileIcon} title="Read them as they look">Open .docx, .docm, .dotx and .dotm files. Text, lists, tables, pictures, headers, footers and footnotes are drawn on the page.</Card>
            <Card icon={CodeIcon} title="Edit with a toolbar" delay={80}>Choose Edit to change the text, tables and pictures, with formatting, search and replace, and an outline. Done goes back to reading.</Card>
            <Card icon={LockIcon} title="Save to your own file" delay={160}>Save writes back to the file you chose in Chrome and Edge. Unsaved changes are kept on this device until you save them. Macros are never run.</Card>
          </div>
        </div>
      </section>

      <section className={cn(section, tinted)}>
        <div className={wrap}>
          <SectionHead eyebrow="Who it helps" title="Made for reading decks you did not make" />
          <dl className="grid gap-x-10 gap-y-8 sm:grid-cols-2 lg:grid-cols-4">
            {[
              ['Students', 'Open lecture slides and search them the night before an exam, without an office licence.'],
              ['Meetings and shared computers', 'Present from whatever machine is in the room, with your notes on your screen.'],
              ['Linux users', 'Read and present PowerPoint files without converting them first.'],
              ['Confidential files', 'Read a contract or an unreleased plan knowing no copy is sent to a service.'],
            ].map(([title, text], i) => (
              <Reveal key={title} delay={i * 70}>
                <div className="border-l-2 border-primary pl-4">
                  <dt className="font-semibold">{title}</dt>
                  <dd className="mt-1.5 text-muted-foreground">{text}</dd>
                </div>
              </Reveal>
            ))}
          </dl>
        </div>
      </section>

      <section className={section}>
        <div className={wrap}>
          <SectionHead center eyebrow="How it works" title="Your browser does all of it" sub="A presentation is a zip of XML files. Opendeck unpacks it and draws each slide itself." />
          <Reveal><FlowDiagram /></Reveal>
          <p className="mt-8 text-center">
            <a className={cn(buttonVariants({ variant: 'outline' }), big)} href="./how-it-works/">See the architecture <ArrowIcon className="size-4" /></a>
          </p>
        </div>
      </section>

      <section className={cn(section, tinted)}>
        <div className={wrap}>
          <SectionHead eyebrow="Compare" title="Where Opendeck fits" sub="It reads presentations, PDFs and Word files, and edits everyday Word documents. For full editing, use an office suite." />
          <Reveal className="overflow-x-auto rounded-xl border bg-card">
            <table className="w-full min-w-150 text-left text-sm">
              <thead className="border-b">
                <tr>
                  <td className="p-4" />
                  <th scope="col" className="bg-primary/10 p-4 text-primary">Opendeck</th>
                  <th scope="col" className="p-4">Upload-to-view sites</th>
                  <th scope="col" className="p-4">Installed office suite</th>
                </tr>
              </thead>
              <tbody>
                {comparison.map(([label, ours, online, office]) => (
                  <tr key={label} className="border-b last:border-0">
                    <th scope="row" className="p-4 font-medium">{label}</th>
                    <td className="bg-primary/10 p-4 font-medium">{ours}</td>
                    <td className="p-4 text-muted-foreground">{online}</td>
                    <td className="p-4 text-muted-foreground">{office}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </Reveal>
        </div>
      </section>

      <section id="install" className={section}>
        <div className={wrap}>
          <SectionHead center eyebrow="Install" title="Up and running in a minute" />
          <div className="grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
            {installs.map((b, i) => (
              <Reveal key={b.name} delay={i * 80}>
                <div className="flex h-full flex-col rounded-xl border bg-card p-6">
                  <h3 className="text-lg font-semibold">{b.name}</h3>
                  <p className="text-sm text-muted-foreground">{b.note}</p>
                  <ol className="my-6 grid gap-3">
                    {b.steps.map((s, n) => (
                      <li key={n} className="flex gap-3">
                        <span className="grid size-6 shrink-0 place-items-center rounded-full bg-primary/10 text-xs font-semibold text-primary">{n + 1}</span>
                        <span className="min-w-0 [overflow-wrap:anywhere]">{s}</span>
                      </li>
                    ))}
                  </ol>
                  <a className={cn(buttonVariants({ variant: b.action[1] === (store?.url ?? RELEASES) ? 'default' : 'outline' }), big, 'mt-auto')} href={b.action[1]}>
                    {b.action[0]}
                  </a>
                </div>
              </Reveal>
            ))}
          </div>
        </div>
      </section>

      <section id="faq" className={cn(section, tinted)}>
        <div className="mx-auto max-w-3xl px-5">
          <SectionHead center eyebrow="FAQ" title="Common questions" />
          {faq.map(([group, items]) => (
            <Reveal key={group} className="mb-8 last:mb-0">
              <h3 className="mb-2 text-sm font-semibold text-muted-foreground">{group}</h3>
              <Accordion className="rounded-xl border bg-card px-5">
                {items.map(([q, a]) => (
                  <AccordionItem key={q} value={q}>
                    <AccordionTrigger className="py-4 text-base">{q}</AccordionTrigger>
                    <AccordionContent className="pb-4 text-base text-muted-foreground">{a}</AccordionContent>
                  </AccordionItem>
                ))}
              </Accordion>
            </Reveal>
          ))}
        </div>
      </section>

      <section className="backdrop py-24 text-center">
        <div className={wrap}>
          <Reveal>
            <h2 className="text-3xl font-semibold tracking-tight text-balance sm:text-4xl">Open your next deck without uploading it</h2>
            <p className="mx-auto mt-3 max-w-xl text-lg text-muted-foreground">Free, open source, and built to work entirely on your device.</p>
            <div className="mt-8 flex flex-wrap justify-center gap-3">
              <a className={cn(buttonVariants(), big)} href="#install">Install Opendeck</a>
              <a className={cn(buttonVariants({ variant: 'outline' }), big)} href={REPO}><CodeIcon className="size-4" /> Read the source</a>
            </div>
          </Reveal>
        </div>
      </section>
    </Layout>
  )
}
