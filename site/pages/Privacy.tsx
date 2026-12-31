import type { ReactNode } from 'react'
import { CheckIcon } from '@/components/ui/icons'
import { cn } from '@/lib/utils'
import { Reveal } from '../Reveal'
import { Layout, SectionHead, wrap } from '../components/Layout'
import { Chain } from '../components/diagrams'
import { REPO } from '../links'

const section = 'py-16 sm:py-20'
const tinted = 'border-y bg-muted/50'

const promises = [
  'No uploads and no servers: files are read and drawn inside your browser.',
  'No analytics, no tracking, no ads, no account.',
  'Word documents are opened, edited and saved without any network request.',
  'Website access is optional and not requested at install.',
  'The extension does not run in private or incognito windows.',
  'This website loads no third-party scripts, fonts or trackers.',
]

const questions: [string, ReactNode][] = [
  [
    'What does the browser prompt about websites mean?',
    'Browsers word this permission broadly ("read and change your data on all websites"). Opendeck asks for it only when you turn on opening downloads (presentations, PDFs or Word files) or PDF links, or use "Open in Opendeck" on a link (which asks for that one site). It uses it to fetch the file you downloaded, right-clicked or opened, and nothing else. It does not read or change web pages.',
  ],
  [
    'Are my cookies used?',
    'The request for a file includes the cookies your browser already holds for that site, as your browser’s own request would, so files behind a sign-in open too. In a Firefox container, a download is left to the browser and a right-clicked link is fetched without cookies.',
  ],
  [
    'What is stored on my computer?',
    'Recent files: up to five (60 MB each, 200 MB together), with their names, sizes, when you opened them and the slide you last viewed. Your settings and theme. A short-lived copy of a file being handed to the viewer, deleted as soon as it is read. While a Word document has unsaved changes, a recovery copy of it, deleted when you save or discard it, or the first time you open Opendeck after 30 days.',
  ],
  [
    'What about my Word documents?',
    'They are read, edited and saved inside your browser, with no network request and no upload. Macros are kept in the file and never run. Pictures and other content a document loads from the web are never loaded. Chrome and Edge save to the file you choose; Firefox, which cannot write to files, downloads a copy of each save.',
  ],
  [
    'What happens to my downloads?',
    'A download from the web always finishes, so you keep the file. Only when you open a file that is already on your computer does Opendeck cancel the duplicate copy into Downloads, once it has read the file.',
  ],
  [
    'How do I take access back or delete my data?',
    'Turn the options off in Settings, or limit and remove site access on your browser’s extensions page. Settings has "Clear recent files". Saving or discarding a Word document deletes its recovery copy. Removing the extension deletes everything it stored.',
  ],
  [
    'Can anything leave my computer?',
    'Only if you click it: a link inside a document, or "Report a problem". That first shows you the text it fills in on GitHub (version, browser, file type and unsupported content, never the file name or text), and you can change it.',
  ],
]

const permissions: [string, string][] = [
  ['downloads', 'Notice when a PowerPoint, PDF or Word file starts downloading, so a copy can open in the viewer.'],
  ['contextMenus', 'Add "Open in Opendeck" to the right-click menu of presentation and PDF links.'],
  ['declarativeNetRequestWithHostAccess', 'While "Open PDF links" is on, send pages with a .pdf address to the viewer. No install warning.'],
  ['notifications', 'Say when a file could not be opened, or how to turn on opening downloads.'],
  ['storage', 'Keep your settings, and remember briefly which downloads are still waiting for a name.'],
  ['Website access (optional)', 'Fetch the file you downloaded, right-clicked or opened. You grant it, and you can remove it.'],
]

export function Privacy() {
  return (
    <Layout page="privacy">
      <div className="backdrop">
        <div className={cn(wrap, 'py-20 text-center')}>
          <h1 className="text-4xl font-semibold tracking-tight text-balance sm:text-5xl">Your files are yours</h1>
          <p className="mx-auto mt-4 max-w-2xl text-lg text-muted-foreground text-pretty">
            Opendeck opens PowerPoint, PDF and Word files entirely on your device, and saves Word files there too. Here is exactly what it does, and what it asks your browser for.
          </p>
        </div>
      </div>

      <section className={cn(section, tinted)}>
        <div className="mx-auto max-w-3xl px-5">
          <SectionHead center eyebrow="The short version" title="Nothing is sent anywhere" />
          <ul className="grid gap-3">
            {promises.map((p) => (
              <li key={p} className="flex gap-3 rounded-lg border bg-card p-4">
                <CheckIcon className="mt-1 size-4 shrink-0 text-primary" />
                {p}
              </li>
            ))}
          </ul>
        </div>
      </section>

      <section className={section}>
        <div className={wrap}>
          <SectionHead eyebrow="Where a file goes" title="From your disk or a website to your screen" sub="The only network request is the one that gets the file from where it already is." />
          <Reveal>
            <Chain
              steps={[
                { title: 'The source', text: 'Your computer, or the website that already has the file' },
                { title: 'Your browser', text: 'Opendeck reads it and draws it here' },
                { title: 'Your screen', text: 'No copy is sent to us or anyone else' },
              ]}
            />
          </Reveal>
        </div>
      </section>

      <section className={cn(section, tinted)}>
        <div className="mx-auto max-w-3xl px-5">
          <SectionHead eyebrow="Plain answers" title="Questions worth asking" />
          <div className="grid gap-8">
            {questions.map(([q, a]) => (
              <Reveal key={q}>
                <h3 className="text-lg font-semibold">{q}</h3>
                <p className="mt-2 text-muted-foreground">{a}</p>
              </Reveal>
            ))}
          </div>
        </div>
      </section>

      <section className={section}>
        <div className={wrap}>
          <SectionHead eyebrow="Permissions" title="Every permission and why" sub={<>The full policy, with its history, is <a className="underline underline-offset-4" href={`${REPO}/blob/master/PRIVACY.md`}>PRIVACY.md</a>.</>} />
          <dl className="divide-y rounded-xl border bg-card">
            {permissions.map(([name, why]) => (
              <div key={name} className="grid gap-1 p-4 md:grid-cols-[1fr_2fr] md:gap-6">
                <dt className="font-mono text-sm font-medium [overflow-wrap:anywhere]">{name}</dt>
                <dd className="text-muted-foreground">{why}</dd>
              </div>
            ))}
          </dl>
        </div>
      </section>
    </Layout>
  )
}
