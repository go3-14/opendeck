import { openZip, readZipText } from '../renderer/unzip.js'

// Finds the content of a Word file that stays in the file but is not shown here. The editor
// draws the rest; each kind below was checked against the editor by opening a sample with it.
// Regular expressions are enough: "<" is always escaped inside XML text, so a tag can only
// be a real tag.

type Kind = 'altChunk' | 'comments' | 'deletions' | 'hidden' | 'ink' | 'background' | 'charts' | 'media' | 'macros'

/** In the order the notice lists them. */
const ORDER: [Kind, string][] = [
  ['altChunk', 'an embedded document'],
  ['comments', 'comments'],
  ['deletions', 'tracked deletions'],
  ['hidden', 'hidden text'],
  ['ink', 'ink drawings'],
  ['background', 'the page background'],
  ['charts', 'some charts'],
  ['media', 'embedded audio or video'],
  ['macros', 'macros (they never run here)'],
]

/** Parts that hold text the reader sees: the body, headers, footers and notes. */
const STORY = /^word\/(?:document|footnotes|endnotes|header\d*|footer\d*)\.xml$/
const CHART = /^word\/charts\/[^/]+\.xml$/
const CHARTEX = /^word\/charts\/chartEx[^/]*\.xml$/i
/** Chart kinds the chart renderer draws (see src/renderer/parse-chart.js). */
const SUPPORTED_CHARTS = new Set([
  'barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart',
  'pieChart', 'pie3DChart', 'ofPieChart', 'doughnutChart',
])
const MEDIA = /^word\/media\/.*\.(?:mp4|m4v|mov|avi|wmv|mpe?g|webm|mkv|mp3|m4a|wav|wma|aac|ogg|oga|flac|midi?)$/i
/** Properties that describe a change rather than the text shown, and paragraph marks. */
const PROPERTIES = /<w:(pPr|pPrChange|rPrChange)(?:\s[^>]*)?(?<!\/)>[\s\S]*?<\/w:\1>/g

/** A toggle such as w:vanish is on unless its val says otherwise. */
function isOn(attrs: string): boolean {
  const val = /\bw:val="([^"]*)"/.exec(attrs)
  return !val || !/^(?:0|false|off)$/.test(val[1])
}

/** Adds what one text part holds. */
function scanStory(xml: string, found: Set<Kind>) {
  if (/<w:altChunk[\s/>]/.test(xml)) found.add('altChunk')
  // A deletion that is an element with content (not a self-closing paragraph mark).
  if (/<w:(?:del|moveFrom)(?:\s[^>]*)?(?<!\/)>/.test(xml)) found.add('deletions')
  if (/<(?:w14:|w:)contentPart[\s/>]/.test(xml)) found.add('ink')
  for (const m of xml.replace(PROPERTIES, '').matchAll(/<w:vanish(?=[\s/>])([^>]*)>/g)) {
    if (isOn(m[1])) found.add('hidden')
  }
}

/**
 * The kinds of content in a Word file that the editor does not show, as short names in the
 * order of ORDER. Returns [] when there are none, and when the file cannot be read.
 */
export async function scanWord(bytes: ArrayBuffer): Promise<string[]> {
  try {
    const zip = await openZip(bytes)
    const names = Object.keys(zip.files)
    const found = new Set<Kind>()

    for (const name of names.filter((n) => STORY.test(n))) {
      scanStory((await readZipText(zip, name)) ?? '', found)
    }

    const mainXml = (await readZipText(zip, 'word/document.xml')) ?? ''
    if (/<w:background[\s/>]/.test(mainXml)) {
      const settings = (await readZipText(zip, 'word/settings.xml')) ?? ''
      for (const m of settings.matchAll(/<w:displayBackgroundShape(?=[\s/>])([^>]*)>/g)) {
        if (isOn(m[1])) found.add('background')
      }
    }

    if (names.includes('word/comments.xml')) {
      const comments = (await readZipText(zip, 'word/comments.xml')) ?? ''
      if (/<w:comment[\s/>]/.test(comments)) found.add('comments')
    }

    for (const name of names) {
      if (CHARTEX.test(name)) found.add('charts')
      else if (CHART.test(name)) {
        const xml = (await readZipText(zip, name)) ?? ''
        for (const m of xml.matchAll(/<c:(\w+Chart)[\s/>]/g)) {
          if (!SUPPORTED_CHARTS.has(m[1])) found.add('charts')
        }
      }
    }

    if (names.some((n) => /^word\/ink\//i.test(n) || /\.inkml$/i.test(n))) found.add('ink')
    if (names.some((n) => MEDIA.test(n))) found.add('media')
    if (names.includes('word/vbaProject.bin')) found.add('macros')

    return ORDER.filter(([kind]) => found.has(kind)).map(([, label]) => label)
  } catch {
    return []
  }
}
