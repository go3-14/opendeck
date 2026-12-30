// The damage check: compares two Word files part by part, so a save that loses, adds or
// breaks anything shows up. Differences that mean nothing are left out: attribute and
// namespace-prefix order, xml:space on text without outer spaces, and revision ids.
import { DOMParser } from '@xmldom/xmldom'
import { strFromU8, unzipSync } from 'fflate'

const isXml = (name) => /\.(xml|rels|vml)$/i.test(name)
const NOISE = /^(w:|w14:|w15:)?(rsid\w*|paraId|textId)$/

function attributes(el) {
  const spaced = /^\s|\s$|\s\s/.test(el.textContent)
  return [...el.attributes]
    .filter((a) => !a.name.startsWith('xmlns') && !NOISE.test(a.name) && (a.name !== 'xml:space' || spaced))
    .map((a) => `${a.name}=${a.name === 'mc:Ignorable' ? a.value.trim().split(/\s+/).sort().join(' ') : a.value}`)
    .sort()
    .join(' ')
}

/** One line per element (its path and attributes) and per text, in document order. */
function lines(xml) {
  const out = []
  const walk = (el, parent) => {
    const path = `${parent}/${el.localName}`
    out.push(`${path} [${attributes(el)}]`)
    for (let node = el.firstChild; node; node = node.nextSibling) {
      if (node.nodeType === 1) walk(node, path)
      else if ((node.nodeType === 3 || node.nodeType === 4) && (node.data.trim() || el.localName === 't')) out.push(`${path} "${node.data}"`)
    }
  }
  const doc = new DOMParser({
    onError: (level, message) => { if (level !== 'warning') throw new Error(message) },
  }).parseFromString(xml, 'text/xml')
  walk(doc.documentElement, '')
  return out
}

/** Lines that occur more often in `a` than in `b`. */
function minus(a, b) {
  const left = new Map()
  for (const line of a) left.set(line, (left.get(line) ?? 0) + 1)
  for (const line of b) if (left.has(line)) left.set(line, left.get(line) - 1)
  return [...left].filter(([, n]) => n > 0).map(([line, n]) => `${n}x ${line}`)
}

/**
 * Every difference between two files, as readable lines; empty when nothing was lost,
 * added, reordered or broken.
 */
export function damage(before, after) {
  const a = unzipSync(before)
  const b = unzipSync(after)
  const names = (parts) => Object.keys(parts).filter((n) => !n.endsWith('/'))
  const found = [
    ...names(a).filter((n) => !(n in b)).map((n) => `${n}: part missing`),
    ...names(b).filter((n) => !(n in a)).map((n) => `${n}: part added`),
  ]
  for (const name of names(a)) {
    if (!(name in b) || Buffer.compare(a[name], b[name]) === 0) continue
    if (!isXml(name)) {
      found.push(`${name}: bytes changed`)
      continue
    }
    try {
      const old = lines(strFromU8(a[name]))
      const now = lines(strFromU8(b[name]))
      const lost = minus(old, now)
      const gained = minus(now, old)
      found.push(...lost.map((l) => `${name}: lost ${l}`), ...gained.map((l) => `${name}: gained ${l}`))
      const listLike = name.endsWith('.rels') || name === '[Content_Types].xml' // order has no meaning there
      if (!lost.length && !gained.length && !listLike && old.join('\n') !== now.join('\n')) found.push(`${name}: order changed`)
    } catch (err) {
      found.push(`${name}: not well-formed (${err.message})`)
    }
  }
  return found
}

/** All XML of a file as one text, to look for marker words in. */
export const xmlText = (bytes) =>
  Object.entries(unzipSync(bytes)).filter(([name]) => isXml(name)).map(([, data]) => strFromU8(data)).join('\n')
