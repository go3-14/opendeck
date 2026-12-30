// PDF images that pdf.js decodes with its WebAssembly decoders: JPEG 2000 (openjpeg.wasm)
// and CCITT fax (jbig2.wasm, which also decodes JBIG2). The decoders ship inside the
// extension (public/pdfjs/wasm/, copied at build time) and are never fetched from elsewhere.
import fs from 'node:fs'
import path from 'node:path'
import { browser, check, near, openDeck, origin, root, settle, watch, work } from '../harness.mjs'

// A 16 x 16 solid blue JPEG 2000 codestream (opj_compress -n 2 of an rgb(0,0,255) image).
const JPX = '/0//UQAvAAAAAAAQAAAAEAAAAAAAAAAAAAAAEAAAABAAAAAAAAAAAAADDwEBDwEBDwEB/1IADAAAAAEBAQQEAAH/XAAHQICIiJD/ZAAlAAFDcmVhdGVkIGJ5IE9wZW5KUEVHIHZlcnNpb24gMi41LjT/kAAKAAAAAAAuAAH/k8/8MDgRUFSjcK6iAAAAAAYSEd/4kDAUAFyviH+AgICA/9k='
// A 32 x 32 CCITT Group 4 image, left half black and right half white (ImageMagick -compress Group4).
const G4 = 'NQL//////////4AIAIA='

/**
 * Writes a one-page PDF (612 x 792 pt): the JPX image fills (72, 92)-(272, 292) and the
 * fax image fills (340, 92)-(540, 292), both in top-down page coordinates.
 */
function writeImagePdf(file) {
  const jpx = Buffer.from(JPX, 'base64')
  const g4 = Buffer.from(G4, 'base64')
  const content = 'q 200 0 0 200 72 500 cm /Jpx Do Q q 200 0 0 200 340 500 cm /Fax Do Q'
  const parts = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /XObject << /Jpx 5 0 R /Fax 6 0 R >> >> >>',
    [`<< /Length ${content.length} >>\nstream\n`, content, '\nendstream'],
    [`<< /Type /XObject /Subtype /Image /Width 16 /Height 16 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /JPXDecode /Length ${jpx.length} >>\nstream\n`, jpx, '\nendstream'],
    [`<< /Type /XObject /Subtype /Image /Width 32 /Height 32 /ImageMask false /ColorSpace /DeviceGray /BitsPerComponent 1 /Filter /CCITTFaxDecode /DecodeParms << /K -1 /Columns 32 /Rows 32 /BlackIs1 true >> /Length ${g4.length} >>\nstream\n`, g4, '\nendstream'],
  ]
  const chunks = [Buffer.from('%PDF-1.5\n%\xff\xff\xff\xff\n', 'latin1')]
  let size = chunks[0].length
  const push = (b) => { const buf = Buffer.isBuffer(b) ? b : Buffer.from(b, 'latin1'); chunks.push(buf); size += buf.length }
  const offsets = []
  parts.forEach((body, i) => {
    offsets.push(size)
    push(`${i + 1} 0 obj\n`)
    for (const piece of [body].flat()) push(piece)
    push('\nendobj\n')
  })
  const xref = size
  push(`xref\n0 ${parts.length + 1}\n0000000000 65535 f \n`)
  for (const o of offsets) push(`${String(o).padStart(10, '0')} 00000 n \n`)
  push(`trailer\n<< /Size ${parts.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`)
  fs.writeFileSync(file, Buffer.concat(chunks))
}

// The CSP the extension's pages run under, read from public/manifest.json. The test server
// sends no CSP, so the checks add a policy themselves, to the viewer page and the pdf.js worker.
const EXTENSION_CSP = JSON.parse(fs.readFileSync(path.join(root, 'public', 'manifest.json'), 'utf8')).content_security_policy.extension_pages
// The same policy without 'wasm-unsafe-eval': WebAssembly cannot be compiled, so pdf.js must
// fall back to its JavaScript decoders.
const NO_WASM_CSP = EXTENSION_CSP.replace(" 'wasm-unsafe-eval'", '')

/** Opens the image PDF under a CSP (or none) and checks the images and what was fetched. */
async function imageChecks(file, label, csp) {
  const context = await browser.newContext({ viewport: { width: 1400, height: 900 } })
  try {
    if (csp) {
      await context.route(/\/viewer\.html|\.m?js$/, async (route) => {
        const response = await route.fetch()
        await route.fulfill({ response, headers: { ...response.headers(), 'content-security-policy': csp } })
      })
    }
    // Every request the page and its pdf.js worker make, so the decoders' source is known.
    const requests = []
    context.on('request', (req) => requests.push(req.url()))
    const page = await context.newPage()
    const problems = watch(page)
    await openDeck(page, file)
    await settle(page)
    await page.waitForTimeout(300)
    await settle(page)

    const at = (x, y) =>
      page.evaluate(([px, py]) => {
        const c = document.querySelector('main canvas')
        const k = c.width / 612
        return Array.from(c.getContext('2d').getImageData(Math.round(px * k), Math.round(py * k), 1, 1).data.slice(0, 3))
      }, [x, y])
    const jpx = await at(172, 192)
    check(`pdf images (${label}): a JPEG 2000 image is drawn`, near(jpx, [0, 0, 255], 30), 'got ' + jpx)
    const faxLeft = await at(390, 192)
    const faxRight = await at(490, 192)
    check(`pdf images (${label}): a CCITT fax image is drawn`, near(faxLeft, [0, 0, 0], 30) && near(faxRight, [255, 255, 255], 30), `left ${faxLeft}, right ${faxRight}`)

    const wasm = requests.filter((u) => /\/pdfjs\/wasm\//.test(u)).map((u) => u.slice(u.indexOf('/pdfjs/')))
    const want = csp === NO_WASM_CSP
      ? ['/pdfjs/wasm/jbig2_nowasm_fallback.js', '/pdfjs/wasm/openjpeg_nowasm_fallback.js']
      : ['/pdfjs/wasm/jbig2.wasm', '/pdfjs/wasm/openjpeg.wasm']
    check(`pdf images (${label}): the decoders come from the extension's own files, ${csp === NO_WASM_CSP ? 'JavaScript copies only' : 'wasm only'}`,
      JSON.stringify([...new Set(wasm)].sort()) === JSON.stringify(want), JSON.stringify(wasm))
    const remote = requests.filter((u) => !u.startsWith(origin) && !/^(data|blob):/.test(u))
    check(`pdf images (${label}): nothing is fetched from another origin`, remote.length === 0, remote.join(' '))
    check(`pdf images (${label}): no console errors or warnings`, problems.length === 0, problems.join(' | '))
  } catch (err) {
    check(`pdf images (${label}) checks ran`, false, String(err))
  } finally {
    await context.close()
  }
}

export default async function pdfImageChecks() {
  const file = path.join(work, 'images.pdf')
  writeImagePdf(file)
  await imageChecks(file, 'no CSP', null)
  await imageChecks(file, 'extension CSP', EXTENSION_CSP)
  await imageChecks(file, 'extension CSP without wasm-unsafe-eval', NO_WASM_CSP)
}
