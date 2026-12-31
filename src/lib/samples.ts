// The sample files offered on the start screen. They are part of the app (public/samples/,
// made by scripts/make-samples.mjs) and read from the page's own folder: no outside request.

export interface Sample {
  label: string
  /** The file in samples/. */
  file: string
  /** The name it opens under. */
  name: string
}

export const SAMPLES: Sample[] = [
  { label: 'Word', file: 'sample.docx', name: 'Sample document.docx' },
  { label: 'PowerPoint', file: 'sample.pptx', name: 'Sample presentation.pptx' },
  { label: 'PDF', file: 'sample.pdf', name: 'Sample.pdf' },
]

export async function loadSample({ file }: Sample): Promise<ArrayBuffer> {
  const response = await fetch(`./samples/${file}`)
  if (!response.ok) throw new Error(`samples/${file}: ${response.status}`)
  return response.arrayBuffer()
}
