// What a problem report is filled in with. Only facts about the program and the kind of
// file: never a file's name, text, size or address, and no settings.
import { isSupportedFile } from '@/lib/files'
import { permissionsSupported } from '@/lib/permissions'
import { version } from '../../public/manifest.json'

/** The browser and its major version, such as "Chrome 131". */
function browser(userAgent = navigator.userAgent): string {
  // Order matters: Edge and Opera also say "Chrome", and Chrome also says "Safari".
  const known: [string, RegExp][] = [
    ['Edge', /Edg(?:e|A|iOS)?\/(\d+)/],
    ['Opera', /OPR\/(\d+)/],
    ['Firefox', /(?:Firefox|FxiOS)\/(\d+)/],
    ['Chrome', /(?:Chrome|CriOS)\/(\d+)/],
    ['Safari', /Version\/(\d+).*Safari/],
  ]
  for (const [name, pattern] of known) {
    const found = pattern.exec(userAgent)
    if (found) return `${name} ${found[1]}`
  }
  return 'unknown'
}

/** The extension of a file that can be opened. Any other name gives nothing of itself away. */
const fileType = (name: string) => (isSupportedFile(name) ? `.${name.toLowerCase().split('.').pop()}` : 'unknown')

/** `notShown` is scanWord's list for a Word file, and null for other files. */
export function reportDetails(filename: string, notShown: string[] | null): string {
  return [
    `Opendeck version: ${version}`,
    `Running as: ${permissionsSupported ? 'extension' : 'web app'}`,
    `Browser: ${browser()}`,
    `File type: ${fileType(filename)}`,
    ...(notShown ? [`In the Word file but not shown: ${notShown.join(', ') || 'nothing found'}`] : []),
  ].join('\n')
}

/** The bug-report form (.github/ISSUE_TEMPLATE/bug.yml) with `version` and `details` filled in. */
export const reportUrl = (details: string) =>
  `https://github.com/go3-14/opendeck/issues/new?${new URLSearchParams({ template: 'bug.yml', version, details })}`
