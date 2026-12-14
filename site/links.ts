export const REPO = 'https://github.com/go3-14/opendeck'
export const RELEASES = `${REPO}/releases/latest`
export const FIREFOX_URL = 'https://addons.mozilla.org/en-US/firefox/addon/opendeck/'

export const EDGE_URL = 'https://microsoftedge.microsoft.com/addons/detail/opendeck/dfeeabopdkikcakgifphbknbiegnachn'

/** The store listing for the visitor's browser, if it has one. */
export const store = /firefox/i.test(navigator.userAgent)
  ? { name: 'Firefox', url: FIREFOX_URL }
  : /\bEdg\//.test(navigator.userAgent)
    ? { name: 'Edge', url: EDGE_URL }
    : null
