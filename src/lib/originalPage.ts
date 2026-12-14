// Opens an address the extension redirected to the viewer, in this tab, without it
// being redirected again: for a web page whose address ends in .pdf.

export async function openOriginalPage(url: string): Promise<void> {
  const rules = typeof chrome !== 'undefined' ? chrome.declarativeNetRequest : undefined
  if (rules) {
    const tab = await chrome.tabs.getCurrent()
    if (tab?.id !== undefined) {
      // Outranks the redirect rule, for this tab only and until the browser closes.
      await rules.updateSessionRules({
        removeRuleIds: [tab.id],
        addRules: [{
          id: tab.id,
          priority: 2,
          action: { type: 'allow' as const },
          condition: { urlFilter: `|${url}`, tabIds: [tab.id], resourceTypes: ['main_frame' as const] },
        }],
      })
    }
  }
  location.replace(url)
}
