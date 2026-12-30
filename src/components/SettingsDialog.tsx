import { useEffect, useState } from 'react'
import { Button } from '@/components/ui/button'
import {
  Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle,
} from '@/components/ui/dialog'
import { setInvertSlides, setTheme, useTheme, type Theme } from '@/lib/theme'
import {
  isFirefox, permissionsSupported, readTakeover, requestAllSites, setTakeover, watchTakeover, type Feature, type Takeover,
} from '@/lib/permissions'

interface Props {
  open: boolean
  onOpenChange: (open: boolean) => void
  onClearRecent: () => void
}

function Section({ title, children }: { title: string; children: React.ReactNode }) {
  return (
    <section className="space-y-1.5">
      <h3 className="text-sm font-medium">{title}</h3>
      {children}
    </section>
  )
}

const OPTIONS: { feature: Feature; label: string; detail: string }[] = [
  {
    feature: 'downloads',
    label: 'Open downloaded presentations and PDFs',
    detail: 'The browser’s own download still finishes as usual.',
  },
  {
    feature: 'wordDownloads',
    label: 'Open downloaded Word files',
    detail: 'Word documents and templates open here to read and edit. Macros never run.',
  },
  {
    feature: 'pdfLinks',
    label: 'Open PDF links in Opendeck',
    detail: 'Links to .pdf files open here instead of in the browser’s own PDF viewer.',
  },
]

export function SettingsDialog({ open, onOpenChange, onClearRecent }: Props) {
  const [takeover, setState] = useState<Takeover | null>(null)
  const [busy, setBusy] = useState(false)
  const themeState = useTheme()

  useEffect(() => {
    if (!open || !permissionsSupported) return
    const read = () => void readTakeover().then(setState)
    read()
    return watchTakeover(read)
  }, [open])

  // Called with the change already started, so a permission prompt is still tied to the click.
  const apply = (change: Promise<unknown>) => {
    setBusy(true)
    void change
      .catch((err) => console.error('[Opendeck] Could not change the setting:', err))
      .then(readTakeover)
      .then(setState)
      .finally(() => setBusy(false))
  }

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-md">
        <DialogHeader>
          <DialogTitle>Settings</DialogTitle>
          <DialogDescription>Everything runs on your device. Nothing is uploaded.</DialogDescription>
        </DialogHeader>

        <div className="space-y-5 text-sm">
          <Section title="Appearance">
            <div className="flex gap-1.5">
              {(['auto', 'light', 'dark'] as Theme[]).map((t) => (
                <Button key={t} size="sm" variant={themeState.theme === t ? 'secondary' : 'outline'} onClick={() => setTheme(t)}>
                  {t === 'auto' ? 'Match system' : t === 'light' ? 'Light' : 'Dark'}
                </Button>
              ))}
            </div>
            <label className="flex items-start gap-2 pt-1.5 text-muted-foreground">
              <input
                type="checkbox"
                className="mt-0.5"
                checked={themeState.invertSlides}
                onChange={(e) => setInvertSlides(e.target.checked)}
              />
              <span>Invert slide colours in dark mode (pictures stay as they are). Printing and exports are never inverted.</span>
            </label>
          </Section>

          <Section title="Open in Opendeck">
            <p className="text-muted-foreground">
              To show a presentation, Word file or PDF you download or follow a link to, the extension has to read that file once.
              Turning on any of these options asks your browser for access to websites. Without it, you can still open files
              with the button or by dropping them on this page.
            </p>
            {permissionsSupported ? (
              <>
                {OPTIONS.map(({ feature, label, detail }) => (
                  <label key={feature} className="flex items-start gap-2 pt-1.5">
                    <input
                      type="checkbox"
                      className="mt-0.5"
                      checked={takeover?.[feature] ?? false}
                      disabled={busy || !takeover}
                      onChange={(e) => {
                        if (!takeover) return
                        const on = e.target.checked
                        apply(setTakeover(takeover, feature, on))
                        setState({ ...takeover, [feature]: on }) // shown at once; read again when done
                      }}
                    />
                    <span>
                      {label}
                      <span className="block text-muted-foreground">{detail}</span>
                    </span>
                  </label>
                ))}
                {takeover?.access === 'some' && (
                  <div className="flex items-center gap-3 pt-1">
                    <span className="text-muted-foreground" role="status">
                      Your browser allows this on some sites only.
                    </span>
                    <Button size="sm" variant="outline" disabled={busy} onClick={() => apply(requestAllSites())}>
                      Allow all sites
                    </Button>
                  </div>
                )}
              </>
            ) : (
              <p className="pt-1 text-muted-foreground">Available when installed as an extension.</p>
            )}
          </Section>

          <Section title="Files on your computer">
            <p className="text-muted-foreground">
              Windows opens a double-clicked file in the app it has chosen, never in an extension. Files from your
              computer open here by these routes: the Open button, dragging a file onto this page, or a file opened in
              the browser (drag it onto a browser tab, or for a PDF use Open with, Edge or Chrome, or make the browser
              your PDF app).
            </p>
            {!isFirefox && (
              <p className="text-muted-foreground">
                For files opened in the browser, also turn on “Allow access to file URLs” for this extension on the
                chrome://extensions page, and keep the matching option above on.
              </p>
            )}
          </Section>

          <Section title="Recent files">
            <p className="text-muted-foreground">
              The last few files you opened are kept in this browser so you can reopen them. They are never sent anywhere.
            </p>
            <Button size="sm" variant="outline" onClick={onClearRecent}>Clear recent files</Button>
          </Section>
        </div>
      </DialogContent>
    </Dialog>
  )
}
