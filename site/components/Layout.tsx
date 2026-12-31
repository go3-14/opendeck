import { useEffect, useRef, useState, type ReactNode } from 'react'
import { MonitorIcon, MoonIcon, SunIcon } from '@/components/ui/icons'
import { buttonVariants } from '@/components/ui/button'
import { nextTheme, setTheme, useTheme } from '@/lib/theme'
import { cn } from '@/lib/utils'
import { Reveal } from '../Reveal'
import { REPO } from '../links'
import { CloseIcon, MenuIcon } from './icons'
import icon from '../../public/icons/icon48.png'

export const wrap = 'mx-auto max-w-6xl px-5'

export type PageName = 'home' | 'how' | 'privacy' | 'guide' | 'what'

function ThemeButton() {
  const { theme } = useTheme()
  const Icon = theme === 'auto' ? MonitorIcon : theme === 'light' ? SunIcon : MoonIcon
  return (
    <button
      type="button"
      onClick={() => setTheme(nextTheme(theme))}
      className={buttonVariants({ variant: 'ghost', size: 'icon' })}
      aria-label={`Theme: ${theme}. Change theme`}
      title={`Theme: ${theme}`}
    >
      <Icon className="size-4" />
    </button>
  )
}

/** `root` is the path from the current page back to the home page: './' or '../'. */
function Header({ page, root }: { page: PageName; root: string }) {
  const [scrolled, setScrolled] = useState(false)
  const [open, setOpen] = useState(false)
  useEffect(() => {
    const update = () => setScrolled(window.scrollY > 8)
    update()
    window.addEventListener('scroll', update, { passive: true })
    return () => window.removeEventListener('scroll', update)
  }, [])

  // Escape closes the phone menu and returns to the button that opened it.
  const menuButton = useRef<HTMLButtonElement>(null)
  useEffect(() => {
    if (!open) return
    const close = (e: KeyboardEvent) => {
      if (e.key !== 'Escape') return
      setOpen(false)
      menuButton.current?.focus()
    }
    window.addEventListener('keydown', close)
    return () => window.removeEventListener('keydown', close)
  }, [open])

  const home = (id: string) => (page === 'home' ? `#${id}` : `${root}#${id}`)
  const links: [string, string, PageName?][] = [
    ['Features', home('features')],
    ['Demo', home('demo')],
    ['How it works', `${root}how-it-works/`, 'how'],
    ['Privacy', `${root}privacy/`, 'privacy'],
    ['GitHub', REPO],
  ]
  const link = ([label, href, name]: (typeof links)[number], className: string) => (
    <a
      key={label}
      href={href}
      onClick={() => setOpen(false)}
      aria-current={name === page ? 'page' : undefined}
      className={cn('text-muted-foreground transition-colors hover:text-foreground aria-[current=page]:text-foreground', className)}
    >
      {label}
    </a>
  )

  return (
    <header className={cn('sticky top-0 z-40 border-b border-transparent bg-background/85 backdrop-blur', (scrolled || open) && 'border-border')}>
      <div className={cn(wrap, 'flex h-16 items-center gap-3')}>
        <a href={page === 'home' ? '#top' : root} className="mr-auto flex items-center gap-2.5 text-lg font-semibold tracking-tight">
          <img src={icon} alt="" className="size-7" />
          Opendeck
        </a>
        <nav aria-label="Main" className="mr-2 hidden items-center gap-6 text-sm md:flex">
          {links.map((l) => link(l, ''))}
        </nav>
        <ThemeButton />
        <a href={home('install')} className={cn(buttonVariants({ size: 'lg' }), 'px-4')}>Install</a>
        <button
          ref={menuButton}
          type="button"
          className={cn(buttonVariants({ variant: 'ghost', size: 'icon' }), 'md:hidden')}
          aria-label="Menu"
          aria-expanded={open}
          onClick={() => setOpen(!open)}
        >
          {open ? <CloseIcon className="size-5" /> : <MenuIcon className="size-5" />}
        </button>
      </div>
      {open && (
        <nav aria-label="Main" className={cn(wrap, 'grid gap-1 pb-4 md:hidden')}>
          {links.map((l) => link(l, 'py-2'))}
        </nav>
      )}
    </header>
  )
}

function Footer({ page, root }: { page: PageName; root: string }) {
  const home = (id: string) => (page === 'home' ? `#${id}` : `${root}#${id}`)
  const columns: [string, [string, string][]][] = [
    ['Product', [['Features', home('features')], ['Live demo', home('demo')], ['Install', home('install')], ['Web app', `${root}app/`]]],
    ['Learn', [['How it works', `${root}how-it-works/`], ['What works', `${root}what-works/`], ['Edit Word without Word', `${root}edit-word-without-word/`], ['Open PowerPoint without PowerPoint', `${root}open-powerpoint-without-powerpoint/`], ['Linux and Chromebook', `${root}open-files-on-linux-and-chromebook/`], ['Privacy and permissions', `${root}privacy/`], ['Common questions', home('faq')]]],
    ['Project', [['Source code', REPO], ['Report a problem', `${REPO}/issues/new?template=bug.yml`], ['Suggest a feature', `${REPO}/issues/new?template=feature.yml`], ['MIT licence', `${REPO}/blob/master/LICENSE`], ['Third-party licences', `${root}THIRD_PARTY_LICENSES.txt`]]],
  ]
  return (
    <footer className="border-t py-12 text-sm">
      <div className={cn(wrap, 'grid gap-10 sm:grid-cols-2 lg:grid-cols-4')}>
        <div>
          <p className="flex items-center gap-2 font-semibold"><img src={icon} alt="" className="size-5" />Opendeck</p>
          <p className="mt-2 max-w-xs text-muted-foreground">PowerPoint, Word and PDF files, opened on your own device.</p>
        </div>
        {columns.map(([title, items]) => (
          <nav key={title} aria-label={title}>
            <p className="font-medium">{title}</p>
            <ul className="mt-3 grid gap-2">
              {items.map(([label, href]) => (
                <li key={label}><a className="text-muted-foreground hover:text-foreground" href={href}>{label}</a></li>
              ))}
            </ul>
          </nav>
        ))}
      </div>
      <p className={cn(wrap, 'mt-10 text-muted-foreground')}>
        PowerPoint is a trademark of Microsoft Corporation. Opendeck is an independent project and is not affiliated with or endorsed by Microsoft.
      </p>
    </footer>
  )
}

export function Layout({ page, children }: { page: PageName; children: ReactNode }) {
  const root = page === 'home' ? './' : '../'
  return (
    <>
      <a href="#top" className="sr-only focus:not-sr-only focus:fixed focus:top-2 focus:left-2 focus:z-50 focus:rounded-md focus:bg-background focus:px-3 focus:py-2 focus:shadow">
        Skip to content
      </a>
      <Header page={page} root={root} />
      <main id="top" tabIndex={-1} className="outline-none">{children}</main>
      <Footer page={page} root={root} />
    </>
  )
}

export function SectionHead({ eyebrow, title, sub, center }: { eyebrow: string; title: string; sub?: ReactNode; center?: boolean }) {
  return (
    <Reveal className={cn('mb-10 max-w-2xl', center && 'mx-auto text-center')}>
      <p className="text-sm font-semibold text-primary">{eyebrow}</p>
      <h2 className="mt-2 text-3xl font-semibold tracking-tight text-balance sm:text-4xl">{title}</h2>
      {sub && <p className="mt-3 text-lg text-muted-foreground text-pretty">{sub}</p>}
    </Reveal>
  )
}

/** A screenshot inside a plain browser window. */
export function BrowserFrame({ children, className }: { children: ReactNode; className?: string }) {
  return (
    <div className={cn('overflow-hidden rounded-xl border bg-card shadow-2xl shadow-primary/10', className)}>
      <div aria-hidden className="flex h-9 items-center gap-1.5 border-b bg-muted px-3">
        {[0, 1, 2].map((i) => <span key={i} className="size-2.5 rounded-full bg-foreground/15" />)}
        <span className="mx-auto max-w-[60%] truncate rounded-md bg-background px-6 py-0.5 text-xs text-muted-foreground">Opendeck</span>
        <span className="w-10" />
      </div>
      {children}
    </div>
  )
}
