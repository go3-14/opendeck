// Line icons used only by the site (the app's own are in src/components/ui/icons).
import type { ReactNode, SVGProps } from 'react'

const icon = (children: ReactNode) =>
  function Icon(props: SVGProps<SVGSVGElement>) {
    return (
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.75} strokeLinecap="round" strokeLinejoin="round" aria-hidden {...props}>
        {children}
      </svg>
    )
  }

export const MenuIcon = icon(<path d="M4 7h16M4 12h16M4 17h16" />)
export const CloseIcon = icon(<path d="M18 6 6 18M6 6l12 12" />)
export const ArrowIcon = icon(<path d="M5 12h14M13 6l6 6-6 6" />)
export const LockIcon = icon(<><rect x="5" y="11" width="14" height="10" rx="2" /><path d="M8 11V7a4 4 0 0 1 8 0v4" /></>)
export const FileIcon = icon(<><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z" /><path d="M14 3v5h5" /></>)
export const UploadIcon = icon(<><path d="M12 16V4M7 9l5-5 5 5" /><path d="M5 20h14" /></>)
export const OffIcon = icon(<><circle cx="12" cy="12" r="9" /><path d="m6 6 12 12" /></>)
export const MoonIcon = icon(<path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z" />)
export const ChartIcon = icon(<path d="M4 20V4M4 20h16M8 16v-5M12 16V8M16 16v-3" />)
export const LayersIcon = icon(<><path d="m12 3 9 5-9 5-9-5z" /><path d="m3 13 9 5 9-5" /></>)
export const WindowIcon = icon(<><rect x="3" y="4" width="18" height="16" rx="2" /><path d="M3 9h18M7 6.5h.01" /></>)
export const CodeIcon = icon(<path d="m8 8-4 4 4 4M16 8l4 4-4 4M14 5l-4 14" />)
export const PlayIcon = icon(<path d="M7 4v16l13-8z" />)
export const SearchIcon = icon(<><circle cx="11" cy="11" r="7" /><path d="m20 20-4-4" /></>)
