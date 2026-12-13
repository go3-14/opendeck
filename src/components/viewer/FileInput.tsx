import type { Ref } from 'react'
import { ACCEPT } from '@/lib/files'

/** The hidden file picker behind "Choose file" and "Open another file…". */
export function FileInput({ inputRef, onFile }: { inputRef: Ref<HTMLInputElement>; onFile: (file: File | undefined) => void }) {
  return (
    <input
      ref={inputRef}
      type="file"
      accept={ACCEPT}
      className="hidden"
      onChange={(e) => {
        onFile(e.target.files?.[0])
        e.target.value = '' // allow re-selecting the same file
      }}
    />
  )
}
