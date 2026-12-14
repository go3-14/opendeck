import { useEffect, useRef, useState } from 'react'
import { Button } from '@/components/ui/button'
import {
  Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle,
} from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import type { PasswordRequest } from '@/hooks/useDocument'

interface Props {
  /** The open request, or null when no password is being asked for. */
  request: PasswordRequest | null
}

/** Asks for the password of a protected PDF, in a field that masks what is typed. */
export function PasswordDialog({ request }: Props) {
  const [password, setPassword] = useState('')
  const input = useRef<HTMLInputElement>(null)

  // Every request (a second one after a wrong password too) starts with an empty field,
  // emptied in the same render that shows the request, so a stale value is never sent.
  const [shown, setShown] = useState(request)
  if (shown !== request) {
    setShown(request)
    setPassword('')
  }
  useEffect(() => {
    if (request) requestAnimationFrame(() => input.current?.focus())
  }, [request])

  return (
    <Dialog open={!!request} onOpenChange={(open) => { if (!open) request?.answer(null) }}>
      <DialogContent className="max-w-sm" initialFocus={input}>
        <form
          className="grid gap-4"
          onSubmit={(e) => {
            e.preventDefault()
            request?.answer(password)
          }}
        >
          <DialogHeader>
            <DialogTitle>Password required</DialogTitle>
            <DialogDescription>
              {request?.wrong ? 'That password was not correct. Enter the password for this PDF.' : 'This PDF is protected. Enter its password.'}
            </DialogDescription>
          </DialogHeader>
          <Input
            ref={input}
            type="password"
            autoComplete="off"
            aria-label="Password"
            aria-invalid={request?.wrong || undefined}
            value={password}
            onChange={(e) => setPassword(e.target.value)}
          />
          <DialogFooter>
            <Button type="button" variant="outline" onClick={() => request?.answer(null)}>Cancel</Button>
            <Button type="submit">Open</Button>
          </DialogFooter>
        </form>
      </DialogContent>
    </Dialog>
  )
}
