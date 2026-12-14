import { Alert, AlertAction, AlertDescription } from '@/components/ui/alert'
import { Button } from '@/components/ui/button'
import { XIcon } from '@/components/ui/icons'

interface Props {
  error: string
  onDismiss: () => void
  className?: string
}

/** An error message with a button that closes it. */
export function ErrorAlert({ error, onDismiss, className }: Props) {
  return (
    <Alert variant="destructive" className={className}>
      <AlertDescription>{error}</AlertDescription>
      <AlertAction className="top-1/2 -translate-y-1/2">
        <Button variant="ghost" size="icon-sm" aria-label="Close" onClick={onDismiss}>
          <XIcon />
        </Button>
      </AlertAction>
    </Alert>
  )
}
