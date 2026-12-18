import type { ReactNode } from 'react'
import { useModalDialog } from './modal-dialog'

/** A .pdf-modal card with the shared modal contract (Escape, first-field focus, focus back). */
export function ModalCard({
  onCancel,
  label,
  escape = true,
  children,
}: {
  onCancel: () => void
  label: string
  /** false while a nested popover owns Escape */
  escape?: boolean
  children: ReactNode
}): React.JSX.Element {
  const ref = useModalDialog(onCancel, { escape })
  return (
    <div
      ref={ref}
      className="pdf-modal"
      role="dialog"
      aria-modal="true"
      aria-label={label}
      onClick={(e) => e.stopPropagation()}
    >
      {children}
    </div>
  )
}
