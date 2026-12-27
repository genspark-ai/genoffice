import type { ReactNode } from 'react'
import { useModalKeys } from './modal-keys'

/** The backdrop of a dialog written in place, where no component of its own can hold the keys. */
export function ModalBackdrop({ onClose, children }: { onClose: () => void; children: ReactNode }) {
  const keys = useModalKeys(onClose)
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      {children}
    </div>
  )
}
