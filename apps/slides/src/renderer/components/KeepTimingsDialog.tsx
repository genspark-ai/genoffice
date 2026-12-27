import { useModalDialog } from './modal-dialog'

/** What a rehearsal or a recording asks at its end: whether its timings are kept */
export function KeepTimingsDialog({
  title,
  summary,
  discardLabel,
  saveLabel,
  onDiscard,
  onEscape = onDiscard,
  onSave,
}: {
  title: string
  summary: string
  discardLabel: string
  saveLabel: string
  onDiscard: () => void
  /** Escape answers No, unless there is something to lose */
  onEscape?: () => void
  onSave: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onEscape)
  return (
    <div className="modal-backdrop">
      <div className="modal dlg" {...dialogProps}>
        <h2 id={titleId}>{title}</h2>
        <div className="dlg-body">
          <p className="dlg-message">{summary}</p>
        </div>
        <div className="modal-actions">
          <button onClick={onDiscard}>{discardLabel}</button>
          <button className="primary" autoFocus onClick={onSave}>
            {saveLabel}
          </button>
        </div>
      </div>
    </div>
  )
}
