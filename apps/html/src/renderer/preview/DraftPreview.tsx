import { memo, useEffect, useRef, type ReactElement } from 'react'
import { isCommandKey } from '@genoffice/ui/command-key'
import { useI18n } from '../i18n/locale'

/** The app's Find key: the command key with F, and neither Shift nor Alt. */
const isFindKey = (event: KeyboardEvent): boolean =>
  isCommandKey(event) && !event.altKey && !event.shiftKey && event.key.toLowerCase() === 'f'

/**
 * Read-only mirror of a page while the AI is still writing it. The draft grows
 * by appending, so it is streamed into one same-origin frame with
 * document.write: the parser picks up where it left off and nothing reloads.
 * (A srcdoc frame is cross-origin and reloads on every change; Chromium then
 * withholds its first paint after each swap, which read as a white mirror.)
 * Scripts stay off through the sandbox; this is a progress view, not the document.
 * A key pressed in the mirror never reaches the app's window, and nothing inside
 * can report it, so the app listens for its Find key on the mirror's document.
 */
export const DraftPreview = memo(function DraftPreview({
  html,
  onFindKey,
}: {
  html: string
  /** the Find key was pressed while the mirror held the keyboard */
  onFindKey?: () => void
}): ReactElement {
  const { t } = useI18n()
  const frameRef = useRef<HTMLIFrameElement>(null)
  const writtenRef = useRef('')
  const onFindKeyRef = useRef(onFindKey)
  onFindKeyRef.current = onFindKey
  // one function for the life of the mirror: adding it a second time changes nothing
  const onKeyDownRef = useRef((event: KeyboardEvent) => {
    if (!onFindKeyRef.current || !isFindKey(event)) return
    event.preventDefault()
    onFindKeyRef.current()
  })

  useEffect(() => {
    const doc = frameRef.current?.contentDocument
    if (!doc) return
    const prev = writtenRef.current
    if (prev && html.startsWith(prev)) {
      if (html.length > prev.length) doc.write(html.slice(prev.length))
    } else {
      doc.open()
      doc.write(html)
    }
    writtenRef.current = html
    // document.open() drops the listeners of the document it starts over
    doc.addEventListener('keydown', onKeyDownRef.current, true)
  }, [html])

  return (
    <div className="draft-preview" aria-hidden>
      <iframe
        ref={frameRef}
        className="draft-preview-frame"
        title={t('viewPreview')}
        sandbox="allow-same-origin"
      />
    </div>
  )
})
