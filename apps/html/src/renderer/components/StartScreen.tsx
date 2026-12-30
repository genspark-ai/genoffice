import { useCallback, useEffect, useRef, useState } from 'react'
import { useI18n } from '../i18n/locale'

/** 20 × 20 outlines: a sheet with a plus, code brackets, a folder */
const ICONS = {
  blank:
    'M11.5 2.75H5.75a1.5 1.5 0 0 0-1.5 1.5v11.5a1.5 1.5 0 0 0 1.5 1.5h8.5a1.5 1.5 0 0 0 1.5-1.5V7zM11.5 2.75V7h4.25M10 9.5v5M7.5 12h5',
  paste: 'M6.5 6 2.5 10l4 4M13.5 6l4 4-4 4M11.5 4.5l-3 11',
  open: 'M2.75 14.75v-9.5a1.25 1.25 0 0 1 1.25-1.25h3.9l2 2.25H16a1.25 1.25 0 0 1 1.25 1.25v7.25A1.25 1.25 0 0 1 16 16H4a1.25 1.25 0 0 1-1.25-1.25zM2.75 8.75h14.5',
}

/** What the canvas of a new, still empty page offers beside the AI panel: start by hand, or from HTML the user has. */
export function StartScreen({
  onBlank,
  onPasteHtml,
  onOpenFile,
}: {
  onBlank: () => void
  /** `text` is what ⌘V brought; without it the clipboard is read. Resolves `false` when there was no HTML */
  onPasteHtml: (text?: string) => Promise<boolean>
  onOpenFile: () => void
}) {
  const { t } = useI18n()
  const [nothingToPaste, setNothingToPaste] = useState(false)
  const root = useRef<HTMLDivElement>(null)
  const pasteRef = useRef(onPasteHtml)
  pasteRef.current = onPasteHtml
  const paste = useCallback(
    (text?: string) => void pasteRef.current(text).then((pasted) => setNothingToPaste(!pasted)),
    [],
  )

  // Undo brings the screen back over a page that may still hold the focus, where ⌘V would go unheard.
  // A field the user is typing in keeps it.
  useEffect(() => {
    const active = document.activeElement
    if (!active || active === document.body || active.tagName === 'IFRAME') root.current?.focus()
  }, [])

  useEffect(() => {
    const onPaste = (event: ClipboardEvent) => {
      const target = event.target instanceof Element ? event.target : null
      if (target?.closest('input, textarea, [contenteditable="true"]')) return
      event.preventDefault()
      paste(event.clipboardData?.getData('text/plain') ?? '')
    }
    document.addEventListener('paste', onPaste)
    return () => document.removeEventListener('paste', onPaste)
  }, [paste])

  const card = (kind: keyof typeof ICONS, name: string, hint: string, onClick: () => void) => (
    <button type="button" className="hx-start-card" onClick={onClick}>
      <span className="hx-start-icon">
        <svg width="20" height="20" viewBox="0 0 20 20" aria-hidden="true">
          <path d={ICONS[kind]} />
        </svg>
      </span>
      <span className="hx-start-name">{name}</span>
      <span className="hx-start-hint">{hint}</span>
    </button>
  )
  return (
    <div className="hx-start" ref={root} tabIndex={-1}>
      <div className="hx-start-body">
        <h1 className="hx-start-title">{t('startTitle')}</h1>
        <div className="hx-start-grid">
          {card('blank', t('startBlank'), t('startBlankHint'), onBlank)}
          {card('paste', t('startPasteHtml'), t('startPasteHtmlHint'), () => paste())}
          {card('open', t('startOpenFile'), t('startOpenFileHint'), onOpenFile)}
        </div>
        <p className="hx-start-note" role="status">
          {nothingToPaste && t('startPasteEmpty')}
        </p>
      </div>
    </div>
  )
}
