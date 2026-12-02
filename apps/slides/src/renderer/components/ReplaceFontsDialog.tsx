/**
 * Replace Fonts: one font used in the deck swapped for another everywhere.
 * The dialog stays open after Replace, like PowerPoint's, with the list of
 * fonts in use read again.
 */
import { useEffect, useState } from 'react'
import { BUILTIN_FONT_FAMILIES, partitionFontFamilies } from '@genoffice/ui'
import { useModalDialog } from './modal-dialog'
import { useI18n } from '../i18n/locale'
import { useSystemFontFamilies } from '../system-fonts'

export function ReplaceFontsDialog({
  onReplace,
  onClose,
}: {
  /** resolves to whether the deck changed */
  onReplace: (from: string, to: string) => Promise<boolean>
  onClose: () => void
}) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const { families, load } = useSystemFontFamilies()
  const [used, setUsed] = useState<string[]>([])
  const [from, setFrom] = useState('')
  const [to, setTo] = useState('')
  const [busy, setBusy] = useState(false)

  const refresh = () =>
    window.slidesApi.listReplaceableFonts().then((fonts) => {
      setUsed(fonts)
      setFrom((current) => (fonts.includes(current) ? current : (fonts[0] ?? '')))
    })
  useEffect(() => {
    load()
    void refresh()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  // the ribbon's own font list: the built-in families the machine has, then the rest it reports
  const { builtin, system } = partitionFontFamilies(BUILTIN_FONT_FAMILIES, families)
  const choices = [...builtin, ...system].filter((family) => family !== from)
  const target = choices.includes(to) ? to : (choices[0] ?? '')
  const replace = async () => {
    if (!from || !target) return
    setBusy(true)
    try {
      if (await onReplace(from, target)) await refresh()
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal" {...dialogProps} onClick={(e) => e.stopPropagation()}>
        <h2 id={titleId}>{t('ribbonReplaceFontTitle')}</h2>
        <label>
          {t('ribbonReplaceFontReplace')}
          <select value={from} onChange={(e) => setFrom(e.target.value)}>
            {used.map((font) => (
              <option key={font} value={font}>
                {font}
              </option>
            ))}
          </select>
        </label>
        <label>
          {t('ribbonReplaceFontWith')}
          <select value={target} onChange={(e) => setTo(e.target.value)}>
            {choices.map((font) => (
              <option key={font} value={font}>
                {font}
              </option>
            ))}
          </select>
        </label>
        <div className="modal-actions">
          <button onClick={onClose}>{t('paneCsdClose')}</button>
          <button className="primary" disabled={busy || !from || !target} onClick={replace}>
            {t('paneFrReplace')}
          </button>
        </div>
      </div>
    </div>
  )
}
