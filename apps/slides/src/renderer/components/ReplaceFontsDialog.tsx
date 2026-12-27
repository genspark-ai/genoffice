/**
 * Replace Fonts: one font used in the deck swapped for another everywhere.
 * The dialog stays open after Replace, like PowerPoint's, with the list of
 * fonts in use read again.
 */
import { useEffect, useState } from 'react'
import { BUILTIN_FONT_FAMILIES, Dropdown, fieldLabel, partitionFontFamilies } from '@genoffice/ui'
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

  const picker = (
    label: string,
    value: string,
    fonts: readonly string[],
    onPick: (font: string) => void,
  ) => (
    <label className="dlg-field txt-above">
      <span className="dlg-label">{fieldLabel(label)}</span>
      <Dropdown
        value={value}
        ariaLabel={fieldLabel(label)}
        options={fonts.map((font) => ({ value: font, label: font }))}
        onPick={onPick}
      />
    </label>
  )

  return (
    <div className="modal-backdrop">
      <div className="modal dlg txt-dlg replace-fonts-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonReplaceFontTitle')}</h2>
        <div className="dlg-body">
          <div className="replace-fonts-fields">
            {picker(t('ribbonReplaceFontReplace'), from, used, setFrom)}
            {picker(t('ribbonReplaceFontWith'), target, choices, setTo)}
          </div>
        </div>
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
