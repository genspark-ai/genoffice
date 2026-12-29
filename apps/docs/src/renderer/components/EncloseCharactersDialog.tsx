import { useState } from 'react'
import { ENCLOSURES, type EncloseStyle } from '@genoffice/docx-engine'
import { ENCLOSE_MAX, encloseMarkClass } from '../editor/eq-layout'
import { useI18n, type StringKey } from '../i18n/locale'
import { useModalKeys } from './modal-keys'

const STYLES: Array<{ style: EncloseStyle; labelKey: StringKey }> = [
  { style: 'none', labelKey: 'ribbonNone' },
  { style: 'shrink', labelKey: 'ribbonEcShrink' },
  { style: 'enlarge', labelKey: 'ribbonEcEnlarge' },
]

// the characters Word lists under the text field: A, a, !, 1, 21, one, formal one, seal
const CHARACTERS = ['A', 'a', '!', '1', '21', '\u4e00', '\u58f9', '\u5370']

/** Word's Format > Asian Layout > Enclose Characters: a character inside a circle, square, triangle or diamond */
export function EncloseCharactersDialog({
  text,
  enclosure,
  style,
  onApply,
  onClose,
}: {
  text: string
  /** the enclosure and style it already has; null for plain text */
  enclosure: string | null
  style: EncloseStyle | null
  /** null takes the enclosure off (Word's style None) */
  onApply: (
    layout: { text: string; enclosure: string; style: Exclude<EncloseStyle, 'none'> } | null,
  ) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  const [chars, setChars] = useState(text)
  const [mark, setMark] = useState(enclosure ?? ENCLOSURES[0])
  const [fit, setFit] = useState<EncloseStyle>(style ?? 'shrink')
  const ready = chars.trim() !== ''
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <form
        className="modal dlg fmt-dlg gs-form tco-dialog hlc-dialog eq-layout-dialog enclose-dialog"
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          if (!ready) return
          onClose()
          onApply(fit === 'none' ? null : { text: chars, enclosure: mark, style: fit })
        }}
      >
        <h2>{t('ribbonEncloseCharacters')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel fmt-one">
            <fieldset className="eq-layout-choices">
              <legend>{t('ribbonPbStyle')}</legend>
              {STYLES.map((item) => (
                <button
                  key={item.style}
                  type="button"
                  role="radio"
                  aria-checked={fit === item.style}
                  className={`eq-layout-choice${fit === item.style ? ' active' : ''}`}
                  onClick={() => setFit(item.style)}
                >
                  <span className="eq-layout-sample">
                    {item.style === 'none' ? (
                      chars || ' '
                    ) : (
                      <span
                        className={`doc-enclose-chars doc-enclose-${item.style}${Array.from(chars).length > 1 ? ' doc-enclose-two' : ''}`}
                      >
                        <span className={`doc-enclose-mark ${encloseMarkClass(mark)}`}>{mark}</span>
                        <span className="doc-enclose-text">{chars}</span>
                      </span>
                    )}
                  </span>
                  <span className="eq-layout-name">{t(item.labelKey)}</span>
                </button>
              ))}
            </fieldset>
            <fieldset className="enclose-columns">
              <legend>{t('ribbonEcEnclosure')}</legend>
              <div className="enclose-column">
                <label>
                  {t('ribbonEcText')}
                  <input
                    type="text"
                    className="dlg-input"
                    value={chars}
                    autoFocus
                    spellCheck={false}
                    onChange={(e) =>
                      setChars(Array.from(e.target.value).slice(0, ENCLOSE_MAX).join(''))
                    }
                  />
                </label>
                <div
                  className="enclose-list dlg-list"
                  role="listbox"
                  aria-label={t('ribbonEcText')}
                >
                  {CHARACTERS.map((item) => (
                    <button
                      key={item}
                      type="button"
                      role="option"
                      aria-selected={chars === item}
                      className={chars === item ? 'active' : ''}
                      onClick={() => setChars(item)}
                    >
                      {item}
                    </button>
                  ))}
                </div>
              </div>
              <div className="enclose-column">
                <span>{t('ribbonEcEnclosure')}</span>
                <div
                  className="enclose-list dlg-list"
                  role="listbox"
                  aria-label={t('ribbonEcEnclosure')}
                >
                  {ENCLOSURES.map((symbol) => (
                    <button
                      key={symbol}
                      type="button"
                      role="option"
                      aria-selected={mark === symbol}
                      aria-label={symbol}
                      className={`eq-layout-mark${mark === symbol ? ' active' : ''}`}
                      onClick={() => setMark(symbol)}
                    >
                      <span className="doc-enclose-chars">
                        <span className={`doc-enclose-mark ${encloseMarkClass(symbol)}`}>
                          {symbol}
                        </span>
                      </span>
                    </button>
                  ))}
                </div>
              </div>
            </fieldset>
          </div>
        </div>
        <div className="modal-actions">
          <div className="tco-actions-right">
            <button type="button" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary" disabled={!ready}>
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}
