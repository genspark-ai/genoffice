import { useMemo, useState } from 'react'
import { useI18n, type StringKey } from '../i18n/locale'
import { useModalKeys } from './modal-keys'
import { SpinField, stepOnGrid } from '@genoffice/ui'
import { fontFamiliesFor } from '../font-list'
import { LengthInput } from './LengthInput'
import {
  DROP_CAP_DEFAULT_LINES,
  DROP_CAP_MAX_GAP,
  DROP_CAP_MAX_LINES,
  clampDropCapLines,
  dropCapGapOf,
  dropCapLinesOf,
} from '../editor/drop-cap'

export type DropCapPosition = 'none' | 'drop' | 'margin'
export interface DropCapValue {
  position: DropCapPosition
  lines: number
  /** distance from the text, twips */
  gap: number
}

/** the paragraph's dropCap attribute (JSON of type and lines) as the dialog shows it */
export function dropCapValueOf(attr: unknown): DropCapValue {
  const none: DropCapValue = { position: 'none', lines: DROP_CAP_DEFAULT_LINES, gap: 0 }
  if (typeof attr !== 'string') return none
  try {
    const parsed = JSON.parse(attr) as { type?: string; lines?: number }
    if (parsed.type !== 'drop' && parsed.type !== 'margin') return none
    return { position: parsed.type, lines: dropCapLinesOf(attr), gap: dropCapGapOf(attr) }
  } catch {
    return none
  }
}

const POSITIONS: Array<[DropCapPosition, StringKey]> = [
  ['none', 'ribbonDropCapNone'],
  ['drop', 'ribbonDropCapDropped'],
  ['margin', 'ribbonDropCapMargin'],
]

/** lines of text with the large first letter among them, beside them, or not there */
function DropCapArt({ position }: { position: DropCapPosition }) {
  const lines = {
    none: 'M10 6h36M10 13h36M10 20h36M10 27h36M10 34h36',
    drop: 'M28 6h18M28 13h18M28 20h18M10 27h36M10 34h36',
    margin: 'M22 6h30M22 13h30M22 20h30M22 27h30M22 34h30',
  }[position]
  const x = position === 'drop' ? 10 : 3
  return (
    <svg viewBox="0 0 56 40" aria-hidden="true">
      <path className="pg-tile-text" d={lines} />
      {position !== 'none' && (
        <path className="pg-tile-ink pg-tile-letter" d={`M${x} 21l7-16 7 16m-11.5-5.5h9`} />
      )}
    </svg>
  )
}

/** Word's Format > Drop Cap: where the first letter sits and how many lines it spans */
export function DropCapDialog({
  current,
  font,
  onApply,
  onClose,
}: {
  current: DropCapValue
  /** the font of the paragraph's first letter; '' when it cannot be told */
  font: string
  /** `font` is passed only when another was picked */
  onApply: (value: DropCapValue, font?: string) => void
  onClose: () => void
}) {
  const { t, lang } = useI18n()
  const keys = useModalKeys(onClose)
  const [position, setPosition] = useState(current.position)
  const [lines, setLines] = useState(String(current.lines))
  const [gap, setGap] = useState(current.gap)
  const [face, setFace] = useState(font)
  const fonts = useMemo(() => {
    const list = [...fontFamiliesFor(lang)]
    return font && !list.includes(font) ? [font, ...list] : list
  }, [lang, font])
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <form
        className="modal dlg fmt-dlg gs-form tco-dialog hlc-dialog dropcap-dialog"
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          onClose()
          onApply(
            { position, lines: clampDropCapLines(lines), gap },
            position !== 'none' && face && face !== font ? face : undefined,
          )
        }}
      >
        <h2>{t('ribbonDropCap')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel fmt-one">
            <section className="dlg-group">
              <h3 className="doc-dialog-caption">{t('ribbonDropCapPosition')}</h3>
              <div className="pg-tiles">
                {POSITIONS.map(([value, labelKey]) => (
                  <label key={value} className="pg-tile">
                    <input
                      type="radio"
                      name="dropcap"
                      checked={position === value}
                      onChange={() => setPosition(value)}
                    />
                    <span className="pg-tile-sample">
                      <DropCapArt position={value} />
                    </span>
                    <span className="pg-tile-name">{t(labelKey)}</span>
                  </label>
                ))}
              </div>
            </section>
            <section className="dlg-group">
              <h3 className="doc-dialog-caption">{t('ribbonGroupHfOptions')}</h3>
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{t('appFontTabFont')}</span>
                  <select
                    name="font"
                    value={face}
                    disabled={position === 'none'}
                    onChange={(e) => setFace(e.target.value)}
                  >
                    {!font && <option value="" />}
                    {fonts.map((f) => (
                      <option key={f} value={f}>
                        {f}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="dlg-field">
                  <span className="dlg-label">{t('ribbonDropCapLines')}</span>
                  <SpinField
                    disabled={position === 'none'}
                    onStep={(d) =>
                      setLines(
                        String(
                          stepOnGrid(clampDropCapLines(lines), d, {
                            step: 1,
                            min: 1,
                            max: DROP_CAP_MAX_LINES,
                          }),
                        ),
                      )
                    }
                  >
                    <input
                      type="number"
                      min={1}
                      max={DROP_CAP_MAX_LINES}
                      value={lines}
                      disabled={position === 'none'}
                      onChange={(e) => setLines(e.target.value)}
                    />
                  </SpinField>
                </label>
                <label className="dlg-field">
                  <span className="dlg-label">{t('ribbonDropCapDistance')}</span>
                  <SpinField disabled={position === 'none'}>
                    <LengthInput
                      value={gap}
                      max={DROP_CAP_MAX_GAP}
                      live
                      disabled={position === 'none'}
                      onCommit={(twips) => setGap(twips ?? 0)}
                    />
                  </SpinField>
                </label>
              </div>
            </section>
          </div>
        </div>
        <div className="modal-actions">
          <span />
          <div className="tco-actions-right">
            <button type="button" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary">
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}
