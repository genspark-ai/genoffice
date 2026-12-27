import { useMemo, useState, type CSSProperties } from 'react'
import type { StyleInfo, StyleParaProps, StyleRunProps, StyleUpsert } from '@genoffice/docx-engine'
import { useI18n, type StringKey } from '../i18n/locale'
import { fontFamiliesFor } from '../font-list'
import { cssFontFamily } from '../text-layout/font-rules'
import { styleLabel, type StyleMap } from '../style-gallery'
import { ColorDropdown } from './ColorDropdown'
import { ParagraphPreview } from './DialogPreviews'
import { IconAlignCenter, IconAlignJustify, IconAlignLeft, IconAlignRight } from './icons'
import { isSubmitEnter, useModalKeys } from './modal-keys'
import { SpinField, stepOnGrid } from '@genoffice/ui'

type Align = NonNullable<StyleParaProps['align']>
const ALIGNS: Array<{ value: Align; labelKey: StringKey; Icon: typeof IconAlignLeft }> = [
  { value: 'left', labelKey: 'appAlignLeft', Icon: IconAlignLeft },
  { value: 'center', labelKey: 'appAlignCenter', Icon: IconAlignCenter },
  { value: 'right', labelKey: 'appAlignRight', Icon: IconAlignRight },
  { value: 'justify', labelKey: 'appAlignJustify', Icon: IconAlignJustify },
]
const LINE_SPACINGS = [1, 1.15, 1.5, 2, 2.5, 3]

/** the sample of a character style: none of the paragraph's own settings */
const NO_PARAGRAPH = { align: null, spaceBefore: null, spaceAfter: null, lineSpacing: null }

/** The formatting the dialog edits; `undefined` = the style does not set it */
export interface StyleFormValues {
  name: string
  type: 'paragraph' | 'character'
  basedOn: string | null
  font: string
  /** East Asian face (w:rFonts w:eastAsia); empty = the style does not set one */
  eastAsiaFont: string
  sizePt: number | null
  bold: boolean
  italic: boolean
  /** hex without '#'; empty = automatic */
  color: string
  align: Align | null
  spaceBeforePt: number | null
  spaceAfterPt: number | null
  lineSpacing: number | null
}

type Field = keyof StyleFormValues

const toPt = (twips: number | undefined): number | null =>
  twips === undefined ? null : Math.round((twips / 20) * 10) / 10

/** initial form state from a style's resolved display (modify) */
export function formValuesOf(info: StyleInfo): StyleFormValues {
  const d = info.display ?? {}
  return {
    name: info.name,
    type: info.type === 'character' ? 'character' : 'paragraph',
    basedOn: info.basedOn ?? null,
    font: d.fontAscii ?? d.font ?? '',
    eastAsiaFont: d.eastAsiaFont ?? '',
    sizePt: d.sizeHalfPoints !== undefined ? d.sizeHalfPoints / 2 : null,
    bold: !!d.bold,
    italic: !!d.italic,
    color: d.color && d.color !== 'auto' ? d.color.toUpperCase() : '',
    align: d.align && d.align !== 'distribute' ? d.align : null,
    spaceBeforePt: toPt(d.spaceBeforeTwips),
    spaceAfterPt: toPt(d.spaceAfterTwips),
    lineSpacing: d.lineSpacing ?? null,
  }
}

/** Word writes the id as the name without spaces; ids must stay ASCII and unique */
export function styleIdFor(name: string, taken: (id: string) => boolean): string {
  const base = name.replace(/[^A-Za-z0-9_-]/g, '') || 'Style'
  let id = base
  for (let n = 1; taken(id); n++) id = `${base}${n}`
  return id
}

/** the w:style patch for the fields the user changed (or every field for a new style) */
export function upsertFromForm(
  styleId: string,
  values: StyleFormValues,
  touched: ReadonlySet<Field> | 'all',
  creating: boolean,
): StyleUpsert {
  const has = (f: Field) => touched === 'all' || touched.has(f)
  const up: StyleUpsert = { styleId }
  if (creating) up.type = values.type
  if (has('name')) up.name = values.name.trim()
  if (has('basedOn')) up.basedOn = values.basedOn
  const rPr: StyleRunProps = {}
  if (has('font')) rPr.font = values.font.trim() || null
  if (has('eastAsiaFont')) rPr.eastAsiaFont = values.eastAsiaFont.trim() || null
  if (has('sizePt')) rPr.sizeHalfPoints = values.sizePt ? Math.round(values.sizePt * 2) : null
  if (has('bold')) rPr.bold = values.bold
  if (has('italic')) rPr.italic = values.italic
  if (has('color')) rPr.color = values.color || null
  if (Object.keys(rPr).length) up.rPr = rPr
  if (values.type === 'paragraph') {
    const pPr: StyleParaProps = {}
    if (has('align')) pPr.align = values.align
    if (has('spaceBeforePt'))
      pPr.spaceBeforeTwips =
        values.spaceBeforePt === null ? null : Math.round(values.spaceBeforePt * 20)
    if (has('spaceAfterPt'))
      pPr.spaceAfterTwips =
        values.spaceAfterPt === null ? null : Math.round(values.spaceAfterPt * 20)
    if (has('lineSpacing')) pPr.lineSpacing = values.lineSpacing
    if (Object.keys(pPr).length) up.pPr = pPr
  }
  return up
}

interface Props {
  /** null = new style */
  target: StyleInfo | null
  initial: StyleFormValues
  styles: StyleMap
  /** the paragraph at the caret, for the sample */
  sampleText?: string
  /** definitions queued for the save that the live map may not show yet */
  pending: Readonly<Record<string, StyleUpsert>>
  onSubmit: (up: StyleUpsert) => void
  onClose: () => void
}

/** Word's Modify Style / New Style dialog, reduced to the formatting the pane cards show */
export function StyleDialog({
  target,
  initial,
  styles,
  sampleText,
  pending,
  onSubmit,
  onClose,
}: Props) {
  const { t, lang } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const [values, setValues] = useState(initial)
  const [touched, setTouched] = useState<Set<Field>>(() => new Set())
  const set = <F extends Field>(f: F, v: StyleFormValues[F]) => {
    setValues((prev) => ({ ...prev, [f]: v }))
    setTouched((prev) => new Set(prev).add(f))
  }
  const creating = target === null
  const fontList = (picked: string) => {
    const list = [...fontFamiliesFor(lang)]
    if (picked && !list.includes(picked)) list.unshift(picked)
    return list
  }
  const fonts = useMemo(() => fontList(values.font), [lang, values.font])
  const eastAsiaFonts = useMemo(() => fontList(values.eastAsiaFont), [lang, values.eastAsiaFont])
  const bases = useMemo(
    () =>
      [...styles.values()].filter(
        (s) => s.type === values.type && !s.linkedCharShell && s.styleId !== target?.styleId,
      ),
    [styles, values.type, target],
  )
  const name = values.name.trim()
  const lower = name.toLowerCase()
  const nameTaken =
    !!name &&
    ([...styles.values()].some(
      (s) => s.styleId !== target?.styleId && s.name.toLowerCase() === lower,
    ) ||
      Object.values(pending).some(
        (up) =>
          !up.remove &&
          up.styleId !== target?.styleId &&
          (up.name ?? styles.get(up.styleId)?.name ?? up.styleId).toLowerCase() === lower,
      ))
  const canSubmit = !!name && !nameTaken
  const submit = () => {
    if (!canSubmit) return
    const id = creating
      ? styleIdFor(name, (candidate) => styles.has(candidate) || candidate in pending)
      : target.styleId
    onSubmit(upsertFromForm(id, values, creating ? 'all' : touched, creating))
  }
  const preview: CSSProperties = {
    fontFamily:
      [values.font, values.eastAsiaFont]
        .filter(Boolean)
        .map((f) => cssFontFamily(f))
        .join(', ') || undefined,
    fontWeight: values.bold ? 700 : 400,
    fontStyle: values.italic ? 'italic' : 'normal',
    color: values.color ? `#${values.color}` : undefined,
  }
  const num = (v: string): number | null => (v.trim() === '' ? null : Math.max(0, Number(v) || 0))

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div className="modal dlg fmt-dlg style-dialog">
        <h2>{t(creating ? 'ribbonStyleDialogNew' : 'ribbonStyleDialogModify')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel fmt-one">
            <div className="dlg-group">
              <h3>{t('ribbonPropertiesTitle')}</h3>
              <div className="font-dialog-row dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{t('ribbonStyleDialogName')}</span>
                  <input
                    value={values.name}
                    autoFocus
                    onChange={(e) => set('name', e.target.value)}
                    onKeyDown={(e) => isSubmitEnter(e) && submit()}
                  />
                </label>
                {nameTaken && (
                  <div className="style-dialog-error">{t('ribbonStyleDialogNameTaken')}</div>
                )}
                <label className="dlg-field">
                  <span className="dlg-label">{t('ribbonStyleDialogType')}</span>
                  <select
                    value={values.type}
                    disabled={!creating}
                    onChange={(e) => {
                      set('type', e.target.value as StyleFormValues['type'])
                      set('basedOn', null)
                    }}
                  >
                    <option value="paragraph">{t('ribbonStyleTypeParagraph')}</option>
                    <option value="character">{t('ribbonStyleTypeCharacter')}</option>
                  </select>
                </label>
                <label className="dlg-field">
                  <span className="dlg-label">{t('ribbonStyleDialogBasedOn')}</span>
                  <select
                    value={values.basedOn ?? ''}
                    onChange={(e) => set('basedOn', e.target.value || null)}
                  >
                    <option value="">{t('ribbonStyleDialogNoBase')}</option>
                    {bases.map((s) => (
                      <option key={s.styleId} value={s.styleId}>
                        {styleLabel(s, t)}
                      </option>
                    ))}
                  </select>
                </label>
              </div>
            </div>
            <div className="dlg-group">
              <h3>{t('ribbonTcFormatting')}</h3>
              <div className="style-format-font">
                <label className="dlg-field fmt-above">
                  <span className="dlg-label">{t('ribbonFontLatin')}</span>
                  <select value={values.font} onChange={(e) => set('font', e.target.value)}>
                    <option value="">{'\u2014'}</option>
                    {fonts.map((f) => (
                      <option key={f} value={f}>
                        {f}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="dlg-field fmt-above">
                  <span className="dlg-label">{t('appFontSizeLabel')}</span>
                  <SpinField
                    onStep={(d) =>
                      set(
                        'sizePt',
                        stepOnGrid(values.sizePt ?? 1, d, { step: 0.5, min: 1, max: 1638 }),
                      )
                    }
                  >
                    <input
                      type="number"
                      min={1}
                      max={1638}
                      step={0.5}
                      value={values.sizePt ?? ''}
                      onChange={(e) => set('sizePt', num(e.target.value))}
                    />
                  </SpinField>
                </label>
                <div className="style-toggles">
                  <label
                    className="style-toggle style-toggle-bold"
                    data-glyph="B"
                    title={t('appFontBold')}
                  >
                    <input
                      type="checkbox"
                      aria-label={t('appFontBold')}
                      checked={values.bold}
                      onChange={(e) => set('bold', e.target.checked)}
                    />
                    <span>{t('appFontBold')}</span>
                  </label>
                  <label
                    className="style-toggle style-toggle-italic"
                    data-glyph="I"
                    title={t('appFontItalic')}
                  >
                    <input
                      type="checkbox"
                      aria-label={t('appFontItalic')}
                      checked={values.italic}
                      onChange={(e) => set('italic', e.target.checked)}
                    />
                    <span>{t('appFontItalic')}</span>
                  </label>
                </div>
                <div className="dlg-field fmt-above">
                  <span className="dlg-label">{t('appFontColor')}</span>
                  <ColorDropdown
                    value={values.color || null}
                    autoLabel={t('ribbonAutomatic')}
                    ariaLabel={t('appFontColor')}
                    onPick={(hex) => set('color', hex ?? '')}
                  />
                </div>
                <label className="dlg-field fmt-above">
                  <span className="dlg-label">{t('ribbonFontEastAsia')}</span>
                  <select
                    value={values.eastAsiaFont}
                    onChange={(e) => set('eastAsiaFont', e.target.value)}
                  >
                    <option value="">{'\u2014'}</option>
                    {eastAsiaFonts.map((f) => (
                      <option key={f} value={f}>
                        {f}
                      </option>
                    ))}
                  </select>
                </label>
              </div>
              {values.type === 'paragraph' && (
                <div className="style-format-para">
                  <div className="style-toggles" role="group" aria-label={t('appAlignment')}>
                    {ALIGNS.map(({ value, labelKey, Icon }) => (
                      <button
                        key={value}
                        type="button"
                        className="style-toggle"
                        aria-label={t(labelKey)}
                        aria-pressed={values.align === value}
                        title={t(labelKey)}
                        // pressed again, the style sets no alignment of its own
                        onClick={() => set('align', values.align === value ? null : value)}
                      >
                        <Icon size={16} />
                      </button>
                    ))}
                  </div>
                  <label className="dlg-field fmt-above">
                    <span className="dlg-label">{t('appLineSpacingLabel')}</span>
                    <select
                      value={values.lineSpacing ?? ''}
                      onChange={(e) =>
                        set('lineSpacing', e.target.value === '' ? null : Number(e.target.value))
                      }
                    >
                      <option value="">{'\u2014'}</option>
                      {LINE_SPACINGS.map((v) => (
                        <option key={v} value={v}>
                          {v}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="dlg-field fmt-above">
                    <span className="dlg-label">{t('appSpaceBefore')}</span>
                    <SpinField
                      onStep={(d) =>
                        set(
                          'spaceBeforePt',
                          stepOnGrid(values.spaceBeforePt ?? 0, d, { step: 1, min: 0, max: 1584 }),
                        )
                      }
                    >
                      <input
                        type="number"
                        min={0}
                        step={1}
                        value={values.spaceBeforePt ?? ''}
                        onChange={(e) => set('spaceBeforePt', num(e.target.value))}
                      />
                    </SpinField>
                  </label>
                  <label className="dlg-field fmt-above">
                    <span className="dlg-label">{t('appSpaceAfter')}</span>
                    <SpinField
                      onStep={(d) =>
                        set(
                          'spaceAfterPt',
                          stepOnGrid(values.spaceAfterPt ?? 0, d, { step: 1, min: 0, max: 1584 }),
                        )
                      }
                    >
                      <input
                        type="number"
                        min={0}
                        step={1}
                        value={values.spaceAfterPt ?? ''}
                        onChange={(e) => set('spaceAfterPt', num(e.target.value))}
                      />
                    </SpinField>
                  </label>
                </div>
              )}
            </div>
          </div>
          <ParagraphPreview
            className="style-dialog-preview"
            text={sampleText}
            look={preview}
            alone={values.type === 'character'}
            sample={
              values.type === 'character'
                ? { ...NO_PARAGRAPH, sizePt: values.sizePt }
                : {
                    sizePt: values.sizePt,
                    align: values.align,
                    spaceBefore: values.spaceBeforePt,
                    spaceAfter: values.spaceAfterPt,
                    lineSpacing: values.lineSpacing,
                  }
            }
          />
        </div>
        <div className="modal-actions">
          <button className="btn-ghost" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button className="btn-primary" disabled={!canSubmit} onClick={submit}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
