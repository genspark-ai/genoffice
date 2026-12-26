import { useRef, useState } from 'react'
import type { ReactNode } from 'react'
import { withStepName } from '../commands/undo-names'
import type { Editor } from '@tiptap/core'
import type { StyleInfo, StyleParaProps } from '@genoffice/docx-engine'
import { Dropdown, SpinField, stepOnGrid } from '@genoffice/ui'
import { useI18n, type StringKey } from '../i18n/locale'
import { setParaAttrs, activeParaAttrs } from './ribbon-tabs'
import {
  effectiveBidi,
  isRtlUiLang,
  setParagraphDirection,
  setSelectionAlign,
} from '../editor/direction'
import { effectiveSizeHalfPoints, selectedFonts } from '../editor/text-style-resolve'
import { textHasCjk } from '../line-metrics'
import { cssRunFontFamily } from '../text-layout/font-rules'
import { runUiOps } from '../ai/ops'
import { collapsedByDefaultAt, setCollapsedByDefault } from '../editor/heading-collapse'
import { useModalKeys } from './modal-keys'
import { LengthInput } from './LengthInput'
import { sampleTextOf } from './dialog-preview'
import { ParagraphPreview } from './DialogPreviews'
import { useMeasurement } from '../use-measurement'
import {
  pickByUnit,
  pickSpecial,
  specialFromFirstLine,
  specialIndentAttrs,
  type SpecialByUnit,
  type SpecialIndent,
} from './paragraph-special-indent'
import { ParagraphAsianTab, type TypographyOptions } from './ParagraphAsianTab'
import { asianTypographyAttrs, asianTypographyFromAttrs } from './paragraph-asian-typography'
import {
  lineSpacingAttrs,
  lineSpacingFromAttrs,
  pickLineSpacing,
  type LineSpacingChoice,
  type LineSpacingState,
} from './paragraph-line-spacing'
import { paragraphDefaultProps, paragraphNewDocProps } from './paragraph-default-props'
import { ParagraphDefaultScope, type ParagraphDefaultScopeChoice } from './ParagraphDefaultScope'

const PT_PER_TWIP = 1 / 20

type AlignValue = 'left' | 'center' | 'right' | 'justify'

/** visual alignment values; setSelectionAlign resolves them per paragraph direction */
const ALIGN_OPTIONS: Array<{ key: AlignValue; nameKey: StringKey }> = [
  { key: 'left', nameKey: 'appAlignLeft' },
  { key: 'center', nameKey: 'appAlignCenter' },
  { key: 'right', nameKey: 'appAlignRight' },
  { key: 'justify', nameKey: 'appAlignJustify' },
]

const LINE_SPACING_CHOICES: Array<{ key: LineSpacingChoice; nameKey: StringKey }> = [
  { key: 'single', nameKey: 'appLineSingle' },
  { key: 'oneHalf', nameKey: 'appLine15' },
  { key: 'double', nameKey: 'appLineDouble' },
  { key: 'atLeast', nameKey: 'appLineAtLeast' },
  { key: 'exact', nameKey: 'appLineExactly' },
  { key: 'multiple', nameKey: 'appLineMultiple' },
]

const SPECIAL_OPTIONS: Array<{ key: SpecialIndent; nameKey: StringKey }> = [
  { key: 'none', nameKey: 'appParaSpecialNone' },
  { key: 'firstLine', nameKey: 'appParaSpecialFirstLine' },
  { key: 'hanging', nameKey: 'appParaSpecialHanging' },
]

/** Letter width: the indent bound when no section is known */
const DEFAULT_PAGE_WIDTH = 12240

type Tab = 'indents' | 'breaks' | 'asian'
const TAB_LABELS: Record<Tab, StringKey> = {
  indents: 'appParaTabIndents',
  breaks: 'appParaTabBreaks',
  asian: 'appParaTabAsian',
}

/** what one press of a field's arrows adds, as in Word */
const SPACE_STEP = { step: 6, min: 0, max: 400 }
const LINE_PT_STEP = { step: 0.5, min: 1, max: 1584 }
const LINE_MULTIPLE_STEP = { step: 0.5, min: 0.06, max: 132 }
const BY_CHARS_STEP = { step: 0.5, min: 0, max: 100 }

const FLAG_KEYS = ['widowControl', 'keepNext', 'keepLines', 'suppressLineNumbers'] as const
type FlagKey = (typeof FLAG_KEYS)[number]
type StyleFlagKey =
  FlagKey | 'pageBreakBefore' | 'contextualSpacing' | 'suppressAutoHyphens' | 'adjustRightInd'
const STYLE_FLAG_KEYS = [
  ...FLAG_KEYS,
  'pageBreakBefore',
  'contextualSpacing',
  'suppressAutoHyphens',
  'adjustRightInd',
] as const
/** flags the style chain is not read for: the checkbox shows the paragraph's own value */
type OwnFlagKey = 'mirrorIndents' | 'snapToGrid'

/** Word shows the effective value: direct pPr, else the style chain, else the Word default */
function resolvedFlag(
  attrs: Record<string, unknown>,
  key: StyleFlagKey,
  style: StyleInfo | undefined,
): boolean {
  const direct = attrs[key]
  if (typeof direct === 'boolean' && (key !== 'pageBreakBefore' || direct)) return direct
  const fromStyle = style?.display?.[key]
  if (typeof fromStyle === 'boolean') return fromStyle
  return key === 'widowControl' || key === 'adjustRightInd'
}

/** outline level shown for the paragraph at the caret (0 = body text); a style-bound
 *  heading level and a list item are displayed but not editable here, like Word */
function outlineLevelOf(editor: Editor): { level: number; editable: boolean } {
  if (editor.isActive('docListItem')) return { level: 0, editable: false }
  if (!editor.isActive('docHeading')) return { level: 0, editable: true }
  const a = editor.getAttributes('docHeading')
  const level = Math.min(Math.max(Number(a.level) || 1, 1), 9)
  return { level, editable: a.outlineOnly === true }
}

/** East Asian text at the selection: the Special By field then opens in Word's
 *  character unit, whose default pick is two characters (issue #1892) */
function selectionHasCjkText(editor: Editor): boolean {
  const { from, to, empty } = editor.state.selection
  const text = empty
    ? (editor.state.doc.resolve(from).parent.textContent ?? '')
    : editor.state.doc.textBetween(from, to, ' ', ' ')
  return textHasCjk(text.slice(0, 4000))
}

export function ParagraphDialog({
  editor,
  onClose,
  styles,
  pageWidth = DEFAULT_PAGE_WIDTH,
  typography,
  onTabs,
  onSetDefault,
}: {
  editor: Editor
  onClose: () => void
  /** the document's typography setting behind Asian Typography > Options… */
  typography?: TypographyOptions
  /** ParsedDoc.styles: resolves the style-inherited state of the checkboxes */
  styles?: Map<string, StyleInfo>
  /** twips; Word lets indents go negative down to the page width */
  pageWidth?: number
  /** Tabs…: the dialog has already applied and closed */
  onTabs?: () => void
  /** Set As Default: what this document's default paragraph style takes from the
   *  dialog, and what new blank documents keep (the same, with the direction);
   *  null when the default is for this document only */
  onSetDefault?: (pPr: StyleParaProps, newDocs: StyleParaProps | null) => void
}) {
  const { t, lang } = useI18n()
  const measure = useMeasurement()
  const [askingScope, setAskingScope] = useState(false)
  const defaultButton = useRef<HTMLButtonElement>(null)
  const leaveScope = () => {
    setAskingScope(false)
    defaultButton.current?.focus()
  }
  // Escape with the focus on neither dialog still only leaves the question
  const modalKeys = useModalKeys(askingScope ? leaveScope : onClose)
  const attrs = activeParaAttrs(editor)
  const [sampled] = useState(() => {
    const { fontLatin, fontEastAsia } = selectedFonts(editor, styles)
    return {
      text: sampleTextOf(editor),
      sizePt: (effectiveSizeHalfPoints(editor, styles) ?? 22) / 2,
      look:
        fontLatin || fontEastAsia
          ? { fontFamily: cssRunFontFamily(fontLatin, fontEastAsia) }
          : undefined,
    }
  })
  const [tab, setTab] = useState<Tab>('indents')
  // the first tab is the largest: the others keep its size, so the dialog stays in place
  const panel = useRef<HTMLDivElement>(null)
  const [panelSize, setPanelSize] = useState<{ minWidth: number; minHeight: number }>()
  const pickTab = (next: Tab) => {
    const el = panel.current
    if (tab === 'indents' && el)
      setPanelSize({ minWidth: el.offsetWidth, minHeight: el.offsetHeight })
    setTab(next)
  }
  const paraStyle =
    (typeof attrs.styleId === 'string' && styles?.get(attrs.styleId)) ||
    (styles && [...styles.values()].find((s) => s.type === 'paragraph' && s.isDefault)) ||
    undefined
  const initFlags = () => {
    const out = {} as Record<StyleFlagKey | OwnFlagKey, boolean>
    for (const k of STYLE_FLAG_KEYS) out[k] = resolvedFlag(attrs, k, paraStyle)
    out.mirrorIndents = attrs.mirrorIndents === true
    out.snapToGrid = attrs.snapToGrid !== false
    return out
  }
  const [flags, setFlags] = useState(initFlags)
  const [initialFlags] = useState(flags)
  const initOutline = outlineLevelOf(editor)
  const [outline, setOutline] = useState(initOutline.level)
  const [initCollapsed] = useState(() => collapsedByDefaultAt(editor))
  const [collapsed, setCollapsed] = useState(initCollapsed.checked)
  // Word offers it to paragraphs with an outline level only
  const canCollapse = initOutline.editable ? outline > 0 : initCollapsed.enabled
  const initRtl = effectiveBidi(attrs)
  const [rtl, setRtl] = useState(initRtl)
  // Word offers the direction where right-to-left text is in use, as the ribbon does
  const showDirection = isRtlUiLang(lang) || initRtl
  // unset align means "start": visually left in LTR, right in RTL (same as the ribbon)
  const [initAlign] = useState<AlignValue>(
    (attrs.align as AlignValue | null) ?? (initRtl ? 'right' : 'left'),
  )
  const [align, setAlign] = useState(initAlign)
  // left / right trade places with the direction, so the start or end side holds
  const pickDirection = (next: boolean) => {
    if (next === rtl) return
    setRtl(next)
    setAlign((a) => (a === 'left' ? 'right' : a === 'right' ? 'left' : a))
  }
  const [line, setLine] = useState<LineSpacingState>(() => lineSpacingFromAttrs(attrs))
  const twipsToPt = (v: unknown) => Math.round((Number(v) || 0) * PT_PER_TWIP)
  const [indentLeft, setIndentLeft] = useState(Number(attrs.indentLeft) || 0)
  const [indentRight, setIndentRight] = useState(Number(attrs.indentRight) || 0)
  const [special, setSpecial] = useState(() => {
    const s = specialFromFirstLine(attrs.indentFirstLine, attrs.indentFirstLineChars)
    // a paragraph with no special indent yet opens the By field in character
    // units on East Asian text, so the default pick is Word's two characters
    if (s.special === 'none' && selectionHasCjkText(editor)) return { ...s, unit: 'chars' as const }
    return s
  })
  const [spaceBefore, setSpaceBefore] = useState(twipsToPt(attrs.spaceBefore))
  const [spaceAfter, setSpaceAfter] = useState(twipsToPt(attrs.spaceAfter))
  const [asian, setAsian] = useState(() => asianTypographyFromAttrs(attrs))
  const [initialAsian] = useState(asian)

  const spaceTwips = (pt: number) => Math.round(pt / PT_PER_TWIP)
  // the character-unit By resolves its twips twin against the effective font
  // size at the selection (w:firstLineChars semantics: the first run's size)
  const specialAttrs = () =>
    specialIndentAttrs(special, (effectiveSizeHalfPoints(editor, styles) ?? 20) * 10)

  const apply = () => withStepName('paragraph-dialog', applyNow)
  const applyNow = () => {
    if (!editor.isEditable) return
    const ptToTwips = (pt: number) => (pt > 0 ? spaceTwips(pt) : null)
    const spacing = lineSpacingAttrs(line)
    if (rtl !== initRtl) setParagraphDirection(editor, rtl ? 'rtl' : 'ltr')
    // align goes through setSelectionAlign so each paragraph resolves the
    // visual value against its own direction (null = start side)
    setSelectionAlign(editor, align)
    // only touched checkboxes become direct pPr: an untouched one keeps showing the style through
    const changed: Record<string, unknown> = {}
    for (const k of STYLE_FLAG_KEYS) if (flags[k] !== initialFlags[k]) changed[k] = flags[k]
    if (flags.mirrorIndents !== initialFlags.mirrorIndents)
      changed.mirrorIndents = flags.mirrorIndents ? true : null
    if (flags.snapToGrid !== initialFlags.snapToGrid)
      changed.snapToGrid = flags.snapToGrid ? null : false
    setParaAttrs(editor, {
      ...spacing,
      indentLeft: indentLeft !== 0 ? indentLeft : null,
      indentRight: indentRight !== 0 ? indentRight : null,
      ...specialAttrs(),
      spaceBefore: ptToTwips(spaceBefore),
      spaceAfter: ptToTwips(spaceAfter),
      ...changed,
      ...asianTypographyAttrs(asian, initialAsian),
    })
    if (initOutline.editable && outline !== initOutline.level)
      runUiOps(editor, [{ op: 'setOutlineLevel', target: { scope: 'selection' }, level: outline }])
    if (canCollapse && collapsed !== initCollapsed.checked) setCollapsedByDefault(editor, collapsed)
  }

  /** the paragraph's own formatting and what the dialog changed; the rest of the style stays */
  const defaultInput = () => ({
    attrs,
    align,
    line: lineSpacingAttrs(line),
    indentLeft,
    indentRight,
    firstLine: specialAttrs().indentFirstLine,
    spaceBefore: spaceTwips(spaceBefore),
    spaceAfter: spaceTwips(spaceAfter),
    flags,
    initialFlags,
    rtl,
  })

  const setDefault = (scope: ParagraphDefaultScopeChoice) => {
    const input = defaultInput()
    const pPr = paragraphDefaultProps(input)
    const newDocs =
      scope === 'newDocuments' ? paragraphNewDocProps({ ...input, initialAlign: initAlign }) : null
    apply()
    onClose()
    onSetDefault?.(pPr, newDocs)
  }

  const check = (key: StyleFlagKey | OwnFlagKey, label: string) => (
    <label className="dlg-check">
      <input
        type="checkbox"
        name={key}
        checked={flags[key]}
        onChange={(e) => setFlags((f) => ({ ...f, [key]: e.target.checked }))}
      />
      {label}
    </label>
  )

  const field = (label: string, control: ReactNode) => (
    <label className="dlg-field">
      <span className="dlg-label">{label}</span>
      {control}
    </label>
  )

  const indentInput = (label: string, value: number, set: (v: number) => void) =>
    field(
      label,
      <SpinField>
        <LengthInput
          value={value}
          min={-pageWidth}
          max={pageWidth}
          ariaLabel={label}
          live
          onCommit={(twips) => set(twips ?? 0)}
        />
      </SpinField>,
    )

  const numInput = (label: string, value: number, set: (v: number) => void) =>
    field(
      label,
      <SpinField unit="pt" onStep={(d) => set(stepOnGrid(value, d, SPACE_STEP))}>
        <input
          type="number"
          min={SPACE_STEP.min}
          max={SPACE_STEP.max}
          aria-label={label}
          value={value}
          onChange={(e) => set(Math.max(0, Number(e.target.value) || 0))}
        />
      </SpinField>,
    )

  const lineValueInput = () => {
    const label = t('appLineValue')
    if (line.choice === 'exact' || line.choice === 'atLeast')
      return field(
        label,
        <SpinField
          unit="pt"
          onStep={(d) => setLine({ ...line, pt: stepOnGrid(line.pt, d, LINE_PT_STEP) })}
        >
          <input
            type="number"
            min={LINE_PT_STEP.min}
            max={LINE_PT_STEP.max}
            step={LINE_PT_STEP.step}
            aria-label={label}
            value={line.pt}
            onChange={(e) => setLine({ ...line, pt: Math.max(0, Number(e.target.value) || 0) })}
          />
        </SpinField>,
      )
    const off = line.choice !== 'multiple'
    return field(
      label,
      <SpinField
        disabled={off}
        onStep={(d) =>
          setLine({ ...line, multiple: stepOnGrid(line.multiple, d, LINE_MULTIPLE_STEP) })
        }
      >
        <input
          type="number"
          min={LINE_MULTIPLE_STEP.min}
          max={LINE_MULTIPLE_STEP.max}
          step={0.01}
          aria-label={label}
          disabled={off}
          value={off ? '' : line.multiple}
          onChange={(e) =>
            setLine({
              ...line,
              multiple: Math.round(Math.max(0.06, Number(e.target.value) || 1) * 100) / 100,
            })
          }
        />
      </SpinField>,
    )
  }

  const byInput = () => {
    const label = t('appParaBy')
    const off = special.special === 'none'
    const setChars = (chars: number) =>
      setSpecial((p) => ({ ...p, by: Math.round(Math.min(100, Math.max(0, chars)) * 100) }))
    return field(
      label,
      <span className="dlg-by">
        {special.unit === 'chars' ? (
          <SpinField
            disabled={off}
            onStep={(d) => setChars(stepOnGrid(special.by / 100, d, BY_CHARS_STEP))}
          >
            <input
              type="number"
              min={0.01}
              max={BY_CHARS_STEP.max}
              step={BY_CHARS_STEP.step}
              disabled={off}
              aria-label={label}
              value={special.by / 100}
              onChange={(e) => setChars(Number(e.target.value) || 0)}
            />
          </SpinField>
        ) : (
          <SpinField disabled={off}>
            <LengthInput
              value={off ? null : special.by}
              min={0}
              max={pageWidth}
              disabled={off}
              ariaLabel={label}
              live
              onCommit={(twips) => setSpecial((prev) => ({ ...prev, by: twips ?? 0 }))}
            />
          </SpinField>
        )}
        <Dropdown
          value={special.unit === 'chars' ? 'chars' : 'cm'}
          ariaLabel={t('appParaUnitChars')}
          disabled={special.special !== 'firstLine'}
          options={[
            // the absolute length, in the app-wide unit (an inch mark alone reads poorly)
            { value: 'cm', label: measure.unit === 'in' ? 'in' : measure.suffix },
            { value: 'chars', label: t('appParaUnitChars') },
          ]}
          onPick={(u) => setSpecial((prev) => pickByUnit(prev, u as SpecialByUnit))}
        />
      </span>,
    )
  }

  const indentsTab = () => (
    <>
      <section className="dlg-group">
        <h3>{t('ribbonPropGeneral')}</h3>
        <div className="dlg-grid">
          {field(
            t('appAlignment'),
            <Dropdown
              value={align}
              ariaLabel={t('appAlignment')}
              options={ALIGN_OPTIONS.map((o) => ({ value: o.key, label: t(o.nameKey) }))}
              onPick={setAlign}
            />,
          )}
          {field(
            t('appParaOutlineLevel'),
            <Dropdown
              value={String(outline)}
              ariaLabel={t('appParaOutlineLevel')}
              disabled={!initOutline.editable}
              options={[
                { value: '0', label: t('appParaOutlineBody') },
                ...Array.from({ length: 9 }, (_, i) => ({
                  value: String(i + 1),
                  label: t('appParaOutlineLevelN', { n: i + 1 }),
                })),
              ]}
              onPick={(v) => setOutline(Number(v))}
            />,
          )}
          <label className="dlg-check dlg-beside">
            <input
              type="checkbox"
              name="collapsed"
              disabled={!canCollapse}
              checked={canCollapse && collapsed}
              onChange={(e) => setCollapsed(e.target.checked)}
            />
            {t('appParaCollapsedByDefault')}
          </label>
          {showDirection &&
            field(
              t('ribbonDocDirection'),
              <Dropdown
                value={rtl ? 'rtl' : 'ltr'}
                ariaLabel={t('ribbonDocDirection')}
                options={[
                  { value: 'rtl', label: t('appDirRtl') },
                  { value: 'ltr', label: t('appDirLtr') },
                ]}
                onPick={(v) => pickDirection(v === 'rtl')}
              />,
            )}
        </div>
      </section>
      <section className="dlg-group">
        <h3>{t('appParaGroupIndentation')}</h3>
        <div className="dlg-grid para-pairs">
          {indentInput(
            t(flags.mirrorIndents ? 'ribbonMarginInside' : 'appIndentLeft'),
            indentLeft,
            setIndentLeft,
          )}
          {indentInput(
            t(flags.mirrorIndents ? 'ribbonMarginOutside' : 'appIndentRight'),
            indentRight,
            setIndentRight,
          )}
          {field(
            t('appParaSpecial'),
            <Dropdown
              value={special.special}
              ariaLabel={t('appParaSpecial')}
              options={SPECIAL_OPTIONS.map((o) => ({ value: o.key, label: t(o.nameKey) }))}
              onPick={(kind) => setSpecial((prev) => pickSpecial(prev, kind))}
            />,
          )}
          {byInput()}
        </div>
        <div className="dlg-check-list">
          {check('mirrorIndents', t('appParaMirrorIndents'))}
          {check('adjustRightInd', t('appParaAdjustRightInd'))}
        </div>
      </section>
      <section className="dlg-group">
        <h3>{t('appParaGroupSpacing')}</h3>
        <div className="dlg-grid para-pairs">
          {numInput(t('appParaBefore'), spaceBefore, setSpaceBefore)}
          {numInput(t('appParaAfter'), spaceAfter, setSpaceAfter)}
          {field(
            t('appLineSpacingLabel'),
            <Dropdown
              value={line.choice}
              ariaLabel={t('appLineSpacingLabel')}
              options={LINE_SPACING_CHOICES.map((c) => ({ value: c.key, label: t(c.nameKey) }))}
              onPick={(choice) => setLine((prev) => pickLineSpacing(prev, choice))}
            />,
          )}
          {lineValueInput()}
        </div>
        <div className="dlg-check-list">
          {check('contextualSpacing', t('appParaNoSpaceSameStyle'))}
          {check('snapToGrid', t('appParaSnapToGrid'))}
        </div>
      </section>
    </>
  )

  const breaksTab = () => (
    <>
      <section className="dlg-group">
        <h3>{t('appParaGroupPagination')}</h3>
        <div className="dlg-check-list">
          {check('widowControl', t('appParaWidowControl'))}
          {check('keepNext', t('appParaKeepWithNext'))}
          {check('keepLines', t('appParaKeepLines'))}
          {check('pageBreakBefore', t('appParaPageBreakBefore'))}
        </div>
      </section>
      <section className="dlg-group">
        <h3>{t('appParaGroupExceptions')}</h3>
        <div className="dlg-check-list">
          {check('suppressLineNumbers', t('appParaSuppressLineNumbers'))}
          {check('suppressAutoHyphens', t('appParaDontHyphenate'))}
        </div>
      </section>
    </>
  )

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div className="modal dlg para-dialog" role="dialog" aria-label={t('appParagraph')}>
        <h2>{t('appParagraph')}</h2>
        <div className="dlg-tabs" role="tablist">
          {(['indents', 'breaks', 'asian'] as const).map((k) => (
            <button
              key={k}
              type="button"
              role="tab"
              aria-selected={tab === k}
              className={tab === k ? 'active' : ''}
              onClick={() => pickTab(k)}
            >
              {t(TAB_LABELS[k])}
            </button>
          ))}
        </div>
        <div className="dlg-body">
          <div
            className="dlg-panel para-panel"
            ref={panel}
            style={tab === 'indents' ? undefined : panelSize}
          >
            {tab === 'asian' ? (
              <ParagraphAsianTab state={asian} onChange={setAsian} typography={typography} />
            ) : tab === 'breaks' ? (
              breaksTab()
            ) : (
              indentsTab()
            )}
          </div>
          <ParagraphPreview
            text={sampled.text}
            look={sampled.look}
            sample={{
              sizePt: sampled.sizePt,
              align,
              rtl,
              indentLeft,
              indentRight,
              firstLine: specialAttrs().indentFirstLine ?? 0,
              spaceBefore,
              spaceAfter,
              ...lineSpacingAttrs(line),
              pageWidth,
            }}
          />
        </div>
        <div className="modal-actions">
          {onTabs && (
            <button
              className="btn-ghost"
              onClick={() => {
                apply()
                onClose()
                onTabs()
              }}
            >
              {t('ribbonTabsTitle')}…
            </button>
          )}
          {onSetDefault && (
            <button
              className="btn-ghost"
              ref={defaultButton}
              disabled={!editor.isEditable}
              onClick={() => setAskingScope(true)}
            >
              {t('ribbonSetAsDefault')}
            </button>
          )}
          <span className="dlg-actions-gap" />
          <button className="btn-ghost" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button
            className="btn-primary"
            onClick={() => {
              apply()
              onClose()
            }}
          >
            {t('appOk')}
          </button>
        </div>
      </div>
      {askingScope && <ParagraphDefaultScope onPick={setDefault} onCancel={leaveScope} />}
    </div>
  )
}
