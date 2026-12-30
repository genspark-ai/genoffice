import { useEffect, useRef, useState } from 'react'
import type { ReactNode } from 'react'
import { withStepName } from '../commands/undo-names'
import type { Editor } from '@tiptap/core'
import type { Mark } from '@tiptap/pm/model'
import type { Selection, Transaction } from '@tiptap/pm/state'
import type { RunOpenType } from '@genoffice/docx-engine'
import {
  Dropdown,
  type DropdownOption,
  isSymbolFontFamily,
  SpinField,
  stepOnGrid,
} from '@genoffice/ui'
import { useI18n, type StringKey } from '../i18n/locale'
import { fontFamiliesFor, systemFamiliesBesidesCandidates } from '../font-list'
import { fontSizeLabel, fontSizeOptions, parseFontSize } from '../font-sizes'
import { useSystemFontFamilies } from '../system-fonts'
import { charScaleEm } from '../line-metrics'
import { cssFontFamily, wordKernsFace } from '../text-layout/font-rules'
import type { FontDefault } from '../design-default'
import {
  UNDERLINE_STYLES,
  declsToStyle,
  emphasisDecls,
  mergeOtfAttr,
  otfFeatureSettings,
  parseOtfAttr,
  underlineDecls,
} from '../editor/run-typography'
import { ColorDropdown } from './ColorDropdown'
import { useModalKeys } from './modal-keys'

/**
 * Word's Font dialog: the Font tab (faces, style, size, color, effects) and the
 * Advanced tab (character scale / spacing / position / kerning). Fields the user
 * never touches are left out of the applied attrs, so a mixed selection keeps
 * its per-run values.
 */

/** what one press of a field's arrows adds */
const SCALE_STEP = { step: 1, min: 1, max: 600 }
const BY_STEP = { step: 0.5, min: 0, max: Infinity }
const KERN_STEP = { step: 0.5, min: 0.5, max: Infinity }

const SCALE_PRESETS = [33, 50, 66, 80, 90, 100, 150, 200]

const FONT_STYLES: Array<{ key: string; nameKey: StringKey }> = [
  { key: 'regular', nameKey: 'appFontRegular' },
  { key: 'italic', nameKey: 'appFontItalic' },
  { key: 'bold', nameKey: 'appFontBold' },
  { key: 'boldItalic', nameKey: 'appFontBoldItalic' },
]

const UNDERLINE_NAMES: Record<(typeof UNDERLINE_STYLES)[number], StringKey> = {
  single: 'appUnderline',
  double: 'ribbonTcMarkDoubleUnderline',
  thick: 'appFontULThick',
  dotted: 'appFontULDotted',
  dash: 'appFontULDashed',
  dotDash: 'ribbonPenDotDash',
  dotDotDash: 'ribbonPenDotDotDash',
  wave: 'appFontULWavy',
}

const EMPHASIS_MARKS: Array<{ key: string; nameKey: StringKey }> = [
  { key: 'dot', nameKey: 'appFontEmDot' },
  { key: 'comma', nameKey: 'appFontEmComma' },
  { key: 'circle', nameKey: 'appFontEmCircle' },
  { key: 'underDot', nameKey: 'appFontEmUnderDot' },
]

const LIGATURES: Array<{ key: string; nameKey: StringKey }> = [
  { key: 'none', nameKey: 'ribbonNone' },
  { key: 'standard', nameKey: 'appFontLigStandard' },
  { key: 'standardContextual', nameKey: 'appFontLigStandardContextual' },
  { key: 'historicalDiscretional', nameKey: 'appFontLigHistorical' },
  { key: 'all', nameKey: 'appFontLigAll' },
]

const STYLISTIC_SET_COUNT = 20

type SpacingMode = 'normal' | 'expanded' | 'condensed'
type PositionMode = 'normal' | 'raised' | 'lowered'
type Tab = 'font' | 'advanced'

/** Advanced-tab state derived from a run's docTextStyle attrs (Word's dialog fields) */
export interface CharSpacingState {
  scalePct: number
  spacing: SpacingMode
  spacingPt: number
  position: PositionMode
  positionPt: number
  kern: boolean
  kernPt: number
}

export function charSpacingFromAttrs(
  attrs: Record<string, unknown>,
  fallbackSizePt: number,
): CharSpacingState {
  const twips = attrs.charSpacingTwips
  const spacingTwips = typeof twips === 'number' ? twips : 0
  const half = attrs.positionHalfPoints
  const positionHalf = typeof half === 'number' ? half : 0
  const kernHalf = attrs.kernHalfPoints
  const scale = attrs.charScalePct
  return {
    scalePct: typeof scale === 'number' && scale > 0 ? scale : 100,
    spacing: spacingTwips > 0 ? 'expanded' : spacingTwips < 0 ? 'condensed' : 'normal',
    spacingPt: spacingTwips ? Math.abs(spacingTwips) / 20 : 1,
    position: positionHalf > 0 ? 'raised' : positionHalf < 0 ? 'lowered' : 'normal',
    positionPt: positionHalf ? Math.abs(positionHalf) / 2 : 3,
    kern: typeof kernHalf === 'number' && kernHalf > 0,
    kernPt: typeof kernHalf === 'number' && kernHalf > 0 ? kernHalf / 2 : fallbackSizePt,
  }
}

/** docTextStyle attrs for the advanced fields the user touched */
export function charSpacingAttrs(
  state: CharSpacingState,
  touched: ReadonlySet<string>,
  prior: Record<string, unknown>,
  sizeHalfPoints: number,
  face: { font?: string; otf?: RunOpenType; bold?: boolean; italic?: boolean } = {},
): Record<string, unknown> {
  const out: Record<string, unknown> = {}
  if (touched.has('scale')) {
    const pct = Math.round(state.scalePct)
    out.charScalePct = pct > 0 && pct !== 100 ? pct : null
    // the display twins are recomputed per text node by setTextStyleWithScale
    out.charScaleX = null
    out.charScaleEm = null
  }
  if (touched.has('spacing')) {
    const twips = Math.round(state.spacingPt * 20)
    out.charSpacingTwips =
      state.spacing === 'normal' || !twips ? null : state.spacing === 'condensed' ? -twips : twips
  }
  if (touched.has('position')) {
    const half = Math.round(state.positionPt * 2)
    out.positionHalfPoints =
      state.position === 'normal' || !half ? null : state.position === 'lowered' ? -half : half
  }
  if (touched.has('kern')) {
    const half = state.kern ? Math.max(1, Math.round(state.kernPt * 2)) : null
    // an explicit 0 switches kerning off when the style asked for it
    const kernHalfPoints = half ?? (prior.kernHalfPoints != null ? 0 : null)
    out.kernHalfPoints = kernHalfPoints
    out.kern =
      wordKernsFace(
        kernHalfPoints ?? undefined,
        sizeHalfPoints,
        face.font,
        face.otf,
        face.bold,
        face.italic,
      ) ?? null
  }
  return out
}

/**
 * setMark('docTextStyle') for the dialog: merges `attrs` over each text node's
 * existing mark in every selection range (a table CellSelection is several) and,
 * when the scale changed, recomputes that node's w:w letter-spacing
 * approximation in the same step, so one undo reverts it all. `otf` goes over
 * each node's own OpenType features, key by key.
 */
export function setTextStyleWithScale(
  tr: Transaction,
  ranges: ReadonlyArray<{ from: number; to: number }>,
  attrs: Record<string, unknown>,
  otf?: RunOpenType,
): boolean {
  const type = tr.doc.type.schema.marks.docTextStyle
  if (ranges.every((r) => r.from === r.to)) {
    // same base as setMark: the pending stored marks, else the marks at the caret
    const base = (tr.storedMarks ?? tr.selection.$from.marks()).find((m) => m.type === type)
    const merged = { ...(base?.attrs ?? {}), ...attrs }
    if ('charScalePct' in attrs) {
      // text not typed yet: assume Latin glyph widths
      const pct = merged.charScalePct as number | null
      merged.charScaleEm = pct && pct !== 100 ? charScaleEm('x', pct) : null
    }
    if (otf) merged.otf = mergeOtfAttr(merged.otf, otf)
    tr.addStoredMark(type.create(merged))
    return true
  }
  for (const { from, to } of ranges) {
    tr.doc.nodesBetween(from, to, (node, pos) => {
      if (!node.isText || !node.text) return
      const merged = { ...(node.marks.find((m) => m.type === type)?.attrs ?? {}), ...attrs }
      if ('charScalePct' in attrs) {
        const pct = merged.charScalePct as number | null
        merged.charScaleEm = pct && pct !== 100 ? charScaleEm(node.text, pct, merged) : null
      }
      if (otf) merged.otf = mergeOtfAttr(merged.otf, otf)
      tr.addMark(Math.max(pos, from), Math.min(pos + node.nodeSize, to), type.create(merged))
    })
  }
  return true
}

/**
 * The dialog's underline fields over each text node's own underline. `line` is a
 * w:u value or 'none'; undefined leaves each node's line as it is, so a colour
 * alone recolours the underlined text and underlines nothing else.
 */
export function setUnderlineMark(
  tr: Transaction,
  ranges: ReadonlyArray<{ from: number; to: number }>,
  change: { line?: string; color?: string | null },
): boolean {
  const type = tr.doc.type.schema.marks.underline
  const next = (base: Mark | undefined): Mark | null | undefined => {
    if (change.line === 'none') return null
    if (change.line === undefined && !base) return undefined
    return type.create({
      line:
        change.line === undefined
          ? (base?.attrs.line ?? null)
          : change.line === 'single'
            ? null
            : change.line,
      color: change.color === undefined ? (base?.attrs.color ?? null) : change.color,
    })
  }
  if (ranges.every((r) => r.from === r.to)) {
    const mark = next((tr.storedMarks ?? tr.selection.$from.marks()).find((m) => m.type === type))
    if (mark === null) tr.removeStoredMark(type)
    else if (mark) tr.addStoredMark(mark)
    return true
  }
  for (const { from, to } of ranges) {
    tr.doc.nodesBetween(from, to, (node, pos) => {
      if (!node.isText) return
      const mark = next(node.marks.find((m) => m.type === type))
      const start = Math.max(pos, from)
      const end = Math.min(pos + node.nodeSize, to)
      if (mark === null) tr.removeMark(start, end, type)
      else if (mark) tr.addMark(start, end, mark)
    })
  }
  return true
}

/**
 * The Advanced tab's snap-to-grid box. Off writes the run's own w:snapToGrid
 * off; on is written only over text that is off the grid, as an explicit on,
 * because that text may be off through its character style.
 */
export function setRunSnapToGrid(
  tr: Transaction,
  ranges: ReadonlyArray<{ from: number; to: number }>,
  on: boolean,
): boolean {
  const type = tr.doc.type.schema.marks.docTextStyle
  const next = (base: Mark | undefined): Mark | undefined => {
    if (on && !base?.attrs.offGrid) return undefined
    return type.create({
      ...(base?.attrs ?? {}),
      offGrid: on ? null : true,
      snapToGridOwn: on,
    })
  }
  if (ranges.every((r) => r.from === r.to)) {
    const mark = next((tr.storedMarks ?? tr.selection.$from.marks()).find((m) => m.type === type))
    if (mark) tr.addStoredMark(mark)
    return true
  }
  for (const { from, to } of ranges) {
    tr.doc.nodesBetween(from, to, (node, pos) => {
      if (!node.isText) return
      const mark = next(node.marks.find((m) => m.type === type))
      if (mark) tr.addMark(Math.max(pos, from), Math.min(pos + node.nodeSize, to), mark)
    })
  }
  return true
}

/** the selection's ranges as plain positions (CellSelection = one per cell) */
export function selectionRanges(sel: Selection): Array<{ from: number; to: number }> {
  return sel.ranges.map((r) => ({ from: r.$from.pos, to: r.$to.pos }))
}

/** Font-tab values the dialog edits; `touched` keys: fontLatin, fontEastAsia, size, color, vertAlign */
export interface FontTabState {
  fontLatin: string
  fontEastAsia: string
  sizePt: number
  /** #RRGGBB; null is Automatic: the run has no colour of its own */
  colorHex: string | null
  vertAlign: string
}

/** docTextStyle attrs for the Font-tab fields the user touched */
export function fontTabAttrs(
  state: FontTabState,
  touched: ReadonlySet<string>,
): Record<string, unknown> {
  const out: Record<string, unknown> = {}
  // each picker writes only its own rFonts slot; empty means inherit
  if (touched.has('fontLatin')) out.fontAscii = state.fontLatin || null
  if (touched.has('fontEastAsia')) {
    out.font = state.fontEastAsia || null
    out.eastAsiaFont = state.fontEastAsia || null
    out.eaSlotEmpty = state.fontEastAsia ? false : null
  }
  if (touched.has('size')) out.sizeHalfPoints = Math.round(state.sizePt * 2)
  if (touched.has('color')) out.color = state.colorHex?.replace('#', '').toUpperCase() ?? null
  if (touched.has('vertAlign')) out.vertAlign = state.vertAlign || null
  return out
}

/** the colour Default… keeps: automatic and black are what a document has without one */
export function fontDefaultColor(colorHex: string): string | undefined {
  const hex = colorHex.replace('#', '').toUpperCase()
  return /^[0-9A-F]{6}$/.test(hex) && hex !== '000000' ? hex : undefined
}

/** Word's sample is the selected text on one line; a caret alone shows the letters */
export function fontSampleText(editor: Editor): string {
  const { from, to } = editor.state.selection
  return editor.state.doc
    .textBetween(from, Math.min(to, from + 200), ' ', ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 80)
}

export function FontDialog({
  editor,
  onDefault,
  onTextEffects,
  onClose,
}: {
  editor: Editor
  /** Default…: the dialog's font becomes what new blank documents start with */
  onDefault: (font: FontDefault) => void
  /** Text Effects, after what this dialog holds is applied */
  onTextEffects: () => void
  onClose: () => void
}) {
  const { t, lang } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const fontFamilies = fontFamiliesFor(lang)
  const sizeOptions = fontSizeOptions(lang)
  const { families: allSystemFontFamilies, load: loadSystemFonts } = useSystemFontFamilies()
  // the dialog opens from a click, so activation is still live here
  useEffect(() => loadSystemFonts(), [loadSystemFonts])
  // every candidate stays listed (the machine may genuinely lack some), so the
  // system section is the candidates-deduped remainder: no builtin is listed twice
  const systemFontFamilies = systemFamiliesBesidesCandidates(fontFamilies, allSystemFontFamilies)
  const textAttrs = editor.getAttributes('docTextStyle')
  const initialStyle = editor.isActive('bold')
    ? editor.isActive('italic')
      ? 'boldItalic'
      : 'bold'
    : editor.isActive('italic')
      ? 'italic'
      : 'regular'

  const [tab, setTab] = useState<Tab>('font')
  const [selected] = useState(() => fontSampleText(editor))
  const sampleText = selected || t('appFontPreviewSample')
  // a tab is at least as large as the one before it, so the dialog does not shrink under the pointer
  const panel = useRef<HTMLDivElement>(null)
  const [panelSize, setPanelSize] = useState<{ minWidth: number; minHeight: number }>()
  const pickTab = (next: Tab) => {
    const el = panel.current
    if (el) setPanelSize({ minWidth: el.offsetWidth, minHeight: el.offsetHeight })
    setTab(next)
  }
  const [fontEastAsia, setFontEastAsia] = useState((textAttrs.font as string | null) ?? '')
  const [fontLatin, setFontLatin] = useState((textAttrs.fontAscii as string | null) ?? '')
  const [size, setSize] = useState(
    textAttrs.sizeHalfPoints ? Number(textAttrs.sizeHalfPoints) / 2 : 11,
  )
  const [style, setStyle] = useState<string>(initialStyle)
  // null is Automatic
  const [color, setColor] = useState<string | null>(
    textAttrs.color && textAttrs.color !== 'auto' ? `#${textAttrs.color as string}` : null,
  )
  const underlineAttrs = editor.getAttributes('underline')
  const [underline, setUnderline] = useState<string>(
    editor.isActive('underline') ? ((underlineAttrs.line as string | null) ?? 'single') : 'none',
  )
  // null is Automatic: the line takes the text colour
  const [underlineColor, setUnderlineColor] = useState<string | null>(
    (underlineAttrs.color as string | null) ?? null,
  )
  const [em, setEm] = useState<string>(
    textAttrs.em && textAttrs.em !== 'none' ? String(textAttrs.em) : 'none',
  )
  const [otf, setOtf] = useState<RunOpenType>(() => parseOtfAttr(textAttrs.otf) ?? {})
  const [strike, setStrike] = useState(editor.isActive('strike'))
  const [vertAlign, setVertAlign] = useState<string>((textAttrs.vertAlign as string | null) ?? '')
  const [dstrike, setDstrike] = useState(textAttrs.dstrike === true)
  const [caps, setCaps] = useState<'all' | 'small' | ''>(
    textAttrs.caps === 'all' || textAttrs.caps === 'small' ? textAttrs.caps : '',
  )
  const [hidden, setHidden] = useState(textAttrs.vanish === true)
  const [snapToGrid, setSnapToGrid] = useState(textAttrs.offGrid !== true)
  const [adv, setAdv] = useState<CharSpacingState>(() => charSpacingFromAttrs(textAttrs, size))
  // only touched fields are written: the initial values are one run's snapshot,
  // and a mixed selection must keep every other run's own value
  const [touched, setTouched] = useState<ReadonlySet<string>>(() => new Set())
  const touch = (key: string) => setTouched((prev) => new Set(prev).add(key))
  const field =
    <T,>(key: string, set: (v: T) => void) =>
    (v: T) => {
      set(v)
      touch(key)
    }
  const setAdvField = <K extends keyof CharSpacingState>(
    group: string,
    key: K,
    value: CharSpacingState[K],
  ) => {
    setAdv((prev) => ({ ...prev, [key]: value }))
    touch(group)
  }

  const setOtfField = <K extends keyof RunOpenType>(key: K, value: RunOpenType[K]) => {
    setOtf((prev) => ({ ...prev, [key]: value }))
    touch(`otf.${key}`)
  }

  const apply = () => {
    if (!editor.isEditable) {
      onClose()
      return
    }
    const sizeHalfPoints = Math.round(size * 2)
    const effects: Record<string, unknown> = {}
    if (touched.has('dstrike')) effects.dstrike = dstrike ? true : textAttrs.dstrike ? false : null
    if (touched.has('caps')) effects.caps = caps || (textAttrs.caps ? 'none' : null)
    if (touched.has('hidden')) {
      effects.vanish = hidden ? true : textAttrs.vanish ? false : null
      effects.vanishOwn = hidden ? true : textAttrs.vanish ? false : null
    }
    if (touched.has('em')) effects.em = em
    const otfPatch: RunOpenType = {}
    if (touched.has('otf.ligatures')) otfPatch.ligatures = otf.ligatures ?? 'none'
    if (touched.has('otf.numSpacing')) otfPatch.numSpacing = otf.numSpacing ?? 'default'
    if (touched.has('otf.numForm')) otfPatch.numForm = otf.numForm ?? 'default'
    if (touched.has('otf.stylisticSets')) otfPatch.stylisticSets = otf.stylisticSets ?? []
    if (touched.has('otf.cntxtAlts')) otfPatch.cntxtAlts = otf.cntxtAlts ?? false
    const hasOtf = Object.keys(otfPatch).length > 0
    const styleAttrs: Record<string, unknown> = {
      ...fontTabAttrs(
        { fontLatin, fontEastAsia, sizePt: size, colorHex: color, vertAlign },
        touched,
      ),
      ...effects,
      ...charSpacingAttrs(adv, touched, textAttrs, sizeHalfPoints, {
        font: fontLatin || undefined,
        otf,
        bold: style === 'bold' || style === 'boldItalic',
        italic: style === 'italic' || style === 'boldItalic',
      }),
    }
    const ranges = selectionRanges(editor.state.selection)
    let chain = editor.chain().focus()
    if (Object.keys(styleAttrs).length > 0 || hasOtf)
      chain = chain.command(({ tr }) =>
        setTextStyleWithScale(tr, ranges, styleAttrs, hasOtf ? otfPatch : undefined),
      )
    if (touched.has('style')) {
      const wantBold = style === 'bold' || style === 'boldItalic'
      const wantItalic = style === 'italic' || style === 'boldItalic'
      chain = wantBold ? chain.setMark('bold') : chain.unsetMark('bold')
      chain = wantItalic ? chain.setMark('italic') : chain.unsetMark('italic')
    }
    if (touched.has('underline') || touched.has('underlineColor'))
      chain = chain.command(({ tr }) =>
        setUnderlineMark(tr, ranges, {
          line: touched.has('underline') ? underline : undefined,
          color: touched.has('underlineColor') ? underlineColor : undefined,
        }),
      )
    if (touched.has('strike')) chain = strike ? chain.setMark('strike') : chain.unsetMark('strike')
    if (touched.has('snapToGrid'))
      chain = chain.command(({ tr }) => setRunSnapToGrid(tr, ranges, snapToGrid))
    withStepName('font-dialog', () => chain.run())
    onClose()
  }

  // Word's Default… applies the dialog as OK does and keeps its font for new documents
  const keepAsDefault = () => {
    const keptColor =
      touched.has('color') || textAttrs.color ? fontDefaultColor(color ?? '') : undefined
    onDefault({
      ...(fontLatin ? { latin: fontLatin } : {}),
      ...(fontEastAsia ? { eastAsia: fontEastAsia } : {}),
      sizeHalfPoints: Math.round(size * 2),
      ...(style === 'bold' || style === 'boldItalic' ? { bold: true } : {}),
      ...(style === 'italic' || style === 'boldItalic' ? { italic: true } : {}),
      ...(keptColor ? { color: keptColor } : {}),
    })
    apply()
  }

  const row = (label: string, control: ReactNode, above = false) => (
    <label className={above ? 'dlg-field fmt-above' : 'dlg-field'}>
      <span className="dlg-label">{label}</span>
      {control}
    </label>
  )

  // not a <label>: the open palette holds labels and buttons of its own
  const colorField = (
    label: string,
    value: string | null,
    onPick: (hex: string | null) => void,
    options?: { autoLabel?: string; disabled?: boolean },
  ) => (
    <div className="dlg-field fmt-above">
      <span className="dlg-label">{label}</span>
      <ColorDropdown value={value} ariaLabel={label} onPick={onPick} {...options} />
    </div>
  )

  const fontPicker = (value: string, onPick: (v: string) => void, label: string) =>
    row(
      label,
      <Dropdown
        value={value}
        ariaLabel={label}
        options={[
          ...fontFamilies.map((f): DropdownOption => ({
            value: f,
            label: f,
            render: <span style={{ fontFamily: cssFontFamily(f) }}>{f}</span>,
          })),
          ...systemFontFamilies.map((f): DropdownOption => ({
            value: f,
            label: f,
            render: (
              // symbol fonts would render their own name as pictographs
              <span style={{ fontFamily: isSymbolFontFamily(f) ? undefined : cssFontFamily(f) }}>
                {f}
              </span>
            ),
          })),
          ...(value && !fontFamilies.includes(value) && !systemFontFamilies.includes(value)
            ? [{ value, label: value } as DropdownOption]
            : []),
        ]}
        onPick={onPick}
      />,
      true,
    )

  const check = (
    label: string,
    checked: boolean,
    onChange: (v: boolean) => void,
    disabled = false,
  ) => (
    <label className="font-check dlg-check">
      <input
        type="checkbox"
        checked={checked}
        disabled={disabled}
        onChange={(e) => onChange(e.target.checked)}
      />
      {label}
    </label>
  )

  const byInput = (value: number, onChange: (v: number) => void, disabled: boolean) => (
    <label className="font-by dlg-field">
      <span className="dlg-label">{t('appCharBy')}</span>
      <SpinField disabled={disabled} onStep={(d) => onChange(stepOnGrid(value, d, BY_STEP))}>
        <input
          type="number"
          step="0.5"
          min="0"
          value={value}
          disabled={disabled}
          onChange={(e) => onChange(Math.max(0, Number(e.target.value) || 0))}
        />
      </SpinField>
    </label>
  )

  const spacingPt =
    adv.spacing === 'normal' ? 0 : adv.spacingPt * (adv.spacing === 'condensed' ? -1 : 1)
  const scaleEm = adv.scalePct !== 100 ? charScaleEm(sampleText, adv.scalePct) : 0
  const positionPt =
    adv.position === 'normal' ? 0 : adv.positionPt * (adv.position === 'lowered' ? -1 : 1)
  const underlined = underline !== 'none'
  const underlineSample = (line: string) => (
    <span
      className="font-underline-sample"
      style={{ textDecorationLine: 'underline', ...declsToStyle(underlineDecls(line, null)) }}
    >
      {'\u00a0'.repeat(16)}
    </span>
  )
  const picker = <K extends string>(
    label: string,
    value: K,
    options: ReadonlyArray<DropdownOption<K>>,
    onPick: (v: K) => void,
    above = false,
  ) =>
    row(
      label,
      <Dropdown value={value} ariaLabel={label} options={options} onPick={onPick} />,
      above,
    )
  const ligatures = otf.ligatures ?? 'none'
  const stylisticSet = String(otf.stylisticSets?.[0] ?? 0)
  const decorations = [
    strike && dstrike ? 'line-through double' : strike || dstrike ? 'line-through' : '',
    hidden ? 'underline dotted' : '',
  ]
    .filter(Boolean)
    .join(' ')

  // Word's zh interface shows the Asian font first
  const asianFirst = lang.startsWith('zh')
  const latinFont = fontPicker(fontLatin, field('fontLatin', setFontLatin), t('ribbonFontLatin'))
  const asianFont = fontPicker(
    fontEastAsia,
    field('fontEastAsia', setFontEastAsia),
    t('ribbonFontEastAsia'),
  )
  const fontTab = (
    <>
      <section className="dlg-group">
        <div className="font-faces">
          {asianFirst ? asianFont : latinFont}
          {row(
            t('appFontStyleLabel'),
            <Dropdown
              value={style}
              ariaLabel={t('appFontStyleLabel')}
              options={FONT_STYLES.map((s) => ({ value: s.key, label: t(s.nameKey) }))}
              onPick={field('style', setStyle)}
            />,
            true,
          )}
          {row(
            t('appFontSizeLabel'),
            <Dropdown
              value={fontSizeLabel(size, lang)}
              ariaLabel={t('appFontSizeLabel')}
              options={[
                ...(sizeOptions.some((o) => o.name === fontSizeLabel(size, lang))
                  ? []
                  : [fontSizeLabel(size, lang)]),
                ...sizeOptions.map((o) => o.name),
              ].map((s) => ({ value: s, label: s }))}
              onPick={(v) => {
                const pt = parseFontSize(v, lang)
                if (pt !== null) field('size', setSize)(pt)
              }}
            />,
            true,
          )}
          {asianFirst ? latinFont : asianFont}
        </div>
      </section>
      <section className="font-colors">
        <h3>{t('appFontColorUnderline')}</h3>
        <div className="font-colors-row">
          {colorField(
            t('appFontColor'),
            color?.replace('#', '').toUpperCase() ?? null,
            (hex) => field('color', setColor)(hex && `#${hex}`),
            { autoLabel: t('ribbonAutomatic') },
          )}
          {picker(
            t('appFontUnderlineStyle'),
            underline,
            [
              { value: 'none', label: t('appParaSpecialNone') },
              ...UNDERLINE_STYLES.map((line) => ({
                value: line as string,
                label: t(UNDERLINE_NAMES[line]),
                render: underlineSample(line),
              })),
              // a line from the file the list does not offer stays what it is
              ...(underlined && !(UNDERLINE_STYLES as readonly string[]).includes(underline)
                ? [{ value: underline, label: underline, render: underlineSample(underline) }]
                : []),
            ],
            field('underline', setUnderline),
            true,
          )}
          {colorField(
            t('appFontUnderlineColor'),
            underlineColor,
            field('underlineColor', setUnderlineColor),
            { autoLabel: t('ribbonAutomatic'), disabled: !underlined },
          )}
          {picker(
            t('appFontEmphasisMark'),
            em,
            [
              { value: 'none', label: t('appParaSpecialNone') },
              ...EMPHASIS_MARKS.map((m) => ({ value: m.key, label: t(m.nameKey) })),
            ],
            field('em', setEm),
            true,
          )}
        </div>
      </section>
      <section className="dlg-group">
        <h3>{t('appFontEffects')}</h3>
        <div
          className="font-dialog-row font-effects dlg-check-list"
          aria-label={t('appFontEffects')}
        >
          {check(t('appStrikethrough'), strike, field('strike', setStrike))}
          {check(t('appDoubleStrikethrough'), dstrike, (v) => {
            setDstrike(v)
            touch('dstrike')
          })}
          {check(t('appSuperscript'), vertAlign === 'superscript', (v) =>
            field('vertAlign', setVertAlign)(v ? 'superscript' : ''),
          )}
          {check(t('appSubscript'), vertAlign === 'subscript', (v) =>
            field('vertAlign', setVertAlign)(v ? 'subscript' : ''),
          )}
          {check(t('appSmallCaps'), caps === 'small', (v) => {
            setCaps(v ? 'small' : '')
            touch('caps')
          })}
          {check(t('appAllCaps'), caps === 'all', (v) => {
            setCaps(v ? 'all' : '')
            touch('caps')
          })}
          {check(t('appHiddenText'), hidden, (v) => {
            setHidden(v)
            touch('hidden')
          })}
        </div>
      </section>
    </>
  )

  const setScale = (pct: number) =>
    setAdvField('scale', 'scalePct', Math.min(600, Math.max(1, pct || 100)))
  const setKernPt = (pt: number) => setAdvField('kern', 'kernPt', Math.max(0.5, pt || 0.5))

  const advancedTab = (
    <>
      <section className="dlg-group">
        <h3>{t('appParaAsianCharSpacing')}</h3>
        <div className="font-dialog-row dlg-grid">
          <label className="dlg-field">
            <span className="dlg-label">{t('appCharScale')}</span>
            <SpinField onStep={(d) => setScale(stepOnGrid(adv.scalePct, d, SCALE_STEP))}>
              <input
                type="number"
                list="font-scale-presets"
                min="1"
                max="600"
                value={adv.scalePct}
                onChange={(e) => setScale(Number(e.target.value))}
              />
            </SpinField>
            <datalist id="font-scale-presets">
              {SCALE_PRESETS.map((p) => (
                <option key={p} value={p} />
              ))}
            </datalist>
          </label>
        </div>
        <div className="font-dialog-row dlg-grid">
          {picker(
            t('appCharSpacing'),
            adv.spacing,
            [
              { value: 'normal', label: t('appCharSpacingNormal') },
              { value: 'expanded', label: t('appCharSpacingExpanded') },
              { value: 'condensed', label: t('appCharSpacingCondensed') },
            ],
            (v) => setAdvField('spacing', 'spacing', v),
          )}
          {byInput(
            adv.spacingPt,
            (v) => setAdvField('spacing', 'spacingPt', v),
            adv.spacing === 'normal',
          )}
          {picker(
            t('appCharPosition'),
            adv.position,
            [
              { value: 'normal', label: t('appCharSpacingNormal') },
              { value: 'raised', label: t('appCharPositionRaised') },
              { value: 'lowered', label: t('appCharPositionLowered') },
            ],
            (v) => setAdvField('position', 'position', v),
          )}
          {byInput(
            adv.positionPt,
            (v) => setAdvField('position', 'positionPt', v),
            adv.position === 'normal',
          )}
        </div>
        <div className="font-dialog-row font-kern">
          {check(t('appKerningFor'), adv.kern, (v) => setAdvField('kern', 'kern', v))}
          <SpinField
            disabled={!adv.kern}
            onStep={(d) => setKernPt(stepOnGrid(adv.kernPt, d, KERN_STEP))}
          >
            <input
              type="number"
              step="0.5"
              min="0.5"
              aria-label={t('appKerningFor')}
              value={adv.kernPt}
              disabled={!adv.kern}
              onChange={(e) => setKernPt(Number(e.target.value))}
            />
          </SpinField>
          <span>{t('appKerningPointsAbove')}</span>
        </div>
        <div className="dlg-check-list">
          {check(t('appFontSnapToGrid'), snapToGrid, field('snapToGrid', setSnapToGrid))}
        </div>
      </section>
      <section className="dlg-group">
        <h3 className="font-group">{t('appFontTypography')}</h3>
        <div className="font-dialog-row dlg-grid font-typography">
          {picker(
            t('appFontLigatures'),
            ligatures,
            [
              ...LIGATURES.map((l) => ({ value: l.key, label: t(l.nameKey) })),
              ...(LIGATURES.some((l) => l.key === ligatures)
                ? []
                : [{ value: ligatures, label: ligatures }]),
            ],
            (v) => setOtfField('ligatures', v),
          )}
          {picker(
            t('appFontNumSpacing'),
            otf.numSpacing ?? 'default',
            [
              { value: 'default', label: t('appFontDefaultValue') },
              { value: 'proportional', label: t('appFontNumProportional') },
              { value: 'tabular', label: t('appFontNumTabular') },
            ],
            (v) => setOtfField('numSpacing', v),
          )}
          {picker(
            t('appFontNumForms'),
            otf.numForm ?? 'default',
            [
              { value: 'default', label: t('appFontDefaultValue') },
              { value: 'lining', label: t('appFontNumLining') },
              { value: 'oldStyle', label: t('appFontNumOldStyle') },
            ],
            (v) => setOtfField('numForm', v),
          )}
          {picker(
            t('appFontStylisticSets'),
            stylisticSet,
            [
              { value: '0', label: t('appFontDefaultValue') },
              ...Array.from({ length: STYLISTIC_SET_COUNT }, (_, i) => ({
                value: String(i + 1),
                label: String(i + 1),
              })),
            ],
            (v) => setOtfField('stylisticSets', v === '0' ? [] : [Number(v)]),
          )}
        </div>
        <div className="dlg-check-list">
          {check(t('appFontContextualAlts'), otf.cntxtAlts === true, (v) =>
            setOtfField('cntxtAlts', v),
          )}
        </div>
      </section>
    </>
  )

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div
        className="modal dlg fmt-dlg font-dialog"
        role="dialog"
        aria-label={t('appFontDialogTitle')}
      >
        <h2>{t('appFontDialogTitle')}</h2>
        <div className="dlg-tabs" role="tablist">
          {(['font', 'advanced'] as Tab[]).map((k) => (
            <button
              key={k}
              type="button"
              role="tab"
              aria-selected={tab === k}
              className={tab === k ? 'active' : undefined}
              onClick={() => pickTab(k)}
            >
              {t(k === 'font' ? 'appFontTabFont' : 'appFontTabAdvanced')}
            </button>
          ))}
        </div>
        <div className="dlg-body" role="tabpanel">
          <div className="dlg-panel" ref={panel} style={panelSize}>
            {tab === 'font' ? fontTab : advancedTab}
          </div>
          <section className="font-preview-group">
            <h3>{t('ribbonPbPreview')}</h3>
            <div
              className="font-preview dlg-preview"
              style={{
                fontFamily:
                  [fontLatin, fontEastAsia]
                    .filter(Boolean)
                    .map((f) => cssFontFamily(f))
                    .join(', ') || undefined,
                fontSize: `${Math.min(size, 28)}pt`,
                fontWeight: style === 'bold' || style === 'boldItalic' ? 600 : 400,
                fontStyle: style === 'italic' || style === 'boldItalic' ? 'italic' : 'normal',
                color: color ?? undefined,
                textDecoration: decorations || undefined,
                textTransform: caps === 'all' ? 'uppercase' : undefined,
                fontVariantCaps: caps === 'small' ? 'small-caps' : undefined,
                opacity: hidden ? 0.5 : undefined,
                letterSpacing:
                  spacingPt || scaleEm ? `calc(${spacingPt}pt + ${scaleEm}em)` : undefined,
                fontKerning: touched.has('kern') ? (adv.kern ? 'normal' : 'none') : undefined,
                // as on the page, where ligatures and contextual forms are off until a run asks
                fontVariantLigatures: 'none',
                fontFeatureSettings: otfFeatureSettings(otf) ?? undefined,
              }}
            >
              <span
                style={{
                  verticalAlign: positionPt ? `${positionPt}pt` : undefined,
                  ...(underlined
                    ? {
                        textDecorationLine: 'underline',
                        ...declsToStyle(underlineDecls(underline, underlineColor)),
                      }
                    : {}),
                  ...declsToStyle(emphasisDecls(em)),
                }}
              >
                {sampleText}
              </span>
            </div>
          </section>
        </div>
        <div className="modal-actions">
          <button type="button" name="default" className="font-default-btn" onClick={keepAsDefault}>
            {t('ribbonDocDefault')}
          </button>
          <button
            type="button"
            name="text-effects"
            className="font-effects-btn"
            onClick={() => {
              apply()
              onTextEffects()
            }}
          >
            {t('ribbonTextEffects')}…
          </button>
          <button className="btn-ghost" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button className="btn-primary" onClick={apply}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
