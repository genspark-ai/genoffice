import { useEffect, useRef, useState } from 'react'

import { dialogTitle, Dropdown, fieldLabel, NumberSpin } from '@genoffice/ui'

import { DialogColorDropdown } from './DialogColorDropdown'
import { draftFromSelection, formatCellsCommands, type FormatCellsDraft } from './format-cells'
import { useI18n, type StringKey } from './i18n/locale'
import {
  clampDecimals,
  categoryPatch,
  currencySymbols,
  datePatterns,
  FRACTION_PATTERNS,
  NEGATIVE_STYLES,
  NUMFMT_CATEGORIES,
  numfmtOptionsOf,
  numfmtPattern,
  numfmtPreview,
  previewSerial,
  sampleValue,
  TIME_PATTERNS,
  type NumfmtCategory,
  type NumfmtOptions,
} from './numfmt-dialog'

import { borderPresetOf, type FormatSummary } from './format-summary'
import { PickColumn } from './PickColumn'
import { fontFamilyGroups, useSystemFontFamilies } from './system-fonts'
import { useModalDialog } from './modal-dialog'
import { TriStateCheck } from './TriStateCheck'

/// Excel's Format Cells dialog (⌘1), scoped to what the save pipeline can
/// persist today: number format, alignment, font, border, fill, and
/// protection flags. It opens prefilled with the selection's current format
/// and emits the same command strings the ribbon uses — but only for
/// settings the user actually changed.

const TABS = ['Number', 'Alignment', 'Font', 'Border', 'Fill', 'Protection'] as const
type Tab = (typeof TABS)[number]

const TAB_LABELS: Record<Tab, StringKey> = {
  Number: 'dlgFcTabNumber',
  Alignment: 'dlgFcTabAlignment',
  Font: 'dlgFcTabFont',
  Border: 'dlgFcTabBorder',
  Fill: 'dlgFcTabFill',
  Protection: 'dlgFcTabProtection',
}

// Excel's Horizontal list, in its order; Fill is left out (nothing paints it).
const H_ALIGNMENTS = [
  'general',
  'left',
  'center',
  'right',
  'justify',
  'centerContinuous',
  'distributed',
] as const
const V_ALIGNMENTS = ['top', 'middle', 'bottom'] as const
const H_ALIGN_LABELS: Record<(typeof H_ALIGNMENTS)[number], StringKey> = {
  general: 'dlgFcNumGeneral',
  left: 'dlgFcAlignLeft',
  center: 'dlgFcAlignCenter',
  right: 'dlgFcAlignRight',
  justify: 'dlgFcAlignJustify',
  centerContinuous: 'dlgFcAlignCenterAcross',
  distributed: 'dlgFcAlignDistributed',
}
const V_ALIGN_LABELS: Record<(typeof V_ALIGNMENTS)[number], StringKey> = {
  top: 'dlgFcAlignTop',
  middle: 'dlgFcAlignMiddle',
  bottom: 'dlgFcAlignBottom',
}
const ROTATIONS: { readonly labelKey: StringKey; readonly value: string }[] = [
  { labelKey: 'dlgFcRotNone', value: '0' },
  { labelKey: 'dlgFcRotCcw', value: '45' },
  { labelKey: 'dlgFcRotCw', value: '-45' },
  { labelKey: 'dlgFcRotUp', value: '90' },
  { labelKey: 'dlgFcRotDown', value: '-90' },
  { labelKey: 'dlgFcRotVertical', value: 'vertical' },
]

const NUMFMT_CATEGORY_LABELS: Record<NumfmtCategory, StringKey> = {
  general: 'dlgFcNumGeneral',
  number: 'dlgFcNumNumber',
  currency: 'dlgFcNumCurrency',
  accounting: 'appNumFmtAccounting',
  date: 'dlgFcNumDate',
  time: 'dlgFcNumTime',
  percentage: 'dlgFcNumPercent',
  fraction: 'appNumFmtFraction',
  scientific: 'dlgFcNumScientific',
  text: 'dlgFcNumText',
  custom: 'dlgFcNumCustomName',
}

const FRACTION_LABELS: readonly StringKey[] = [
  'dlgFcFracD1',
  'dlgFcFracD2',
  'dlgFcFracD3',
  'dlgFcFracHalf',
  'dlgFcFracQuarter',
  'dlgFcFracEighth',
  'dlgFcFracSixteenth',
  'dlgFcFracTenth',
]

const DECIMAL_CATEGORIES: readonly NumfmtCategory[] = [
  'number',
  'currency',
  'accounting',
  'percentage',
  'scientific',
]

const FONT_SIZES = ['9', '10', '11', '12', '14', '16', '18', '22', '26']
const FONT_STYLES: {
  readonly value: string
  readonly labelKey: StringKey
  readonly bold: 'on' | 'off'
  readonly italic: 'on' | 'off'
}[] = [
  { value: 'regular', labelKey: 'dlgFcRegular', bold: 'off', italic: 'off' },
  { value: 'italic', labelKey: 'dlgFcItalic', bold: 'off', italic: 'on' },
  { value: 'bold', labelKey: 'dlgFcBold', bold: 'on', italic: 'off' },
  { value: 'boldItalic', labelKey: 'dlgFcBoldItalic', bold: 'on', italic: 'on' },
]
/// OOXML ST_BorderStyle names offered by the line-style picker; the
/// journal maps them 1:1 to Univer BorderStyleTypes and back to the file.
const BORDER_LINE_STYLES: { readonly labelKey: StringKey; readonly value: string }[] = [
  { labelKey: 'dlgFcStyleThin', value: 'thin' },
  { labelKey: 'dlgFcStyleMedium', value: 'medium' },
  { labelKey: 'dlgFcStyleThick', value: 'thick' },
  { labelKey: 'dlgFcStyleDouble', value: 'double' },
  { labelKey: 'dlgFcStyleHair', value: 'hair' },
  { labelKey: 'dlgFcStyleDashed', value: 'dashed' },
  { labelKey: 'dlgFcStyleDotted', value: 'dotted' },
]

type BorderEdge = 'top' | 'bottom' | 'left' | 'right' | 'middle' | 'center'

/// The lines of a two by two range each border command draws.
const BORDER_EDGES: Record<string, readonly BorderEdge[]> = {
  none: [],
  outer: ['top', 'bottom', 'left', 'right'],
  all: ['top', 'bottom', 'left', 'right', 'middle', 'center'],
  'thick-outer': ['top', 'bottom', 'left', 'right'],
  top: ['top'],
  bottom: ['bottom'],
  left: ['left'],
  right: ['right'],
}

const ALL_EDGES: readonly BorderEdge[] = ['top', 'bottom', 'left', 'right', 'middle', 'center']

const BORDER_PRESETS: { readonly labelKey: StringKey; readonly value: string }[] = [
  { labelKey: 'dlgFcBorderNone', value: 'none' },
  { labelKey: 'dlgFcBorderOutline', value: 'outer' },
  { labelKey: 'dlgFcBorderAll', value: 'all' },
  { labelKey: 'dlgFcBorderThickOutline', value: 'thick-outer' },
]
const BORDER_SIDES: { readonly labelKey: StringKey; readonly value: string }[] = [
  { labelKey: 'dlgFcBorderTop', value: 'top' },
  { labelKey: 'dlgFcBorderLeft', value: 'left' },
  { labelKey: 'dlgFcBorderRight', value: 'right' },
  { labelKey: 'dlgFcBorderBottom', value: 'bottom' },
]

const LINE_WIDTHS: Record<string, number> = {
  medium: 2,
  thick: 3,
  mediumDashed: 2,
  mediumDashDot: 2,
  mediumDashDotDot: 2,
  slantDashDot: 2,
}
const LINE_DASHES: Record<string, string> = {
  hair: '1 1',
  dashed: '6 3',
  dotted: '2 2',
  mediumDashed: '8 4',
  dashDot: '6 3 2 3',
  mediumDashDot: '8 3 3 3',
  slantDashDot: '8 3 3 3',
  dashDotDot: '6 3 2 3 2 3',
  mediumDashDotDot: '8 3 3 3 3 3',
}

type LineEnds = Record<'x1' | 'y1' | 'x2' | 'y2', number | string>

/// One line in an OOXML border style; a double one is two thin lines.
function BorderLine({
  style,
  color,
  ends,
}: {
  readonly style: string
  readonly color: string
  readonly ends: LineEnds
}): React.JSX.Element {
  const line = (
    <line
      {...ends}
      stroke={color}
      strokeWidth={LINE_WIDTHS[style] ?? 1}
      strokeDasharray={LINE_DASHES[style]}
    />
  )
  if (style !== 'double') return line
  const across = ends.y1 === ends.y2 ? [0, 1.5] : [1.5, 0]
  return (
    <>
      <g transform={`translate(${-across[0]!} ${-across[1]!})`}>{line}</g>
      <g transform={`translate(${across[0]!} ${across[1]!})`}>{line}</g>
    </>
  )
}

function edgeEnds(edge: BorderEdge, x: number, y: number, w: number, h: number): LineEnds {
  switch (edge) {
    case 'top':
      return { x1: x, y1: y, x2: x + w, y2: y }
    case 'middle':
      return { x1: x, y1: y + h / 2, x2: x + w, y2: y + h / 2 }
    case 'bottom':
      return { x1: x, y1: y + h, x2: x + w, y2: y + h }
    case 'left':
      return { x1: x, y1: y, x2: x, y2: y + h }
    case 'center':
      return { x1: x + w / 2, y1: y, x2: x + w / 2, y2: y + h }
    case 'right':
      return { x1: x + w, y1: y, x2: x + w, y2: y + h }
  }
}

/// The picture on a border button: the lines it draws over a dotted cell grid.
function BorderGlyph({ value }: { readonly value: string }): React.JSX.Element {
  const drawn = BORDER_EDGES[value] ?? []
  return (
    <svg width="20" height="20" viewBox="0 0 20 20" aria-hidden="true">
      <g opacity="0.4">
        {BORDER_EDGES.all!.map((edge) => (
          <BorderLine
            key={edge}
            style="dotted"
            color="currentColor"
            ends={edgeEnds(edge, 2, 2, 16, 16)}
          />
        ))}
      </g>
      {drawn.map((edge) => (
        <BorderLine
          key={edge}
          style={value === 'thick-outer' ? 'thick' : 'medium'}
          color="currentColor"
          ends={edgeEnds(edge, 2, 2, 16, 16)}
        />
      ))}
    </svg>
  )
}

const FONT_PREVIEW_TEXT = 'AaBbCcYyZz'

export function FormatCellsDialog({
  readFormat,
  anchorValue,
  onCommand,
  onClose,
}: {
  /// What the selected cells have in common; read once, when the dialog opens.
  readonly readFormat: () => FormatSummary | null
  /// Value of the selection's top-left cell, for the number-format preview.
  readonly anchorValue: number | string | null
  readonly onCommand: (command: string) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t, lang } = useI18n()
  const [tab, setTab] = useState<Tab>('Number')
  const body = useRef<HTMLDivElement>(null)
  const pickTab = (next: Tab): void => {
    setTab(next)
    if (body.current) body.current.scrollTop = 0
  }
  // The selection format at open time is the change baseline; the live echo
  // must not move it while the dialog is up.
  const [format] = useState(readFormat)
  const [initial] = useState(() => draftFromSelection(format))
  const [draft, setDraft] = useState(initial)
  const set = <K extends keyof FormatCellsDraft>(key: K, value: FormatCellsDraft[K]): void =>
    setDraft((previous) => ({ ...previous, [key]: value }))
  const patch = (changes: Partial<FormatCellsDraft>): void =>
    setDraft((previous) => ({ ...previous, ...changes }))

  const [numOptions, setNumOptions] = useState<NumfmtOptions>(() =>
    numfmtOptionsOf(initial.pattern),
  )
  const updateNumfmt = (change: Partial<NumfmtOptions>): void => {
    const next = { ...numOptions, ...change }
    setNumOptions(next)
    set('pattern', numfmtPattern(next))
  }
  // Freeze the preview inputs at open time so the sample doesn't tick.
  const previewBase = useRef({ anchor: anchorValue, serial: previewSerial() })
  const sample = sampleValue(
    numOptions.category,
    previewBase.current.anchor,
    previewBase.current.serial,
  )
  const negativeSample = -Math.abs(typeof sample === 'number' ? sample : 1234.56)

  const { families: systemFontFamilies, load: loadSystemFonts } = useSystemFontFamilies()
  // the dialog opens from a click, so activation is still live here
  useEffect(() => loadSystemFonts(), [loadSystemFonts])
  const fontGroups = fontFamilyGroups(lang, systemFontFamilies, draft.family)
  const sizeOptions =
    !draft.size || FONT_SIZES.includes(draft.size)
      ? FONT_SIZES
      : [...FONT_SIZES, draft.size].sort((a, b) => Number(a) - Number(b))

  function handleApply(): void {
    for (const command of formatCellsCommands(initial, draft)) onCommand(command)
    onClose()
  }

  const modal = useModalDialog(onClose)

  // offered only where the cells differ: elsewhere the dialog shows what they have
  const unchanged = (mixed: boolean): { value: string; label: string }[] =>
    mixed ? [{ value: '', label: t('dlgFcUnchanged') }] : []
  const { category } = numOptions
  const usesSymbol = category === 'currency' || category === 'accounting'

  const picker = (
    labelKey: StringKey,
    key: 'hAlign' | 'vAlign' | 'underline',
    options: readonly { readonly value: string; readonly label: string }[],
  ): React.JSX.Element => (
    <label className="dlg-field dlg-above">
      <span className="dlg-label">{fieldLabel(t(labelKey))}</span>
      <Dropdown
        ariaLabel={t(labelKey)}
        value={draft[key]}
        options={[...unchanged(initial[key] === ''), ...options]}
        onPick={(v) => patch({ [key]: v })}
      />
    </label>
  )
  const triState = (
    labelKey: StringKey,
    key: 'strike' | 'wrapText' | 'locked' | 'hidden',
  ): React.JSX.Element => (
    <TriStateCheck
      label={t(labelKey)}
      value={draft[key]}
      initial={initial[key]}
      onChange={(v) => set(key, v)}
    />
  )
  const typeList = (
    rows: readonly { readonly value: string; readonly label: string }[],
    current: string,
    onPick: (value: string) => void,
  ): React.JSX.Element => (
    <div className="dlg-above fc-types">
      <span className="dlg-label">{fieldLabel(t('dlgFcTypeLabel'))}</span>
      <div className="dlg-list" role="listbox" aria-label={t('dlgFcTypeLabel')}>
        {rows.map((row) => (
          <button
            key={row.value}
            type="button"
            role="option"
            aria-selected={row.value === current}
            className={row.value === current ? 'active' : undefined}
            onClick={() => onPick(row.value)}
          >
            {row.label}
          </button>
        ))}
      </div>
    </div>
  )
  const shownBorder = draft.border || borderPresetOf(format?.borders)
  const borderButton = (
    { labelKey, value }: (typeof BORDER_PRESETS)[number],
    named: boolean,
  ): React.JSX.Element => (
    <button
      key={value}
      type="button"
      data-border={value}
      className={shownBorder === value ? 'active' : undefined}
      aria-pressed={shownBorder === value}
      aria-label={named ? undefined : t(labelKey)}
      title={named ? undefined : t(labelKey)}
      onClick={() => set('border', draft.border === value ? '' : value)}
    >
      <BorderGlyph value={value} />
      {named && t(labelKey)}
    </button>
  )

  const numberTab = (
    <div className="fc-number">
      <div className="dlg-above">
        <span className="dlg-label">{fieldLabel(t('dlgFcCategory'))}</span>
        <div className="dlg-list fc-categories" role="listbox" aria-label={t('dlgFcCategory')}>
          {NUMFMT_CATEGORIES.map((candidate) => (
            <button
              key={candidate}
              type="button"
              role="option"
              aria-selected={draft.pattern !== '' && candidate === category}
              className={draft.pattern !== '' && candidate === category ? 'active' : undefined}
              onClick={() => updateNumfmt(categoryPatch(numOptions, candidate, draft.pattern))}
            >
              {t(NUMFMT_CATEGORY_LABELS[candidate])}
            </button>
          ))}
        </div>
      </div>
      <div className="fc-number-options">
        <div className="dlg-above fc-sample">
          <span className="dlg-label">{fieldLabel(t('dlgFcSample'))}</span>
          <output className="dlg-preview">{numfmtPreview(draft.pattern, sample)}</output>
        </div>
        {DECIMAL_CATEGORIES.includes(category) && (
          <div className="dlg-grid dlg-one">
            <label className="dlg-field">
              <span className="dlg-label">{fieldLabel(t('dlgFcDecimals'))}</span>
              <NumberSpin>
                <input
                  type="number"
                  min={0}
                  max={30}
                  value={numOptions.decimals}
                  onChange={(e) =>
                    updateNumfmt({ decimals: clampDecimals(Number(e.target.value)) })
                  }
                />
              </NumberSpin>
            </label>
            {usesSymbol && (
              <label className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('dlgFcCurrencySymbol'))}</span>
                <Dropdown
                  ariaLabel={t('dlgFcCurrencySymbol')}
                  value={numOptions.symbol}
                  options={[
                    { value: '', label: t('dlgFcSymbolNone') },
                    ...currencySymbols().map((symbol) => ({ value: symbol, label: symbol })),
                  ]}
                  onPick={(v) => updateNumfmt({ symbol: v })}
                />
              </label>
            )}
          </div>
        )}
        {category === 'number' && (
          <label className="dlg-check">
            <input
              type="checkbox"
              checked={numOptions.thousands}
              onChange={(e) => updateNumfmt({ thousands: e.target.checked })}
            />
            {t('dlgFcThousandsSep')}
          </label>
        )}
        {(category === 'number' || category === 'currency') && (
          <div className="dlg-above">
            <span className="dlg-label">{fieldLabel(t('dlgFcNegNumbers'))}</span>
            <div className="dlg-list fc-negatives" role="listbox" aria-label={t('dlgFcNegNumbers')}>
              {NEGATIVE_STYLES.map((style) => (
                <button
                  key={style}
                  type="button"
                  role="option"
                  aria-selected={style === numOptions.negative}
                  className={`${style === numOptions.negative ? 'active' : ''} ${
                    style.includes('red') ? 'red' : ''
                  }`.trim()}
                  onClick={() => updateNumfmt({ negative: style })}
                >
                  {numfmtPreview(numfmtPattern({ ...numOptions, negative: style }), negativeSample)}
                </button>
              ))}
            </div>
          </div>
        )}
        {category === 'date' &&
          typeList(
            datePatterns().map((value) => ({ value, label: numfmtPreview(value, sample) })),
            numOptions.datePattern,
            (v) => updateNumfmt({ datePattern: v }),
          )}
        {category === 'time' &&
          typeList(
            TIME_PATTERNS.map((value) => ({ value, label: numfmtPreview(value, sample) })),
            numOptions.timePattern,
            (v) => updateNumfmt({ timePattern: v }),
          )}
        {category === 'fraction' &&
          typeList(
            FRACTION_PATTERNS.map((value, index) => ({
              value,
              label: t(FRACTION_LABELS[index] ?? 'dlgFcFracD1'),
            })),
            numOptions.fractionPattern,
            (v) => updateNumfmt({ fractionPattern: v }),
          )}
        {category === 'custom' && (
          <label className="dlg-field dlg-above">
            <span className="dlg-label">{fieldLabel(t('dlgFcCustomCode'))}</span>
            <input
              value={draft.pattern}
              placeholder="#,##0.00"
              onChange={(e) => {
                setNumOptions({ ...numOptions, custom: e.target.value })
                set('pattern', e.target.value)
              }}
            />
          </label>
        )}
        {category === 'general' && draft.pattern !== '' && (
          <p className="dlg-note">{t('dlgFcGeneralNote')}</p>
        )}
        {category === 'text' && <p className="dlg-note">{t('dlgFcTextNote')}</p>}
      </div>
    </div>
  )

  const alignmentTab = (
    <>
      <div className="dlg-columns fc-alignment">
        <section className="dlg-group" aria-label={t('dlgFcTextAlignment')}>
          <div className="fc-stack">
            {picker(
              'dlgFcHorizontal',
              'hAlign',
              H_ALIGNMENTS.map((h) => ({ value: h, label: t(H_ALIGN_LABELS[h]) })),
            )}
            {picker(
              'dlgFcVertical',
              'vAlign',
              V_ALIGNMENTS.map((v) => ({ value: v, label: t(V_ALIGN_LABELS[v]) })),
            )}
            <label className="dlg-field dlg-above">
              <span className="dlg-label">{fieldLabel(t('dlgFcIndent'))}</span>
              <NumberSpin>
                <input
                  type="number"
                  min="0"
                  max="250"
                  value={draft.indent}
                  placeholder={t('dlgFcUnchanged')}
                  onChange={(e) => set('indent', e.target.value)}
                />
              </NumberSpin>
            </label>
          </div>
        </section>
        <section className="dlg-group">
          <label className="dlg-field dlg-above">
            <span className="dlg-label">{fieldLabel(t('dlgFcOrientation'))}</span>
            <Dropdown
              ariaLabel={t('dlgFcOrientation')}
              value={draft.rotation}
              options={[
                ...unchanged(initial.rotation === ''),
                ...ROTATIONS.map((r) => ({ value: r.value, label: t(r.labelKey) })),
                ...(initial.rotation === '' || ROTATIONS.some((r) => r.value === initial.rotation)
                  ? []
                  : [{ value: initial.rotation, label: `${initial.rotation}°` }]),
              ]}
              onPick={(v) => set('rotation', v)}
            />
          </label>
        </section>
      </div>
      <section className="dlg-group">
        <h3>{t('dlgFcTextControl')}</h3>
        <div className="dlg-check-list">{triState('dlgFcWrapText', 'wrapText')}</div>
      </section>
    </>
  )

  const fontStyle =
    draft.bold === '' || draft.italic === ''
      ? ''
      : (FONT_STYLES.find((s) => s.bold === draft.bold && s.italic === draft.italic)?.value ?? '')
  const mixedStyle = initial.bold === '' || initial.italic === ''

  const fontTab = (
    <>
      <section className="dlg-group">
        <div className="fc-faces">
          {/* the family echoed from the cell may be in both lists */}
          <PickColumn
            label={fieldLabel(t('dlgFcFont'))}
            value={draft.family}
            options={[
              ...unchanged(initial.family === ''),
              ...[
                ...fontGroups.common,
                ...fontGroups.system.filter((f) => !fontGroups.common.includes(f)),
              ].map((f) => ({ value: f, label: f })),
            ]}
            onPick={(v) => set('family', v)}
          />
          <PickColumn
            label={t('dlgFcFontStyle')}
            value={fontStyle}
            options={[
              ...unchanged(mixedStyle),
              ...FONT_STYLES.map((s) => ({ value: s.value, label: t(s.labelKey) })),
            ]}
            onPick={(v) => {
              const picked = FONT_STYLES.find((s) => s.value === v) ?? initial
              patch({ bold: picked.bold, italic: picked.italic })
            }}
          />
          <PickColumn
            label={fieldLabel(t('dlgFcSize'))}
            value={draft.size}
            options={[
              ...unchanged(initial.size === ''),
              ...sizeOptions.map((s) => ({ value: s, label: s })),
            ]}
            onPick={(v) => set('size', v)}
          />
          {picker('dlgFcUnderline', 'underline', [
            { value: 'off', label: t('dlgFcUnderlineNone') },
            { value: 'on', label: t('dlgFcUnderlineSingle') },
            ...(initial.underline === 'double'
              ? [{ value: 'double', label: t('dlgFcUnderlineDouble') }]
              : []),
          ])}
          <div className="dlg-field dlg-above fc-font-color">
            <span className="dlg-label">{fieldLabel(t('dlgFcColor'))}</span>
            <DialogColorDropdown
              label={t('dlgFcColor')}
              value={draft.fontColor}
              {...(initial.fontColor
                ? {}
                : { auto: t(format?.fontColor === null ? 'appAutomaticColor' : 'dlgFcUnchanged') })}
              onPick={(hex) => set('fontColor', hex ?? '')}
            />
          </div>
        </div>
      </section>
      <section className="dlg-group">
        <div className="dlg-columns fc-effects">
          <section className="dlg-group" role="group" aria-label={t('dlgFcEffects')}>
            <h3>{t('dlgFcEffects')}</h3>
            {triState('dlgFcStrikethrough', 'strike')}
          </section>
          <section className="dlg-group">
            <h3>{t('dlgFcPreview')}</h3>
            <div
              className="dlg-sheet fc-font-preview"
              style={{
                fontFamily: draft.family ? JSON.stringify(draft.family) : undefined,
                fontSize: draft.size ? `${Math.min(Number(draft.size), 26)}pt` : undefined,
                fontWeight: draft.bold === 'on' ? 700 : 400,
                fontStyle: draft.italic === 'on' ? 'italic' : 'normal',
                color: draft.fontColor || undefined,
                textDecoration:
                  [
                    draft.underline === 'on' || draft.underline === 'double' ? 'underline' : '',
                    draft.strike === 'on' ? 'line-through' : '',
                    draft.underline === 'double' ? 'double' : '',
                  ]
                    .join(' ')
                    .trim() || undefined,
              }}
            >
              {FONT_PREVIEW_TEXT}
            </div>
          </section>
        </div>
      </section>
    </>
  )

  const borderTab = (
    <div className="dlg-columns fc-border">
      <section className="dlg-group">
        <h3>{t('dlgFcBorderStyle')}</h3>
        <div className="dlg-list" role="listbox" aria-label={t('dlgFcBorderStyle')}>
          {BORDER_LINE_STYLES.map((style) => (
            <button
              key={style.value}
              type="button"
              role="option"
              data-line-style={style.value}
              aria-selected={style.value === draft.borderStyle}
              aria-label={t(style.labelKey)}
              title={t(style.labelKey)}
              className={style.value === draft.borderStyle ? 'active' : undefined}
              onClick={() => set('borderStyle', style.value)}
            >
              <svg width="100%" height="9" aria-hidden="true">
                <BorderLine
                  style={style.value}
                  color="currentColor"
                  ends={{ x1: 0, y1: 4.5, x2: '100%', y2: 4.5 }}
                />
              </svg>
            </button>
          ))}
        </div>
        <div className="dlg-field dlg-above">
          <span className="dlg-label">{fieldLabel(t('dlgFcColor'))}</span>
          <DialogColorDropdown
            label={t('dlgFcColor')}
            value={draft.borderColor}
            onPick={(hex) => {
              if (hex) set('borderColor', hex)
            }}
          />
        </div>
      </section>
      <div>
        <section className="dlg-group">
          <h3>{t('dlgFcBorderPresets')}</h3>
          <div className="fc-presets" role="group" aria-label={t('dlgFcBorderPresets')}>
            {BORDER_PRESETS.map((preset) => borderButton(preset, true))}
          </div>
        </section>
        <section className="dlg-group">
          <h3>{t('dlgFcTabBorder')}</h3>
          <div className="fc-border-diagram" role="group" aria-label={t('dlgFcTabBorder')}>
            {BORDER_SIDES.map((side) => borderButton(side, false))}
            <svg className="dlg-sheet" width="170" height="100" viewBox="0 0 170 100" aria-hidden>
              <path
                className="fc-border-corners"
                d="M10 5v5H5M85 5v5M160 5v5h5M5 50h5M160 50h5M5 90h5v5M85 90v5M165 90h-5v5"
              />
              {[47, 123].map((x) =>
                [34, 74].map((y) => (
                  <text key={`${x}-${y}`} className="dlg-sheet-ink" x={x} y={y} textAnchor="middle">
                    {t('dlgFcNumText')}
                  </text>
                )),
              )}
              {ALL_EDGES.map((edge) => {
                const line = draft.border
                  ? BORDER_EDGES[draft.border]?.includes(edge) && {
                      style: draft.borderStyle,
                      color: draft.borderColor,
                    }
                  : format?.borders?.[edge]
                return (
                  line && (
                    <BorderLine
                      key={edge}
                      style={line.style}
                      color={line.color}
                      ends={edgeEnds(edge, 10, 10, 150, 80)}
                    />
                  )
                )
              })}
            </svg>
          </div>
        </section>
      </div>
    </div>
  )

  // Clearing emits a command only where there is a fill to clear. Over cells
  // with different fills the words of the empty field say "unchanged", so
  // clearing them has its own check box.
  const fillTab = (
    <>
      <section className="dlg-group">
        <div className="dlg-field dlg-above fc-fill">
          <span className="dlg-label">{fieldLabel(t('dlgFcBackground'))}</span>
          <DialogColorDropdown
            label={t('dlgFcBackground')}
            value={draft.noFill ? '' : draft.fill}
            auto={t(initial.mixedFill && !draft.noFill ? 'dlgFcUnchanged' : 'dlgFcNoFill')}
            onPick={(hex) =>
              patch(
                hex
                  ? { fill: hex, noFill: false }
                  : { fill: initial.fill, noFill: draft.noFill || initial.fill !== '' },
              )
            }
          />
        </div>
        {initial.mixedFill && (
          <div className="dlg-check-list fc-no-fill">
            <label className="dlg-check">
              <input
                type="checkbox"
                checked={draft.noFill}
                onChange={(e) => patch({ noFill: e.target.checked, fill: '' })}
              />
              {t('dlgFcNoFill')}
            </label>
          </div>
        )}
      </section>
      <section className="dlg-group">
        <h3>{t('dlgFcSample')}</h3>
        <div
          className="dlg-sheet fc-fill-sample"
          style={{ background: (!draft.noFill && draft.fill) || undefined }}
        />
      </section>
    </>
  )

  const protectionTab = (
    <section className="dlg-group">
      <p className="dlg-note">{t('dlgFcProtectionNote')}</p>
      <div className="dlg-check-list">
        {triState('dlgFcLocked', 'locked')}
        {triState('dlgFcHidden', 'hidden')}
      </div>
    </section>
  )

  const panels: Record<Tab, React.JSX.Element> = {
    Number: numberTab,
    Alignment: alignmentTab,
    Font: fontTab,
    Border: borderTab,
    Fill: fillTab,
    Protection: protectionTab,
  }

  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg cell-format-dialog"
        role="dialog"
        {...modal}
        aria-label={t('dlgFcTitle')}
      >
        <h2>{dialogTitle(t('dlgFcTitle'))}</h2>
        <div className="dlg-tabs" role="tablist">
          {TABS.map((candidate) => (
            <button
              key={candidate}
              type="button"
              role="tab"
              aria-selected={candidate === tab}
              className={candidate === tab ? 'active' : undefined}
              onClick={() => pickTab(candidate)}
            >
              {t(TAB_LABELS[candidate])}
            </button>
          ))}
        </div>
        {/* every tab is laid out, so the dialog has the size of the largest one */}
        <div className="dlg-body" ref={body}>
          {TABS.map((candidate) => (
            <div
              key={candidate}
              className={candidate === tab ? 'dlg-panel' : 'dlg-panel fc-hidden'}
              role="tabpanel"
              aria-label={t(TAB_LABELS[candidate])}
              aria-hidden={candidate !== tab}
            >
              {panels[candidate]}
            </div>
          ))}
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary" onClick={handleApply}>
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
