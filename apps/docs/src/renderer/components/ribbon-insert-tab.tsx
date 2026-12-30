import { RibbonGroup } from '@genoffice/ui/ribbon-group'
import { useState } from 'react'
import type { CSSProperties } from 'react'
import type { Editor } from '@tiptap/core'
import {
  dialogTitle,
  ShapePreview,
  SpinField,
  stepOnGrid,
  WORDART_PRESETS,
  wordArtStrokePx,
} from '@genoffice/ui'
import { CHART_TYPE_LABELS, type ChartType } from './chart-types'
import { EquationGallery } from './EquationModal'
import { COVER_PRESETS, coverPageRange, type CoverPreset } from '../editor/cover-pages'
import { useI18n, type StringKey } from '../i18n/locale'
import { isPlanned, type ActionCommandId } from '../../shared/commands'
import { NONE } from '../commands/menu-commands'
import {
  RbCommand,
  RbMenuCommand,
  useCommandGreyed,
  useRibbonCommand,
  useRunCommand,
} from './ribbon-command'
import { useModalKeys } from './modal-keys'
export { LinkInsertModal } from './LinkDialog'
import { IconCaret } from './icons'
import { HfDesignGallery } from './hf-design-gallery'
import { WordIcon, type WordIconName } from './word-icons'
import { PageNumberMenu, type PageNumberAction } from './ribbon-page-number-menu'
import { ChartThumb } from './chart-thumbs'
import { dropCapValueOf, type DropCapPosition } from './DropCapDialog'

/** icon size for the big icon-over-label ribbon buttons (slides ribbon parity) */
import {
  InsertTabProps,
  DOC_SHAPE_GROUPS,
  insertTableAt,
  MAX_TABLE_COLS,
  MAX_TABLE_ROWS,
  toggleDropdown,
} from './ribbon-tabs'

/** Word for Mac's Insert ▸ Chart menu: chart families, each flying out its types */
const CHART_FAMILIES: Array<{ icon: WordIconName; label: StringKey; types: ChartType[] }> = [
  { icon: 'chartColumn', label: 'ribbonChartBar', types: ['bar', 'barH'] },
  { icon: 'chartLine', label: 'ribbonChartLine', types: ['line', 'area'] },
  { icon: 'chartPie', label: 'ribbonChartPie', types: ['pie'] },
  { icon: 'chartHierarchy', label: 'ribbonChartFamilyHierarchy', types: ['treemap', 'sunburst'] },
  {
    icon: 'chartStat',
    label: 'ribbonChartFamilyStatistic',
    types: ['histogram', 'pareto', 'boxWhisker'],
  },
  { icon: 'chartScatter', label: 'ribbonChartFamilyScatter', types: ['scatter'] },
  {
    icon: 'chartWaterfall',
    label: 'ribbonChartWaterfall',
    types: ['waterfall', 'funnel', 'stock', 'surface', 'radar'],
  },
]

/** The Drop Cap menu, in its order */
const DROP_CAPS: ReadonlyArray<{
  position: DropCapPosition
  icon: WordIconName
  label: StringKey
  tip: StringKey
}> = [
  { position: 'none', icon: 'dropCapNone', label: 'ribbonNone', tip: 'ribbonDropCapNoneDesc' },
  {
    position: 'drop',
    icon: 'dropCapDropped',
    label: 'ribbonDropCapDropped',
    tip: 'ribbonDropCapDroppedDesc',
  },
  {
    position: 'margin',
    icon: 'dropCapMargin',
    label: 'ribbonDropCapMargin',
    tip: 'ribbonDropCapMarginDesc',
  },
]

const SYMBOLS = [
  '—',
  '…',
  '·',
  '§',
  '¶',
  '†',
  '©',
  '®',
  '™',
  '°',
  '±',
  '×',
  '÷',
  '≤',
  '≥',
  '≠',
  '≈',
  '∞',
  '√',
  'µ',
  '€',
  '£',
  '¥',
  '¢',
  '←',
  '→',
  '↑',
  '↓',
  '⇐',
  '⇒',
  '★',
  '☆',
  '✓',
  '✗',
  '●',
  '○',
  '■',
  '□',
  '◆',
  '◇',
  '①',
  '②',
  '③',
  '④',
  '⑤',
  '⑥',
  '⑦',
  '⑧',
  '⑨',
  '⑩',
]

/** Word's Insert Table dialog: explicit row/column counts beyond the hover grid's reach */
export function TableInsertModal({
  editor,
  onClose,
  onInserted,
}: {
  editor: Editor
  onClose: () => void
  onInserted?: () => void
}) {
  const { t } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const [cols, setCols] = useState(5)
  const [rows, setRows] = useState(2)

  const insert = () => {
    if (!editor.isEditable) return
    insertTableAt(editor, rows, cols)
    onInserted?.()
    onClose()
  }

  const countInput = (label: string, value: number, max: number, set: (v: number) => void) => (
    <label className="dlg-field">
      <span className="dlg-label">{label}</span>
      <SpinField onStep={(d) => set(stepOnGrid(value, d, { step: 1, min: 1, max }))}>
        <input
          type="number"
          min={1}
          max={max}
          value={value}
          onChange={(e) => {
            const v = Math.round(Number(e.target.value))
            set(Number.isFinite(v) ? Math.min(max, Math.max(1, v)) : 1)
          }}
          onKeyDown={(e) => e.key === 'Enter' && insert()}
        />
      </SpinField>
    </label>
  )

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div className="modal dlg ins ins-one table-insert-dialog">
        <h2>{dialogTitle(t('ribbonTableInsertDialog'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="font-dialog-row dlg-grid">
              {countInput(t('ribbonTableColsLabel'), cols, MAX_TABLE_COLS, setCols)}
              {countInput(t('ribbonTableRowsLabel'), rows, MAX_TABLE_ROWS, setRows)}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button className="btn-ghost" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button className="btn-primary" onClick={insert}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

/** Mini cover-page preview: scaled render of the preset data (twips ≈ /130 px, font size ≈ /14 px) */
function CoverThumb({ preset }: { preset: CoverPreset }) {
  return (
    <div className="cover-thumb-page">
      {preset.paras.map((p, i) => {
        const style: CSSProperties = {
          textAlign: p.align ?? 'left',
          marginTop: p.spaceBefore ? p.spaceBefore / 130 : 0,
          marginBottom: p.spaceAfter ? p.spaceAfter / 130 : 0,
          marginLeft: p.indentLeft ? p.indentLeft / 130 : 0,
          marginRight: p.indentRight ? p.indentRight / 130 : 0,
        }
        if (p.shadingFill) style.backgroundColor = `#${p.shadingFill}`
        if (p.color) style.color = `#${p.color}`
        if (p.bold) style.fontWeight = 700
        if (p.italic) style.fontStyle = 'italic'
        if (p.sizeHalfPoints) style.fontSize = Math.max(3, p.sizeHalfPoints / 14)
        if (p.borders) {
          const line = '0.5px solid #666'
          if (p.borders.includes('t')) style.borderTop = line
          if (p.borders.includes('b')) style.borderBottom = line
          if (p.borders.includes('l')) style.borderLeft = line
          if (p.borders.includes('r')) style.borderRight = line
        }
        return (
          <div key={i} className="cover-thumb-para" style={style}>
            {p.text ?? '\u00a0'}
          </div>
        )
      })}
    </div>
  )
}

export function InsertTab({
  editor,
  hasDoc,
  dropdown,
  setDropdown,
  header,
  footer,
  isProtected,
  commentsAllowed,
}: InsertTabProps) {
  const { t } = useI18n()
  const [grid, setGrid] = useState<{ r: number; c: number }>({ r: 0, c: 0 })
  const runCommand = useRunCommand()
  // commenting outlives the comments-only restriction, which the protection terms below answer
  const commentOff = useCommandGreyed('insert-comment', { editable: true })
  const dropCapOff = useCommandGreyed('drop-cap') || !hasDoc
  const convertText = useRibbonCommand('convert-text-to-table')
  const textFromFile = useRibbonCommand('insert-file')
  /** a pick from a gallery: run the command, close the gallery */
  const pick = (id: ActionCommandId, payload?: string) => {
    runCommand(id, payload)
    setDropdown(() => null)
  }
  const pickPageNumber = (action: PageNumberAction) => {
    if (action.type === 'pageNumber') pick('page-number', `${action.kind},${action.align}`)
    else if (action.type === 'pageNumberHere') pick('insert-field', 'PAGE')
    else if (action.type === 'pageNumberFormat') pick('page-number-format')
    else if (action.type === 'removePageNumbers') pick('page-number-remove')
  }

  return (
    <>
      {/* Word: Pages (cover page / blank page / page break) sits leftmost */}
      <RibbonGroup ownItems label={t('ribbonGroupPages')}>
        <div className="ribbon-group-items">
          <div className="rb-col" data-wide="2">
            <div className="rb-split-wrap">
              <button
                className="rb-small"
                disabled={!hasDoc}
                data-tip={t('ribbonCoverPageTip')}
                onClick={() => toggleDropdown(setDropdown, 'cover')}
              >
                <WordIcon name="coverPage" />
                <span className="rb-small-label">{t('ribbonCoverPage')}</span>
                <IconCaret />
              </button>
              {dropdown === 'cover' && (
                <div data-rb-panel="" className="cover-gallery">
                  {COVER_PRESETS.map((preset) => (
                    <button
                      key={preset.id}
                      className="cover-card"
                      data-tip={t('ribbonInsertCoverTip', { name: preset.name })}
                      onClick={() => pick('insert-cover-page', preset.id)}
                    >
                      <CoverThumb preset={preset} />
                      <span className="cover-card-name">{preset.name}</span>
                    </button>
                  ))}
                  <button
                    className="cover-gallery-remove"
                    disabled={!coverPageRange(editor.state.doc)}
                    onClick={() => pick('remove-cover-page')}
                  >
                    {t('ribbonRemoveCoverPage')}
                  </button>
                </div>
              )}
            </div>
            <RbCommand cmd="insert-blank-page" look="small">
              <WordIcon name="blankPage" />
            </RbCommand>
            <RbCommand cmd="insert-page-break" look="small">
              <WordIcon name="pageBreak" />
            </RbCommand>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupPages')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonGroupTables')}>
        <div className="ribbon-group-items">
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc}
              data-tip={t('ribbonTableTip')}
              onClick={() => toggleDropdown(setDropdown, 'table')}
            >
              <span className="rb-big-icon">
                <WordIcon name="table" />
                <IconCaret />
              </span>
              <span>{t('ribbonTable')}</span>
            </button>
            {dropdown === 'table' && (
              <div
                data-rb-panel=""
                className="table-picker"
                onMouseLeave={() => setGrid({ r: 0, c: 0 })}
              >
                <div className="table-picker-title">
                  {grid.r > 0
                    ? t('ribbonTableSize', { r: grid.r, c: grid.c })
                    : t('ribbonTablePickSize')}
                </div>
                <div className="table-picker-grid">
                  {Array.from({ length: 8 }, (_, ri) =>
                    Array.from({ length: 10 }, (_, ci) => (
                      <button
                        key={`${ri}-${ci}`}
                        className={`table-cell ${ri < grid.r && ci < grid.c ? 'hot' : ''}`}
                        onMouseEnter={() => setGrid({ r: ri + 1, c: ci + 1 })}
                        onClick={() => pick('insert-table-grid', `${ri + 1},${ci + 1}`)}
                      />
                    )),
                  )}
                </div>
                <button
                  className="table-picker-custom"
                  onClick={() => {
                    setDropdown(() => null)
                    runCommand('insert-table')
                  }}
                >
                  <WordIcon name="table" size={16} />
                  {t('ribbonTableInsertDialog')}
                </button>
                <button
                  className="table-picker-custom"
                  disabled={convertText.disabled}
                  onClick={() => {
                    setDropdown(() => null)
                    convertText.run()
                  }}
                >
                  <WordIcon name="textToTable" />
                  {t('ribbonConvertTextToTableTitle')}…
                </button>
              </div>
            )}
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupTables')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonGroupIllustrations')}>
        <div className="ribbon-group-items">
          <RbCommand cmd="insert-image" look="big">
            <WordIcon name="picture" />
          </RbCommand>
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc}
              data-tip={t('ribbonShapesTip')}
              onClick={() => toggleDropdown(setDropdown, 'shape')}
            >
              <span className="rb-big-icon">
                <WordIcon name="shapes" />
                <IconCaret />
              </span>
              <span>{t('ribbonShapes')}</span>
            </button>
            {dropdown === 'shape' && (
              <div data-rb-panel="" className="shape-palette rb-shape-gallery">
                {DOC_SHAPE_GROUPS.map((group) => (
                  <div key={group.groupKey}>
                    <div className="rb-drop-title">{t(group.groupKey as StringKey)}</div>
                    <div className="rb-shape-grid">
                      {group.shapes.map((s) => (
                        <button
                          key={s.prst}
                          className="rb-shape-cell"
                          data-tip={t(s.labelKey as StringKey)}
                          aria-label={t(s.labelKey as StringKey)}
                          onClick={() => pick('insert-shape', s.prst)}
                        >
                          <ShapePreview prst={s.prst} size={30} filled />
                        </button>
                      ))}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
          <RbCommand cmd="insert-icons" look="big">
            <WordIcon name="iconSet" />
          </RbCommand>
          {/* Word: Chart opens a menu of chart families; each family's own
              types fly out beside it, and a pick puts that chart on the page */}
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc}
              data-tip={t('ribbonChartTip')}
              aria-haspopup="menu"
              aria-expanded={dropdown === 'chart'}
              onClick={() => toggleDropdown(setDropdown, 'chart')}
            >
              <span className="rb-big-icon">
                <WordIcon name="chart" />
                <IconCaret />
              </span>
              <span>{t('ribbonChart')}</span>
            </button>
            {dropdown === 'chart' && (
              <div data-rb-panel="" className="layout-menu chart-menu" role="menu">
                {CHART_FAMILIES.map(({ icon, label, types }) => (
                  <div key={label} className="chart-menu-family" tabIndex={0} role="menuitem">
                    <WordIcon name={icon} />
                    <span className="chart-menu-label">{t(label)}</span>
                    <span className="chart-menu-arrow" aria-hidden>
                      ▶
                    </span>
                    <div className="chart-submenu" role="menu">
                      <div className="chart-gallery-head">{t(label)}</div>
                      <div className="chart-gallery-grid">
                        {types.map((type) => (
                          <button
                            key={type}
                            className="chart-gallery-tile"
                            onClick={() => pick('insert-chart', type)}
                          >
                            <ChartThumb type={type} />
                            <span>{t(CHART_TYPE_LABELS[type])}</span>
                          </button>
                        ))}
                      </div>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupIllustrations')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      {/* Word: Link/Bookmark/Cross-reference are small vertical buttons */}
      <RibbonGroup ownItems label={t('ribbonGroupLinks')}>
        <div className="ribbon-group-items">
          <div className="rb-col" data-wide="1">
            <RbCommand cmd="insert-link" look="small">
              <WordIcon name="link" />
            </RbCommand>
            <RbCommand cmd="insert-bookmark" look="small">
              <WordIcon name="bookmark" />
            </RbCommand>
            <RbCommand cmd="insert-cross-reference" look="small">
              <WordIcon name="crossRef" />
            </RbCommand>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupLinks')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonGroupComments')}>
        <div className="ribbon-group-items">
          {/* Word: Insert → Comment starts a new comment; the pane toggle stays on Review.
              Deliberately not gated on this tab's hasDoc (= canEdit): under the comments-only
              restriction the body is read-only yet commenting stays allowed, matching the
              Review tab's New Comment. */}
          <button
            className="rb-big"
            disabled={commentOff || (isProtected && !commentsAllowed)}
            data-tip={commentOff ? t('ribbonNewCommentSelectTip') : t('ribbonNewCommentTip')}
            onClick={() => runCommand('insert-comment')}
          >
            <span className="rb-big-icon">
              <WordIcon name="comment" />
            </span>
            <span>{t('ribbonComment')}</span>
          </button>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupComments')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonGroupHeaderFooter')}>
        <div className="ribbon-group-items">
          <div className="rb-split-wrap">
            <button
              className={`rb-big ${header?.text ? 'active' : ''}`}
              disabled={!hasDoc}
              data-tip={t('ribbonHeaderTip')}
              onClick={() => toggleDropdown(setDropdown, 'header')}
            >
              <span className="rb-big-icon">
                <WordIcon name="header" />
                <IconCaret />
              </span>
              <span>{t('ribbonHeader')}</span>
            </button>
            {dropdown === 'header' && (
              <div data-rb-panel="" className="layout-menu rb-icon-menu">
                <HfDesignGallery
                  kind="header"
                  onPick={(id) => pick('header-footer-design', `header,${id}`)}
                />
                <button onClick={() => pick('edit-header-footer', 'header')}>
                  <WordIcon name="headerEdit" />
                  {t('ribbonHfEditHeader')}
                </button>
                <button onClick={() => pick('remove-header-footer', 'header')}>
                  <WordIcon name="headerRemove" />
                  {t('ribbonHfRemoveHeader')}
                </button>
              </div>
            )}
          </div>
          <div className="rb-split-wrap">
            <button
              className={`rb-big ${footer?.text ? 'active' : ''}`}
              disabled={!hasDoc}
              data-tip={t('ribbonFooterTip')}
              onClick={() => toggleDropdown(setDropdown, 'footer')}
            >
              <span className="rb-big-icon">
                <WordIcon name="footer" />
                <IconCaret />
              </span>
              <span>{t('ribbonFooter')}</span>
            </button>
            {dropdown === 'footer' && (
              <div data-rb-panel="" className="layout-menu rb-icon-menu">
                <HfDesignGallery
                  kind="footer"
                  onPick={(id) => pick('header-footer-design', `footer,${id}`)}
                />
                <button onClick={() => pick('edit-header-footer', 'footer')}>
                  <WordIcon name="footerEdit" />
                  {t('ribbonHfEditFooter')}
                </button>
                <button onClick={() => pick('remove-header-footer', 'footer')}>
                  <WordIcon name="footerRemove" />
                  {t('ribbonHfRemoveFooter')}
                </button>
              </div>
            )}
          </div>
          <div className="rb-split-wrap">
            <button
              className={`rb-big ${footer?.pageNumber ? 'active' : ''}`}
              disabled={!hasDoc}
              data-tip={t('ribbonPageNumber')}
              onClick={() => toggleDropdown(setDropdown, 'pagenum')}
            >
              <span className="rb-big-icon">
                <WordIcon name="pageNumber" />
                <IconCaret />
              </span>
              <span>{t('ribbonPageNumber')}</span>
            </button>
            {dropdown === 'pagenum' && <PageNumberMenu pick={pickPageNumber} />}
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupHeaderFooter')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      {/* Text group: text box + WordArt + drop cap */}
      <RibbonGroup ownItems label={t('ribbonGroupText')}>
        <div className="ribbon-group-items">
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc}
              data-tip={t('ribbonTextBoxTip')}
              onClick={() => toggleDropdown(setDropdown, 'textBox')}
            >
              <span className="rb-big-icon">
                <WordIcon name="textBox" />
                <IconCaret />
              </span>
              <span>{t('ribbonTextBox')}</span>
            </button>
            {dropdown === 'textBox' && (
              <div data-rb-panel="" className="layout-menu rb-icon-menu rb-textbox-menu">
                <button onClick={() => pick('insert-text-box', 'draw')}>
                  <WordIcon name="textBoxDraw" />
                  {t('ribbonTextBoxDraw')}
                </button>
                <button onClick={() => pick('insert-vertical-text-box')}>
                  <WordIcon name="textBoxVertical" />
                  {t('ribbonTextBoxDrawVertical')}
                </button>
                <button onClick={() => pick('insert-text-box', 'simple')}>
                  <WordIcon name="textBoxSimple" />
                  {t('ribbonTextBoxSimple')}
                </button>
              </div>
            )}
          </div>
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc}
              data-tip={t('ribbonWordArtTip')}
              onClick={() => toggleDropdown(setDropdown, 'wordArt')}
            >
              <span className="rb-big-icon">
                <WordIcon name="wordArt" />
                <IconCaret />
              </span>
              <span>{t('ribbonWordArt')}</span>
            </button>
            {dropdown === 'wordArt' && (
              <div data-rb-panel="" className="wordart-palette">
                {WORDART_PRESETS.map((p) => (
                  <button
                    key={p.id}
                    className="wordart-cell"
                    data-tip={t(p.nameKey as StringKey)}
                    style={{
                      color: p.fill,
                      WebkitTextStroke: p.outline
                        ? `${wordArtStrokePx(p.outline.widthEmu)}px ${p.outline.color}`
                        : undefined,
                      fontWeight: p.bold ? 800 : 400,
                      fontStyle: p.italic ? 'italic' : undefined,
                    }}
                    onClick={() => pick('insert-wordart', p.id)}
                  >
                    {t('ribbonWordArtPreviewChar')}
                  </button>
                ))}
              </div>
            )}
          </div>
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={dropCapOff}
              data-tip={t('ribbonDropCap')}
              onClick={() => toggleDropdown(setDropdown, 'dropCap')}
            >
              <span className="rb-big-icon">
                <WordIcon name="dropCap" />
                <IconCaret />
              </span>
              <span>{t('ribbonDropCap')}</span>
            </button>
            {dropdown === 'dropCap' && (
              <div data-rb-panel="" className="layout-menu rb-icon-menu dropcap-menu">
                {DROP_CAPS.map(({ position, icon, label, tip }) => (
                  <button
                    key={position}
                    className={
                      dropCapValueOf(editor.getAttributes('docParagraph').dropCap).position ===
                      position
                        ? 'active'
                        : ''
                    }
                    data-tip={t(tip)}
                    onClick={() => pick('drop-cap', position === 'none' ? NONE : position)}
                  >
                    <WordIcon name={icon} />
                    {t(label)}
                  </button>
                ))}
                <div className="rb-menu-sep" />
                <RbMenuCommand cmd="format-drop-cap" onRun={() => setDropdown(() => null)}>
                  <WordIcon name="dropCap" size={16} />
                  {t('ribbonDropCapOptions')}
                </RbMenuCommand>
              </div>
            )}
          </div>
          <div className="rb-col" data-collapse="2">
            <div className="rb-split-wrap">
              <button
                className="rb-small"
                disabled={!hasDoc}
                data-tip={t('ribbonFieldTip')}
                onClick={() => toggleDropdown(setDropdown, 'field')}
              >
                <WordIcon name="field" />
                <span className="rb-small-label">{t('ribbonField')}</span>
                <IconCaret />
              </button>
              {dropdown === 'field' && (
                <div data-rb-panel="" className="layout-menu">
                  {(
                    [
                      ['DATE', t('ribbonFieldDate')],
                      ['TIME', t('ribbonFieldTime')],
                      ['PAGE', t('ribbonFieldPage')],
                      ['NUMPAGES', t('ribbonFieldNumPages')],
                      ['FILENAME', t('ribbonFieldFileName')],
                    ] as const
                  ).map(([instr, label]) => (
                    <button key={instr} onClick={() => pick('insert-field', instr)}>
                      {label}
                    </button>
                  ))}
                </div>
              )}
            </div>
            <RbCommand cmd="insert-date-time" look="small">
              <WordIcon name="dateTime" />
            </RbCommand>
            <div className="rb-split-wrap">
              <button
                className="rb-small"
                disabled={!hasDoc}
                data-tip={t('ribbonObject')}
                onClick={() => toggleDropdown(setDropdown, 'object')}
              >
                <WordIcon name="object" />
                <span className="rb-small-label">{t('ribbonObject')}</span>
                <IconCaret />
              </button>
              {dropdown === 'object' && (
                <div data-rb-panel="" className="layout-menu rb-icon-menu">
                  {!isPlanned('insert-object') && (
                    <button onClick={() => pick('insert-object' as ActionCommandId)}>
                      <WordIcon name="object" />
                      {t('ribbonObject')}…
                    </button>
                  )}
                  <button disabled={textFromFile.disabled} onClick={() => pick('insert-file')}>
                    <WordIcon name="textFromFile" />
                    {t('ribbonTextFromFile')}…
                  </button>
                </div>
              )}
            </div>
          </div>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupText')}</div>
      </RibbonGroup>

      <div className="ribbon-sep" />

      <RibbonGroup ownItems label={t('ribbonGroupSymbols')}>
        <div className="ribbon-group-items">
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc}
              data-tip={t('ribbonEquationTip')}
              onClick={() => toggleDropdown(setDropdown, 'equation')}
            >
              <span className="rb-big-icon">
                <WordIcon name="equation" />
                <IconCaret />
              </span>
              <span>{t('ribbonEquation')}</span>
            </button>
            {dropdown === 'equation' && (
              <EquationGallery
                editor={editor}
                onPick={() => setDropdown(() => null)}
                onCustom={() => {
                  setDropdown(() => null)
                  runCommand('insert-equation')
                }}
              />
            )}
          </div>
          <div className="rb-split-wrap">
            <button
              className="rb-big"
              disabled={!hasDoc}
              data-tip={t('ribbonSymbolTip')}
              onClick={() => toggleDropdown(setDropdown, 'symbol')}
            >
              <span className="rb-big-icon">
                <WordIcon name="symbol" />
                <IconCaret />
              </span>
              <span>{t('ribbonSymbol')}</span>
            </button>
            {dropdown === 'symbol' && (
              <div data-rb-panel="" className="symbol-palette">
                {SYMBOLS.map((s) => (
                  <button key={s} className="symbol-cell" onClick={() => pick('insert-symbol', s)}>
                    {s}
                  </button>
                ))}
                <button className="symbol-more" onClick={() => pick('insert-advanced-symbol')}>
                  {t('ribbonMoreSymbols')}
                </button>
              </div>
            )}
          </div>
          <RbCommand cmd="insert-number" look="big">
            <WordIcon name="number" />
          </RbCommand>
        </div>
        <div className="ribbon-group-label">{t('ribbonGroupSymbols')}</div>
      </RibbonGroup>
    </>
  )
}

/* ================= Design ================= */
