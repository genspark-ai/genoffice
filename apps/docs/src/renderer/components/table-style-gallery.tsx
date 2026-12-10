import { useEffect, useMemo, useState, type ReactNode } from 'react'
import {
  BUILT_IN_TABLE_STYLES,
  styledCell,
  type BuiltInTableStyleGroup,
  type CellBorder,
  type StyleInfo,
  type TableLook,
  type TableStyleDisplay,
  type ThemeColors,
} from '@genoffice/docx-engine'
import { styledCellWithLines } from '../editor/table-style-apply'
import { loadBuiltInTableStyleInfos } from '../editor/built-in-table-style-infos'
import { useI18n, type StringKey } from '../i18n/locale'
import { IconCaret } from './icons'

// Previews draw document data: a style's own colors on white paper, as Word's
// gallery does in every UI theme.
const PAPER = '#FFFFFF'
const INK = '#000000'
const hex = (color: string | undefined, fallback: string) =>
  !color || color === 'auto' ? fallback : `#${color}`

/** a line's look in a preview: Word's gallery draws every style at a hairline or two */
function lineStroke(line: CellBorder): { width: number; dash?: string; double: boolean } {
  const width = (line.szEighths ?? 4) >= 12 ? 1.6 : 1
  const dash =
    line.style === 'dotted'
      ? '1 1.5'
      : line.style === 'dashed' || line.style === 'dashSmallGap'
        ? '3 2'
        : line.style === 'dotDash'
          ? '3 1.5 1 1.5'
          : line.style === 'dotDotDash'
            ? '3 1.5 1 1.5 1 1.5'
            : undefined
  return { width, dash, double: line.style === 'double' }
}

const ROWS = 5
const COLS = 5
const CELL_W = 13
const CELL_H = 9

/** a miniature 5×5 table in the style, under the table's current style options */
export function TableStyleThumb({
  display,
  look,
}: {
  display: TableStyleDisplay | undefined
  look: TableLook
}) {
  const cells: ReactNode[] = []
  const lines: ReactNode[] = []
  const textColor = (row: number, col: number) => {
    const cond =
      (look.firstRow && row === 0 && display?.firstRow) ||
      (look.lastRow && row === ROWS - 1 && display?.lastRow) ||
      (look.firstColumn && col === 0 && display?.firstCol) ||
      (look.lastColumn && col === COLS - 1 && display?.lastCol) ||
      undefined
    return {
      color: hex(cond?.color ?? display?.wholeTable?.color, INK),
      bold: !!(cond?.bold ?? display?.wholeTable?.bold),
    }
  }
  const at = (row: number, col: number) => ({ row, rows: ROWS, col, span: 1, cols: COLS })
  const drawn = (line: CellBorder | undefined) =>
    line && line.style !== 'none' && line.style !== 'nil' ? line : undefined
  const own = (row: number, col: number, side: 'top' | 'right' | 'bottom' | 'left') =>
    row < 0 || col < 0 ? undefined : drawn(styledCell(display, look, at(row, col)).borders?.[side])
  const weight = (line: CellBorder) => (line.style === 'double' ? 1000 : 0) + (line.szEighths ?? 4)
  // both cells of a shared edge may be given a line there (a header's underline,
  // a total row's double top): the heavier shows, as in the collapsed table
  const shared = (before: CellBorder | undefined, after: CellBorder | undefined) =>
    before && after ? (weight(after) > weight(before) ? after : before) : (before ?? after)
  for (let row = 0; row < ROWS; row++) {
    for (let col = 0; col < COLS; col++) {
      const { fill, borders } = styledCellWithLines(display, look, at(row, col))
      const x = col * CELL_W
      const y = row * CELL_H
      const key = `${row}-${col}`
      cells.push(
        <rect
          key={`f${key}`}
          x={x}
          y={y}
          width={CELL_W}
          height={CELL_H}
          fill={hex(fill ?? undefined, PAPER)}
        />,
      )
      const text = textColor(row, col)
      cells.push(
        <line
          key={`t${key}`}
          x1={x + 3}
          x2={x + CELL_W - 3}
          y1={y + CELL_H / 2}
          y2={y + CELL_H / 2}
          stroke={text.color}
          strokeWidth={text.bold ? 1.6 : 0.9}
        />,
      )
      // each cell draws its top and left edge, the last row/column its far ones too
      const edges: Array<['top' | 'left' | 'bottom' | 'right', number, number, number, number]> = [
        ['top', x, y, x + CELL_W, y],
        ['left', x, y, x, y + CELL_H],
      ]
      if (row === ROWS - 1) edges.push(['bottom', x, y + CELL_H, x + CELL_W, y + CELL_H])
      if (col === COLS - 1) edges.push(['right', x + CELL_W, y, x + CELL_W, y + CELL_H])
      for (const [side, x1, y1, x2, y2] of edges) {
        const line =
          (side === 'top'
            ? shared(own(row - 1, col, 'bottom'), own(row, col, 'top'))
            : side === 'left'
              ? shared(own(row, col - 1, 'right'), own(row, col, 'left'))
              : undefined) ?? drawn(borders?.[side])
        if (!line) continue
        const stroke = lineStroke(line)
        const color = hex(line.color, INK)
        const offsets = stroke.double ? [-0.9, 0.9] : [0]
        for (const offset of offsets) {
          const horizontal = y1 === y2
          lines.push(
            <line
              key={`b${key}${side}${offset}`}
              x1={horizontal ? x1 : x1 + offset}
              x2={horizontal ? x2 : x2 + offset}
              y1={horizontal ? y1 + offset : y1}
              y2={horizontal ? y2 + offset : y2}
              stroke={color}
              strokeWidth={stroke.double ? 0.6 : stroke.width}
              strokeDasharray={stroke.dash}
            />,
          )
        }
      }
    }
  }
  return (
    <svg
      className="tbl-thumb-svg"
      width={COLS * CELL_W + 2}
      height={ROWS * CELL_H + 2}
      viewBox={`-1 -1 ${COLS * CELL_W + 2} ${ROWS * CELL_H + 2}`}
      aria-hidden="true"
    >
      {cells}
      {lines}
    </svg>
  )
}

interface GalleryEntry {
  styleId: string
  name: string
  group: BuiltInTableStyleGroup | 'custom'
  display: TableStyleDisplay | undefined
  /** false while a built-in style's definition is still being read */
  ready: boolean
}

const GROUP_LABELS: Record<GalleryEntry['group'], StringKey> = {
  custom: 'ribbonTableStylesCustom',
  plain: 'ribbonTableStylesPlain',
  grid: 'ribbonTableStylesGrid',
  list: 'ribbonTableStylesList',
}

const PAGE = 6

/**
 * Table Design ▸ Table Styles: a strip of previews with Word's row arrows and
 * a ▾ that opens every style, grouped like Word's gallery (the document's own
 * styles first), with Clear at the bottom.
 */
export function TableStyleGallery({
  styles,
  themeColors,
  look,
  activeStyleId,
  open,
  onOpenChange,
  onPick,
}: {
  styles: Map<string, StyleInfo> | undefined
  themeColors: ThemeColors | null
  look: TableLook
  activeStyleId: string | null
  open: boolean
  onOpenChange: (open: boolean) => void
  /** a style id, or null to clear the table's style */
  onPick: (styleId: string | null) => void
}) {
  const { t } = useI18n()
  const [builtIns, setBuiltIns] = useState<Map<string, StyleInfo> | null>(null)
  useEffect(() => {
    let live = true
    void loadBuiltInTableStyleInfos(themeColors).then((infos) => {
      if (live) setBuiltIns(infos)
    })
    return () => {
      live = false
    }
  }, [themeColors])

  const entries = useMemo<GalleryEntry[]>(() => {
    const tableStyles = [...(styles?.values() ?? [])].filter((info) => info.type === 'table')
    // Word knows a built-in style by its name: a document from another Word
    // language or another app can carry it under a different id
    const byName = new Map(tableStyles.map((info) => [info.name.toLowerCase(), info]))
    const builtIn = BUILT_IN_TABLE_STYLES.map((style) => {
      const own =
        tableStyles.find((info) => info.styleId === style.styleId) ??
        byName.get(style.name.toLowerCase())
      return {
        styleId: own?.styleId ?? style.styleId,
        name: style.name,
        group: style.group,
        // a style the document already has is previewed as the document defines it
        display: own?.tableDisplay ?? builtIns?.get(style.styleId)?.tableDisplay,
        ready: !!own || !!builtIns,
      }
    })
    const taken = new Set(builtIn.map((entry) => entry.styleId))
    const custom = tableStyles
      .filter(
        (info) =>
          !taken.has(info.styleId) &&
          !info.isDefault &&
          info.styleId !== 'TableNormal' &&
          info.name.toLowerCase() !== 'normal table',
      )
      .map((info) => ({
        styleId: info.styleId,
        name: info.name,
        group: 'custom' as const,
        display: info.tableDisplay,
        ready: true,
      }))
    return [...custom, ...builtIn]
  }, [styles, builtIns])

  const activeIndex = entries.findIndex((entry) => entry.styleId === activeStyleId)
  const [page, setPage] = useState(0)
  useEffect(() => {
    if (activeIndex >= 0) setPage(Math.floor(activeIndex / PAGE))
  }, [activeIndex])
  const pages = Math.max(1, Math.ceil(entries.length / PAGE))
  const shown = entries.slice(page * PAGE, page * PAGE + PAGE)

  const thumb = (entry: GalleryEntry) => (
    <button
      key={entry.styleId}
      className={`tbl-thumb${entry.styleId === activeStyleId ? ' active' : ''}`}
      data-tip={entry.name}
      aria-label={entry.name}
      aria-pressed={entry.styleId === activeStyleId}
      disabled={!entry.ready}
      onClick={() => {
        onPick(entry.styleId)
        onOpenChange(false)
      }}
    >
      <TableStyleThumb display={entry.display} look={look} />
    </button>
  )

  return (
    <div className="tbl-gallery">
      <div className="tbl-gallery-strip">{shown.map(thumb)}</div>
      <div className="tbl-gallery-nav">
        <button
          className="tbl-gallery-step"
          aria-label={t('ribbonTableStylesPrev')}
          data-tip={t('ribbonTableStylesPrev')}
          disabled={page === 0}
          onClick={() => setPage((p) => Math.max(0, p - 1))}
        >
          <span className="tbl-gallery-up">
            <IconCaret size={10} />
          </span>
        </button>
        <button
          className="tbl-gallery-step"
          aria-label={t('ribbonTableStylesNext')}
          data-tip={t('ribbonTableStylesNext')}
          disabled={page >= pages - 1}
          onClick={() => setPage((p) => Math.min(pages - 1, p + 1))}
        >
          <IconCaret size={10} />
        </button>
        <button
          className={`tbl-gallery-step tbl-gallery-more${open ? ' active' : ''}`}
          aria-label={t('ribbonTableStylesMore')}
          data-tip={t('ribbonTableStylesMore')}
          aria-expanded={open}
          onClick={() => onOpenChange(!open)}
        >
          <IconCaret size={10} />
        </button>
      </div>
      {open && (
        <div data-rb-panel="" className="tbl-gallery-panel">
          {(['custom', 'plain', 'grid', 'list'] as const).map((group) => {
            const inGroup = entries.filter((entry) => entry.group === group)
            if (inGroup.length === 0) return null
            return (
              <section key={group}>
                <div className="tbl-gallery-heading">{t(GROUP_LABELS[group])}</div>
                <div className="tbl-gallery-grid">{inGroup.map(thumb)}</div>
              </section>
            )
          })}
          <div className="tbl-gallery-sep" />
          <button
            className="tbl-gallery-clear"
            onClick={() => {
              onPick(null)
              onOpenChange(false)
            }}
          >
            {t('ribbonTableStyleClear')}
          </button>
        </div>
      )}
    </div>
  )
}
