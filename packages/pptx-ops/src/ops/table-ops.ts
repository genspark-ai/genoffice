/**
 * Table and chart edit ops. Structure changes (merge/insert/delete) and style
 * edits reparse the slide, which regenerates element ids — those ops report
 * the surviving element's new id in the record's `after` so callers can keep
 * the selection.
 */
import {
  applyParagraphFormat,
  editChartElement,
  editTableCellText,
  editTableStructure,
  ensureTableStylePart,
  findGroupMember,
  markChartEditable,
  cleanupSupersededSlideResources,
  mergeTableCells,
  patchSlideXml,
  setTableCellAnchor,
  setTableCellMargins,
  setTableCellVert,
  setTableColWidth,
  setTableRowHeight,
  TABLE_STYLE_PRESETS,
  EMU_PER_PT,
  type Slide,
  type SlideElement,
  type TableElement,
  type TableMergeOp,
  type TableStructureOp,
  type TableStyleEdit,
} from '@genoffice/pptx-engine'
import {
  BUILTIN_TABLE_STYLES,
  editTableStyle,
  resolveBuiltinTableStyleId,
} from '@genoffice/pptx-engine'
import type { EditParagraph } from '../types'
import { applyEditParagraphs, collectParagraphFormatPatches } from '../edit-text'
import {
  GuidedError,
  register,
  requireRunColorSchemes,
  resolveElement,
  resolveGroup,
  resolveGroupChildId,
  resolveSlide,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'

/** PowerPoint's line weight ceiling. */
const MAX_BORDER_WIDTH_PT = 1584

/** Per-edit cell targets accepted by setTableStyle (a table is at most 50x50). */
const MAX_TABLE_STYLE_CELLS = 4096

function resolveStyleCells(raw: unknown): TableStyleEdit['cells'] | undefined {
  if (raw == null) return undefined
  if (!Array.isArray(raw)) {
    throw new GuidedError(
      'op "setTableStyle": cells must be an array of { "row": number, "col": number } pairs.',
    )
  }
  if (raw.length > MAX_TABLE_STYLE_CELLS) {
    throw new GuidedError(
      `op "setTableStyle": cells takes at most ${MAX_TABLE_STYLE_CELLS} entries, got ${raw.length}.`,
    )
  }
  return raw.map((entry, i) => {
    if (typeof entry !== 'object' || entry === null) {
      throw new GuidedError(`op "setTableStyle": cells[${i}] must be a { row, col } object.`)
    }
    const { row, col } = entry as { row?: unknown; col?: unknown }
    if (!Number.isInteger(row) || !Number.isInteger(col)) {
      throw new GuidedError(`op "setTableStyle": cells[${i}] row and col must be integers.`)
    }
    if ((row as number) < 0 || (col as number) < 0) {
      throw new GuidedError(`op "setTableStyle": cells[${i}] row and col must be >= 0.`)
    }
    return { row: row as number, col: col as number }
  })
}

const cellList = (raw: unknown): raw is Array<{ row: number; col: number }> =>
  Array.isArray(raw) &&
  raw.length > 0 &&
  raw.every((c) => Number.isInteger(c?.row) && Number.isInteger(c?.col))

register({
  name: 'setTableCell',
  validate(op, ctx) {
    resolveElement(ctx, op, { types: ['table'] })
    if (typeof op.row !== 'number' || typeof op.col !== 'number' || !Array.isArray(op.paragraphs)) {
      throw new GuidedError('op "setTableCell" needs "row", "col" and "paragraphs".')
    }
    requireRunColorSchemes(op.paragraphs, 'setTableCell')
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op, { types: ['table'] })
    const row = op.row as number
    const col = op.col as number
    // Callers (the cell editor, the AI tools, scripts) send EditParagraphs:
    // rebuild them onto the cell's current paragraphs exactly like setText does
    // for shapes, so the run/paragraph properties the caller cannot express
    // (size, color, font, bold, bullets, theme links) stay with the cell instead
    // of falling back to the table-style defaults.
    const cell = (el as TableElement).rows[row]?.[col]
    const previousXml = patchSlideXml(slide)
    const edited = op.paragraphs as EditParagraph[]
    const paragraphs = applyEditParagraphs(cell?.text?.paragraphs ?? [], edited)
    // Bullets, spacing and direction toggled during the edit session ride along
    // as per-paragraph patches (bullet/lineSpacingPct/spaceBeforePt/spaceAfterPt/
    // rtl); setText applies them through setElementParagraphFormat, which is
    // table-wide for a table, so patch the cell's rebuilt paragraphs directly.
    for (const { index: pi, patch } of collectParagraphFormatPatches(edited)) {
      const target = paragraphs[pi]
      if (!target) continue
      // the rebuild spread shares pPrExplicit with the cell's current paragraph
      if (target.pPrExplicit) target.pPrExplicit = { ...target.pPrExplicit }
      applyParagraphFormat([target], patch)
    }
    if (!editTableCellText(slide, el.id, row, col, paragraphs)) {
      throw new GuidedError(
        `op "setTableCell": cell (${op.row}, ${op.col}) does not exist on table "${el.id}".`,
      )
    }
    // a Fallback picture that went with the table's last equation leaves no relationship behind
    cleanupSupersededSlideResources(ctx.opened, slide, previousXml, patchSlideXml(slide))
    return { op }
  },
})

register({
  name: 'tableMerge',
  validate(op, ctx) {
    resolveElement(ctx, op, { types: ['table'] })
    if (typeof op.kind !== 'string' || typeof op.row !== 'number' || typeof op.col !== 'number') {
      throw new GuidedError('op "tableMerge" needs "kind", "row" and "col".')
    }
    if (op.kind === 'merge-range' && (typeof op.row2 !== 'number' || typeof op.col2 !== 'number')) {
      throw new GuidedError('op "tableMerge" with kind "merge-range" needs "row2" and "col2".')
    }
    if (op.kind === 'split' && (op.cols !== undefined || op.rows !== undefined)) {
      const count = (v: unknown) => v === undefined || (Number.isInteger(v) && (v as number) >= 1)
      if (!count(op.cols) || !count(op.rows) || (op.cells !== undefined && !cellList(op.cells))) {
        throw new GuidedError(
          'op "tableMerge" with kind "split": "cols" and "rows" are whole numbers from 1, "cells" a list of {row, col}.',
        )
      }
    }
  },
  apply(op, ctx): OpRecord {
    const { index, el } = resolveElement(ctx, op, { types: ['table'] })
    const r = mergeTableCells(ctx.opened, index, el.id, {
      kind: op.kind,
      row: op.row,
      col: op.col,
      ...(op.kind === 'merge-range' ? { row2: op.row2, col2: op.col2 } : {}),
      ...(op.kind === 'split' && op.cols !== undefined ? { cols: op.cols } : {}),
      ...(op.kind === 'split' && op.rows !== undefined ? { rows: op.rows } : {}),
      ...(op.kind === 'split' && op.cells ? { cells: op.cells } : {}),
    } as TableMergeOp)
    if (!r) {
      throw new GuidedError(
        `op "tableMerge": ${op.kind} is not possible at (${op.row}, ${op.col}) — check merge boundaries.`,
      )
    }
    return { op, after: { elementId: r.elementId } }
  },
})

register({
  name: 'tableStructure',
  validate(op, ctx) {
    resolveElement(ctx, op, { types: ['table'] })
    if (typeof op.kind !== 'string' || typeof op.index !== 'number') {
      throw new GuidedError('op "tableStructure" needs "kind" and "index".')
    }
  },
  apply(op, ctx): OpRecord {
    const { index, el } = resolveElement(ctx, op, { types: ['table'] })
    const failed = () =>
      new GuidedError(
        `op "tableStructure": ${op.kind} at index ${op.index} failed (index outside the table, or the last row/column?).`,
      )
    // several rows or columns at once: deleted one by one from `index` on, or inserted one by one beside it
    const deleting = op.kind === 'delete-row' || op.kind === 'delete-col'
    const count = Number.isInteger(op.count) && (op.count as number) > 1 ? op.count : 1
    const table = el as TableElement
    const total = op.kind === 'delete-row' ? table.rowHeights.length : table.colWidths.length
    if (deleting && (op.index as number) + (count as number) > total) throw failed()
    if (deleting && (count as number) >= total) throw failed()
    let elementId = el.id
    for (let i = 0; i < (count as number); i++) {
      const r = editTableStructure(ctx.opened, index, elementId, {
        kind: op.kind,
        index: op.index,
        ...(op.before ? { before: true } : {}),
      } as TableStructureOp)
      if (!r) throw failed()
      elementId = r.elementId
    }
    return { op, after: { elementId } }
  },
})

register({
  name: 'setTableRowHeight',
  validate(op, ctx) {
    resolveElement(ctx, op, { types: ['table'] })
    if (typeof op.row !== 'number' || typeof op.hEmu !== 'number') {
      throw new GuidedError('op "setTableRowHeight" needs "row" and "hEmu".')
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op, { types: ['table'] })
    if (!setTableRowHeight(slide, el.id, op.row as number, op.hEmu as number)) {
      throw new GuidedError(`op "setTableRowHeight": row ${op.row} does not exist on "${el.id}".`)
    }
    return { op }
  },
})

register({
  name: 'setTableCellAnchor',
  validate(op, ctx) {
    resolveElement(ctx, op, { types: ['table'] })
    if (typeof op.row !== 'number' || typeof op.col !== 'number') {
      throw new GuidedError('op "setTableCellAnchor" needs "row" and "col".')
    }
    if (!['top', 'middle', 'bottom'].includes(String(op.anchor))) {
      throw new GuidedError('op "setTableCellAnchor" needs "anchor": top/middle/bottom.')
    }
    if (op.centered !== undefined && typeof op.centered !== 'boolean') {
      throw new GuidedError('op "setTableCellAnchor": "centered" must be true or false.')
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op, { types: ['table'] })
    if (
      !setTableCellAnchor(
        slide,
        el.id,
        op.row as number,
        op.col as number,
        op.anchor as 'top' | 'middle' | 'bottom',
        op.centered as boolean | undefined,
      )
    ) {
      throw new GuidedError(
        `op "setTableCellAnchor": cell (${op.row}, ${op.col}) does not exist on "${el.id}".`,
      )
    }
    return { op }
  },
})

register({
  name: 'setTableCellMargins',
  validate(op, ctx) {
    resolveElement(ctx, op, { types: ['table'] })
    const cells = op.cells as Array<{ row?: unknown; col?: unknown }> | undefined
    if (
      !Array.isArray(cells) ||
      !cells.length ||
      cells.some((c) => typeof c?.row !== 'number' || typeof c?.col !== 'number')
    ) {
      throw new GuidedError('op "setTableCellMargins" needs "cells": [{row, col}, …].')
    }
    if (op.margins === null) return
    const m = op.margins as Record<string, unknown> | undefined
    const sides = ['l', 'r', 't', 'b'].filter((k) => m?.[k] !== undefined)
    if (!m || !sides.length || sides.some((k) => !Number.isFinite(m[k]) || (m[k] as number) < 0)) {
      throw new GuidedError(
        'op "setTableCellMargins" needs "margins": any of {l, r, t, b} in EMU (0 or more), or null for the default margins.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op, { types: ['table'] })
    const cells = op.cells as Array<{ row: number; col: number }>
    const margins = op.margins as Partial<Record<'l' | 'r' | 't' | 'b', number>> | null
    if (!setTableCellMargins(slide, el.id, cells, margins)) {
      throw new GuidedError(`op "setTableCellMargins": a cell given does not exist on "${el.id}".`)
    }
    return { op }
  },
})

const CELL_VERTS = ['horz', 'vert', 'vert270', 'wordArtVert', 'eaVert'] as const

register({
  name: 'setTableCellTextDirection',
  validate(op, ctx) {
    resolveElement(ctx, op, { types: ['table'] })
    if (!cellList(op.cells)) {
      throw new GuidedError('op "setTableCellTextDirection" needs "cells": [{row, col}, …].')
    }
    if (!CELL_VERTS.includes(op.vert as (typeof CELL_VERTS)[number])) {
      throw new GuidedError(
        `op "setTableCellTextDirection" needs "vert": ${CELL_VERTS.join(' / ')}.`,
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op, { types: ['table'] })
    const cells = op.cells as Array<{ row: number; col: number }>
    if (!setTableCellVert(slide, el.id, cells, op.vert as (typeof CELL_VERTS)[number])) {
      throw new GuidedError(
        `op "setTableCellTextDirection": a cell given does not exist on "${el.id}".`,
      )
    }
    return { op }
  },
})

register({
  name: 'setTableColWidth',
  validate(op, ctx) {
    resolveElement(ctx, op, { types: ['table'] })
    if (typeof op.col !== 'number' || typeof op.wEmu !== 'number') {
      throw new GuidedError('op "setTableColWidth" needs "col" and "wEmu".')
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op, { types: ['table'] })
    if (!setTableColWidth(slide, el.id, op.col as number, op.wEmu as number)) {
      throw new GuidedError(`op "setTableColWidth": column ${op.col} does not exist on "${el.id}".`)
    }
    return { op }
  },
})

// ── setTableStyle ───────────────────────────────────────────────────────
// Model-facing fields resolve here so the ribbon and the AI send the same op:
// a preset name pins its fixed-color style definition into tableStyles.xml
// (built-in GUIDs track theme colors, so colors would drift), and applying a
// preset clears direct cell formatting like PowerPoint's style gallery does.
const HEX_RE = /^#[0-9A-Fa-f]{6}$/
const STYLE_FIELDS = [
  'styleId',
  'firstRow',
  'lastRow',
  'firstCol',
  'lastCol',
  'bandRow',
  'bandCol',
  'rtl',
  'shadingColor',
  'borderColor',
  'borderWidthPt',
  'borderPreset',
  'cells',
] as const

interface ResolvedTableStyle {
  edit: TableStyleEdit
  stylePart?: { styleId: string; styleDefXml: string }
}

function resolveTableStyle(op: Op): ResolvedTableStyle {
  if (op.styleName != null) {
    const preset = TABLE_STYLE_PRESETS[String(op.styleName)]
    if (!preset) {
      throw new GuidedError(
        `op "setTableStyle": unknown styleName "${String(op.styleName)}". Presets: ${Object.keys(TABLE_STYLE_PRESETS).join(', ')}.`,
      )
    }
    return {
      edit: {
        tblPrXml: preset.tblPrXml,
        clearDirectFormatting: true,
        // Grid presets draw the outer frame with direct borders (styles only have inner lines)
        ...(preset.border
          ? {
              borderPreset: 'all' as const,
              borderColor: preset.border.color,
              borderWidthEmu: preset.border.widthEmu,
            }
          : {}),
      },
      ...(preset.styleId
        ? { stylePart: { styleId: preset.styleId, styleDefXml: preset.styleDefXml! } }
        : {}),
    }
  }
  if (!STYLE_FIELDS.some((f) => op[f] != null)) {
    throw new GuidedError(
      'op "setTableStyle" needs "styleName", "styleId" (a built-in style name or GUID) or at least one of firstRow, lastRow, firstCol, lastCol, bandRow, bandCol, shadingColor, borderColor, borderWidthPt, borderPreset.',
    )
  }
  let styleId: string | undefined
  if (op.styleId != null) {
    if (typeof op.styleId !== 'string' || !op.styleId.trim()) {
      throw new GuidedError('op "setTableStyle": "styleId" must be a built-in style name or GUID.')
    }
    styleId = resolveBuiltinTableStyleId(op.styleId)
    if (!styleId) {
      throw new GuidedError(
        `op "setTableStyle": unknown styleId "${op.styleId}". Built-in styles: ${BUILTIN_TABLE_STYLES.map((s) => s.name).join(', ')}.`,
      )
    }
  }
  if (
    op.shadingColor != null &&
    op.shadingColor !== 'none' &&
    !HEX_RE.test(String(op.shadingColor).trim())
  ) {
    throw new GuidedError('op "setTableStyle": shadingColor must be #RRGGBB or "none".')
  }
  if (op.borderColor != null && !HEX_RE.test(String(op.borderColor).trim())) {
    throw new GuidedError('op "setTableStyle": borderColor must be #RRGGBB.')
  }
  if (op.borderWidthPt != null) {
    const w = Number(op.borderWidthPt)
    if (!Number.isFinite(w) || w <= 0 || w > MAX_BORDER_WIDTH_PT) {
      throw new GuidedError(
        'op "setTableStyle": borderWidthPt must be a finite number > 0 and <= 1584.',
      )
    }
  }
  if (op.borderPreset != null && op.borderPreset !== 'all' && op.borderPreset !== 'none') {
    throw new GuidedError('op "setTableStyle": borderPreset must be "all" or "none".')
  }
  return {
    edit: {
      ...(styleId ? { styleId } : {}),
      // a gallery pick clears direct cell fills so the style shows, like the preset path
      ...(styleId && op.keepFormatting !== true ? { clearDirectFormatting: true } : {}),
      ...(op.firstRow != null ? { firstRow: Boolean(op.firstRow) } : {}),
      ...(op.lastRow != null ? { lastRow: Boolean(op.lastRow) } : {}),
      ...(op.firstCol != null ? { firstCol: Boolean(op.firstCol) } : {}),
      ...(op.lastCol != null ? { lastCol: Boolean(op.lastCol) } : {}),
      ...(op.bandCol != null ? { bandCol: Boolean(op.bandCol) } : {}),
      ...(op.bandRow != null ? { bandRow: Boolean(op.bandRow) } : {}),
      ...(op.rtl != null ? { rtl: Boolean(op.rtl) } : {}),
      ...(op.shadingColor != null ? { shadingColor: String(op.shadingColor).trim() } : {}),
      ...(op.borderColor != null ? { borderColor: String(op.borderColor).trim() } : {}),
      ...(op.borderWidthPt != null
        ? { borderWidthEmu: Math.round(Number(op.borderWidthPt) * EMU_PER_PT) }
        : {}),
      ...(op.borderPreset != null ? { borderPreset: op.borderPreset as 'all' | 'none' } : {}),
      ...(op.cells != null ? { cells: resolveStyleCells(op.cells) } : {}),
    },
  }
}

register({
  name: 'setTableStyle',
  validate(op, ctx) {
    resolveElement(ctx, op, { types: ['table'] })
    resolveTableStyle(op)
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op, { types: ['table'] })
    const { edit, stylePart } = resolveTableStyle(op)
    if (stylePart) ensureTableStylePart(ctx.opened, stylePart.styleId, stylePart.styleDefXml)
    if (!editTableStyle(slide, el.id, edit)) {
      throw new GuidedError(`op "setTableStyle": table "${el.id}" rejected the style edit.`)
    }
    return { op, after: edit }
  },
})

function resolveChart(
  ctx: OpContext,
  op: Op,
): { index: number; slide: Slide; el: SlideElement; groupId?: string } {
  if (!op.group) return resolveElement(ctx, op, { types: ['chart'] })
  const { index, slide } = resolveSlide(ctx, op)
  const groupId = resolveGroup(op, index, slide.elements)
  const ref = String(op.target?.el ?? '')
  const el = findGroupMember(slide, groupId, resolveGroupChildId(slide, groupId, ref))?.chain.at(-1)
  if (el?.type !== 'chart') {
    throw new GuidedError(
      `op "${op.op}": no chart "${ref}" in group "${String(op.group)}" on slide ${index}; target.el is a chart member of that group, at any depth.`,
    )
  }
  return { index, slide, el, groupId }
}

// ── setChart ────────────────────────────────────────────────────────────
// The chart part XML (and embedded workbook) is rewritten wholesale; the
// import-confirmation dialog is UI and stays in the shim.
register({
  name: 'setChart',
  validate(op, ctx) {
    resolveChart(ctx, op)
    if (typeof op.patch !== 'object' || op.patch === null) {
      throw new GuidedError('op "setChart" needs "patch": a chart edit object.')
    }
    const shapes = (op.patch as { seriesShapes?: unknown }).seriesShapes
    if (shapes !== undefined) {
      const known = ['box', 'cylinder', 'cone', 'coneToMax', 'pyramid', 'pyramidToMax']
      if (
        typeof shapes !== 'object' ||
        shapes === null ||
        Object.values(shapes).some((v) => !known.includes(v as string))
      ) {
        throw new GuidedError(
          `op "setChart": "seriesShapes" maps a series index to one of ${known.join(', ')}.`,
        )
      }
    }
  },
  apply(op, ctx): OpRecord {
    const { index, slide, el, groupId } = resolveChart(ctx, op)
    // Mark aislides-chart on first edit (the conversion itself is lossless; no re-prompt after one confirmation)
    markChartEditable(slide, el.id, groupId)
    if (
      !editChartElement(
        ctx.opened,
        index,
        el.id,
        op.patch as Parameters<typeof editChartElement>[3],
        groupId,
      )
    ) {
      throw new GuidedError(`op "setChart": chart "${el.id}" rejected the edit.`)
    }
    return { op, after: op.patch }
  },
})
