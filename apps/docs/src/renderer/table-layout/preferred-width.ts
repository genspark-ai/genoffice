import type { TableAutoFitMode, TableModel, TablePreferredWidth } from '@genoffice/docx-engine'
import { expandAutofitColWidths } from './column-widths'

type TableAttrs = Record<string, unknown>

/**
 * The AutoFit choice a table stands on. A dxa w:tblW without a fixed w:tblLayout is
 * drawn at its declared grid ('fixed' in the attrs) but Word still autofits it.
 */
export function tableAutoFitModeOf(attrs: TableAttrs): TableAutoFitMode {
  if (attrs.tblAutoFit === 'contents' || attrs.tblAutoFit === 'window') return attrs.tblAutoFit
  const autofitLayout =
    attrs.docxIndex != null &&
    !attrs.tblAutoFitEdited &&
    attrs.tblDxaWidth === true &&
    attrs.tblFixedLayout !== true
  return autofitLayout ? 'contents' : 'fixed'
}

/** The w:tblW an edited table is saved with; undefined = the one its AutoFit mode implies. */
export function savedPreferredWidth(
  attrs: TableAttrs,
  gridTwips: number | undefined,
  columns: number,
): TablePreferredWidth | undefined {
  const width = (attrs.tblWidth as TablePreferredWidth | null | undefined) ?? undefined
  // a fixed table is as wide as its grid: a column inserted later moves its width
  if (width?.type === 'dxa' && attrs.tblAutoFit === 'fixed' && gridTwips) {
    if (Math.abs(gridTwips - width.twips) > columns) return { type: 'dxa', twips: gridTwips }
  }
  return width
}

/** The preferred width a table has now, as a save would write it. */
export function preferredWidthOf(attrs: TableAttrs): TablePreferredWidth {
  const gridTwips = Math.round((Number(attrs.widthPx) || 0) * 15)
  const columns = (attrs.colWidthsPct as number[] | null)?.length ?? 1
  const width = attrs.tblWidthEdited
    ? savedPreferredWidth(attrs, gridTwips, columns)
    : (attrs.tblWidth as TablePreferredWidth | null)
  if (width) return width
  if (attrs.tblAutoFit === 'window') return { type: 'pct', pct: 100 }
  if (attrs.tblAutoFit === 'contents' || !gridTwips) return { type: 'auto' }
  return { type: 'dxa', twips: gridTwips }
}

/**
 * The grid of a table given another w:tblW: the columns keep their shares of the new
 * width, as the parser stretches a grid to its declared width. A fixed layout stops
 * there; otherwise the autofit pass runs as for an opened file (min-content floor,
 * reclaim; auto widths past the text column shrink to it, probes 2026-09-17 / 09-23).
 */
export function layoutPreferredWidth(
  table: TableModel,
  gridTwips: number[],
  width: TablePreferredWidth,
  fixedLayout: boolean,
  fitTwips: number,
): TableModel {
  const now = gridTwips.reduce((sum, w) => sum + w, 0) || 1
  const total =
    width.type === 'dxa' ? width.twips : width.type === 'pct' ? (width.pct / 100) * fitTwips : now
  const model: TableModel = {
    rows: table.rows,
    cellMarTwips: table.cellMarTwips,
    align: table.align,
    indentTwips: table.indentTwips,
    colWidthsTwips: gridTwips.map((w) => Math.max(1, (w / now) * total)),
    colWidthsPct: gridTwips.map((w) => (w / now) * 100),
    // past the text column the grid carries the width, as in an opened file
    ...(width.type === 'pct' && width.pct <= 100 ? { widthPct: width.pct } : {}),
  }
  if (fixedLayout) return { ...model, fixedLayout: true }
  const autofit: TableModel =
    width.type === 'dxa' ? { ...model, dxaWidth: true } : { ...model, autoLayout: true }
  return expandAutofitColWidths(autofit, fitTwips)
}
