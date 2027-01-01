import { z } from 'zod'
import type { EncryptedOpenProblem } from './encrypted-open'
import { normalizeCustomProfile } from '@genoffice/ai-provider/browser'

import {
  HEADER_FOOTER_PICTURE_POSITION,
  MAX_CREATE_DOCUMENT_CONTENT_CHARS,
  MAX_CREATE_DOCUMENT_TITLE_CHARS,
  MAX_CSV_EXPORT_CHARS,
  MAX_PDF_EXPORT_PARTS,
  MAX_PRINT_HTML_CHARS,
  MAX_PDF_TEMPLATE_CHARS,
  MAX_SAVE_EDITS,
  MAX_SAVE_EDITS_TOTAL,
  MAX_SAVE_STRUCTURAL_OPS,
  SAVE_EDITS_CHUNK_JSON_MAX,
  SAVE_EDITS_CHUNK_MAX,
} from './ipc-channels'
import { ADDABLE_SHAPE_TYPES } from '@genoffice/xlsx-gateway/shared/shape-types'
import {
  PIVOT_AGGREGATIONS,
  PIVOT_SHOW_DATA_AS,
} from '@genoffice/xlsx-gateway/domain/pivot-value-modes'
import {
  CHART_CATEGORY_WIRE_MAX,
  CHART_TEXT_WIRE_MAX,
  drawingAnchorSchema,
  hexColorSchema,
  shapePaintSchema,
  pageMarginsSettingSchema,
  richRunSchema,
  workbookChartEditSchema,
  workbookStyleEditSchema,
  workbookVisualEditSchema,
} from '@genoffice/xlsx-gateway/shared/edit-schemas'
import type {
  AiChatRequest,
  AiChatResponse,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  GenSparkAccountStatus,
} from '@genoffice/ai-provider'
import type { AiPanelPrefs } from '@genoffice/ui'

// edit schemas shared with the xlsx gateway package; re-exported so IPC consumers keep one import site
export {
  CHART_CATEGORY_WIRE_MAX,
  CHART_TEXT_WIRE_MAX,
  MAX_PATCH_ENTRY_BYTES,
  editableBorderStyleSchema,
  workbookChartEditSchema,
  workbookStyleEditSchema,
  workbookVisualEditSchema,
} from '@genoffice/xlsx-gateway/shared/edit-schemas'
export type {
  WorkbookChartEdit,
  WorkbookRichRun,
  WorkbookStyleEdit,
  WorkbookVisualEdit,
} from '@genoffice/xlsx-gateway/shared/edit-schemas'

const MAX_RANGE_CELLS = 100_000
const cellScalarSchema = z.union([z.string(), z.number().finite(), z.boolean(), z.null()])
const cellAreaSchema = z
  .object({
    startRow: z.number().int().nonnegative(),
    startColumn: z.number().int().nonnegative(),
    endRow: z.number().int().nonnegative(),
    endColumn: z.number().int().nonnegative(),
  })
  .strict()
const sheetThreadReplySchema = z
  .object({
    id: z.string().max(64),
    personId: z.string().max(64),
    author: z.string().max(255),
    dT: z.string().max(40),
    text: z.string().max(32_767),
  })
  .strict()

/// Threaded (modern) comment identity; the root text is the note's `text`.
export const sheetThreadSchema = z
  .object({
    id: z.string().max(64),
    personId: z.string().max(64),
    author: z.string().max(255),
    dT: z.string().max(40),
    done: z.boolean(),
    replies: z.array(sheetThreadReplySchema).max(500),
  })
  .strict()
export type SheetThread = z.infer<typeof sheetThreadSchema>
export type SheetThreadReply = z.infer<typeof sheetThreadReplySchema>

const sheetProtectionAllowSchema = z
  .object({
    selectLockedCells: z.boolean(),
    selectUnlockedCells: z.boolean(),
    formatCells: z.boolean(),
    formatColumns: z.boolean(),
    formatRows: z.boolean(),
    insertColumns: z.boolean(),
    insertRows: z.boolean(),
    insertHyperlinks: z.boolean(),
    deleteColumns: z.boolean(),
    deleteRows: z.boolean(),
    sort: z.boolean(),
    autoFilter: z.boolean(),
    pivotTables: z.boolean(),
    objects: z.boolean(),
    scenarios: z.boolean(),
  })
  .strict()
const sheetPasswordHashSchema = z.union([
  z.object({ legacy: z.string().min(1).max(8) }).strict(),
  z
    .object({
      algorithmName: z.string().min(1).max(32),
      hashValue: z.string().max(1024),
      saltValue: z.string().max(1024),
      spinCount: z.number().int().nonnegative(),
    })
    .strict(),
])
const sheetProtectionSchema = z
  .object({
    protected: z.boolean(),
    hasPassword: z.boolean(),
    /// Absent from stale sidecar binaries.
    allow: sheetProtectionAllowSchema.optional(),
    password: sheetPasswordHashSchema.optional(),
  })
  .strict()
  .nullable()
const protectedRangesSchema = z
  .array(
    z
      .object({
        name: z.string().min(1),
        sqref: z.string().min(1),
        hasPassword: z.boolean(),
      })
      .strict(),
  )
  .max(1_024)

const sparklineGroupsSchema = z
  .array(
    z
      .object({
        type: z.enum(['line', 'column', 'stacked']),
        color: z.string().optional(),
        negativeColor: z.string().optional(),
        cells: z
          .array(
            z
              .object({
                /// A1 address of the host cell.
                cell: z.string().min(2),
                /// `Sheet1!A2:C2` source range (sheet-qualified, `$` allowed).
                sourceRef: z.string().min(1),
              })
              .strict(),
          )
          .max(500),
      })
      .strict(),
  )
  .max(100)

/// OOXML customFilter comparison operators; absent means "equal". Wildcard
/// matching (contains / begins with) is encoded in the value string itself.
const customFilterOperatorSchema = z.enum([
  'equal',
  'notEqual',
  'greaterThan',
  'greaterThanOrEqual',
  'lessThan',
  'lessThanOrEqual',
])

/// One filter column's criteria — shared by the save snapshot
/// (WorkbookFilterState) and the open-time restore (WorkbookRangeResult).
const filterColumnStateSchema = z
  .object({
    /// 0-based offset from the filter range's first column, per OOXML.
    colId: z.number().int().nonnegative().max(16_383),
    /// Filter values are cell texts, so they share the cell's 32,767 cap.
    values: z.array(z.string().max(32_767)).max(10_000).optional(),
    blank: z.boolean().optional(),
    customs: z
      .object({
        and: z.boolean().optional(),
        filters: z
          .array(
            z
              .object({
                val: z.union([z.string().max(32_767), z.number().finite()]),
                operator: customFilterOperatorSchema.optional(),
              })
              .strict(),
          )
          .min(1)
          .max(2),
      })
      .strict()
      .optional(),
  })
  .strict()
  .refine(
    (column) =>
      column.values !== undefined || column.blank !== undefined || column.customs !== undefined,
    { message: 'A filter column needs values, a blank flag, or custom criteria.' },
  )

const A1_CELL_PATTERN = /^[A-Z]{1,3}[1-9][0-9]{0,6}$/
const SQREF_PATTERN =
  /^[A-Z]{1,3}[1-9][0-9]{0,6}(?::[A-Z]{1,3}[1-9][0-9]{0,6})?(?: [A-Z]{1,3}[1-9][0-9]{0,6}(?::[A-Z]{1,3}[1-9][0-9]{0,6})?)*$/
export const MAX_SQREF_LENGTH = 2_000

/// A1 references as the file has them; the renderer checks them against the grid.
const sheetViewPositionSchema = z
  .object({
    topLeftCell: z.string().max(16).optional(),
    activeCell: z.string().max(16).optional(),
    sqref: z.string().max(MAX_SQREF_LENGTH).optional(),
    tabSelected: z.boolean().optional(),
  })
  .strict()

const worksheetMetadataSchema = z
  .object({
    id: z.string().min(1),
    name: z.string().min(1),
    rowCount: z.number().int().positive(),
    columnCount: z.number().int().positive(),
    /// Uncompressed worksheet XML size reported by the sidecar. Optional for
    /// compatibility with an older sidecar binary.
    sourceXmlBytes: z.number().int().nonnegative().optional(),
    progressive: z.boolean().optional(),
    /// Worksheet protection from the metadata pass. Absent for old sidecars.
    protection: z
      .object({ sheetProtection: sheetProtectionSchema, protectedRanges: protectedRangesSchema })
      .strict()
      .optional(),
    /// Cells with a value, formula or style (rowCount x columnCount is only
    /// the bounding box). Optional for compatibility with an older sidecar.
    storedCellCount: z.number().int().nonnegative().optional(),
    /// Stored cells with a value or formula, and the box they span.
    valueCellCount: z.number().int().nonnegative().optional(),
    valueRowCount: z.number().int().nonnegative().optional(),
    valueColumnCount: z.number().int().nonnegative().optional(),
    columnWidths: z.array(
      z
        .object({
          startColumn: z.number().int().nonnegative(),
          endColumn: z.number().int().nonnegative(),
          width: z.number().nonnegative().optional(),
          hidden: z.boolean(),
          outlineLevel: z.number().int().min(1).max(7).optional(),
          collapsed: z.boolean().optional(),
          styleIndex: z.number().int().positive().optional(),
        })
        .strict(),
    ),
    // 0 is legal in the file (sheetFormatPr on all-hidden sheets) and means
    // "no default"; the engine normalizes it to null, but a stray 0 must not
    // reject the whole workbook — the preload maps it back to null.
    defaultRowHeight: z.number().nonnegative().nullable(),
    /// sheetFormatPr/@customHeight — the default row height is user-fixed, so
    /// wrap rows without their own ht are NOT auto-fit on open. Optional for
    /// compatibility with an older sidecar binary.
    defaultRowHeightFixed: z.boolean().optional(),
    defaultColumnWidth: z.number().nonnegative().nullable(),
    /// sheetFormatPr/@baseColWidth — the built-in default column width is
    /// derived from this (default 8) when defaultColWidth is absent.
    /// Optional for compatibility with an older sidecar binary.
    baseColumnWidth: z.number().nonnegative().nullable().optional(),
    freeze: z
      .object({
        frozenColumns: z.number().int().nonnegative(),
        frozenRows: z.number().int().nonnegative(),
      })
      .strict()
      .nullable(),
    hidden: z.boolean(),
    /// state="veryHidden": only VBA can unhide it in Excel.
    veryHidden: z.boolean().optional(),
    tabColor: z.string().nullable(),
    showGridLines: z.boolean(),
    /// sheetView/@showFormulas — the sheet opens in formula view.
    showFormulas: z.boolean().optional(),
    /// sheetView/@showRowColHeaders — false hides the heading strips.
    showRowColHeaders: z.boolean().optional(),
    /// sheetView/@rightToLeft — the grid is mirrored (column A at the right).
    rightToLeft: z.boolean().optional(),
    /// Saved normal-view zoom percent (10-400); omitted at the 100% default.
    zoomScale: z.number().int().min(10).max(400).optional(),
    /// Where the sheet was left when it was saved (the first sheetView).
    viewPosition: sheetViewPositionSchema.optional(),
    /// sheetFormatPr/@outlineLevelRow|Col — outline depth before rows stream in.
    outlineLevelRow: z.number().int().min(1).max(7).optional(),
    outlineLevelCol: z.number().int().min(1).max(7).optional(),
    /// sheetPr/outlinePr summaryBelow / summaryRight; omitted at the default (true).
    outlineSummaryBelow: z.literal(false).optional(),
    outlineSummaryRight: z.literal(false).optional(),
    tables: z.array(
      z
        .object({
          range: cellAreaSchema,
          headerRowCount: z.number().int().nonnegative(),
          showRowStripes: z.boolean(),
          showColumnStripes: z.boolean(),
          /// autoFilter has live criteria: Excel re-ranks row stripes by
          /// visible order while a filter hides rows.
          filterActive: z.boolean().optional(),
          /// The table part's own per-column criteria (same shape as the
          /// sheet level's autoFilterColumns), read back for the open-time
          /// restore so an Excel-table filter survives the round trip.
          filterColumns: z.array(filterColumnStateSchema).max(1_000).optional(),
          /// table/@displayName (falling back to @name) — the structured-reference token.
          name: z.string().optional(),
          /// tableColumn/@name in column order, for the formula engine's titleMap.
          columns: z.array(z.string()).optional(),
          styleName: z.string().optional(),
          headerFill: z.string().optional(),
          headerFontColor: z.string().optional(),
          stripeFill: z.string().optional(),
          secondRowStripeFill: z.string().optional(),
          columnStripeFill: z.string().optional(),
          secondColumnStripeFill: z.string().optional(),
          wholeTableFill: z.string().optional(),
          firstColumnFill: z.string().optional(),
          lastColumnFill: z.string().optional(),
          totalRowFill: z.string().optional(),
          totalRowFontColor: z.string().optional(),
          /// Rule Excel draws across the top of the totals band.
          totalRowBorderColor: z.string().optional(),
          totalRowBorderStyle: z.string().optional(),
          /// Data-band text color (Dark families paint white on the solid body).
          bodyFontColor: z.string().optional(),
          firstHeaderCellFontColor: z.string().optional(),
          /// table/@totalsRowCount — bottom rows styled as the totals band.
          totalsRowCount: z.number().int().nonnegative().optional(),
          /// Style frame color (outline + header rule) for border-drawn families.
          borderColor: z.string().optional(),
          /// Custom-style wholeTable borders: outline + inner grid + header rule.
          wholeTableBorderColor: z.string().optional(),
          wholeTableBorderStyle: z.string().optional(),
          innerHorizontalBorderColor: z.string().optional(),
          innerHorizontalBorderStyle: z.string().optional(),
          innerVerticalBorderColor: z.string().optional(),
          innerVerticalBorderStyle: z.string().optional(),
          headerBottomBorderColor: z.string().optional(),
          headerBottomBorderStyle: z.string().optional(),
        })
        .strict(),
    ),
    comments: z.array(
      z
        .object({
          row: z.number().int().nonnegative(),
          column: z.number().int().nonnegative(),
          author: z.string(),
          text: z.string(),
          thread: sheetThreadSchema.extend({ text: z.string() }).optional(),
          /// The picture the note's shape is showing, fetched with readMedia
          /// under this id — the same shape a cell image would use.
          image: z.object({ id: z.string() }).strict().optional(),
        })
        .strict(),
    ),
    /// PivotTable output areas; the renderer blocks edits inside them.
    pivotRanges: z.array(cellAreaSchema).max(1_000),
    /// Part paths for on-demand pivot definition reads (refresh support).
    /// Defaulted so a stale sidecar binary degrades to "no refresh" gracefully.
    pivotTables: z
      .array(
        z
          .object({
            path: z.string().min(1),
            cachePath: z.string().min(1).nullable(),
            outputRef: z.string().min(1),
            /// Pivot style bands resolved sidecar-side from pivotTableStyleInfo
            /// (Excel keeps pivot styling out of cell xfs). Each band carries
            /// fill / font color / bold; an absent value inherits the band
            /// below it. Precedence, lowest first: wholeTable, row stripes,
            /// column stripes, firstColumn, subheading / subtotal, header
            /// (+ firstHeaderCell), totalRow.
            headerFill: z.string().optional(),
            headerFontColor: z.string().optional(),
            headerBold: z.boolean().optional(),
            /// Top-left cell of the output area, above the header band.
            firstHeaderCellFontColor: z.string().optional(),
            firstHeaderCellBold: z.boolean().optional(),
            wholeTableFill: z.string().optional(),
            wholeTableFontColor: z.string().optional(),
            /// Row stripes: even offsets from firstDataRow take stripeFill,
            /// odd ones secondRowStripeFill (only sent with showRowStripes).
            stripeFill: z.string().optional(),
            secondRowStripeFill: z.string().optional(),
            /// Column stripes over the data columns from firstDataCol (only
            /// sent with showColStripes); they skip the header rows.
            columnStripeFill: z.string().optional(),
            secondColumnStripeFill: z.string().optional(),
            /// Row-label columns left of firstDataCol (Excel "Row Headers").
            firstColumnFill: z.string().optional(),
            firstColumnBold: z.boolean().optional(),
            /// Level-1 row subheadings (rowKinds 's').
            subheadingFill: z.string().optional(),
            subheadingFontColor: z.string().optional(),
            subheadingBold: z.boolean().optional(),
            /// Deeper row subheadings (rowKinds 'S').
            subheading2Fill: z.string().optional(),
            subheading2FontColor: z.string().optional(),
            subheading2Bold: z.boolean().optional(),
            /// Subtotal rows (rowKinds 't').
            subtotalFill: z.string().optional(),
            subtotalFontColor: z.string().optional(),
            subtotalBold: z.boolean().optional(),
            /// Grand-total row (rowKinds 'g').
            totalRowFill: z.string().optional(),
            totalRowFontColor: z.string().optional(),
            totalRowBold: z.boolean().optional(),
            /// A named pivotTableStyleInfo: band rows bold even with no fills.
            styled: z.boolean().optional(),
            firstDataRow: z.number().int().nonnegative().optional(),
            firstDataCol: z.number().int().nonnegative().optional(),
            rowGrandTotals: z.boolean().optional(),
            /// One char per output row from firstDataRow down: d data, s/S
            /// subheading level 1/deeper, t subtotal, g grand total, b blank.
            rowKinds: z
              .string()
              .regex(/^[dsStgb]*$/)
              .max(1_048_576)
              .optional(),
          })
          .strict(),
      )
      .max(100)
      .default([]),
    /// x14 sparkline groups (in-cell line/column/win-loss minicharts).
    /// Defaulted for stale sidecar binaries, like pivotTables.
    sparklines: sparklineGroupsSchema.default([]),
    /// Saved `_xlnm.Print_Area` / `_xlnm.Print_Titles` formulas for this
    /// sheet, verbatim from workbook.xml.
    printArea: z.string().min(1).max(2_000).optional(),
    printTitles: z.string().min(1).max(2_000).optional(),
    /// Any localSheetId-scoped definedName targets this sheet (hidden and
    /// _xlnm.* built-ins included); duplication is gated on it up front
    /// because the save refuses to clone such sheets. Optional for an older
    /// sidecar binary.
    hasScopedDefinedNames: z.boolean().optional(),
    /// In-cell rich-value pictures (Excel "place picture in cell"): the id is
    /// a media lookup key for readWorkbookMedia, like a visual id.
    /// Defaulted for stale sidecar binaries, like sparklines.
    cellImages: z
      .array(
        z
          .object({
            id: z.string().min(1),
            row: z.number().int().nonnegative(),
            column: z.number().int().nonnegative(),
          })
          .strict(),
      )
      .max(500)
      .default([]),
  })
  .strict()
const conditionalRuleSchema = z
  .object({
    ranges: z.array(cellAreaSchema),
    ruleType: z.string(),
    operator: z.string().optional(),
    formulas: z.array(z.string()),
    text: z.string().optional(),
    dxfIndex: z.number().int().nonnegative().optional(),
    priority: z.number().int(),
    /// cfRule/@stopIfTrue; optional so an older sidecar build stays parseable.
    stopIfTrue: z.boolean().optional(),
    rank: z.number().int().nonnegative().optional(),
    percent: z.boolean(),
    bottom: z.boolean(),
    cfvos: z.array(
      z
        .object({
          kind: z.string(),
          value: z.string().optional(),
          gte: z.boolean().optional(),
        })
        .strict(),
    ),
    colors: z.array(z.string()),
    iconSetName: z.string().optional(),
    iconReverse: z.boolean(),
    showValue: z.boolean(),
    /// x14:dataBar negativeFillColor merged from the worksheet extLst.
    negativeColor: z.string().optional(),
    /// x14:dataBar/@negativeBarColorSameAsPositive; absent means no x14 twin.
    negativeSameAsPositive: z.boolean().optional(),
    /// x14:dataBar/@gradient; absent means the ECMA default (gradient fill).
    gradient: z.boolean().optional(),
    /// x14:dataBar/@axisPosition; absent means automatic (or no x14 twin).
    axisPosition: z.enum(['automatic', 'middle', 'none']).optional(),
    /// x14:dataBar/axisColor as #RRGGBB (kept for the save side and future
    /// renderers; Univer's bar painter has no axis line).
    axisColor: z.string().optional(),
    /// Effective bar extents (% of the cell width): 2006 minLength/maxLength
    /// (defaults 10/90) or the x14 twin's (defaults 0/100). Only dataBar
    /// rules carry them; an older sidecar omits them.
    minLength: z.number().int().min(0).max(100).optional(),
    maxLength: z.number().int().min(0).max(100).optional(),
  })
  .strict()
const borderEdgeSchema = z
  .object({
    style: z.string().min(1),
    color: z.string().optional(),
  })
  .strict()
const cellStyleSchema = z
  .object({
    fontFamily: z.string().optional(),
    fontSize: z.number().positive().optional(),
    bold: z.boolean(),
    italic: z.boolean(),
    underline: z.boolean(),
    /// font <u val> beyond single; absent for single (a bare <u/> is single).
    underlineStyle: z.enum(['double', 'singleAccounting', 'doubleAccounting']).optional(),
    strikethrough: z.boolean(),
    /// font <vertAlign val>; absent for baseline.
    vertAlign: z.enum(['superscript', 'subscript']).optional(),
    wrapText: z.boolean(),
    /// alignment/@shrinkToFit; omitted by the sidecar when false.
    shrinkToFit: z.boolean().optional(),
    fontColor: z.string().optional(),
    fillColor: z.string().optional(),
    /// Theme provenance (palette slot + tint) for theme-resolved colors, so
    /// the renderer can re-resolve them when the document theme changes.
    fontColorTheme: z.number().int().nonnegative().optional(),
    fontColorTint: z.number().min(-1).max(1).optional(),
    fillColorTheme: z.number().int().nonnegative().optional(),
    fillColorTint: z.number().min(-1).max(1).optional(),
    /// font/scheme: the family follows the theme's major/minor font.
    fontScheme: z.enum(['major', 'minor']).optional(),
    horizontalAlignment: z.string().optional(),
    verticalAlignment: z.string().optional(),
    /// OOXML alignment indent steps read from the xf; absent when 0.
    indent: z.number().int().nonnegative().optional(),
    /// alignment/@textRotation: 1-90 ccw, 91-180 encodes cw, 255 stacked.
    textRotation: z.number().int().min(1).max(255).optional(),
    numberFormat: z.string().optional(),
    borderTop: borderEdgeSchema.optional(),
    borderBottom: borderEdgeSchema.optional(),
    borderLeft: borderEdgeSchema.optional(),
    borderRight: borderEdgeSchema.optional(),
    borderDiagonal: borderEdgeSchema.optional(),
    diagonalUp: z.boolean(),
    diagonalDown: z.boolean(),
    /// protection/@locked; the sidecar sends it only when the xf unlocks.
    locked: z.boolean().optional(),
    /// protection/@hidden; sent only when the xf hides the formula.
    hidden: z.boolean().optional(),
  })
  .strict()
/// c:txPr//a:defRPr shorthand shared by the chart title and data labels.
const chartTextStyleSchema = z
  .object({
    size: z.number().finite().optional(),
    bold: z.boolean().optional(),
    color: z.string().optional(),
  })
  .strict()
const chartAxisInfoSchema = z
  .object({
    title: z.string().optional(),
    min: z.number().finite().optional(),
    max: z.number().finite().optional(),
    majorUnit: z.number().finite().optional(),
    numFmt: z.string().optional(),
    majorGridlines: z.boolean(),
    /// c:delete — the axis scales series but is not drawn.
    hidden: z.boolean().default(false),
    /// c:scaling/c:orientation val="maxMin".
    reversed: z.boolean().default(false),
    /// c:axPos side the axis is drawn on.
    position: z.enum(['l', 'r', 't', 'b']).optional(),
    /// Tick label / axis title font sizes in points (c:txPr defRPr sz).
    labelSize: z.number().finite().positive().optional(),
    labelColor: z.string().optional(),
    titleSize: z.number().finite().positive().optional(),
    titleColor: z.string().optional(),
    /// c:dispUnits divisor; tick values display divided by it.
    displayUnit: z.number().finite().positive().optional(),
    /// c:dispUnitsLbl text, only when the file draws the label.
    displayUnitLabel: z.string().optional(),
  })
  .strict()

const pictureCropSchema = z
  .object({
    left: z.number().min(-1).max(1),
    top: z.number().min(-1).max(1),
    right: z.number().min(-1).max(1),
    bottom: z.number().min(-1).max(1),
  })
  .strict()

const visualObjectSchema = z
  .object({
    id: z.string().min(1),
    sheetId: z.string().min(1),
    /// `ole`: a worksheet <oleObject> embed, read-only — rendered from its
    /// cached preview picture (mediaPath) or as an icon+caption placeholder.
    /// `slicer`: a slicer/timeline graphicFrame, read-only — drawn as a
    /// bordered frame with the caption (`text`) in place of the real control.
    kind: z.enum(['chart', 'image', 'shape', 'ole', 'slicer']),
    anchor: drawingAnchorSchema,
    chart: z
      .object({
        chartTypes: z.array(z.string()),
        barDirection: z.string().optional(),
        title: z.string(),
        series: z.array(
          z
            .object({
              name: z.string(),
              /// `c:tx` cell reference when the name has no cached text; the
              /// renderer resolves it from the live cells.
              nameRef: z.string().optional(),
              categories: z.array(z.string()),
              values: z.array(z.number().finite()),
              /// Blank value-cache slots (values hold a 0 filler there);
              /// the chart-level dispBlanksAs decides how they plot.
              blanks: z.array(z.number().int().nonnegative()).optional(),
              numberFormat: z.string().optional(),
              /// numCache formatCode of the category (or scatter X) data.
              categoryFormat: z.string().optional(),
              color: z.string().optional(),
              trendline: z.string().optional(),
              /// `c:f` range references (groundwork for E5 data-range editing).
              valuesRef: z.string().optional(),
              categoriesRef: z.string().optional(),
              /// Explicit per-point fills (`c:dPt`), e.g. pie slice colors.
              pointColors: z
                .array(
                  z
                    .object({
                      index: z.number().int().nonnegative(),
                      color: z.string(),
                    })
                    .strict(),
                )
                .optional(),
              /// Pie `c:ser/c:explosion` (% of radius) and per-slice overrides.
              explosionPct: z.number().optional(),
              pointExplosions: z
                .array(
                  z
                    .object({
                      index: z.number().int().nonnegative(),
                      pct: z.number(),
                    })
                    .strict(),
                )
                .optional(),
              /// spPr/a:ln color; "none" for an explicit noFill line.
              lineColor: z.string().optional(),
              /// spPr/a:ln/@w in CSS px (EMU / 12700 pt · 96/72).
              lineWidth: z.number().finite().optional(),
              smooth: z.boolean().optional(),
              /// c:marker symbol — "none" hides scatter/line markers.
              marker: z.string().optional(),
              /// Parent plot group (barChart, lineChart, ...) of the series.
              plot: z.string().optional(),
              /// Combo Select Data: the series rides the secondary axis
              /// pair (edit-pipeline only; a reload infers it from the
              /// group).
              secondaryAxis: z.boolean().optional(),
              /// Label mode the series resolves to: its own `c:dLbls`, else
              /// the plot element's.
              dataLabels: z
                .enum(['none', 'value', 'percent', 'category-percent', 'category-value-percent'])
                .optional(),
              /// Per-point `c:dLbl`: value shown, plus the manualLayout
              /// offset from the default anchor (fractions of the chart).
              pointLabels: z
                .array(
                  z
                    .object({
                      index: z.number().int().nonnegative(),
                      /// Absent: the series label mode applies to this point.
                      showVal: z.boolean().optional(),
                      offsetX: z.number().finite().optional(),
                      offsetY: z.number().finite().optional(),
                    })
                    .strict(),
                )
                .optional(),
              /// First outer multiLvlStrCache level; start/end index the
              /// compacted `categories` (end exclusive).
              categoryGroups: z
                .array(
                  z
                    .object({
                      label: z.string(),
                      start: z.number().int().nonnegative(),
                      end: z.number().int().nonnegative(),
                    })
                    .strict(),
                )
                .optional(),
            })
            .strict(),
        ),
        /// Parsed from the chart part by the sidecar; session edits overlay the
        /// same fields so the on-screen chart previews the pending save.
        legend: z.enum(['none', 'right', 'bottom', 'top', 'left']).optional(),
        axisTitles: z
          .object({
            category: z.string().nullable().optional(),
            value: z.string().nullable().optional(),
          })
          .strict()
          .optional(),
        /// 'category-value-percent' is read-only (parsed from files that show
        /// all three); edits write the four writable modes.
        dataLabels: z
          .enum(['none', 'value', 'percent', 'category-percent', 'category-value-percent'])
          .optional(),
        /// `c:dLblPos` and `c:numFmt` on the plot-level data labels.
        dataLabelPosition: z.enum(['center', 'inside-end', 'outside-end']).optional(),
        dataLabelFormat: z.string().optional(),
        /// bar/line/area `c:grouping`; absent for pie/scatter and older parts.
        grouping: z.enum(['clustered', 'stacked', 'percentStacked', 'standard']).optional(),
        /// Value-axis major gridlines; absent on pie/doughnut.
        gridlines: z.boolean().optional(),
        /// Explicit value-axis bounds (`c:scaling`); absent keys mean auto.
        valueAxis: z
          .object({
            min: z.number().finite().optional(),
            max: z.number().finite().optional(),
          })
          .strict()
          .optional(),
        /// `c:numFmt` on the category/date axis; wins over the series-level
        /// categoryFormat.
        categoryAxisFormat: z.string().optional(),
        gapWidthPct: z.number().optional(),
        holeSizePct: z.number().optional(),
        /// Per-side axes (b/t → x, l/r → y): titles, explicit scale, numFmt.
        xAxis: chartAxisInfoSchema.optional(),
        yAxis: chartAxisInfoSchema.optional(),
        /// Second left/right value axis (combo charts).
        secondaryYAxis: chartAxisInfoSchema.optional(),
        /// c:scatterStyle — whether scatter points connect with lines.
        scatterStyle: z.string().optional(),
        /// Plot-level c:lineChart/c:marker flag; per-series symbols refine it.
        lineMarkers: z.boolean().optional(),
        /// `c:dispBlanksAs` — how blank cells plot (OOXML defaults to zero).
        dispBlanksAs: z.enum(['gap', 'zero', 'span']).optional(),
        titleStyle: chartTextStyleSchema.optional(),
        /// c:dLbls/c:txPr — explicit data-label font (Numbers' white labels).
        dataLabelStyle: chartTextStyleSchema.optional(),
        /// c:chartSpace/c:spPr and c:plotArea/c:spPr fills (flat colors).
        chartAreaFill: z.string().optional(),
        plotAreaFill: z.string().optional(),
        /// Session-added charts only: part path of the PivotTable the chart
        /// was created from (`xl/pivotTables/…`). The save resolves it into a
        /// chartSpace <c:pivotSource> so Excel recognizes the PivotChart.
        /// The sidecar never emits this field.
        pivotTablePath: z.string().min(1).max(255).optional(),
      })
      .strict()
      .optional(),
    chartPath: z.string().optional(),
    mediaPath: z.string().optional(),
    mediaType: z.string().optional(),
    /// a:blip/a:alphaModFix amt as 0..1 picture opacity.
    opacity: z.number().min(0).max(1).optional(),
    /// a:srcRect as 0..1 fractions cut from each source edge.
    crop: pictureCropSchema.optional(),
    /// spPr/a:blipFill on a shape — the image painted clipped to the
    /// preset geometry.
    fillMediaPath: z.string().optional(),
    fillMediaType: z.string().optional(),
    /// Renderer-only: preview bytes for images added this session (not yet in
    /// the package); the sidecar never emits this.
    mediaDataUrl: z.string().optional(),
    name: z.string().optional(),
    shapeType: z.string().optional(),
    /// a:custGeom pathLst as one SVG path string in its own path coordinate
    /// space; the renderer scales it into the anchor frame.
    customPath: z
      .object({
        width: z.number().finite().positive(),
        height: z.number().finite().positive(),
        d: z.string(),
        /// Every subpath is stroke-only (a:path fill="none").
        strokeOnly: z.boolean().optional(),
        /// Fillable subpaths only; present when subpath fills are mixed.
        fillD: z.string().optional(),
      })
      .strict()
      .optional(),
    fillColor: z.string().optional(),
    /// xdr:style fillRef resolved against a theme fillStyleLst gradient;
    /// fillColor stays the flat approximation.
    fillGradient: z
      .object({
        /// Degrees clockwise, 0 = left-to-right.
        angle: z.number().finite(),
        stops: z
          .array(
            z
              .object({
                /// 0..1 along the gradient axis.
                position: z.number().min(0).max(1),
                color: z.string(),
              })
              .strict(),
          )
          .min(2),
      })
      .strict()
      .optional(),
    /// Shape outline (spPr/a:ln or xdr:style lnRef); "none" = no outline.
    lineColor: z.string().optional(),
    /// a:ln width in points.
    lineWidth: z.number().finite().optional(),
    /// a:ln/a:prstDash val — solid when absent.
    lineDash: z.string().optional(),
    /// a:ln cap — rnd | sq | flat.
    lineCap: z.string().optional(),
    /// a:xfrm flipH/flipV — mirror the preset geometry.
    flipH: z.boolean().optional(),
    flipV: z.boolean().optional(),
    /// xdr:style fontRef color — default run color.
    textColor: z.string().optional(),
    /// a:bodyPr anchor — t | ctr | b.
    textAnchor: z.string().optional(),
    /// a:bodyPr vertOverflow / horzOverflow — overflow (default) | clip | ellipsis.
    textVertOverflow: z.string().optional(),
    textHorzOverflow: z.string().optional(),
    /// txBody paragraphs with per-run styling; `text` stays the flat join.
    paragraphs: z
      .array(
        z
          .object({
            align: z.string().optional(),
            /// a:pPr marL / indent in points; a negative indent hangs the bullet.
            marginLeft: z.number().finite().optional(),
            indent: z.number().finite().optional(),
            /// a:buAutoNum type + startAt, or a:buChar char.
            bulletScheme: z.string().optional(),
            bulletStartAt: z.number().int().nonnegative().optional(),
            bulletChar: z.string().optional(),
            runs: z.array(
              z
                .object({
                  text: z.string(),
                  color: z.string().optional(),
                  bold: z.boolean().optional(),
                  italic: z.boolean().optional(),
                  underline: z.boolean().optional(),
                  /// a:rPr/@u beyond single ("dbl" et al.); display-only.
                  underlineStyle: z.string().max(32).optional(),
                  size: z.number().finite().optional(),
                  /// a:rPr cap — all | small (display-only; `text` keeps its casing).
                  caps: z.enum(['all', 'small']).optional(),
                })
                .strict(),
            ),
          })
          .strict(),
      )
      .max(200)
      .optional(),
    text: z.string().optional(),
    /// <oleObject progId> of an `ole` visual (e.g. "Word.Document.12").
    progId: z.string().optional(),
    rotation: z.number().finite().optional(),
    /// a:xfrm ext in EMU — a rotated shape's true unrotated frame (the
    /// anchor stores rotated bounds, centered on the shape center).
    frameWidth: z.number().finite().positive().optional(),
    frameHeight: z.number().finite().positive().optional(),
    /// Save-side edit locator: the drawing part this visual lives in and its
    /// anchor index within that part (document order, skipped anchors counted).
    drawingPath: z
      .string()
      .regex(/^xl\/drawings\/[A-Za-z0-9._/-]+\.xml$/)
      .optional(),
    drawingIndex: z.number().int().nonnegative().max(10_000).optional(),
    /// cNvPr descr (alt text), twoCellAnchor editAs (absent for other anchor
    /// kinds), and the cNvPr hlinkClick target.
    altText: z.string().optional(),
    editAs: z.enum(['twoCell', 'oneCell', 'absolute']).optional(),
    hyperlink: z.string().optional(),
  })
  .strict()

export const workbookFileSchema = z
  .object({
    sessionId: z.string().uuid(),
    name: z.string().min(1),
    /// Absolute on-disk path; feeds CELL("filename"). Absent for sessions
    /// that never touched disk.
    path: z.string().min(1).optional(),
    sha256: z.string().length(64),
    /// Byte size of the opened snapshot; gates the IronCalc recalc fallback.
    fileBytes: z.number().int().nonnegative().optional(),
    entryCount: z.number().int().nonnegative(),
    sheets: z.array(worksheetMetadataSchema).min(1),
    /// workbookView/@activeTab — sheet index Excel had active on save.
    /// Defaulted so a stale sidecar binary keeps opening on the first sheet.
    activeTab: z.number().int().nonnegative().default(0),
    /// `<calcPr fullCalcOnLoad="1"/>`: the file marks its own cached formula
    /// results stale and asks every reader to recompute before showing them.
    /// The main process reads it out of the package; absent means "caches are
    /// the file's own results", which is what an older build reports.
    fullCalcOnLoad: z.boolean().optional(),
    styles: z.array(cellStyleSchema),
    dxfStyles: z.array(cellStyleSchema),
    visuals: z.array(visualObjectSchema),
    definedNames: z.array(
      z
        .object({
          name: z.string().min(1),
          formula: z.string().min(1),
          /// localSheetId: position in workbook sheet order (sheet-scoped names).
          sheetIndex: z.number().int().nonnegative().optional(),
        })
        .strict(),
    ),
    readOnly: z.boolean(),
    /// Converted .xls import: the first save opens a Save As dialog,
    /// so background flows (AutoSave) must not trigger mode 'save'.
    needsSaveAs: z.boolean().optional(),
    /// The shell's "New spreadsheet" before its first save: still needsSaveAs
    /// for Ctrl+S, but AutoSave and the recovery copy keep running (a quiet
    /// save writes the backing temp file in place, no dialog).
    unsavedNew: z.boolean().optional(),
    /// CSV session: the original .csv on disk. Save keeps the CSV identity —
    /// the renderer sends csvContent with the save and the main process
    /// writes it back here. Background flows (AutoSave, crash recovery)
    /// stand down: silently flattening the file would lose data.
    csvPath: z.string().min(1).optional(),
    /// The source CSV had no data rows; the renderer opens a blank grid with one notice.
    emptyCsv: z.boolean().optional(),
    /// Session opened from a restored crash-recovery copy: Save silently
    /// writes back to the original file, and the 30s recovery writer stands
    /// down (it would overwrite the copy the sidecar is streaming from).
    restoredFromRecovery: z.boolean().optional(),
    /// Very large worksheet XML entries use too much memory in the current
    /// string-based patcher to rewrite safely every 30 seconds. Manual Save
    /// remains available; only the background crash-recovery copy is disabled.
    automaticRecoveryDisabled: z.boolean().optional(),
    /// True when the OOXML package is encrypted with an Office open password.
    passwordProtected: z.boolean().optional(),
    /// Theme palette as #RRGGBB in theme index order [lt1, dk1, lt2, dk2,
    /// accent1-6, hlink, folHlink]; absent without a readable theme.
    themeColors: z.array(z.string()).length(12).optional(),
    themeFonts: z
      .object({
        major: z.string(),
        minor: z.string(),
        /// minorFont <a:ea typeface> when non-empty (CJK scheme-font face).
        minorEa: z.string().optional(),
      })
      .strict()
      .optional(),
    /// Literal cached <name val> of the Normal (cellXfs[0]) font before
    /// theme-scheme substitution; column-width MDW follows this face.
    normalFontName: z.string().optional(),
    /// workbook.xml <workbookProtection>; absent when the element is missing.
    workbookProtection: z
      .object({ lockStructure: z.boolean(), hasPassword: z.boolean() })
      .strict()
      .optional(),
    /// workbookPr/@date1904: serial dates count from 1904-01-01.
    date1904: z.boolean().optional(),
    /// System short-date pattern the sidecar applied to builtin numFmtIds 14/22.
    shortDateFormat: z.string().optional(),
  })
  .strict()

export const workbookRangeRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    sheetId: z.string().min(1),
    // Interactive reads never wait in the sidecar command queue. Status
    // requests return only progress when the visible cells are already loaded.
    mode: z.enum(['viewport', 'status']).optional(),
    foreground: z.boolean().optional(),
    preloadPlan: z.literal(true).optional(),
    rows: z.array(z.number().int().nonnegative()).min(1).max(512).optional(),
    range: z
      .object({
        startRow: z.number().int().nonnegative(),
        endRow: z.number().int().nonnegative(),
        startColumn: z.number().int().nonnegative(),
        endColumn: z.number().int().nonnegative(),
      })
      .strict(),
  })
  .strict()
  .superRefine((request, context) => {
    const { range } = request
    if (range.startRow > range.endRow || range.startColumn > range.endColumn) {
      context.addIssue({ code: 'custom', message: 'Range boundaries are reversed.' })
      return
    }
    if (
      request.rows?.some(
        (row, i, rows) =>
          row < range.startRow || row > range.endRow || (i > 0 && row <= rows[i - 1]!),
      )
    ) {
      context.addIssue({ code: 'custom', message: 'Invalid sparse row selection.' })
    }
    const rows = request.rows?.length ?? range.endRow - range.startRow + 1
    const columns = range.endColumn - range.startColumn + 1
    if (rows * columns > MAX_RANGE_CELLS) {
      context.addIssue({ code: 'custom', message: `Range exceeds ${MAX_RANGE_CELLS} cells.` })
    }
  })

const filterRow = z.number().int().min(0).max(1_048_575)
const filterColumn = z
  .object({
    fileColumn: z.number().int().min(0).max(16_383).nullable(),
    overrides: z
      .array(
        z
          .object({
            startRow: filterRow,
            endRow: filterRow,
            value: cellScalarSchema,
          })
          .strict(),
      )
      .max(1_048_576),
    predicate: z
      .discriminatedUnion('kind', [
        z
          .object({
            kind: z.literal('values'),
            values: z.array(z.string()).max(1_048_576),
            blank: z.boolean(),
          })
          .strict(),
        z
          .object({
            kind: z.literal('conditions'),
            and: z.boolean(),
            conditions: z
              .array(
                z
                  .object({
                    value: z.union([z.string(), z.number()]),
                    operator: z
                      .enum([
                        'equal',
                        'notEqual',
                        'greaterThan',
                        'greaterThanOrEqual',
                        'lessThan',
                        'lessThanOrEqual',
                      ])
                      .optional(),
                  })
                  .strict(),
              )
              .max(2),
          })
          .strict(),
      ])
      .optional(),
  })
  .strict()

export const workbookFilterRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    sheetId: z.string().min(1),
    startRow: filterRow,
    endRow: filterRow,
    spans: z
      .array(z.object({ startRow: filterRow, endRow: filterRow, fileStartRow: filterRow }).strict())
      .max(1_048_576),
    criteria: z.array(filterColumn).max(16_384),
    page: z
      .object({
        column: filterColumn,
        query: z.string().max(32_767),
        offset: z.number().int().min(0).max(1_048_576),
        limit: z.number().int().min(1).max(200),
      })
      .strict()
      .optional(),
  })
  .strict()

export const workbookFilterResultSchema = z
  .object({
    ready: z.boolean(),
    hidden: z.string().max(174_764).optional(),
    page: z
      .object({
        total: z.number().int().min(0).max(1_048_576),
        values: z
          .array(
            z
              .object({
                text: z.string(),
                count: z.number().int().min(1).max(1_048_576),
                styleIndex: z.number().int().nonnegative().optional(),
              })
              .strict(),
          )
          .max(200),
      })
      .strict()
      .optional(),
  })
  .strict()

export type WorkbookFilterRequest = z.infer<typeof workbookFilterRequestSchema>
export type WorkbookFilterResult = z.infer<typeof workbookFilterResultSchema>

const workbookCellRecordSchema = z
  .object({
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
    value: cellScalarSchema,
    formula: z.string().optional(),
    /// `<f t="array" ref>`: the legacy CSE range this master formula fills.
    arrayRef: z.string().max(64).optional(),
    styleIndex: z.number().int().nonnegative().optional(),
    rich: z.array(richRunSchema).optional(),
  })
  .strict()

export const workbookRangeResultSchema = z
  .object({
    cells: z.array(workbookCellRecordSchema).max(MAX_RANGE_CELLS),
    rows: z
      .array(
        z
          .object({
            row: z.number().int().nonnegative(),
            height: z.number().nonnegative().optional(),
            /// customHeight="1": user-fixed height (clip); absent means ht is
            /// an auto-fit result the renderer may grow past.
            customHeight: z.boolean().optional(),
            hidden: z.boolean(),
            outlineLevel: z.number().int().min(1).max(7).optional(),
            collapsed: z.boolean().optional(),
            styleIndex: z.number().int().positive().optional(),
          })
          .strict(),
      )
      .max(MAX_RANGE_CELLS),
    merges: z.array(cellAreaSchema).max(MAX_RANGE_CELLS),
    hyperlinks: z
      .array(
        z
          .object({
            row: z.number().int().nonnegative(),
            column: z.number().int().nonnegative(),
            target: z.string(),
          })
          .strict(),
      )
      .max(MAX_RANGE_CELLS),
    conditionalRules: z.array(conditionalRuleSchema).max(MAX_RANGE_CELLS),
    autoFilter: cellAreaSchema.nullable(),
    /// The autoFilter's live per-column criteria, available with metadata,
    /// empty when the filter has none (or the sheet has no filter).
    autoFilterColumns: z.array(filterColumnStateSchema).max(1_000),
    dataValidations: z
      .array(
        z
          .object({
            ranges: z.array(cellAreaSchema),
            ruleType: z.string(),
            operator: z.string().optional(),
            formulas: z.array(z.string()),
            allowBlank: z.boolean(),
            /// Raw OOXML showDropDown flag — true SUPPRESSES the in-cell dropdown.
            suppressDropdown: z.boolean(),
            showInputMessage: z.boolean(),
            showErrorMessage: z.boolean(),
            errorStyle: z.string().optional(),
            errorTitle: z.string().optional(),
            error: z.string().optional(),
            promptTitle: z.string().optional(),
            prompt: z.string().optional(),
          })
          .strict(),
      )
      .max(MAX_RANGE_CELLS),
    /// Authoritative when metadataReady or indexingComplete is true.
    /// null then means that the worksheet has no <sheetProtection>.
    sheetProtection: sheetProtectionSchema,
    sparklines: sparklineGroupsSchema.optional(),
    preloadRanges: z.array(cellAreaSchema).optional(),
    cellCounts: z
      .object({
        storedCellCount: z.number().int().nonnegative(),
        valueCellCount: z.number().int().nonnegative(),
        valueRowCount: z.number().int().nonnegative(),
        valueColumnCount: z.number().int().nonnegative(),
      })
      .strict()
      .optional(),
    /// Manual page breaks (0-based index of the row/column after the break).
    rowBreaks: z.array(z.number().int().nonnegative()).max(1_024),
    colBreaks: z.array(z.number().int().nonnegative()).max(1_024),
    /// Saved print settings (pageSetup / pageMargins / printOptions /
    /// headerFooter). Absent/null when the sheet
    /// declares none (also for stale sidecar binaries).
    pageSetup: z
      .object({
        orientation: z.enum(['portrait', 'landscape']).optional(),
        paperSize: z.number().int().min(1).max(256).optional(),
        scale: z.number().int().min(10).max(400).optional(),
        fitToWidth: z.number().int().min(0).max(32_767).optional(),
        fitToHeight: z.number().int().min(0).max(32_767).optional(),
        fitToPage: z.boolean().optional(),
        /// Inches.
        margins: z
          .object({
            left: z.number().min(0).max(10),
            right: z.number().min(0).max(10),
            top: z.number().min(0).max(10),
            bottom: z.number().min(0).max(10),
            header: z.number().min(0).max(10),
            footer: z.number().min(0).max(10),
          })
          .strict()
          .optional(),
        printGridlines: z.boolean().optional(),
        printHeadings: z.boolean().optional(),
        /// Excel-encoded odd header/footer (&L/&C/&R sections, field codes).
        oddHeader: z.string().min(1).max(500).optional(),
        oddFooter: z.string().min(1).max(500).optional(),
        /// headerFooter/@differentOddEven and @differentFirst: even pages
        /// print the even* texts, page 1 the first* texts.
        differentOddEven: z.boolean().optional(),
        differentFirst: z.boolean().optional(),
        /// headerFooter/@scaleWithDoc="0": the header/footer keeps its size
        /// instead of following the print scale (Excel's default).
        headerFooterFixedSize: z.boolean().optional(),
        evenHeader: z.string().min(1).max(500).optional(),
        evenFooter: z.string().min(1).max(500).optional(),
        firstHeader: z.string().min(1).max(500).optional(),
        firstFooter: z.string().min(1).max(500).optional(),
        /// `&G` pictures (legacyDrawingHF): `id` is a readWorkbookMedia key,
        /// `position` the VML slot (L/C/R × H/F, optional EVEN/FIRST suffix).
        headerFooterPictures: z
          .array(
            z
              .object({
                id: z.string().min(1).max(64),
                position: z.string().regex(HEADER_FOOTER_PICTURE_POSITION),
                widthPt: z.number().positive().max(2_000),
                heightPt: z.number().positive().max(2_000),
                mediaType: z.string().regex(/^image\//),
              })
              .strict(),
          )
          .max(18)
          .optional(),
      })
      .strict()
      .nullish()
      .default(null),
    /// Allow-edit ranges (<protectedRanges>); sheet-wide, complete-only.
    protectedRanges: protectedRangesSchema,
    indexedThroughRow: z.number().int().nonnegative().nullable(),
    indexingComplete: z.boolean(),
    /// Older sidecars publish the sheet-wide metadata at indexingComplete.
    metadataReady: z.boolean().optional(),
    metadataScanFailed: z.boolean().optional(),
  })
  .strict()

export const workbookFormulaCellsRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    sheetId: z.string().min(1),
    // A workbook-wide background scan observes the index without starting
    // or accelerating a sheet the user has not visited.
    background: z.boolean().optional(),
  })
  .strict()

/// Row outline attributes indexed so far (every <row> carrying outlineLevel
/// or collapsed), so the gutter does not wait for rows to stream in.
export const workbookRowOutlineResultSchema = z
  .object({
    rows: z
      .array(
        z
          .object({
            row: z.number().int().nonnegative(),
            level: z.number().int().min(0).max(7),
            collapsed: z.boolean().optional(),
            hidden: z.boolean().optional(),
          })
          .strict(),
      )
      .max(1_048_576),
    indexingComplete: z.boolean(),
  })
  .strict()

/// One `<f t="shared">` group of a sheet: the master cell's formula plus
/// the followers that inherit it shifted by their offset — either the
/// exact `ref` span or an explicit `[row, column]` list (file coordinates).
export const workbookSharedFormulaGroupSchema = z
  .object({
    si: z.number().int().nonnegative(),
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
    formula: z.string(),
    range: cellAreaSchema.optional(),
    cells: z
      .array(z.tuple([z.number().int().nonnegative(), z.number().int().nonnegative()]))
      .optional(),
  })
  .strict()

/// Masters and ordinary formula cells of one sheet (shared-formula followers
/// arrive as `sharedGroups`), for closure-mode analysis.
export const workbookFormulaCellsResultSchema = z
  .object({
    cells: z.array(workbookCellRecordSchema).max(100_000),
    sharedGroups: z.array(workbookSharedFormulaGroupSchema).max(100_000),
    indexingComplete: z.boolean(),
    truncated: z.boolean(),
  })
  .strict()

/// Per-page cap of the sidecar's find_cells (mirrors MAX_FIND_MATCHES).
export const MAX_FIND_CELLS_PAGE = 100_000

const findCellsCursorSchema = z
  .object({
    sheetId: z.string().min(1),
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
  })
  .strict()

/// Excel-style Find executed in the sidecar over file cells (journal edits
/// are overlaid by the renderer). `resumeAt` is the inclusive position the
/// previous page's `nextCursor` reported.
export const workbookFindCellsRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    sheetId: z.string().min(1).optional(),
    query: z.string().min(1).max(10_000),
    matchCase: z.boolean(),
    matchEntireCell: z.boolean(),
    lookIn: z.enum(['values', 'formulas', 'formulas_only', 'both']),
    wildcards: z.boolean(),
    resumeAt: findCellsCursorSchema.optional(),
    limit: z.number().int().min(1).max(MAX_FIND_CELLS_PAGE),
  })
  .strict()

export const workbookFindCellsResultSchema = z
  .object({
    matches: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            row: z.number().int().nonnegative(),
            column: z.number().int().nonnegative(),
            value: cellScalarSchema,
            valueText: z.string().nullable(),
            formulaText: z.string().optional(),
          })
          .strict(),
      )
      .max(MAX_FIND_CELLS_PAGE),
    complete: z.boolean(),
    nextCursor: findCellsCursorSchema.optional(),
    indexingComplete: z.boolean(),
  })
  .strict()

/// IronCalc recalculation fallback (closure mode unavailable): pending edits
/// go in as user input (formulas verbatim), evaluated values come back for the
/// requested ranges. The main process resolves sheet ids to file sheet names
/// — sheets added this session have no file part and fail the request.
export const workbookRecalcRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    edits: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            row: z.number().int().nonnegative().max(1_048_575),
            column: z.number().int().nonnegative().max(16_383),
            input: z.string().max(32_767),
          })
          .strict(),
      )
      .max(10_000),
    reads: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            range: z
              .object({
                // xlsx sheet limits, 0-indexed
                startRow: z.number().int().nonnegative().max(1_048_575),
                endRow: z.number().int().nonnegative().max(1_048_575),
                startColumn: z.number().int().nonnegative().max(16_383),
                endColumn: z.number().int().nonnegative().max(16_383),
              })
              .strict(),
          })
          .strict(),
      )
      .max(200),
  })
  .strict()
  .superRefine((request, context) => {
    let total = 0
    for (const read of request.reads) {
      const { range } = read
      if (range.startRow > range.endRow || range.startColumn > range.endColumn) {
        context.addIssue({ code: 'custom', message: 'Range boundaries are reversed.' })
        return
      }
      total += (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1)
    }
    if (total > MAX_RANGE_CELLS) {
      context.addIssue({ code: 'custom', message: `Recalc read exceeds ${MAX_RANGE_CELLS} cells.` })
    }
  })

export const workbookRecalcResultSchema = z
  .object({
    cells: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            row: z.number().int().nonnegative(),
            column: z.number().int().nonnegative(),
            formatted: z.string(),
            number: z.number().optional(),
            isError: z.boolean().optional(),
            isFormula: z.boolean(),
          })
          .strict(),
      )
      .max(MAX_RANGE_CELLS),
  })
  .strict()

export const workbookCellEditSchema = z
  .object({
    sheetId: z.string().min(1),
    row: z.number().int().nonnegative().max(1_048_575),
    column: z.number().int().nonnegative().max(16_383),
    /// false = style-only edit; the cell's stored content must stay untouched.
    writeValue: z.boolean(),
    value: cellScalarSchema,
    formula: z.string().min(1).max(8_192).optional(),
    style: workbookStyleEditSchema.optional(),
    /// Per-run styling for a rich-text value; `value` holds the joined text.
    rich: z.array(richRunSchema).max(1_000).optional(),
    /// Clear Formats / Clear All: reset the cell to the default style before
    /// applying any `style` delta.
    styleReset: z.boolean().optional(),
  })
  .strict()
  .refine((edit) => edit.writeValue || edit.style !== undefined || edit.styleReset === true, {
    message: 'A style-only edit needs a style delta or a reset.',
  })

/// One constant value painted over a rectangular range. Large lazy-workbook
/// fills stay declarative through renderer journal, IPC, and save planning
/// instead of allocating one object per cell.
export const workbookBulkConstantFillSchema = z
  .object({
    sheetId: z.string().min(1),
    startRow: z.number().int().nonnegative().max(1_048_575),
    endRow: z.number().int().nonnegative().max(1_048_575),
    startColumn: z.number().int().nonnegative().max(16_383),
    endColumn: z.number().int().nonnegative().max(16_383),
    value: cellScalarSchema,
  })
  .strict()
  .refine((fill) => fill.endRow >= fill.startRow && fill.endColumn >= fill.startColumn, {
    message: 'Invalid bulk constant-fill range.',
  })

/// One structural operation, in the coordinate space produced by all
/// preceding operations (they replay in order at save time). One operation can
/// insert, delete or move every row of a sheet.
export const workbookStructuralOpSchema = z.union([
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.enum(['insert-rows', 'remove-rows', 'insert-cols', 'remove-cols']),
      index: z.number().int().nonnegative().max(1_048_575),
      count: z.number().int().positive().max(1_048_576),
    })
    .strict(),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.literal('move-rows'),
      index: z.number().int().nonnegative().max(1_048_575),
      count: z.number().int().positive().max(1_048_576),
      /// Pre-move insertion row; must lie outside the moved block.
      before: z.number().int().nonnegative().max(1_048_576),
    })
    .strict()
    .refine((op) => op.before < op.index || op.before > op.index + op.count, {
      message: 'A row move target must lie outside the moved block.',
    }),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.enum(['merge-cells', 'unmerge-cells']),
      range: cellAreaSchema,
    })
    .strict(),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.enum(['set-row-size', 'set-col-size']),
      start: z.number().int().nonnegative().max(1_048_575),
      end: z.number().int().nonnegative().max(1_048_575),
      /// File units: points for rows (Excel max 409.5), character width for
      /// columns (max 255). null resets to the sheet default.
      size: z.union([z.number().positive().max(500), z.null()]),
      /// Rows only: an auto-fit result, written as ht without customHeight.
      fitted: z.boolean().optional(),
    })
    .strict()
    .refine((op) => op.end >= op.start && op.end - op.start < 100_000, {
      message: 'Invalid axis span.',
    }),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.literal('set-col-style'),
      start: z.number().int().nonnegative().max(1_048_575),
      end: z.number().int().nonnegative().max(1_048_575),
      /// Column default format (Excel select-all/full-column semantics): new
      /// cells in the span inherit it, at any row, forever.
      style: workbookStyleEditSchema,
    })
    .strict()
    .refine((op) => op.end >= op.start && op.end - op.start < 100_000, {
      message: 'Invalid axis span.',
    }),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.enum(['set-rows-hidden', 'set-cols-hidden']),
      start: z.number().int().nonnegative().max(1_048_575),
      end: z.number().int().nonnegative().max(1_048_575),
      hidden: z.boolean(),
    })
    .strict()
    .refine((op) => op.end >= op.start && op.end - op.start < 100_000, {
      message: 'Invalid axis span.',
    }),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.enum(['set-rows-outline', 'set-cols-outline']),
      start: z.number().int().nonnegative().max(1_048_575),
      end: z.number().int().nonnegative().max(1_048_575),
      /// Absolute outline level; 0 removes the attribute. An omitted collapsed
      /// leaves the file's collapsed flag untouched.
      level: z.number().int().min(0).max(7),
      collapsed: z.boolean().optional(),
    })
    .strict()
    .refine((op) => op.end >= op.start && op.end - op.start < 100_000, {
      message: 'Invalid axis span.',
    }),
  z
    .object({
      sheetId: z.string().min(1),
      kind: z.literal('set-outline-pr'),
      summaryBelow: z.boolean(),
      summaryRight: z.boolean(),
    })
    .strict(),
])

/// Declarative conditional-formatting snapshot for one sheet: the FULL rule
/// set in evaluation order (empty = remove all rules). Each `rule` carries
/// the Univer rule-config JSON; the gateway maps it strictly to OOXML and
/// fails the save on shapes it cannot represent.
export const workbookCfStateSchema = z
  .object({
    sheetId: z.string().min(1),
    rules: z
      .array(
        z
          .object({
            ranges: z.array(cellAreaSchema).min(1).max(100),
            stopIfTrue: z.boolean(),
            rule: z.record(z.string(), z.unknown()),
          })
          .strict(),
      )
      .max(500),
  })
  .strict()

/// Declarative data-validation snapshot for one sheet: the FULL rule set
/// (empty = remove all rules). Same recipe as conditional formatting — the
/// Univer rule JSON is the wire format, mapped strictly by the gateway.
export const workbookDvStateSchema = z
  .object({
    sheetId: z.string().min(1),
    rules: z
      .array(
        z
          .object({
            ranges: z.array(cellAreaSchema).min(1).max(100),
            rule: z.record(z.string(), z.unknown()),
          })
          .strict(),
      )
      .max(500),
  })
  .strict()

/// One printed header or footer: Excel's left/center/right sections, each
/// carrying field codes verbatim (&P page, &N pages, &D date, &T time,
/// &F file name, &A sheet name, && literal ampersand).
const headerFooterPartsSchema = z
  .object({
    left: z.string().max(255).optional(),
    center: z.string().max(255).optional(),
    right: z.string().max(255).optional(),
  })
  .strict()

/// Page Layout settings the user changed this session for one sheet; absent
/// fields stay verbatim in the file. Margins are a standard normal/wide/narrow
/// preset or six explicit distances in inches.
export const workbookPageSetupStateSchema = z
  .object({
    sheetId: z.string().min(1),
    orientation: z.enum(['portrait', 'landscape']).optional(),
    /// OOXML paper-size code (1 = Letter, 9 = A4, …).
    paperSize: z.number().int().min(1).max(118).optional(),
    scale: z.number().int().min(10).max(400).optional(),
    fitToWidth: z.number().int().min(0).max(1_000).optional(),
    fitToHeight: z.number().int().min(0).max(1_000).optional(),
    fitToPage: z.boolean().optional(),
    margins: pageMarginsSettingSchema.optional(),
    printGridlines: z.boolean().optional(),
    printHeadings: z.boolean().optional(),
    showGridlines: z.boolean().optional(),
    /// sheetView/@zoomScale, normal-view zoom percent.
    zoomScale: z.number().int().min(10).max(400).optional(),
    showFormulas: z.boolean().optional(),
    showHeadings: z.boolean().optional(),
    /// sheetView/@rightToLeft — the grid is mirrored (column A at the right).
    rightToLeft: z.boolean().optional(),
    printArea: z.union([z.string().min(1).max(255), z.null()]).optional(),
    printTitles: z.union([z.string().regex(/^\d{1,7}:\d{1,7}$/), z.null()]).optional(),
    /// Frozen pane counts; both present together, 0/0 removes the pane.
    frozenRows: z.number().int().min(0).max(1_048_575).optional(),
    frozenColumns: z.number().int().min(0).max(16_383).optional(),
    /// Where the sheet is left: the top-left cell of the area that scrolls,
    /// the selection, and whether this is the tab the workbook opens on.
    topLeftCell: z.string().regex(A1_CELL_PATTERN).optional(),
    selection: z
      .object({
        activeCell: z.string().regex(A1_CELL_PATTERN),
        sqref: z.string().max(MAX_SQREF_LENGTH).regex(SQREF_PATTERN),
      })
      .strict()
      .optional(),
    tabSelected: z.boolean().optional(),
    /// Printed header/footer sections, or null to clear that half.
    header: z.union([headerFooterPartsSchema, z.null()]).optional(),
    footer: z.union([headerFooterPartsSchema, z.null()]).optional(),
    /// Manual page breaks (0-based index of the row/column after the break).
    /// Presence replaces the sheet's break set; [] clears all manual breaks.
    rowBreaks: z.array(z.number().int().min(1).max(1_048_575)).max(1_023).optional(),
    colBreaks: z.array(z.number().int().min(1).max(16_383)).max(1_023).optional(),
  })
  .strict()
  .refine((state) => Object.keys(state).length > 1, {
    message: 'A page-setup state needs at least one setting.',
  })

/// One hyperlink change at a cell, in final (post-operation) coordinates.
/// A '#Sheet!A1' target becomes an internal `location` anchor; anything else
/// is written as a TargetMode="External" relationship. null removes the link.
export const workbookHyperlinkEditSchema = z
  .object({
    sheetId: z.string().min(1),
    row: z.number().int().nonnegative().max(1_048_575),
    column: z.number().int().nonnegative().max(16_383),
    target: z.union([z.string().min(1).max(2083), z.null()]),
  })
  .strict()

/// Declarative per-sheet filter snapshot taken at save time. `filter: null`
/// removes the sheet's autoFilter; `visibilityRange` rows not listed in
/// `hiddenRows` are unhidden (filtered-out rows and Excel's own filter
/// behavior treat hidden state declaratively within the range).
export const workbookFilterStateSchema = z
  .object({
    sheetId: z.string().min(1),
    filter: z
      .object({
        range: cellAreaSchema,
        columns: z.array(filterColumnStateSchema).max(1_000),
      })
      .strict()
      .nullable(),
    hiddenRows: z.array(z.number().int().nonnegative().max(1_048_575)).max(1_048_576),
    visibilityRange: cellAreaSchema,
  })
  .strict()

/// 1-31 characters, none of \ / ? * [ ] :, no leading/trailing apostrophe.
const sheetNameSchema = z
  .string()
  .min(1)
  .max(31)
  .regex(/^[^\\/?*[\]:]+$/)
  .refine((name) => !name.startsWith("'") && !name.endsWith("'"))

export const workbookSheetOpSchema = z.union([
  z
    .object({
      kind: z.literal('rename-sheet'),
      sheetId: z.string().min(1),
      newName: sheetNameSchema,
    })
    .strict(),
  z
    .object({
      kind: z.literal('add-sheet'),
      sheetId: z.string().min(1),
      name: sheetNameSchema,
    })
    .strict(),
  /// Like add-sheet, but the part is seeded by cloning sourceSheetId's part.
  z
    .object({
      kind: z.literal('duplicate-sheet'),
      sheetId: z.string().min(1),
      name: sheetNameSchema,
      sourceSheetId: z.string().min(1),
    })
    .strict(),
  z
    .object({
      kind: z.literal('remove-sheet'),
      sheetId: z.string().min(1),
    })
    .strict(),
  z
    .object({
      kind: z.literal('set-sheet-hidden'),
      sheetId: z.string().min(1),
      hidden: z.boolean(),
    })
    .strict(),
  z
    .object({
      kind: z.literal('set-sheet-tab-color'),
      sheetId: z.string().min(1),
      color: z
        .string()
        .regex(/^#[0-9A-F]{6}$/)
        .nullable(),
    })
    .strict(),
  /// Marker: only the tab order changed; the order itself rides sheetOrder.
  z.object({ kind: z.literal('reorder-sheets') }).strict(),
])

/// A visual created in the editor this session; the save writes charts as new
/// chart + drawing parts, shapes as anchors on the sheet's drawing part.
/// Arrange-tab properties a session shape/picture carries into the file.
const visualAddPropertiesShape = {
  rotation: z.number().finite().min(-360).max(360).optional(),
  flipH: z.boolean().optional(),
  flipV: z.boolean().optional(),
  frameSize: z
    .object({ width: z.number().int().positive(), height: z.number().int().positive() })
    .strict()
    .optional(),
  altText: z.string().max(2_000).optional(),
  hyperlink: z.string().max(2_048).optional(),
  editAs: z.enum(['twoCell', 'oneCell', 'absolute']).optional(),
}

export const workbookVisualAddSchema = z
  .object({
    sheetId: z.string().min(1),
    anchor: drawingAnchorSchema,
    chart: z
      .object({
        chartType: z.enum([
          'column',
          'bar',
          'line',
          'area',
          'pie',
          'scatter',
          'radar',
          'doughnut',
          'combo',
        ]),
        title: z.string().max(CHART_TEXT_WIRE_MAX),
        series: z
          .array(
            z
              .object({
                name: z.string().max(CHART_TEXT_WIRE_MAX),
                categories: z.array(z.string().max(CHART_CATEGORY_WIRE_MAX)).max(1_000),
                values: z.array(z.number().finite()).max(1_000),
                valuesRef: z.string().max(512).optional(),
                categoriesRef: z.string().max(512).optional(),
                color: hexColorSchema.optional(),
                /// Combo chart: plot group the series joins ('lineChart' =
                /// line, anything else / absent = column). Untagged series
                /// keep Insert Chart's combo shape.
                plot: z.enum(['barChart', 'lineChart']).optional(),
                /// Combo chart: the series rides the secondary axis pair.
                secondaryAxis: z.boolean().optional(),
                /// Per-point fills (`c:dPt`), keyed by 0-based point index.
                pointColors: z.record(z.string().regex(/^[0-9]{1,3}$/), hexColorSchema).optional(),
                explosionPct: z.number().int().min(0).max(400).optional(),
                pointExplosions: z
                  .record(z.string().regex(/^[0-9]{1,3}$/), z.number().int().min(0).max(400))
                  .optional(),
              })
              .strict(),
          )
          .min(1)
          .max(24),
        legend: z.enum(['none', 'right', 'bottom', 'top', 'left']).optional(),
        dataLabels: z.enum(['none', 'value', 'percent', 'category-percent']).optional(),
        dataLabelPosition: z.enum(['center', 'inside-end', 'outside-end']).optional(),
        dataLabelFormat: z.string().max(64).optional(),
        axisTitles: z
          .object({
            category: z.string().max(CHART_TEXT_WIRE_MAX).optional(),
            value: z.string().max(CHART_TEXT_WIRE_MAX).optional(),
          })
          .strict()
          .optional(),
        grouping: z.enum(['clustered', 'stacked', 'percentStacked', 'standard']).optional(),
        gridlines: z.boolean().optional(),
        valueAxis: z
          .object({
            min: z.number().finite().optional(),
            max: z.number().finite().optional(),
          })
          .strict()
          .optional(),
        gapWidthPct: z.number().int().min(0).max(500).optional(),
        holeSizePct: z.number().int().min(10).max(90).optional(),
        /// PivotChart marker: part path of the PivotTable the chart is bound
        /// to; the save writes chartSpace <c:pivotSource> from it.
        pivotTablePath: z.string().min(1).max(255).optional(),
        altText: visualAddPropertiesShape.altText,
        editAs: visualAddPropertiesShape.editAs,
      })
      .strict()
      .optional(),
    shape: z
      .object({
        shapeType: z.enum(ADDABLE_SHAPE_TYPES),
        fillColor: z
          .string()
          .regex(/^#[0-9a-fA-F]{6}$/)
          .optional(),
        lineColor: shapePaintSchema.optional(),
        text: z.string().max(1_000).optional(),
        isTextBox: z.boolean().optional(),
        ...visualAddPropertiesShape,
      })
      .strict()
      .optional(),
    image: z
      .object({
        mediaType: z.enum(['image/png', 'image/jpeg', 'image/gif']),
        /// ~20MB decoded
        base64: z.string().min(1).max(28_000_000),
        /// Carried over when a file picture is cut/copied and pasted.
        opacity: z.number().min(0).max(1).optional(),
        crop: pictureCropSchema.optional(),
        ...visualAddPropertiesShape,
      })
      .strict()
      .optional(),
  })
  .strict()
  .refine(
    (visual) =>
      [visual.chart, visual.shape, visual.image].filter((kind) => kind !== undefined).length === 1,
    { message: 'A visual addition carries exactly one of chart, shape, or image.' },
  )

/// A picture embedded in a cell ("Place in Cell"): the save writes Excel's
/// rich-value parts and marks the host cell with `vm=`.
export const workbookCellImageAddSchema = z
  .object({
    sheetId: z.string().min(1),
    row: z.number().int().nonnegative().max(1_048_575),
    column: z.number().int().nonnegative().max(16_383),
    mediaType: z.enum(['image/png', 'image/jpeg', 'image/gif']),
    /// ~20MB decoded
    base64: z.string().min(1).max(28_000_000),
  })
  .strict()

/// A cell whose file picture was cleared: the save drops the cell's `vm=`
/// link. Post-operation coordinates, like the additions.
export const workbookCellImageRemovalSchema = z
  .object({
    sheetId: z.string().min(1),
    row: z.number().int().nonnegative().max(1_048_575),
    column: z.number().int().nonnegative().max(16_383),
  })
  .strict()

/// Declarative note snapshot: the sheet's full comment set after the edit
/// (empty list removes all comments).
export const workbookNoteStateSchema = z
  .object({
    sheetId: z.string().min(1),
    notes: z
      .array(
        z
          .object({
            row: z.number().int().nonnegative().max(1_048_575),
            column: z.number().int().nonnegative().max(16_383),
            author: z.string().max(255),
            text: z.string().max(32_767),
            thread: sheetThreadSchema.nullable().optional(),
            /**
             * The picture this note shows. Absent keeps whatever the note was
             * already carrying; `null` takes the picture away.
             */
            picture: z
              .object({
                mediaType: z.enum(['image/png', 'image/jpeg', 'image/gif']),
                /// ~20MB decoded
                base64: z.string().min(1).max(28_000_000),
                /// The picture's pixel size: the note's shape is given it, so a
                /// photograph is shown at its own proportions.
                widthPx: z.number().int().positive().max(200_000),
                heightPx: z.number().int().positive().max(200_000),
                /// The file name, carried into the picture's title.
                name: z.string().max(255).optional(),
              })
              .strict()
              .nullable()
              .optional(),
          })
          .strict(),
      )
      .max(1_000),
  })
  .strict()

/// A table (ListObject) created in the editor this session; the save writes
/// a new xl/tables part and registers it on the worksheet. The header row is
/// always the area's first row (headerRowCount=1).
export const workbookTableAddSchema = z
  .object({
    sheetId: z.string().min(1),
    /// Table range in final (post-operation) coordinates, header row included.
    area: cellAreaSchema,
    /// Final unique table name (renderer-assigned when the AI op omits one).
    name: z.string().min(1).max(255),
    /// Header-row cell texts captured at apply time. The save reconciles them
    /// against journaled header-cell edits; blanks become Column1, Column2, …
    columnNames: z.array(z.string().max(255)).min(1).max(1_000),
    /// Built-in table style name; omitted = TableStyleMedium2.
    style: z
      .string()
      .regex(/^TableStyle(?:Light|Medium|Dark)[1-9][0-9]?$/)
      .optional(),
    bandedRows: z.boolean(),
    /// Table Design options; omitted = Excel defaults (header on, totals
    /// off, first/last column off, column stripes off, filter button on).
    headerRow: z.boolean().optional(),
    totalsRow: z.boolean().optional(),
    firstColumn: z.boolean().optional(),
    lastColumn: z.boolean().optional(),
    bandedColumns: z.boolean().optional(),
    filterButton: z.boolean().optional(),
  })
  .strict()

/// Table Design changes to a table that came with the file, located by its
/// displayName at open time. The save rewrites the table part in place
/// (or removes it for Convert to Range).
export const workbookTableEditSchema = z
  .object({
    sheetId: z.string().min(1),
    tableName: z.string().min(1).max(255),
    name: z.string().min(1).max(255).optional(),
    /// Final coordinates, header and totals rows included.
    area: cellAreaSchema.optional(),
    /// Full column list after a resize (header texts, blanks = ColumnN).
    columnNames: z.array(z.string().max(255)).min(1).max(1_000).optional(),
    style: z
      .string()
      .regex(/^TableStyle(?:Light|Medium|Dark)[1-9][0-9]?$/)
      .optional(),
    headerRow: z.boolean().optional(),
    totalsRow: z.boolean().optional(),
    bandedRows: z.boolean().optional(),
    bandedColumns: z.boolean().optional(),
    firstColumn: z.boolean().optional(),
    lastColumn: z.boolean().optional(),
    filterButton: z.boolean().optional(),
    remove: z.literal(true).optional(),
  })
  .strict()

/// A PivotTable created in the editor this session. The aggregated grid is
/// already baked into cells (as ordinary cell edits); the save additionally
/// writes native pivot parts (cache with refreshOnLoad + table definition)
/// so Excel turns the baked grid into a live pivot on open.
export const workbookPivotAddSchema = z
  .object({
    /// Sheet that receives the pivot output.
    sheetId: z.string().min(1),
    sourceSheetId: z.string().min(1),
    /// Source data range, header row included (final coordinates).
    sourceArea: cellAreaSchema,
    /// Baked output area, headers and grand totals included.
    location: cellAreaSchema,
    name: z.string().min(1).max(255),
    /// All source field headers, in source-column order (cacheFields order).
    fieldNames: z.array(z.string().min(1).max(255)).min(1).max(200),
    /// Indices into fieldNames for the row dimension levels (outer → inner).
    rowFieldIndices: z.array(z.number().int().nonnegative()).min(1).max(8),
    columnFieldIndex: z.number().int().nonnegative().optional(),
    /// Indices into fieldNames for page (report-filter) fields, their member
    /// lists (parallel), and the selected member per field (null = all).
    pageFieldIndices: z.array(z.number().int().nonnegative()).max(4).optional(),
    pageLevelItems: z
      .array(z.array(z.string().max(255)).max(10_000))
      .max(4)
      .optional(),
    pageItems: z.array(z.number().int().nonnegative().nullable()).max(4).optional(),
    /// Distinct row/column item captions in baked (first-appearance) order.
    rowItems: z.array(z.string().max(255)).min(1).max(10_000),
    /// Deduplicated member lists per row level (required for multi-level rows;
    /// omissible for single level = [rowItems]).
    rowLevelItems: z
      .array(z.array(z.string().max(255)).max(10_000))
      .max(8)
      .optional(),
    /// Row-by-row layout of the output data rows (required for multi-level rows):
    /// data rows' members cover all levels; default (subtotal) rows only hold the
    /// fixed prefix levels.
    rowLines: z
      .array(
        z
          .object({
            t: z.enum(['data', 'default']),
            members: z.array(z.number().int().nonnegative()).min(1).max(8),
          })
          .strict(),
      )
      .max(20_000)
      .optional(),
    columnItems: z.array(z.string().max(255)).max(1_000).optional(),
    /// Multi-level columns: column dimension field indices (outer → inner). Takes
    /// precedence over columnFieldIndex when provided.
    columnFieldIndices: z.array(z.number().int().nonnegative()).min(1).max(8).optional(),
    /// Deduplicated member lists per column level (required with ≥2 column levels,
    /// symmetric with rowLevelItems).
    colLevelItems: z
      .array(z.array(z.string().max(255)).max(1_000))
      .max(8)
      .optional(),
    /// Column-by-column layout of the output data columns (excluding the trailing
    /// grand-total column; required with ≥2 column levels): data columns' members
    /// cover all levels; default (subtotal) columns only hold the fixed prefix
    /// levels.
    colLines: z
      .array(
        z
          .object({
            t: z.enum(['data', 'default']),
            members: z.array(z.number().int().nonnegative()).min(1).max(8),
          })
          .strict(),
      )
      .max(1_000)
      .optional(),
    /// Value/label filters: applied to row/column dimension fields, at most one
    /// per field.
    filters: z
      .array(
        z.discriminatedUnion('kind', [
          z
            .object({
              kind: z.literal('label'),
              field: z.number().int().nonnegative(),
              op: z.enum(['equal', 'contains', 'beginsWith']),
              value: z.string().max(255),
            })
            .strict(),
          z
            .object({
              kind: z.literal('value'),
              field: z.number().int().nonnegative(),
              /// The data field it measures (values array index).
              dataField: z.number().int().nonnegative(),
              op: z.enum(['top', 'greaterThan', 'between']),
              count: z.number().int().min(1).max(10_000).optional(),
              from: z.number().finite().optional(),
              to: z.number().finite().optional(),
            })
            .strict(),
        ]),
      )
      .max(16)
      .optional(),
    /// Filter-hidden member indices per row/column level (matching level items
    /// order).
    rowHiddenItems: z.array(z.array(z.number().int().nonnegative()).max(10_000)).max(8).optional(),
    colHiddenItems: z.array(z.array(z.number().int().nonnegative()).max(1_000)).max(8).optional(),
    /// Grouping rules for dimension fields (dates by year/quarter/month, numbers by
    /// fixed-step intervals).
    groupings: z
      .array(
        z.discriminatedUnion('kind', [
          z
            .object({
              kind: z.literal('date'),
              fieldIndex: z.number().int().nonnegative(),
              dateUnit: z.enum(['year', 'quarter', 'month']),
            })
            .strict(),
          z
            .object({
              kind: z.literal('range'),
              fieldIndex: z.number().int().nonnegative(),
              rangeStep: z.number().positive().finite(),
              rangeStart: z.number().finite().optional(),
            })
            .strict(),
        ]),
      )
      .max(8)
      .optional(),
    values: z
      .array(
        z
          .object({
            /// Source field index; -1 for calculated fields (formula present).
            fieldIndex: z.number().int().min(-1),
            agg: z.enum(PIVOT_AGGREGATIONS),
            /// Optional Excel number format string, e.g. "#,##0.00"
            numFmt: z.string().min(1).max(255).optional(),
            /// "Show values as" mode; absent = plain aggregate value.
            showDataAs: z.enum(PIVOT_SHOW_DATA_AS).optional(),
            /// "Show values as" base field (index into fieldNames; must sit on
            /// rows/columns); present for the base-field modes.
            baseFieldIndex: z.number().int().nonnegative().max(199).optional(),
            /// Base item index within the base field's member list; present for
            /// difference / percentDiff / percentOf.
            baseItemIndex: z.number().int().nonnegative().max(9_999).optional(),
            /// Custom data-field caption; absent = "Sum of <field>".
            name: z.string().min(1).max(255).optional(),
            /// Calculated field: formula (referencing source field names) plus the new
            /// field name; agg is fixed to sum.
            formula: z.string().min(1).max(1_024).optional(),
            calcName: z.string().min(1).max(255).optional(),
          })
          .strict(),
      )
      .min(1)
      .max(8),
  })
  .strict()

/// Chunked transfer for edit sets too large to inline in one save request.
/// The renderer opens a transfer, uploads ordered slices, then references the
/// transfer from the save request; the main process concatenates the slices
/// back into one edits array before applying.
export const workbookSaveEditsBeginSchema = z
  .object({
    sessionId: z.string().uuid(),
    transferId: z.string().uuid(),
    total: z.number().int().positive().max(MAX_SAVE_EDITS_TOTAL),
  })
  .strict()

export const workbookSaveEditsChunkSchema = z
  .object({
    sessionId: z.string().uuid(),
    transferId: z.string().uuid(),
    /// 0-based slice index; chunks must arrive in order.
    seq: z.number().int().nonnegative(),
    /// JSON-serialized WorkbookCellEdit[] — a flat string crosses the context
    /// bridge and the IPC hop in milliseconds where a live array of the same
    /// edits costs seconds; the main process parses and validates it against
    /// saveEditsChunkArraySchema before storing.
    editsJson: z.string().min(2).max(SAVE_EDITS_CHUNK_JSON_MAX),
  })
  .strict()

/// Validates a chunk's parsed editsJson in the main process.
export const saveEditsChunkArraySchema = z
  .array(workbookCellEditSchema)
  .min(1)
  .max(SAVE_EDITS_CHUNK_MAX)

/// Renderer-initiated cleanup when an upload or its save fails: frees the
/// accumulated edits immediately instead of waiting for the idle expiry.
export const workbookSaveEditsAbortSchema = z
  .object({
    sessionId: z.string().uuid(),
    transferId: z.string().uuid(),
  })
  .strict()

/**
 * One withheld rectangle, in zero-based screen coordinates — the shape the
 * gateway's own `RedactionMark` uses, restated here so the renderer never has
 * to trust a main-process payload it did not validate.
 */
const redactionMarkSchema = z
  .object({
    startRow: z.number().int().nonnegative(),
    endRow: z.number().int().nonnegative(),
    startColumn: z.number().int().nonnegative(),
    endColumn: z.number().int().nonnegative(),
    label: z.string().min(1).max(255),
    /**
     * The fill the cell carried before the mark, so clearing can restore it.
     *
     * Optional and nullable, and it has to be: `.strict()` on this schema
     * rejects an unknown key outright, so a renderer that starts sending
     * `previousFill` without a matching field here would have every save
     * refused — the mark would silently never reach the file. `#RRGGBB` only,
     * because it is written back onto a cell as a literal fill.
     */
    previousFill: z
      .string()
      .regex(/^#[0-9A-Fa-f]{6}$/)
      .nullish(),
  })
  .strict()

/** Marks per sheet are bounded so a damaged part cannot balloon a session. */
const MAX_REDACTION_MARKS = 100_000

/**
 * Exported for the test that pins this boundary: the fill a mark displaced has
 * to survive `.strict()` here, or every save is refused and the mark silently
 * never reaches the file.
 */
export const redactionStatesSchema = z
  .array(
    z
      .object({
        sheetName: z.string().min(1).max(255),
        marks: z.array(redactionMarkSchema).max(MAX_REDACTION_MARKS),
      })
      .strict(),
  )
  .max(1_000)

/// Breaks and source retargets of the workbook's external links, applied by
/// the save planner on the final entry contents. Indexes are the stored `[n]`
/// positions in `<externalReferences>`; a break also needs the affected cells
/// journaled as literals, so the model and the file agree after the save.
export const externalLinkOpsSchema = z
  .object({
    broken: z.array(z.number().int().positive()).max(64),
    retargets: z
      .array(
        z
          .object({
            index: z.number().int().positive(),
            target: z.string().min(1).max(2_048),
          })
          .strict(),
      )
      .max(64),
  })
  .strict()
export type ExternalLinkOps = z.infer<typeof externalLinkOpsSchema>

/// A copied range as the Windows clipboard helper consumes it: displayed text
/// plus per-cell alignment, geometry in the grid's pixel units (genoffice#1985
/// stage 1 — the helper turns this into an EMF so CAD paste dialogs offer a
/// "Picture (Enhanced Metafile)" entry).
export const copyEmfRequestSchema = z
  .object({
    colWidths: z.array(z.number().finite().min(0)).min(1).max(16_384),
    rowHeights: z.array(z.number().finite().min(0)).min(1).max(1_048_576),
    cells: z
      .array(
        z
          .array(
            z.object({
              v: z.string().max(32_000),
              a: z.enum(['l', 'r', 'c']),
            }),
          )
          .max(16_384),
      )
      .min(1)
      .max(1_048_576),
    merges: z
      .array(
        z.object({
          r: z.number().int().min(0),
          c: z.number().int().min(0),
          rs: z.number().int().min(1),
          cs: z.number().int().min(1),
        }),
      )
      .max(2_000),
  })
  .strict()
export type CopyEmfRequest = z.infer<typeof copyEmfRequestSchema>

export const workbookSaveRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    mode: z.enum(['save', 'save-as']),
    /// MCP explicit-path save (planning/mcp-server.md): write to this absolute
    /// path with no dialog. Skips the Save-As dialog entirely; overwrite policy
    /// is enforced here, not in the renderer.
    targetPath: z.string().min(1).max(1024).optional(),
    overwrite: z.boolean().optional(),
    /// Restored crash-recovery session writing back to the original file: the
    /// change is the workbook bytes themselves, so the request is valid with
    /// an otherwise empty payload (like an explicit Save As).
    restoreWriteBack: z.boolean().optional(),
    /// Background save (AutoSave, AI-run autosave): an unsaved new workbook
    /// then writes its backing file in place instead of asking where to save.
    quiet: z.boolean().optional(),
    /// The periodic AutoSave asks to write the file and leave the session
    /// open; the main process honors it for a plain in-place save only.
    keepSession: z.boolean().optional(),
    /// Name offered by the Save As dialog in place of the file's own. A stem
    /// the model proposed for a document the reader named by hand: it prefills
    /// the dialog rather than replacing it, so the reader still chooses where
    /// the file goes, and cancelling still cancels.
    defaultName: z.string().min(1).max(1024).optional(),
    /// CSV session in-place save: the active sheet serialized as CSV text.
    /// Written back to the session's original .csv after the xlsx save.
    csvContent: z.string().max(MAX_CSV_EXPORT_CHARS).optional(),
    edits: z.array(workbookCellEditSchema).max(MAX_SAVE_EDITS),
    /// Edit sets above MAX_SAVE_EDITS arrive through the chunked transfer
    /// (saveEditsBegin/saveEditsChunk) instead of inline: the request then
    /// carries the transfer id and an empty edits array, and the main process
    /// splices the accumulated chunks back in before applying.
    editsTransferId: z.string().uuid().optional(),
    bulkConstantFills: z.array(workbookBulkConstantFillSchema).max(1_000).optional(),
    structuralOps: z.array(workbookStructuralOpSchema).max(MAX_SAVE_STRUCTURAL_OPS),
    chartEdits: z.array(workbookChartEditSchema).max(100),
    visualEdits: z.array(workbookVisualEditSchema).max(100),
    visualAdditions: z.array(workbookVisualAddSchema).max(50),
    cellImageAdditions: z.array(workbookCellImageAddSchema).max(50).optional(),
    /// One per cleared file picture. The reader reports up to 500 pictures a
    /// sheet, so the count grows with the sheets; the bound is the one for
    /// other per-cell records and must never be what fails a save.
    cellImageRemovals: z.array(workbookCellImageRemovalSchema).max(MAX_SAVE_EDITS).optional(),
    tableAdditions: z.array(workbookTableAddSchema).max(50),
    tableEdits: z.array(workbookTableEditSchema).max(100).optional(),
    pivotAdditions: z.array(workbookPivotAddSchema).max(20),
    sheetOps: z.array(workbookSheetOpSchema).max(100),
    /// Final tab order (Univer sheet ids); required with any sheet op.
    sheetOrder: z.array(z.string().min(1)).max(1_000),
    filterStates: z.array(workbookFilterStateSchema).max(1_000),
    hyperlinkEdits: z.array(workbookHyperlinkEditSchema).max(1_000),
    cfStates: z.array(workbookCfStateSchema).max(1_000),
    dvStates: z.array(workbookDvStateSchema).max(1_000),
    pageSetupStates: z.array(workbookPageSetupStateSchema).max(1_000),
    noteStates: z.array(workbookNoteStateSchema).max(1_000),
    /// Recalculated formula-cell values written back into <v> so the saved file's
    /// inputs and outputs agree for readers without a formula engine.
    formulaValues: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            row: z.number().int().min(0),
            column: z.number().int().min(0),
            value: z.union([
              z.string().max(10_000),
              z.number(),
              z.boolean(),
              z.null(),
              z.object({ error: z.string().max(32) }).strict(),
            ]),
          })
          .strict(),
      )
      .max(MAX_SAVE_EDITS),
    /// pivotCacheDefinition paths to flag refreshOnLoad (recomputed pivots).
    pivotCacheRefreshPaths: z.array(z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/)).max(100),
    /// Pivot output-area expansion after layout growth: on save, the
    /// pivotTableDefinition's location ref is widened to newOutputRef (conflict
    /// checks fail closed in the gateway). When relayout (an A3 layout edit) is
    /// present, the whole definition/cacheDefinition is regenerated from the new
    /// layout (original name/cacheId/records rel kept; records are emptied and
    /// rebuilt via refreshOnLoad); its name is a placeholder — the saver uses the
    /// original name from the file.
    pivotRefreshUpdates: z
      .array(
        z
          .object({
            cachePath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
            sheetId: z.string().min(1),
            newOutputRef: z.string().min(3).max(64),
            relayout: workbookPivotAddSchema.optional(),
          })
          .strict(),
      )
      .max(100),
    /// Desired worksheet-protection state per sheet. `verified` = the
    /// renderer checked the file's password, so unprotecting may drop it.
    sheetProtections: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            protected: z.boolean(),
            allow: sheetProtectionAllowSchema.optional(),
            password: sheetPasswordHashSchema.nullable().optional(),
            verified: z.boolean().optional(),
          })
          .strict(),
      )
      .max(1_000),
    /// x14 sparkline groups created this session (defaulted so older callers
    /// keep working).
    sparklineAdditions: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            type: z.enum(['line', 'column', 'stacked']),
            color: hexColorSchema.optional(),
            cells: z
              .array(
                z
                  .object({
                    cell: z.string().regex(/^[A-Z]{1,3}[1-9][0-9]{0,6}$/),
                    /// Sheet-qualified source range, e.g. `Sheet1!A2:F2`.
                    sourceRef: z.string().min(1).max(512),
                  })
                  .strict(),
              )
              .min(1)
              .max(500),
          })
          .strict(),
      )
      .max(50)
      .default([]),
    /// Session slicer panels persisted as x14 slicer parts on this save
    /// (created, edited, or deleted this session; null = nothing
    /// slicer-related rides the save, leaving any file parts untouched).
    slicerState: z
      .object({
        slicers: z
          .array(
            z
              .object({
                sheetId: z.string().min(1),
                /// Package-absolute pivot part path (file.sheets[].pivotTables).
                pivotPath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
                /// Cache field name (slicerCacheDefinition@sourceName).
                sourceName: z.string().min(1).max(255),
                caption: z.string().max(255),
                /// File identity from the restore; present = update in place.
                name: z.string().min(1).max(255).optional(),
                partPath: z
                  .string()
                  .regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/)
                  .optional(),
                cachePath: z
                  .string()
                  .regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/)
                  .optional(),
                cacheName: z.string().min(1).max(255).optional(),
                /// Every member with its selection (x = sharedItems index).
                items: z
                  .array(
                    z
                      .object({
                        x: z.number().int().nonnegative(),
                        selected: z.boolean(),
                      })
                      .strict(),
                  )
                  .min(1)
                  .max(100_000),
              })
              .strict(),
          )
          .max(100),
        /// Controls restored from the file and deleted this session: their
        /// parts and references are removed; file slicers the session never
        /// restored are never listed here (and never touched).
        removals: z
          .array(
            z
              .object({
                partPath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
                cachePath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
              })
              .strict(),
          )
          .max(200),
      })
      .strict()
      .nullable()
      .default(null),
    /// Declarative defined-names snapshot (null = untouched). `preserveNames`
    /// lists file names the editor could not model — they stay verbatim, as do
    /// _xlnm.* built-ins and hidden names.
    definedNamesState: z
      .object({
        names: z
          .array(
            z
              .object({
                name: z.string().min(1).max(255),
                formula: z.string().min(1).max(8_192),
                sheetIndex: z.number().int().nonnegative().optional(),
              })
              .strict(),
          )
          .max(100_000),
        preserveNames: z
          .array(
            z
              .object({
                name: z.string().min(1).max(255),
                sheetIndex: z.number().int().nonnegative().optional(),
              })
              .strict(),
          )
          .max(100_000),
      })
      .strict()
      .nullable(),
    /// Document theme change (null = untouched): rewrites theme1.xml's
    /// clrScheme and/or fontScheme. Colors are #RRGGBB in theme index order.
    themeState: z
      .object({
        colors: z
          .object({
            name: z.string().min(1).max(64),
            values: z.array(hexColorSchema).length(12),
          })
          .strict()
          .optional(),
        fonts: z
          .object({
            name: z.string().min(1).max(64),
            major: z.string().min(1).max(128),
            minor: z.string().min(1).max(128),
          })
          .strict()
          .optional(),
      })
      .strict()
      .nullable()
      .default(null),
    /// Desired workbook structure protection (null = untouched, no password).
    workbookProtectionState: z
      .object({ lockStructure: z.boolean() })
      .strict()
      .nullable()
      .default(null),
    /// Full allow-edit-range snapshots for sheets whose set changed. A range may
    /// carry its password as the hash the renderer already computed (legacy or
    /// spi form, see SheetPasswordHash); the file never hands hashes back.
    protectedRangeStates: z
      .array(
        z
          .object({
            sheetId: z.string().min(1),
            ranges: z
              .array(
                z
                  .object({
                    name: z.string().min(1).max(255),
                    sqref: z.string().min(1).max(1_024),
                    password: sheetPasswordHashSchema.optional(),
                  })
                  .strict(),
              )
              .max(1_000),
          })
          .strict(),
      )
      .max(1_000)
      .default([]),
    /**
     * The cells the reader withheld from the model. Keyed by sheet NAME rather
     * than by id, like the part itself: the marks are re-keyed for the renames
     * and removals this save performs, and that re-keying maps the name the
     * session loaded onto the name the file ends up with. Main passes them
     * through without a translation step.
     */
    redactionStates: redactionStatesSchema.nullable().default(null),
    externalLinkOps: externalLinkOpsSchema.nullable().default(null),
  })
  .strict()
  .refine(
    (request) =>
      // Explicit Save As, the restore write-back and a save that keeps the session
      // (its edits can all be undone since the last one) are valid requests even
      // with nothing to apply: they write the unchanged workbook to a path.
      request.mode === 'save-as' ||
      request.restoreWriteBack === true ||
      request.keepSession === true ||
      request.editsTransferId !== undefined ||
      request.edits.length > 0 ||
      (request.bulkConstantFills?.length ?? 0) > 0 ||
      request.structuralOps.length > 0 ||
      request.chartEdits.length > 0 ||
      request.visualEdits.length > 0 ||
      request.sheetOps.length > 0 ||
      request.filterStates.length > 0 ||
      request.hyperlinkEdits.length > 0 ||
      request.cfStates.length > 0 ||
      request.dvStates.length > 0 ||
      request.pageSetupStates.length > 0 ||
      request.noteStates.length > 0 ||
      request.pivotCacheRefreshPaths.length > 0 ||
      request.pivotRefreshUpdates.length > 0 ||
      request.sheetProtections.length > 0 ||
      request.definedNamesState !== null ||
      request.themeState !== null ||
      request.workbookProtectionState !== null ||
      request.protectedRangeStates.length > 0 ||
      request.visualAdditions.length > 0 ||
      (request.cellImageAdditions?.length ?? 0) > 0 ||
      (request.cellImageRemovals?.length ?? 0) > 0 ||
      request.tableAdditions.length > 0 ||
      (request.tableEdits?.length ?? 0) > 0 ||
      request.pivotAdditions.length > 0 ||
      request.sparklineAdditions.length > 0 ||
      request.slicerState !== null ||
      (request.redactionStates?.length ?? 0) > 0 ||
      request.externalLinkOps !== null,
    { message: 'A save needs at least one edit.' },
  )
  .refine((request) => request.sheetOps.length === 0 || request.sheetOrder.length > 0, {
    message: 'Sheet operations need the final sheet order.',
  })

export const workbookSaveResultSchema = z.union([
  z
    .object({
      canceled: z.literal(true),
      /// The user picked the CSV format in the Save As dialog: no xlsx was
      /// written; the renderer serializes the active sheet to this path via
      /// the CSV export channel instead.
      csvSaveAsPath: z.string().min(1).optional(),
    })
    .strict(),
  z
    .object({
      canceled: z.literal(false),
      file: workbookFileSchema,
      touchedEntries: z.array(z.string()).max(MAX_SAVE_EDITS),
    })
    .strict(),
  /// Written with the session left open: the renderer keeps its workbook.
  z
    .object({
      canceled: z.literal(false),
      sessionKept: z.literal(true),
      touchedEntries: z.array(z.string()).max(MAX_SAVE_EDITS),
    })
    .strict(),
])

export const workbookMediaRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    visualId: z.string().min(1),
  })
  .strict()

/// Opens the file an embedded object holds. `labels` are the words of the
/// questions the main process asks before a file leaves the workbook.
export const workbookOpenObjectRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    visualId: z.string().min(1),
    labels: z
      .object({
        /// `{name}` is the file's name
        ask: z.string().max(500),
        warn: z.string().max(500),
        open: z.string().max(100),
        cancel: z.string().max(100),
        blocked: z.string().max(500),
      })
      .strict(),
  })
  .strict()

/// `asked`: the user was told or asked in a dialog, nothing is left to say.
/// `linked`: the file is outside the workbook. `unreadable`: the object holds
/// no file this app can take out.
export const workbookOpenObjectResultSchema = z.enum([
  'opened',
  'asked',
  'linked',
  'unreadable',
  'failed',
])

/// Reads a user-named local image for AI-proposed insertion; the main
/// process verifies extension, magic bytes, and size before returning.
export const localImageRequestSchema = z
  .object({
    path: z.string().min(1).max(1024),
  })
  .strict()

export const localImageResultSchema = z
  .object({
    mediaType: z.enum(['image/png', 'image/jpeg', 'image/gif']),
    /// ~20MB decoded, mirroring the picker-based insert limit.
    base64: z.string().min(1).max(28_000_000),
  })
  .strict()

/// Insert → Screenshot: enumerate capturable windows/screens for the picker
/// grid, then grab the chosen source at full resolution. 'denied' means the
/// OS blocks capture (macOS Screen Recording permission) — the picker shows
/// guidance instead of an empty grid.
export const screenSourcesResultSchema = z
  .object({
    status: z.enum(['ok', 'denied']),
    sources: z.array(
      z
        .object({
          id: z.string().min(1),
          name: z.string(),
          kind: z.enum(['screen', 'window']),
          /// Small preview as a data URL; empty when the OS returned none.
          thumbnail: z.string(),
        })
        .strict(),
    ),
  })
  .strict()

export const screenCaptureRequestSchema = z
  .object({
    id: z.string().min(1).max(256),
  })
  .strict()

export const screenCaptureResultSchema = z
  .object({
    mediaType: z.literal('image/png'),
    base64: z.string().min(1).max(28_000_000),
    width: z.number().int().positive(),
    height: z.number().int().positive(),
  })
  .strict()

export const workbookPivotRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    /// Part paths straight from the sheet metadata's pivotTables entries.
    path: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
    cachePath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
  })
  .strict()

export const workbookSlicerStateRequestSchema = z.object({ sessionId: z.string().uuid() }).strict()

/// One slicer control the file carries, as parsed by the gateway (see
/// xlsx-slicer parseSlicerState). The renderer binds the pivot through
/// pivotCacheDefinitionPath against the sheet metadata's pivotTables entries,
/// then rebuilds the session panel (with file identity for update-in-place).
export const workbookSlicerPartSchema = z
  .object({
    /// `sheet-<sheetId>` — matches WorkbookFile sheets[].id.
    sheetId: z.string().min(1),
    worksheetPath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
    partPath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
    cachePath: z.string().regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/),
    name: z.string().min(1).max(255),
    cacheName: z.string().min(1).max(255),
    sourceName: z.string().max(255),
    caption: z.string().max(255),
    pivotCacheDefinitionPath: z
      .string()
      .regex(/^xl\/[A-Za-z0-9._/-]+\.xml$/)
      .nullable(),
    /// sharedItems indices of the selected members; null = the cache carried
    /// no item list (treat as unfiltered).
    selectedItems: z.array(z.number().int().nonnegative()).max(100_000).nullable(),
  })
  .strict()

export const workbookSlicerStateResultSchema = z.array(workbookSlicerPartSchema).max(1_000)
export const workbookQueriesRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
  })
  .strict()

/** Data › Queries & Connections (read-only): one entry per connection in xl/connections.xml */
export const workbookQueriesResultSchema = z
  .array(
    z
      .object({
        name: z.string().max(1_000),
        kind: z.enum(['powerQuery', 'web', 'text', 'database', 'other']),
        source: z.string().max(4_000).optional(),
        description: z.string().max(4_000).optional(),
        destination: z
          .object({
            sheet: z.string().max(1_000),
            table: z.string().max(1_000).optional(),
            hasTable: z.boolean(),
            range: z.string().max(100),
            headerRows: z.number().int().min(0),
            totalsRows: z.number().int().min(0),
            rows: z.number().int().min(0),
          })
          .strict()
          .optional(),
      })
      .strict(),
  )
  .max(1_000)

export const workbookRedactionsRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
  })
  .strict()

/**
 * The redaction part read at open, in three states rather than two.
 *
 * `absent` and `unreadable` must stay distinguishable: the first is the common
 * case of a workbook that withholds nothing, the second is a part this version
 * cannot understand. Collapsing the second into an empty `states` array would
 * read as "nothing is withheld" and hand the model exactly the values the
 * reader hid, so the failure is carried to the renderer instead of being
 * smoothed over here.
 */
export const workbookRedactionsResultSchema = z.discriminatedUnion('status', [
  z.object({ status: z.literal('absent') }).strict(),
  z
    .object({
      status: z.literal('ok'),
      states: redactionStatesSchema,
      /// Which copy answered — the package part, or the defined-name mirror that
      /// stands in when a reader dropped the part. Same cells either way; the
      /// difference is whether the workbook is intact.
      source: z.enum(['part', 'mirror']),
    })
    .strict(),
  z.object({ status: z.literal('unreadable'), error: z.string().min(1).max(4_000) }).strict(),
])

const pivotLayoutLineSchema = z
  .object({
    t: z.string().max(32),
    members: z.array(z.number().int().nullable()).max(64),
    depth: z.number().int().nonnegative().max(64),
    dataField: z.number().int().nonnegative().max(255),
  })
  .strict()

/// Mirror of the gateway parser's PivotDefinition (validated across IPC).
export const workbookPivotDefinitionSchema = z
  .object({
    outputRef: z.string().min(1).max(64),
    firstDataRow: z.number().int().nonnegative().max(1_048_575),
    firstDataCol: z.number().int().nonnegative().max(16_383),
    fields: z
      .array(
        z
          .object({
            name: z.string().max(255),
            sharedItems: z
              .array(z.union([z.string().max(32_767), z.number(), z.boolean(), z.null()]))
              .max(100_000),
            /// Grouped field (date/numeric ranges): when present, sharedItems are group
            /// labels.
            grouping: z
              .discriminatedUnion('kind', [
                z
                  .object({
                    kind: z.literal('date'),
                    dateUnit: z.enum(['year', 'quarter', 'month']),
                  })
                  .strict(),
                z
                  .object({
                    kind: z.literal('range'),
                    rangeStep: z.number().positive().finite(),
                    rangeStart: z.number().finite().optional(),
                  })
                  .strict(),
              ])
              .optional(),
            /// Calculated field (cacheField@formula): not a source data column, takes no
            /// cache records.
            formula: z.string().max(2_048).optional(),
          })
          .strict(),
      )
      .max(1_000),
    fieldItems: z
      .array(
        z
          .array(
            z
              .object({
                x: z.number().int().nullable(),
                hidden: z.boolean(),
              })
              .strict(),
          )
          .max(100_000),
      )
      .max(1_000),
    rowFields: z.array(z.number().int()).max(64),
    colFields: z.array(z.number().int()).max(64),
    rowLines: z.array(pivotLayoutLineSchema).max(100_000),
    colLines: z.array(pivotLayoutLineSchema).max(10_000),
    dataFields: z
      .array(
        z
          .object({
            name: z.string().max(255),
            field: z.number().int().nonnegative().max(1_000),
            subtotal: z.string().max(32),
            /// "Show values as" mode; the parser only carries it over when supported.
            showDataAs: z.enum(PIVOT_SHOW_DATA_AS).optional(),
            /// Base field (cache-field index) / base item (fieldItems index) of
            /// the "show values as" calculation; present for the base modes.
            baseField: z.number().int().nonnegative().max(1_000).optional(),
            baseItem: z.number().int().nonnegative().max(100_000).optional(),
            /// Calculated-field formula (carried when fld points at a cacheField with a
            /// formula).
            formula: z.string().max(2_048).optional(),
          })
          .strict(),
      )
      .max(256),
    pageFields: z
      .array(
        z
          .object({
            field: z.number().int().nonnegative().max(1_000),
            item: z.number().int().nullable(),
          })
          .strict(),
      )
      .max(256),
    /// Value/label filters (pivotFilters); filtered-out members are hidden entries
    /// in fieldItems.
    filters: z
      .array(
        z.discriminatedUnion('kind', [
          z
            .object({
              kind: z.literal('label'),
              field: z.number().int().nonnegative().max(1_000),
              op: z.enum(['equal', 'contains', 'beginsWith']),
              value: z.string().max(255),
            })
            .strict(),
          z
            .object({
              kind: z.literal('value'),
              field: z.number().int().nonnegative().max(1_000),
              dataField: z.number().int().nonnegative().max(255),
              op: z.enum(['top', 'greaterThan', 'between']),
              count: z.number().int().min(1).optional(),
              from: z.number().optional(),
              to: z.number().optional(),
            })
            .strict(),
        ]),
      )
      .max(64),
    sourceSheet: z.string().max(255),
    sourceRef: z.string().max(64),
    unsupported: z.array(z.string().max(255)).max(100),
  })
  .strict()

export const workbookMediaResultSchema = z
  .object({
    mediaType: z.string().regex(/^image\//),
    base64: z.string().min(1),
  })
  .strict()

export type WorkbookFile = z.infer<typeof workbookFileSchema>
export type WorkbookCellEdit = z.infer<typeof workbookCellEditSchema>
export type WorkbookBulkConstantFill = z.infer<typeof workbookBulkConstantFillSchema>
export type WorkbookStructuralOp = z.infer<typeof workbookStructuralOpSchema>
export type WorkbookHyperlinkEdit = z.infer<typeof workbookHyperlinkEditSchema>
export type WorkbookCfState = z.infer<typeof workbookCfStateSchema>
export type WorkbookDvState = z.infer<typeof workbookDvStateSchema>
export type WorkbookPageSetupState = z.infer<typeof workbookPageSetupStateSchema>
export type WorkbookNoteState = z.infer<typeof workbookNoteStateSchema>
export type WorkbookSheetOp = z.infer<typeof workbookSheetOpSchema>
export type WorkbookFilterState = z.infer<typeof workbookFilterStateSchema>
export type WorkbookSaveRequest = z.infer<typeof workbookSaveRequestSchema>
export type WorkbookSaveEditsBegin = z.infer<typeof workbookSaveEditsBeginSchema>
export type WorkbookSaveEditsChunk = z.infer<typeof workbookSaveEditsChunkSchema>
export type WorkbookSaveEditsAbort = z.infer<typeof workbookSaveEditsAbortSchema>
export type WorkbookSaveResult = z.infer<typeof workbookSaveResultSchema>
export type WorkbookRangeRequest = z.infer<typeof workbookRangeRequestSchema>
export type WorkbookFormulaCellsRequest = z.infer<typeof workbookFormulaCellsRequestSchema>
export type WorkbookFormulaCellsResult = z.infer<typeof workbookFormulaCellsResultSchema>
export type WorkbookFindCellsRequest = z.infer<typeof workbookFindCellsRequestSchema>
export type WorkbookFindCellsResult = z.infer<typeof workbookFindCellsResultSchema>
export type WorkbookFindCellsMatch = WorkbookFindCellsResult['matches'][number]
export type WorkbookSharedFormulaGroup = z.infer<typeof workbookSharedFormulaGroupSchema>
export type WorkbookRowOutlineResult = z.infer<typeof workbookRowOutlineResultSchema>
export type WorkbookRangeResult = z.infer<typeof workbookRangeResultSchema>
/// The sheet's saved print settings as parsed from the file.
export type WorkbookPagePrintSettings = NonNullable<WorkbookRangeResult['pageSetup']>
export type WorkbookRecalcRequest = z.infer<typeof workbookRecalcRequestSchema>

/// External-link reads and retargets are addressed by the open session, not a
/// renderer-supplied path: the main process resolves the workbook this tab
/// actually has open (the same binding the other workbook handlers use).
export const externalLinksRequestSchema = z.object({ sessionId: z.string().uuid() }).strict()
export type ExternalLinksRequest = z.infer<typeof externalLinksRequestSchema>

/// Locate a source: the renderer names the link index of its own session, never
/// a path, so the main process resolves the target from what the sidecar reads.
export const externalLinkRevealRequestSchema = z
  .object({ sessionId: z.string().uuid(), index: z.number().int().positive() })
  .strict()
export type ExternalLinkRevealRequest = z.infer<typeof externalLinkRevealRequestSchema>

/// One link as the read-only listing carries it. Deliberately no `reachable`:
/// listing the links must not probe the targets on disk (a dead network share
/// can block the open), so reachability is answered only by the explicit
/// update.
export const externalLinkListStatusSchema = z
  .object({
    index: z.number().int().positive(),
    rawTarget: z.string(),
    source: z.string().nullable(),
    sheetNames: z.array(z.string()),
  })
  .strict()
export type ExternalLinkListStatus = z.infer<typeof externalLinkListStatusSchema>

/// One row of the links panel: the listing's fields, plus the update's
/// reachability verdict once it has run.
export type ExternalLinkRow = ExternalLinkListStatus & { readonly reachable?: boolean }

export const externalLinkStatusSchema = z
  .object({
    index: z.number().int().positive(),
    rawTarget: z.string(),
    source: z.string().nullable(),
    reachable: z.boolean(),
    sheetNames: z.array(z.string()),
  })
  .strict()
export type ExternalLinkStatus = z.infer<typeof externalLinkStatusSchema>

/// The panel's non-probing listing (the sidecar's `list_external_links`).
export const externalLinksResultSchema = z
  .object({ links: z.array(externalLinkListStatusSchema) })
  .strict()
export type ExternalLinksResult = z.infer<typeof externalLinksResultSchema>

/// The kinds an external-formula cell's value can have: the save path writes a
/// boolean as `t="b"` and an error as `t="e"` instead of spelling them as a
/// text cache.
export const externalLinkCellKindSchema = z.enum(['number', 'text', 'boolean', 'error'])
export type ExternalLinkCellKind = z.infer<typeof externalLinkCellKindSchema>

// One external-formula cell of an update report. `row` and `column` are
// 0-based in the report; IronCalc, which computed the value, addresses the
// same cells 1-based. `kind` is absent when the cell has no usable value (a
// formula the file never cached), so the host keeps the cell's own cache;
// older sidecars spell that as `null`.
export const externalLinkCellSchema = z
  .object({
    sheet: z.string(),
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
    formatted: z.string(),
    number: z.number().nullable().optional(),
    kind: externalLinkCellKindSchema.nullish(),
    formula: z.string(),
  })
  .strict()
export type ExternalLinkCell = z.infer<typeof externalLinkCellSchema>

export const externalLinksUpdateResultSchema = z
  .object({
    links: z.array(externalLinkStatusSchema),
    cells: z.array(externalLinkCellSchema),
  })
  .strict()
export type ExternalLinksUpdateResult = z.infer<typeof externalLinksUpdateResultSchema>

/// One formula cell that references a link, as the usage scan carries it: the
/// value a break would freeze the cell at, typed by the cached `<v>`. `row`
/// and `column` are 0-based.
export const externalLinkUsageCellSchema = z
  .object({
    sheet: z.string(),
    row: z.number().int().nonnegative(),
    column: z.number().int().nonnegative(),
    value: z.union([
      z.object({ kind: z.literal('number'), value: z.number() }).strict(),
      z.object({ kind: z.literal('text'), value: z.string() }).strict(),
      z.object({ kind: z.literal('bool'), value: z.boolean() }).strict(),
      z.object({ kind: z.literal('error'), value: z.string() }).strict(),
      z.object({ kind: z.literal('missing') }).strict(),
    ]),
  })
  .strict()
export type ExternalLinkUsageCell = z.infer<typeof externalLinkUsageCellSchema>

/// Every formula cell of the workbook that references link `[n]`.
export const externalLinkUsageSchema = z
  .object({
    index: z.number().int().positive(),
    cells: z.array(externalLinkUsageCellSchema),
  })
  .strict()
export type ExternalLinkUsage = z.infer<typeof externalLinkUsageSchema>

export const externalLinkUsageResultSchema = z
  .object({ links: z.array(externalLinkUsageSchema) })
  .strict()
export type ExternalLinkUsageResult = z.infer<typeof externalLinkUsageResultSchema>

// ── cross-workbook range picking (genoffice#2109) ──────────────────────

/// Another open workbook tab, as the picker's book list shows it.
export const workbookTabSchema = z
  .object({
    wcId: z.number().int().positive(),
    name: z.string().min(1),
    path: z.string().min(1),
  })
  .strict()
export type WorkbookTab = z.infer<typeof workbookTabSchema>

export const workbookTabsResultSchema = z.object({ tabs: z.array(workbookTabSchema) }).strict()
export type WorkbookTabsResult = z.infer<typeof workbookTabsResultSchema>

export const pickIdPayloadSchema = z.object({ pickId: z.string().min(1) }).strict()
export type PickIdPayload = z.infer<typeof pickIdPayloadSchema>

/// One picked range on another workbook's grid, relayed to the tab whose
/// formula is being edited. 0-based bounds, Univer's RANGE_TYPE for 1=rows,
/// 2=columns picks.
export const workbookPickSelectionSchema = z
  .object({
    pickId: z.string().min(1),
    sheetName: z.string().min(1),
    startRow: z.number().int().nonnegative(),
    endRow: z.number().int().nonnegative(),
    startColumn: z.number().int().nonnegative(),
    endColumn: z.number().int().nonnegative(),
    rangeType: z.number().int().optional(),
  })
  .strict()
export type WorkbookPickSelection = z.infer<typeof workbookPickSelectionSchema>
export type WorkbookRecalcResult = z.infer<typeof workbookRecalcResultSchema>
export type WorkbookMediaRequest = z.infer<typeof workbookMediaRequestSchema>
export type WorkbookMediaResult = z.infer<typeof workbookMediaResultSchema>
export type WorkbookOpenObjectRequest = z.infer<typeof workbookOpenObjectRequestSchema>
export type WorkbookOpenObjectResult = z.infer<typeof workbookOpenObjectResultSchema>
export type WorkbookPivotRequest = z.infer<typeof workbookPivotRequestSchema>
export type WorkbookPivotDefinition = z.infer<typeof workbookPivotDefinitionSchema>
export type WorkbookSlicerStateRequest = z.infer<typeof workbookSlicerStateRequestSchema>
export type WorkbookSlicerPart = z.infer<typeof workbookSlicerPartSchema>
export type WorkbookSlicerState = z.infer<typeof workbookSlicerStateResultSchema>
export type WorkbookQueriesRequest = z.infer<typeof workbookQueriesRequestSchema>
export type WorkbookQueriesResult = z.infer<typeof workbookQueriesResultSchema>
export type WorkbookRedactionsRequest = z.infer<typeof workbookRedactionsRequestSchema>
export type WorkbookRedactionsResult = z.infer<typeof workbookRedactionsResultSchema>
export type LocalImageRequest = z.infer<typeof localImageRequestSchema>
export type LocalImageResult = z.infer<typeof localImageResultSchema>
export type ScreenSourcesResult = z.infer<typeof screenSourcesResultSchema>
export type ScreenCaptureRequest = z.infer<typeof screenCaptureRequestSchema>
export type ScreenCaptureResult = z.infer<typeof screenCaptureResultSchema>
export type WorkbookVisualObject = z.infer<typeof visualObjectSchema>
export type WorkbookVisualAdd = z.infer<typeof workbookVisualAddSchema>
export type WorkbookCellImageAdd = z.infer<typeof workbookCellImageAddSchema>
export type WorkbookCellImageRemoval = z.infer<typeof workbookCellImageRemovalSchema>
export type WorkbookTableAdd = z.infer<typeof workbookTableAddSchema>
export type WorkbookTableEdit = z.infer<typeof workbookTableEditSchema>
export type WorkbookPivotAdd = z.infer<typeof workbookPivotAddSchema>
export type WorkbookCellStyle = z.infer<typeof cellStyleSchema>
export type WorkbookConditionalRule = z.infer<typeof conditionalRuleSchema>

// ---- AI settings + chat/stream: canonical types live in @genoffice/ai-provider,
// shared with apps/docs. Validated here like every other renderer→main request in
// this file; the validated shape is cast to AiSettings at the main-process call
// site, which has every known provider key once merged through
// resolveAiSettings/defaultAiSettings. ----

const aiCustomCompatSchema = z
  .object({
    omitTemperature: z.boolean().optional(),
    echoReasoning: z.boolean().optional(),
    vision: z.boolean().optional(),
    useMaxCompletionTokens: z.boolean().optional(),
  })
  .strict()

const aiCustomModelProfileSchema = z
  .object({
    id: z.string().trim().min(1),
    alias: z.string().optional(),
    name: z.string().optional(),
    ...aiCustomCompatSchema.shape,
    maxTokens: z.number().int().positive().optional(),
    contextWindow: z.number().int().positive().optional(),
  })
  .strict()

// Keep IPC fields explicit, then use the canonical normalizer for header
// legality and profile size bounds, just like the other apps' settings gate.
const aiCustomProfileSchema = z
  .object({
    api: z.enum(['openai-compatible', 'openai-responses', 'anthropic', 'gemini']).optional(),
    apiKeyEnv: z.string().optional(),
    headers: z.record(z.string(), z.string()).optional(),
    idleTimeoutMs: z.number().int().positive().optional(),
    compat: aiCustomCompatSchema.optional(),
    bodyExtras: z.record(z.string(), z.unknown()).optional(),
    modelProfiles: z.array(aiCustomModelProfileSchema).optional(),
    probedProfiles: z.array(aiCustomModelProfileSchema).optional(),
  })
  .strict()

const aiProviderConfigSchema = z
  .object({
    apiKey: z.string(),
    model: z.string(),
    baseUrl: z.string().optional(),
    cliPath: z.string().optional(),
    profile: aiCustomProfileSchema.transform(normalizeCustomProfile).optional(),
  })
  .strict()

const aiMediaProviderConfigSchema = z
  .object({
    apiKey: z.string(),
    baseUrl: z.string().optional(),
    imageModel: z.string(),
    analysisModel: z.string(),
  })
  .strict()

const aiCustomEndpointSchema = z
  .object({
    id: z.string().min(1),
    name: z.string(),
    baseUrl: z.string(),
    apiKey: z.string(),
    model: z.string(),
    models: z.array(z.string()).optional(),
    ...aiCustomProfileSchema.shape,
  })
  .strict()
  .transform(({ id, name, baseUrl, apiKey, model, models, ...profile }) => ({
    id,
    name,
    baseUrl,
    apiKey,
    model,
    ...(models !== undefined ? { models } : {}),
    ...normalizeCustomProfile(profile),
  }))

export const aiSettingsInputSchema = z
  .object({
    provider: z.string().min(1),
    providers: z.record(z.string(), aiProviderConfigSchema),
    customEndpoints: z.array(aiCustomEndpointSchema).optional(),
    customEndpoint: z.string().optional(),
    gskToolsEnabled: z.boolean().optional(),
    media: z
      .object({
        imageProvider: z.string().min(1).optional(),
        analysisProvider: z.string().min(1).optional(),
        videoAnalysisProvider: z.string().min(1).optional(),
        // pre-catalog single choice, still accepted on read
        provider: z.string().min(1).optional(),
        providers: z.record(z.string(), aiMediaProviderConfigSchema),
      })
      .strict()
      .optional(),
    search: z
      .object({
        provider: z.string().min(1),
        providers: z.record(
          z.string(),
          // baseUrl: Gen Search only; the URL gate runs in sanitizeAiSettings
          z.object({ apiKey: z.string(), baseUrl: z.string().max(2048).optional() }).strict(),
        ),
      })
      .strict()
      .optional(),
    // bounds are enforced by clampMaxOutputTokens on read; the schema only
    // rejects nonsense (this object is .strict(), so an omitted key here would
    // make the whole settings save fail)
    maxOutputTokens: z.number().int().positive().optional(),
  })
  .strict()

const agentToolResultSchema = z
  .object({
    id: z.string(),
    name: z.string(),
    output: z.string(),
    isError: z.boolean().optional(),
  })
  .strict()

const agentToolCallSchema = z
  .object({
    id: z.string(),
    name: z.string(),
    input: z.record(z.string(), z.unknown()),
    signature: z.string().optional(),
  })
  .strict()

/// Inline vision input on a user turn (image attachments, base64 without data: prefix).
const agentImageSchema = z
  .object({
    base64: z.string().min(1),
    mime: z.string().min(1).max(64),
  })
  .strict()

const agentMessageSchema = z.union([
  z
    .object({
      role: z.literal('user'),
      text: z.string(),
      images: z.array(agentImageSchema).max(20).optional(),
    })
    .strict(),
  z
    .object({
      role: z.literal('assistant'),
      text: z.string(),
      toolCalls: z.array(agentToolCallSchema).optional(),
      // captured model thinking, echoed back for interleaved-thinking models
      reasoning: z.string().optional(),
    })
    .strict(),
  z.object({ role: z.literal('tool'), results: z.array(agentToolResultSchema) }).strict(),
])

const agentToolDefSchema = z
  .object({
    name: z.string(),
    description: z.string(),
    inputSchema: z.record(z.string(), z.unknown()),
  })
  .strict()

const MAX_AI_MESSAGES = 500
const MAX_AI_TOOLS = 50

export const aiChatRequestSchema = z
  .object({
    settings: aiSettingsInputSchema,
    system: z.string(),
    user: z.string(),
  })
  .strict()

export const aiStreamRequestSchema = z
  .object({
    requestId: z.string().min(1),
    sessionId: z.string().uuid().optional(),
    settings: aiSettingsInputSchema,
    system: z.string(),
    messages: z.array(agentMessageSchema).max(MAX_AI_MESSAGES),
    tools: z.array(agentToolDefSchema).max(MAX_AI_TOOLS).optional(),
    maxTokens: z.number().int().positive().optional(),
  })
  .strict()

export type AiSettingsInput = z.infer<typeof aiSettingsInputSchema>
export type AiChatRequestInput = z.infer<typeof aiChatRequestSchema>
export type AiStreamRequestInput = z.infer<typeof aiStreamRequestSchema>

const pdfPageVariantSchema = z
  .object({
    headerTemplate: z.string().min(1).max(MAX_PDF_TEMPLATE_CHARS).optional(),
    footerTemplate: z.string().min(1).max(MAX_PDF_TEMPLATE_CHARS).optional(),
  })
  .strict()

/// A rendered print job: the renderer lays the sheet out as HTML, the main
/// process turns it into a PDF via a hidden window.
export const workbookExportPdfRequestSchema = z
  .object({
    fileName: z.string().min(1).max(255),
    html: z.string().min(1).max(MAX_PRINT_HTML_CHARS),
    landscape: z.boolean(),
    pageSize: z.union([
      z.enum(['A3', 'A4', 'A5', 'Legal', 'Letter', 'Tabloid']),
      /// Custom size in inches.
      z
        .object({
          width: z.number().positive().max(100),
          height: z.number().positive().max(100),
        })
        .strict(),
    ]),
    /// Inches.
    margins: z
      .object({
        top: z.number().min(0).max(3),
        bottom: z.number().min(0).max(3),
        left: z.number().min(0).max(3),
        right: z.number().min(0).max(3),
      })
      .strict(),
    scale: z.number().min(0.1).max(2),
    /// Chromium print header/footer templates (rendered in the margin
    /// boxes; `pageNumber`/`totalPages` spans resolve per page). These are
    /// the odd-page (default) templates.
    headerTemplate: z.string().min(1).max(MAX_PDF_TEMPLATE_CHARS).optional(),
    footerTemplate: z.string().min(1).max(MAX_PDF_TEMPLATE_CHARS).optional(),
    /// Excel's differentFirst / differentOddEven variants. Presence means
    /// the variant is active (an empty object prints page 1 / even pages
    /// with no header or footer); the main process renders them in extra
    /// printToPDF passes and stitches the pages together.
    firstPage: pdfPageVariantSchema.optional(),
    evenPages: pdfPageVariantSchema.optional(),
    /// Headless export mode only (--headless-export): write here instead of
    /// opening the save dialog. Ignored by a normal GUI session.
    outPath: z.string().min(1).max(4096).optional(),
    /// Export only: one of the consecutive parts a job too large for one
    /// request is sent in, each under the html cap. The main process keeps
    /// the parts in order and writes the joined PDF when the last arrives;
    /// the save dialog (or `outPath`) belongs to part 0.
    part: z
      .object({
        id: z.string().min(1).max(64),
        index: z.number().int().min(0),
        count: z.number().int().min(1).max(MAX_PDF_EXPORT_PARTS),
      })
      .strict()
      .refine((part) => part.index < part.count)
      .optional(),
    /// Print only: silent print on this printer ('' = the system default);
    /// absent opens the system print dialog.
    deviceName: z.string().max(255).optional(),
    copies: z.number().int().min(1).max(999).optional(),
    collate: z.boolean().optional(),
    /// Print only: which sides of the sheet carry the job. Absent = the
    /// printer's own default (simplex on most).
    duplex: z.enum(['simplex', 'longEdge', 'shortEdge']).optional(),
  })
  .strict()

export const printerInfoSchema = z
  .object({
    name: z.string().max(255),
    displayName: z.string().max(255),
  })
  .strict()
export type PrinterInfo = z.infer<typeof printerInfoSchema>

export const workbookExportPdfResultSchema = z.union([
  z.object({ canceled: z.literal(true) }).strict(),
  z.object({ canceled: z.literal(false), path: z.string().min(1) }).strict(),
])

export type WorkbookExportPdfRequest = z.infer<typeof workbookExportPdfRequestSchema>
export type WorkbookExportPdfResult = z.infer<typeof workbookExportPdfResultSchema>

/// Print of the same laid-out HTML through the system print dialog. `ok: false`
/// without an error is the user closing the dialog.
export const workbookPrintResultSchema = z.union([
  z.object({ ok: z.literal(true) }).strict(),
  z.object({ ok: z.literal(false), error: z.string().optional() }).strict(),
])
export type WorkbookPrintResult = z.infer<typeof workbookPrintResultSchema>

/// CSV export of the active sheet: the renderer serializes display values,
/// the main process runs the loss warning + save dialog and writes the bytes.
export const workbookExportCsvRequestSchema = z
  .object({
    fileName: z.string().min(1).max(255),
    content: z.string().max(MAX_CSV_EXPORT_CHARS),
    /// The exported sheet carries formulas — CSV keeps their values only, so
    /// the main process offers Save As .xlsx first (Excel's warning flow).
    hasFormulas: z.boolean(),
    /// Set when the workbook has more sheets than the exported one.
    activeSheetName: z.string().max(255).optional(),
    /// Write straight to this path (from the Save As dialog's CSV pick)
    /// instead of opening another save dialog.
    targetPath: z.string().min(1).optional(),
  })
  .strict()

export const workbookExportCsvResultSchema = z.union([
  z
    .object({
      canceled: z.literal(true),
      /// The user chose "Save as .xlsx" in the formula-loss warning; the
      /// renderer routes into the regular Save As flow instead.
      saveAsXlsxInstead: z.boolean().optional(),
    })
    .strict(),
  z.object({ canceled: z.literal(false), path: z.string().min(1) }).strict(),
])

export type WorkbookExportCsvRequest = z.infer<typeof workbookExportCsvRequestSchema>
export type WorkbookExportCsvResult = z.infer<typeof workbookExportCsvResultSchema>

/// AI create_document: a new standalone file written into the default save
/// folder (no dialog) under a unique sanitized name and opened in a new tab.
/// xlsx/csv carry one worksheet's serialized CSV in content (the renderer
/// reads the grid, mirroring the manual CSV export); docx/pdf/md carry
/// AI-authored HTML/Markdown, routed by the shell into the docs-owned
/// creation flow (#960).
export const workbookCreateDocumentRequestSchema = z
  .object({
    type: z.enum(['xlsx', 'csv', 'docx', 'pdf', 'md', 'html']),
    title: z.string().min(1).max(MAX_CREATE_DOCUMENT_TITLE_CHARS),
    content: z.string().min(1).max(MAX_CSV_EXPORT_CHARS),
    /// xlsx only: the worksheet name inside the created workbook (the source
    /// sheet's name, so it already satisfies Excel's naming rules).
    sheetName: z.string().min(1).max(31).optional(),
  })
  .strict()
  .superRefine((request, ctx) => {
    if (
      request.type !== 'xlsx' &&
      request.type !== 'csv' &&
      request.content.length > MAX_CREATE_DOCUMENT_CONTENT_CHARS
    ) {
      ctx.addIssue({
        code: z.ZodIssueCode.custom,
        path: ['content'],
        message: `content must not exceed ${MAX_CREATE_DOCUMENT_CONTENT_CHARS} characters for docx/pdf/md`,
      })
    }
  })

/// Loose result shape (ok: boolean, not a literal union) so the shell can
/// wire the docs-owned creator in directly — its CreateDocumentResult is
/// structurally identical.
export const workbookCreateDocumentResultSchema = z
  .object({
    ok: z.boolean(),
    path: z.string().min(1).optional(),
    error: z.string().optional(),
  })
  .strict()

export type WorkbookCreateDocumentRequest = z.infer<typeof workbookCreateDocumentRequestSchema>
export type WorkbookCreateDocumentResult = z.infer<typeof workbookCreateDocumentResultSchema>

// ---- Chat attachments (local files fed to the agent via tools; same structure
// as apps/docs and apps/slides) ----

/** Image attachment extensions: no text extraction; read as base64 on send and
 * passed to the model as a multimodal image with the user message */
export const ATTACHMENT_IMAGE_EXTS = new Set(['png', 'jpg', 'jpeg', 'gif', 'webp'])

export interface AttachmentMeta {
  /** Absolute local path; the file never leaves the machine */
  path: string
  name: string
  /** Lowercase extension, no dot */
  ext: string
  sizeBytes: number
}

export interface AttachmentAddResult {
  accepted: AttachmentMeta[]
  /** Per-file rejection reason (too large/unsupported type/unreadable) */
  rejected: string[]
}

export interface AttachmentReadResult {
  ok: boolean
  error?: string
  name?: string
  /** Total character count of the extracted text */
  totalChars?: number
  /** The requested chunk */
  text?: string
  offset?: number
}

/** Raw bytes of an image attachment (multimodal input) */
export interface AttachmentImageResult {
  ok: boolean
  /** raw base64 (no data: prefix) */
  base64?: string
  mime?: string
  error?: string
}

export type UiTheme = 'light' | 'dark' | 'system'

/**
 * Document page theme preference (genoffice#1811): what the editors' canvas/paper does
 * relative to the UI theme. 'follow' keeps the previous single-theme behavior.
 */
export type DocTheme = 'follow' | 'light' | 'dark'

/** shell-wide AutoSave default; updatedAt is 0 until the user has ever set it */
export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}

/** Autosave-recovery prompt raised by main during workbook open (strings pre-localized). */
export interface RecoveryPromptPayload {
  title: string
  body: string
  restoreLabel: string
  discardLabel: string
  /** base name of the workbook being opened */
  fileName: string
  /** mtime of the recovery copy (epoch ms) — when the unsaved work was last autosaved */
  savedAtMs: number
}

/** MCP visible-grid bridge message (shell → renderer, correlated by requestId). */
export interface McpCommandMessage {
  requestId: string
  command: 'apply_ops' | 'read_sheet' | 'save_sheet'
  payload: unknown
}

/** MCP visible-grid bridge reply (renderer → shell). */
export interface McpCommandResult {
  requestId: string
  ok: boolean
  result?: unknown
  error?: string
}

export interface DesktopApi {
  /** open any shell-routed document path (an AI answer's filenav citation) */
  openSourcePath(path: string, opts?: { page?: number }): Promise<void>
  /** current UI language (persisted by the shell in app-settings.json) */
  getLanguage(): Promise<'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar'>
  /** BCP 47 tag of the OS region, whose decimal and group separators the grid follows */
  getNumberLocale?(): Promise<string>
  /** a headless export keeps canonical dates and currency whatever the UI language */
  isHeadlessExport?(): Promise<boolean>
  /** language switched from the shell home page */
  onLanguageChanged(
    handler: (
      lang: 'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar',
    ) => void,
  ): () => void
  /** current UI theme preference (persisted by the shell in app-settings.json) */
  getTheme(): Promise<UiTheme>
  /** theme switched from the shell home page */
  onThemeChanged(handler: (theme: UiTheme) => void): () => void
  /** app-wide measurement unit (Settings ▸ General), a MeasurementUnitState from the shell */
  getMeasurementUnit?(): Promise<unknown>
  onMeasurementUnitChanged?(handler: (state: unknown) => void): () => void
  /** current document page theme preference (genoffice#1811, persisted by the shell in app-settings.json) */
  getDocumentTheme(): Promise<DocTheme>
  /** document page theme switched from the shell home page */
  onDocumentThemeChanged(handler: (theme: DocTheme) => void): () => void
  /** shell-wide AutoSave default (see useAutoSavePref) */
  getAutoSaveDefault(): Promise<AutoSaveDefault>
  /** the ceiling a delimited import may reach, in MB (the user's setting) */
  getCsvImportLimit(): Promise<number>
  onAutoSaveDefaultChanged(handler: (value: AutoSaveDefault) => void): () => void
  /** AI panel text size + chat-input spellcheck (Settings → General in the shell) */
  getAiPanelPrefs(): Promise<AiPanelPrefs>
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  onAiPanelPrefsChanged(handler: (prefs: AiPanelPrefs) => void): () => void
  /**
   * the user pressed the shell chrome (tab strip) or started dragging the
   * window — no DOM event or blur reaches this view, so the shell relays the
   * press for dismissing open popovers
   */
  onChromePressed(handler: () => void): () => void
  selectWorkbook(): Promise<WorkbookFile | { passwordRequired: true; path: string } | null>
  /** How far a delimited import is: 'read' parses the text, 'write' builds the
   *  workbook. The fraction is 0..1 within the phase. `null` means the import
   *  is over — the bar belongs to one import and must not outlive it. */
  onImportProgress?: (
    listener: (
      progress: { readonly phase: 'read' | 'write'; readonly fraction: number } | null,
    ) => void,
  ) => (() => void) | undefined
  /** Stop the delimited import that is running for this tab */
  cancelImport?: () => Promise<void>
  openEncryptedWorkbook(
    path: string,
    password: string,
  ): Promise<WorkbookFile | EncryptedOpenProblem | null>
  updateWorkbookPassword(
    sessionId: string,
    newPassword: string,
  ): Promise<
    { sha256: string; fileBytes: number; passwordProtected: true } | { failure: 'changed-on-disk' }
  >
  /** multi-select xlsx picker; each file opens a secondary sidecar session for merge reads */
  selectWorkbooksForMerge(): Promise<WorkbookFile[] | null>
  /** open explicit spreadsheet paths (chat attachments) as merge-source sessions */
  openWorkbooksForMerge(paths: string[]): Promise<WorkbookFile[] | null>
  /// Re-open a known path through the normal open path (the pipeline
  /// selectWorkbook runs) to adopt a live session after a sidecar crash.
  /// Not the merge-source open: a recovered workbook is a normal session, and
  /// a csv/xls is imported as the workbook itself, not as a merge input.
  reopenWorkbook(path: string): Promise<WorkbookFile | null>
  /// The sidecar process died: every session id this renderer holds is gone.
  /// A positive crash signal — the main process raises it only for an actual
  /// process death, never for a session it closed or swapped on purpose.
  onSidecarCrashed(callback: () => void): () => void
  readWorkbookRange(request: WorkbookRangeRequest): Promise<WorkbookRangeResult>
  readWorkbookFormulas(request: WorkbookFormulaCellsRequest): Promise<WorkbookFormulaCellsResult>
  filterWorkbookRows(request: WorkbookFilterRequest): Promise<WorkbookFilterResult>
  findWorkbookCells(request: WorkbookFindCellsRequest): Promise<WorkbookFindCellsResult>
  /** The workbook's refreshable data connections (web queries for now). */
  listWorkbookConnections(request: WorkbookConnectionsRequest): Promise<WorkbookConnectionsResult>
  /** Fetch a web query's table: main resolves its URL from the workbook part. */
  refreshWorkbookConnection(request: WorkbookRefreshRequest): Promise<WorkbookRefreshResult>
  readWorkbookRowOutline(request: WorkbookFormulaCellsRequest): Promise<WorkbookRowOutlineResult>
  recalcWorkbook(request: WorkbookRecalcRequest): Promise<WorkbookRecalcResult>
  listExternalLinks(request: ExternalLinksRequest): Promise<ExternalLinksResult>
  updateExternalLinks(request: ExternalLinksRequest): Promise<ExternalLinksUpdateResult>
  /// The formula cells referencing each [n] link, with the value a break
  /// would freeze them at — the file-level scan, not the model's view.
  readExternalLinkUsage(request: ExternalLinksRequest): Promise<ExternalLinkUsageResult>
  /// A single-workbook file picker for "Change Source" (a link's new source).
  selectExternalLinkSource(): Promise<string | null>
  /// Other open workbook tabs (the cross-workbook range picker's book list).
  listWorkbookTabs(): Promise<{ tabs: WorkbookTab[] }>
  /// Arms a cross-workbook pick from this tab; other sheets' grids become
  /// the pick target until a selection or a cancel.
  armWorkbookPick(wcId: number): Promise<{ pickId: string }>
  sendWorkbookPickSelection(selection: WorkbookPickSelection): Promise<void>
  cancelWorkbookPick(pickId: string): Promise<void>
  onWorkbookPickArmed(listener: (payload: { pickId: string }) => void): () => void
  onWorkbookPickSelected(listener: (selection: WorkbookPickSelection) => void): () => void
  onWorkbookPickCancelled(listener: (payload: { pickId: string }) => void): () => void
  revealLinkSource(request: ExternalLinkRevealRequest): void
  readWorkbookMedia(request: WorkbookMediaRequest): Promise<WorkbookMediaResult>
  openEmbeddedObject(request: WorkbookOpenObjectRequest): Promise<WorkbookOpenObjectResult>
  readPivotDefinition(request: WorkbookPivotRequest): Promise<WorkbookPivotDefinition>
  /// Slicer controls the file carries; read once per open so the session can
  /// restore the panels (and re-save them update-in-place). Timelines are not
  /// read or restored: they stay session-only for now.
  readSlicerState(request: WorkbookSlicerStateRequest): Promise<WorkbookSlicerState>
  /**
   * The cells the reader withheld from the model, read once per open. An
   * unreadable part is reported as such rather than as "nothing withheld" —
   * see `workbookRedactionsResultSchema`.
   */
  readWorkbookRedactions(request: WorkbookRedactionsRequest): Promise<WorkbookRedactionsResult>
  /** Data › Queries & Connections: the workbook's connections and where each loads (read-only) */
  readWorkbookQueries(request: WorkbookQueriesRequest): Promise<WorkbookQueriesResult>
  readLocalImage(request: LocalImageRequest): Promise<LocalImageResult>
  captureScreenSources(): Promise<ScreenSourcesResult>
  /// null when the source vanished between listing and capture.
  captureScreenSource(request: ScreenCaptureRequest): Promise<ScreenCaptureResult | null>
  saveWorkbookEdits(request: WorkbookSaveRequest): Promise<WorkbookSaveResult>
  /// Chunked upload of a large save's cell edits (above MAX_SAVE_EDITS):
  /// begin a transfer, send ordered slices, then reference the transfer via
  /// editsTransferId in the following save/recovery request.
  beginSaveEditsTransfer(request: WorkbookSaveEditsBegin): Promise<void>
  sendSaveEditsChunk(request: WorkbookSaveEditsChunk): Promise<void>
  /// Frees an unconsumed transfer after a failed upload or save; silent no-op
  /// if the transfer was already consumed or expired.
  abortSaveEditsTransfer(request: WorkbookSaveEditsAbort): Promise<void>
  /// Crash-recovery copy of the pending edits, written under userData.
  /// Best-effort: never prompts, never touches the opened file.
  writeWorkbookRecovery(request: WorkbookSaveRequest): Promise<{ ok: boolean }>
  /// Rename a still-untitled workbook after AI-generated content (no-op unless
  /// the file still carries the shell's auto-created untitled name).
  autoRenameWorkbook(
    sessionId: string,
    baseName: string,
  ): Promise<{ renamed: boolean; name?: string }>
  exportPdf(request: WorkbookExportPdfRequest): Promise<WorkbookExportPdfResult>
  printWorkbook(request: WorkbookExportPdfRequest): Promise<WorkbookPrintResult>
  listPrinters(): Promise<PrinterInfo[]>
  exportCsv(request: WorkbookExportCsvRequest): Promise<WorkbookExportCsvResult>
  /// First Save of a CSV session: native "keep this format?" dialog.
  confirmCsvSave(): Promise<'csv' | 'xlsx' | 'cancel'>
  /// AI create_document: write a new standalone file into the default save
  /// folder (no dialog) and open it in a new tab.
  createDocument(request: WorkbookCreateDocumentRequest): Promise<WorkbookCreateDocumentResult>
  closeWorkbook(sessionId: string): Promise<void>
  openExternal(url: string): Promise<void>
  /// Application-menu File commands (Open/Save/Save As); returns unsubscribe.
  onMenuAction(callback: (action: MenuAction) => void): () => void
  /// The open workbook was renamed on disk (renamed in the shell Home list);
  /// emits the new file name.
  onWorkbookRenamed(callback: (newName: string) => void): () => void
  /// Mirrors the pending-edit badge to the main process for the close guard.
  notifyPendingEdits(count: number): void
  /// Main asks the renderer to save before closing; reply via reportCloseSaveResult.
  onCloseSaveRequest(callback: () => void): () => void
  reportCloseSaveResult(ok: boolean): void
  /// Main found a newer autosaved recovery copy while opening a workbook; the
  /// renderer shows the styled restore prompt and replies via replyRecoveryPrompt.
  /// Strings arrive pre-localized from the main process.
  onRecoveryPrompt(callback: (prompt: RecoveryPromptPayload) => void): () => void
  replyRecoveryPrompt(restore: boolean): void
  /// Returns true once when this tab was opened via "New Spreadsheet" from the
  /// shell home.
  consumeNewBlankWorkbook(): Promise<boolean>
  /// MCP visible-grid bridge (see renderer/mcp-bridge.ts): the shell pushes one
  /// command at a time; the renderer executes it and reports the correlated
  /// result. onMcpCommand returns unsubscribe.
  onMcpCommand(callback: (message: McpCommandMessage) => void): () => void
  reportMcpResult(result: McpCommandResult): void
  signalMcpReady(): void
  /// Is a shell-queued workbook path still waiting to be opened? (The shell's
  /// 'open' nudge loop can time out on slow cold starts; the renderer pulls.)
  hasQueuedWorkbook(): Promise<boolean>
  /// Headless export mode (--headless-export): the PDF path this hidden
  /// renderer must export to; null in a normal session.
  consumeHeadlessExport(): Promise<string | null>
  /// Headless export mode: report the export outcome so the main process can quit.
  headlessExportDone(result: { ok: boolean; error?: string }): void
  /// Author name for threaded comments (Settings → General, falling back to the OS account).
  getUserDisplayName(): Promise<string>
  onUserDisplayNameChanged(handler: (name: string) => void): () => void
  getAiSettings(): Promise<AiSettings>
  setAiSettings(settings: AiSettings): Promise<void>
  /// ai-settings.json was rewritten by any renderer; re-read it
  onAiSettingsChanged(handler: () => void): () => void
  /// shell only: switch to Home and open Settings › AI Model (rejects in standalone)
  openAiModelSettings(): Promise<void>
  /// shell only: switch to Home and open Settings › Integrations (the skills list)
  openSkillsSettings(): Promise<void>
  /// the skills installed into GenOffice's own folder
  skillsList(): Promise<UserSkillEntry[]>
  /// one installed skill's body, by name; the main process resolves the path
  skillText(name: string): Promise<string>
  aiChat(request: AiChatRequest): Promise<AiChatResponse>
  /// start a streaming AI call; deltas arrive via onAiStream with the same requestId
  aiStream(request: AiStreamRequest): Promise<void>
  aiStreamCancel(requestId: string): Promise<void>
  /// Genspark account status (gsk login state); withEmail also returns the email
  /// (needs a network request, slower)
  aiGskStatus(withEmail?: boolean): Promise<GenSparkAccountStatus>
  /// Opens the browser to sign in to Genspark (fire-and-forget; aiGskStatus
  /// becomes signed-in on completion)
  aiGskLogin(): Promise<void>
  /// A browser-approved Genspark login landed (whichever surface started it)
  onGskLoginLanded(handler: () => void): () => void
  /// Web search (main-process Serper/DuckDuckGo, shared with docs/slides)
  webSearch(query: string, maxResults?: number): Promise<WebSearchResult>
  /// Image search (same shared main-process channel as docs/slides)
  imageSearch(query: string, maxResults?: number): Promise<ImageSearchResponse>
  /// AI image generation via the Genspark account (sheets-owned channel)
  generateImage(op: { prompt: string; aspectRatio?: string }): Promise<GenerateImageResult>
  /// Downloads an image URL in the main process (SSRF-guarded); null on failure
  fetchImage(url: string): Promise<{ base64: string; mime: string } | null>
  onAiStream(handler: (chunk: AiStreamChunk) => void): () => void
  /// Chat attachments: multi-select file dialog (returns null on cancel)
  pickAttachments(): Promise<AttachmentAddResult | null>
  /// Validates dropped paths and returns attachment metadata
  addAttachmentPaths(paths: string[]): Promise<AttachmentAddResult>
  /// Persists a clipboard-pasted image (no local path) to a temp file and adds it
  /// as an attachment
  addPastedImage(data: ArrayBuffer, ext: string): Promise<AttachmentAddResult>
  /// Appends the copied range's EMF rendering to the Windows clipboard, so
  /// CAD paste dialogs offer it as a picture. A no-op off Windows and a
  /// silent failure without the helper: the EMF is an extra clipboard format,
  /// never a required one.
  appendCopyEmf(request: CopyEmfRequest): Promise<{ ok: boolean }>
  /** Whether the copy EMF helper can run here; false everywhere but Windows
   *  with the sidecar present, so the renderer skips building the payload. */
  isCopyEmfAvailable(): Promise<boolean>
  /// Reads one chunk of an attachment's extracted text
  readAttachment(path: string, offset: number, maxChars: number): Promise<AttachmentReadResult>
  /// Reads an image attachment as base64 for multimodal input (≤5MB)
  readAttachmentImage(path: string): Promise<AttachmentImageResult>
  /// Absolute path of a File dropped onto the window (Electron webUtils)
  getPathForFile(file: File): string
}

export type MenuAction =
  | 'open'
  | 'save'
  | 'save-as'
  | 'name-with-ai'
  | 'print'
  | 'export-pdf'
  | 'export-csv'
  | 'undo'
  | 'redo'
  | 'select-all'

export interface WebSearchResult {
  results: Array<{ title: string; url: string; snippet: string }>
  answer?: string
  method: string
  /** failure reason when method === 'error' */
  error?: string
}

export interface ImageSearchResponse {
  images: Array<{
    title: string
    imageUrl: string
    sourceUrl: string
    source: string
    width?: number
    height?: number
  }>
  method: string
  /** failure reason when method === 'error' */
  error?: string
}

export interface GenerateImageResult {
  url?: string
  error?: string
}

/// A workbook's data connections that can be refreshed: a web query fills a
/// range on a sheet, and its URL lives in the workbook's connection part.
/// Text queries are not listed yet: a local path cannot go through the SSRF
/// gate, so refreshing one would only fail (genoffice#2363 review).
export const workbookConnectionSchema = z
  .object({
    id: z.string(),
    name: z.string(),
    /** only web queries are refreshable for now */
    kind: z.literal('web'),
    /** the URL the query reads */
    source: z.string(),
    /** the sheet the query's rows land on */
    sheetName: z.string(),
    /** the A1 range the query fills, header row included */
    range: z.string(),
    /** rows at the top of the range that are the query's header (0 or 1) */
    headerRows: z.number().int().min(0),
    /** trailing rows that hold a ListObject's totals row, left untouched */
    totalsRows: z.number().int().min(0),
    /** true when the rows live in a ListObject, whose column names pin the header cells */
    hasTable: z.boolean(),
  })
  .strict()

export const workbookConnectionsRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
  })
  .strict()

export const workbookConnectionsResultSchema = z
  .object({
    connections: z.array(workbookConnectionSchema),
  })
  .strict()

export const workbookRefreshRequestSchema = z
  .object({
    sessionId: z.string().uuid(),
    /** the connection list's id; main resolves the URL from the workbook */
    connectionId: z.string().min(1).max(200),
  })
  .strict()

export const workbookRefreshResultSchema = z
  .object({
    headers: z.array(z.string()),
    rows: z.array(z.array(z.string())),
  })
  .strict()

export type WorkbookConnection = z.infer<typeof workbookConnectionSchema>
export type WorkbookConnectionsRequest = z.infer<typeof workbookConnectionsRequestSchema>
export type WorkbookConnectionsResult = z.infer<typeof workbookConnectionsResultSchema>
export type WorkbookRefreshRequest = z.infer<typeof workbookRefreshRequestSchema>
export type WorkbookRefreshResult = z.infer<typeof workbookRefreshResultSchema>

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}
