//! Serialized protocol types: the workbook / sheet metadata, cell, range,
//! print, protection and conditional-formatting records the sidecar writes
//! to the JSON wire. Field names are the camelCase protocol contract.

use super::*;

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookMetadata {
    pub session_id: String,
    pub name: String,
    pub entry_count: usize,
    pub sheets: Vec<SheetMetadata>,
    /// workbookView/@activeTab (sheet index in workbook order); 0 when absent.
    pub active_tab: usize,
    pub styles: Vec<CellStyle>,
    pub dxf_styles: Vec<CellStyle>,
    pub visuals: Vec<VisualObject>,
    pub defined_names: Vec<DefinedName>,
    /// Theme palette as `#RRGGBB` in theme index order; None without a theme.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub theme_colors: Option<Vec<String>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub theme_fonts: Option<ThemeFonts>,
    /// Literal cached <name val> of the Normal (cellXfs[0]) font, before any
    /// theme-scheme substitution; the renderer derives column-width MDW from
    /// it the way Excel does.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub normal_font_name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub workbook_protection: Option<WorkbookProtectionInfo>,
    /// workbookPr/@date1904: serial dates count from 1904-01-01.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub date1904: bool,
    /// System short-date pattern applied to builtin numFmtIds 14/22, echoed
    /// so the renderer's own short-date affordances match.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub short_date_format: Option<String>,
}

#[derive(Clone, Copy, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookProtectionInfo {
    pub lock_structure: bool,
    /// workbookPassword= (legacy) or workbookHashValue= (modern) present.
    pub has_password: bool,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DefinedName {
    pub name: String,
    pub formula: String,
    /// localSheetId attribute: position in workbook sheet order.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sheet_index: Option<usize>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetMetadata {
    pub id: String,
    pub name: String,
    pub row_count: usize,
    pub column_count: usize,
    /// Uncompressed worksheet XML size. The host uses this to avoid
    /// background recovery saves whose string-based patch path would require
    /// several copies of a very large entry in the Electron main process.
    pub source_xml_bytes: u64,
    /// Cells with a value, formula or style — the full-load budget the host
    /// gates on (row_count x column_count is only the bounding box). Absent
    /// once the workbook's STORED_CELL_COUNT_BUDGET is spent.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stored_cell_count: Option<usize>,
    /// Stored cells with a value or formula — what sorting and filtering
    /// need resident; style-only blanks are the remainder.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value_cell_count: Option<usize>,
    /// Rows and columns spanned by the value cells (1-based extents).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value_row_count: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value_column_count: Option<usize>,
    pub column_widths: Vec<ColumnWidth>,
    pub default_row_height: Option<f64>,
    /// sheetFormatPr/@customHeight: the default row height is user-fixed, so
    /// Excel keeps wrap rows without their own ht at the default (clipped)
    /// instead of auto-fitting them on open.
    pub default_row_height_fixed: bool,
    pub default_column_width: Option<f64>,
    /// sheetFormatPr/@baseColWidth — Excel derives its built-in default
    /// column width from this (default 8) when defaultColWidth is absent.
    pub base_column_width: Option<f64>,
    pub freeze: Option<FreezePane>,
    pub hidden: bool,
    /// state="veryHidden": hidden too, but Excel only unhides it via VBA.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub very_hidden: bool,
    pub tab_color: Option<String>,
    pub show_grid_lines: bool,
    /// sheetView/@showFormulas: the sheet opens in formula view (#188).
    pub show_formulas: bool,
    /// sheetView/@showRowColHeaders: row/column heading strips.
    pub show_row_col_headers: bool,
    /// sheetView/@rightToLeft: the grid is mirrored (column A at the right).
    pub right_to_left: bool,
    /// Saved normal-view zoom percent (10-400); omitted at the 100% default.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub zoom_scale: Option<u16>,
    /// Where the sheet was left when it was saved; omitted when the file says nothing.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub view_position: Option<SheetViewPosition>,
    /// sheetFormatPr/@outlineLevelRow|Col: the outline gutter sizes itself
    /// from these before any row streams in.
    #[serde(skip_serializing_if = "is_zero_u8")]
    pub outline_level_row: u8,
    #[serde(skip_serializing_if = "is_zero_u8")]
    pub outline_level_col: u8,
    /// sheetPr/outlinePr summaryBelow / summaryRight; omitted at the default (true).
    #[serde(skip_serializing_if = "Clone::clone")]
    pub outline_summary_below: bool,
    #[serde(skip_serializing_if = "Clone::clone")]
    pub outline_summary_right: bool,
    pub tables: Vec<TableInfo>,
    pub comments: Vec<CommentInfo>,
    /// PivotTable output areas — protected from edits by the renderer.
    pub pivot_ranges: Vec<MergedRange>,
    /// One entry per pivot table part: enough for the host to read and
    /// parse the definition on demand.
    pub pivot_tables: Vec<PivotTableInfo>,
    /// x14 sparkline groups from the worksheet extLst.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub sparklines: Vec<SparklineGroupInfo>,
    /// Saved `_xlnm.Print_Area` formula for this sheet (workbook.xml).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub print_area: Option<String>,
    /// Saved `_xlnm.Print_Titles` formula for this sheet.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub print_titles: Option<String>,
    /// Any localSheetId-scoped definedName targets this sheet (including
    /// hidden and _xlnm.* built-ins): the save refuses to clone such a
    /// sheet, so the host gates duplication up front on the same predicate.
    pub has_scoped_defined_names: bool,
    /// In-cell rich-value pictures ("place picture in cell").
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub cell_images: Vec<CellImageInfo>,
    /// The streaming index supplies the tail metadata for this sheet.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub progressive: bool,
    /// Only authoritative at open when progressive is false.
    pub protection: SheetProtectionMetadata,
}

#[derive(Clone, Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetProtectionMetadata {
    pub sheet_protection: Option<SheetProtectionInfo>,
    pub protected_ranges: Vec<ProtectedRangeInfo>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellImageInfo {
    /// `CellPictures::id`: names the picture, not the cell, and is what the
    /// read_media command looks up, like a visual id.
    pub id: String,
    pub row: usize,
    pub column: usize,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SparklineGroupInfo {
    #[serde(rename = "type")]
    pub kind: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub negative_color: Option<String>,
    pub cells: Vec<SparklineCellInfo>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SparklineCellInfo {
    pub cell: String,
    pub source_ref: String,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PivotTableInfo {
    pub path: String,
    pub cache_path: Option<String>,
    pub output_ref: String,
    /// Render-time pivot style bands (Excel keeps pivot styling out of cell
    /// xfs entirely), resolved from pivotTableStyleInfo by
    /// `pivot_style_palette`. Each band carries fill / font color / bold;
    /// absent = inherit the band below it (precedence, lowest first:
    /// wholeTable, row/column stripes, firstColumn, subheading, subtotal,
    /// header, totalRow).
    #[serde(flatten)]
    pub palette: PivotStylePalette,
    /// pivotTableStyleInfo carries a style name: band rows stay bold even
    /// when the resolved palette has no fills (Light 1-7, stripes off).
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub styled: bool,
    /// location/@firstDataRow — rows above it inside the output ref are
    /// header rows.
    #[serde(skip_serializing_if = "is_zero")]
    pub first_data_row: usize,
    /// location/@firstDataCol — columns left of it are the row-label
    /// columns (Excel's "Row Headers" band). Always serialized: 0 (no row
    /// fields) must not fall back to the renderer's default of 1.
    pub first_data_col: usize,
    /// Always serialized: false must reach the renderer (a missing field
    /// falls back to Excel's default of true).
    pub row_grand_totals: bool,
    /// Row band per output row from firstDataRow down (see
    /// `visuals::PivotPartInfo::row_kinds`).
    #[serde(skip_serializing_if = "String::is_empty")]
    pub row_kinds: String,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ColumnWidth {
    pub start_column: usize,
    pub end_column: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,
    pub hidden: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub outline_level: Option<u8>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub collapsed: bool,
    /// <col style=>: the default xf for cells in this span that carry no own style.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style_index: Option<usize>,
}

/// A1 references of the first sheetView, as the file has them.
#[derive(Clone, Debug, Default, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetViewPosition {
    /// Top-left cell of the area that scrolls: the frozen pane's own when panes are frozen.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub top_left_cell: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub active_cell: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sqref: Option<String>,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub tab_selected: bool,
}

#[derive(Clone, Copy, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FreezePane {
    pub frozen_columns: usize,
    pub frozen_rows: usize,
}

#[derive(Clone, Copy, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RowProperty {
    pub row: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub height: Option<f64>,
    /// customHeight="1": the user fixed this height; without it ht is just
    /// Excel's last auto-fit result and the row should keep auto-sizing.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub custom_height: bool,
    pub hidden: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub outline_level: Option<u8>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub collapsed: bool,
    /// <row s= customFormat="1">: the default xf for cells in this row that
    /// carry no own style. Rows beat columns, cells beat rows (OOXML order).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style_index: Option<usize>,
}

#[derive(Clone, Copy, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct MergedRange {
    pub start_row: usize,
    pub start_column: usize,
    pub end_row: usize,
    pub end_column: usize,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TableInfo {
    pub range: MergedRange,
    pub header_row_count: usize,
    pub show_row_stripes: bool,
    pub show_column_stripes: bool,
    /// The table's autoFilter carries live criteria: Excel then re-ranks row
    /// stripes by visible order instead of physical row parity.
    #[serde(skip_serializing_if = "is_false")]
    pub filter_active: bool,
    /// The autoFilter's live per-column criteria (same shape as the sheet
    /// level's auto_filter_columns); colId is table-relative per OOXML.
    /// Color/icon/dynamic/top10-only columns stay criteria-less.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub filter_columns: Vec<FilterColumnCriteria>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub columns: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style_name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header_fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header_font_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stripe_fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub second_row_stripe_fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub column_stripe_fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub second_column_stripe_fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub whole_table_fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_column_fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub last_column_fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub total_row_fill: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub total_row_font_color: Option<String>,
    /// Rule Excel draws across the top of the totals band (thin/medium/double).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub total_row_border_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub total_row_border_style: Option<String>,
    /// Data-band text color (Dark families paint white on the solid body).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub body_font_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_header_cell_font_color: Option<String>,
    /// table/@totalsRowCount — rows at the bottom styled as the totals band.
    #[serde(skip_serializing_if = "is_zero")]
    pub totals_row_count: usize,
    /// Style frame color (outline + header rule) for border-drawn families.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub border_color: Option<String>,
    /// wholeTable borders (custom-style dxfs and the gridded builtin Light
    /// 15-21 block): outline + inner grid + header rule.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub whole_table_border_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub whole_table_border_style: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inner_horizontal_border_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inner_horizontal_border_style: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inner_vertical_border_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inner_vertical_border_style: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header_bottom_border_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub header_bottom_border_style: Option<String>,
}

pub(crate) fn is_zero_u8(value: &u8) -> bool {
    *value == 0
}

pub(crate) fn is_zero(value: &usize) -> bool {
    *value == 0
}

pub(crate) fn is_false(value: &bool) -> bool {
    !*value
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentInfo {
    pub row: usize,
    pub column: usize,
    pub author: String,
    pub text: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub thread: Option<ThreadInfo>,
    /// The picture the note's shape is showing, when it has one.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub image: Option<CommentImageInfo>,
}

/// A note's picture, fetched through the `read_media` command rather than
/// carried inline: the bytes of a photograph do not belong in the metadata a
/// workbook hands back for every sheet it has.
#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommentImageInfo {
    /// Media lookup key for the read_media command.
    pub id: String,
    #[serde(skip_serializing)]
    pub media_path: String,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ThreadReplyInfo {
    pub id: String,
    pub person_id: String,
    pub author: String,
    pub d_t: String,
    pub text: String,
}

/// A threaded (modern) comment's identity, replies and resolved flag; the
/// root text is the comment's `text` when `replies` is empty, otherwise the
/// `text` is the display body and the root text lives here.
#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ThreadInfo {
    pub id: String,
    pub person_id: String,
    pub author: String,
    pub d_t: String,
    pub done: bool,
    pub text: String,
    pub replies: Vec<ThreadReplyInfo>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DataValidationRule {
    pub ranges: Vec<MergedRange>,
    pub rule_type: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub operator: Option<String>,
    pub formulas: Vec<String>,
    pub allow_blank: bool,
    /// Raw OOXML flag: "1" SUPPRESSES the in-cell dropdown (inverted name).
    pub suppress_dropdown: bool,
    pub show_input_message: bool,
    pub show_error_message: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub error_style: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub error_title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub error: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub prompt_title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub prompt: Option<String>,
}

#[derive(Clone, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellRange {
    pub start_row: usize,
    pub end_row: usize,
    pub start_column: usize,
    pub end_column: usize,
}

impl CellRange {
    pub(crate) fn validate(
        &self,
        sheet: &SheetMetadata,
        sparse_rows: Option<&[usize]>,
    ) -> Result<(), SidecarError> {
        if self.start_row > self.end_row || self.start_column > self.end_column {
            return Err(SidecarError::InvalidRequest(
                "Range boundaries are reversed.".into(),
            ));
        }
        if self.end_row >= sheet.row_count || self.end_column >= sheet.column_count {
            return Err(SidecarError::InvalidRequest(
                "Range is outside the worksheet.".into(),
            ));
        }
        if sparse_rows.is_some_and(|rows| {
            rows.is_empty()
                || rows.len() > 512
                || rows[0] < self.start_row
                || rows[rows.len() - 1] > self.end_row
                || rows.windows(2).any(|pair| pair[0] >= pair[1])
        }) {
            return Err(SidecarError::InvalidRequest(
                "Invalid sparse row selection.".into(),
            ));
        }
        let row_count = sparse_rows.map_or(self.end_row - self.start_row + 1, <[usize]>::len);
        let column_count = self.end_column - self.start_column + 1;
        if row_count.saturating_mul(column_count) > MAX_RANGE_CELLS {
            return Err(SidecarError::InvalidRequest(format!(
                "Range exceeds the {MAX_RANGE_CELLS} cell response limit."
            )));
        }
        Ok(())
    }
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(untagged)]
pub enum CellValue {
    String(String),
    Number(f64),
    Boolean(bool),
}

#[derive(Clone, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CellRecord {
    pub row: usize,
    pub column: usize,
    pub value: Option<CellValue>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formula: Option<String>,
    /// `<f t="array" ref>`: the legacy CSE range this master formula fills.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub array_ref: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style_index: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub rich: Option<Vec<RichRun>>,
    /// The picture placed in this cell (`CellPictures::id`).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub picture: Option<String>,
}

#[derive(Clone, Debug, Default, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RichRun {
    pub text: String,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    /// rPr <u val> beyond single ("double" et al.); absent for single.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub underline_style: Option<String>,
    pub strikethrough: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub size: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub family: Option<String>,
    /// "subscript" | "superscript" (rPr <vertAlign val>).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub vert_align: Option<String>,
}

#[derive(Clone, Debug, Deserialize, Serialize)]
pub struct SharedString {
    pub(crate) text: String,
    pub(crate) runs: Option<Vec<RichRun>>,
}

#[derive(Clone, Copy, Debug, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum RangeReadMode {
    #[default]
    Wait,
    Viewport,
    Status,
}

#[derive(Clone, Copy, Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct IndexedCellCounts {
    pub stored_cell_count: usize,
    pub value_cell_count: usize,
    pub value_row_count: usize,
    pub value_column_count: usize,
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RangeResult {
    pub cells: Vec<CellRecord>,
    pub rows: Vec<RowProperty>,
    pub merges: Vec<MergedRange>,
    pub hyperlinks: Vec<HyperlinkRecord>,
    /// Sheet-wide rules, populated once the worksheet metadata is ready.
    pub conditional_rules: Vec<ConditionalRule>,
    /// Also sheet-wide, available with the metadata.
    pub auto_filter: Option<MergedRange>,
    /// The autoFilter's live per-column criteria (filterColumn children);
    /// empty when the filter has no criteria.
    pub auto_filter_columns: Vec<FilterColumnCriteria>,
    pub data_validations: Vec<DataValidationRule>,
    pub sheet_protection: Option<SheetProtectionInfo>,
    /// Manual page breaks (0-based index of the row/column after the break).
    pub row_breaks: Vec<usize>,
    pub col_breaks: Vec<usize>,
    /// protectedRanges entries, available with the metadata.
    pub protected_ranges: Vec<ProtectedRangeInfo>,
    /// Deferred file sparklines, published with the rest of the sheet tail.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sparklines: Option<Vec<SparklineGroupInfo>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cell_counts: Option<IndexedCellCounts>,
    /// Present on preload-plan reads, with ranges available at EOF.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub preload_ranges: Option<Vec<CellRange>>,
    /// Saved print settings, None when the sheet declares none.
    pub page_setup: Option<PagePrintInfo>,
    pub indexed_through_row: Option<usize>,
    pub indexing_complete: bool,
    /// Protection, merges, filters and other sheet-wide metadata are known.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub metadata_ready: bool,
    /// Early scan failed; the full index can still supply the metadata.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub metadata_scan_failed: bool,
}

/// One `<filterColumn>` of a worksheet autoFilter: checked values
/// (`<filters>`), the blank flag, or comparison criteria
/// (`<customFilters>`). Color/icon/dynamic/top10 criteria have no renderer
/// mapping and their column is omitted.
#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FilterColumnCriteria {
    /// 0-based offset from the filter range's first column, per OOXML.
    pub col_id: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub values: Option<Vec<String>>,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub blank: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub customs: Option<CustomFilterCriteria>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CustomFilterCriteria {
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub and: bool,
    pub filters: Vec<CustomFilterItem>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CustomFilterItem {
    pub val: String,
    /// OOXML comparison token; absent means "equal".
    #[serde(skip_serializing_if = "Option::is_none")]
    pub operator: Option<String>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetProtectionInfo {
    pub protected: bool,
    /// password= (legacy) or algorithmName/hashValue (modern) present.
    pub has_password: bool,
    pub allow: SheetProtectionAllow,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub password: Option<SheetPasswordHash>,
}

/// What stays available while the sheet is protected (Excel's dialog list).
#[derive(Clone, Copy, Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetProtectionAllow {
    pub select_locked_cells: bool,
    pub select_unlocked_cells: bool,
    pub format_cells: bool,
    pub format_columns: bool,
    pub format_rows: bool,
    pub insert_columns: bool,
    pub insert_rows: bool,
    pub insert_hyperlinks: bool,
    pub delete_columns: bool,
    pub delete_rows: bool,
    pub sort: bool,
    pub auto_filter: bool,
    pub pivot_tables: bool,
    pub objects: bool,
    pub scenarios: bool,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all_fields = "camelCase", untagged)]
pub enum SheetPasswordHash {
    Legacy {
        legacy: String,
    },
    Hashed {
        algorithm_name: String,
        hash_value: String,
        salt_value: String,
        spin_count: u32,
    },
}

/// Inches, from `<pageMargins>`.
#[derive(Clone, Copy, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PageMarginsInfo {
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    pub header: f64,
    pub footer: f64,
}

/// The sheet's saved print settings (printOptions / pageMargins / pageSetup /
/// sheetPr/pageSetUpPr / headerFooter), sanitized to Excel's valid ranges.
#[derive(Clone, Debug, Default, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PagePrintInfo {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub orientation: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub paper_size: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub scale: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fit_to_width: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fit_to_height: Option<u32>,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub fit_to_page: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub margins: Option<PageMarginsInfo>,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub print_gridlines: bool,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub print_headings: bool,
    /// Excel-encoded odd header/footer text (&L/&C/&R sections, field codes).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub odd_header: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub odd_footer: Option<String>,
    /// headerFooter/@differentOddEven: even pages print the even_* texts.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub different_odd_even: bool,
    /// headerFooter/@differentFirst: page 1 prints the first_* texts.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub different_first: bool,
    /// headerFooter/@scaleWithDoc="0": the header/footer keeps its size
    /// instead of following the print scale (Excel's default is to follow).
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub header_footer_fixed_size: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub even_header: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub even_footer: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_header: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_footer: Option<String>,
    /// `&G` pictures declared by `<legacyDrawingHF>` (VML shapes LH/CH/RH/
    /// LF/CF/RF, with an EVEN/FIRST suffix for the page variants).
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub header_footer_pictures: Vec<HeaderFooterPictureInfo>,
}

/// One header/footer picture slot; the bytes are fetched on demand through
/// read_media with `id`, like a visual.
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct HeaderFooterPictureInfo {
    /// Media lookup key for the read_media command, like a visual id.
    pub id: String,
    /// VML shape id, upper-cased: L/C/R × H/F plus an optional EVEN or
    /// FIRST suffix (`CH`, `LHFIRST`, `RFEVEN`).
    pub position: String,
    /// Declared picture size in points (the VML shape's style width/height).
    pub width_pt: f64,
    pub height_pt: f64,
    pub media_type: String,
    #[serde(skip_serializing)]
    pub media_path: String,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ProtectedRangeInfo {
    pub name: String,
    pub sqref: String,
    pub has_password: bool,
}

/// Outline attributes of every <row> that carries them, collected while
/// indexing so the gutter does not depend on which rows have streamed in.
#[derive(Clone, Copy, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RowOutlineEntry {
    pub row: usize,
    pub level: u8,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub collapsed: bool,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub hidden: bool,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RowOutlineResult {
    pub rows: Vec<RowOutlineEntry>,
    pub indexing_complete: bool,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FormulaCellsResult {
    /// Masters and ordinary formula cells only; shared-formula followers are
    /// described by `shared_groups`.
    pub cells: Vec<CellRecord>,
    pub shared_groups: Vec<SharedFormulaGroup>,
    pub indexing_complete: bool,
    /// True when the sheet has more formula cells than the response cap —
    /// the caller must treat the list as unusable for closure analysis.
    pub truncated: bool,
}

/// One `<f t="shared">` group: the master cell plus the follower cells that
/// inherit its formula shifted by their offset. `range` is set when the
/// followers fill the declared `ref` span exactly; otherwise `cells` lists
/// every follower (0-based `[row, column]`).
#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SharedFormulaGroup {
    pub si: u32,
    pub row: usize,
    pub column: usize,
    pub formula: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub range: Option<MergedRange>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cells: Option<Vec<[usize; 2]>>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct HyperlinkRecord {
    pub row: usize,
    pub column: usize,
    pub target: String,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ConditionalRule {
    pub ranges: Vec<MergedRange>,
    pub rule_type: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub operator: Option<String>,
    pub formulas: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dxf_index: Option<usize>,
    pub priority: i64,
    /// cfRule/@stopIfTrue: a matched rule stops lower-priority rules.
    pub stop_if_true: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub rank: Option<u32>,
    pub percent: bool,
    pub bottom: bool,
    pub cfvos: Vec<Cfvo>,
    pub colors: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub icon_set_name: Option<String>,
    pub icon_reverse: bool,
    pub show_value: bool,
    /// x14:dataBar negativeFillColor, merged from the worksheet extLst.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub negative_color: Option<String>,
    /// x14:dataBar/@negativeBarColorSameAsPositive (spec default true when
    /// the x14 twin exists; absent means no x14 twin).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub negative_same_as_positive: Option<bool>,
    /// x14:dataBar/@gradient; absent means the ECMA default (gradient fill).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub gradient: Option<bool>,
    /// x14:dataBar/@axisPosition (automatic | middle | none); absent means
    /// no x14 twin or the spec default (automatic).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub axis_position: Option<String>,
    /// x14:dataBar/axisColor resolved to #RRGGBB.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub axis_color: Option<String>,
    /// Effective bar extents as a percentage of the cell width. Set on every
    /// dataBar rule: the 2006 element's minLength/maxLength (schema defaults
    /// 10/90), overridden by the x14 twin's attributes (defaults 0/100)
    /// whenever a twin exists.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub min_length: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub max_length: Option<u32>,
}

#[derive(Clone, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Cfvo {
    pub kind: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub gte: Option<bool>,
}
