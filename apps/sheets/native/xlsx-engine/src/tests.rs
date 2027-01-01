use std::borrow::Cow;

use super::*;
use crate::visuals::resolve_part_target;
use crate::visuals::{reset_sheet_passes, sheet_passes};

#[test]
fn normalizes_crlf_and_stray_cr_to_lf() {
    let mut crlf = "Hyderabad Day Shift\r\n(500 Seats)".to_owned();
    normalize_line_endings(&mut crlf);
    assert_eq!(crlf, "Hyderabad Day Shift\n(500 Seats)");

    let mut stray_cr = "a\rb\r\nc".to_owned();
    normalize_line_endings(&mut stray_cr);
    assert_eq!(stray_cr, "a\nb\nc");

    let mut untouched = "plain\ntext".to_owned();
    normalize_line_endings(&mut untouched);
    assert_eq!(untouched, "plain\ntext");
}

#[test]
fn decodes_xlsx_character_escapes() {
    assert_eq!(decode_xlsx_escapes("a_x000D_b"), "a\rb");
    assert_eq!(decode_xlsx_escapes("a_x0009_b"), "a\tb");
    assert_eq!(decode_xlsx_escapes("a_x001b_b"), "a\u{1b}b");
    assert_eq!(decode_xlsx_escapes("_x005F_x000D_"), "_x000D_");
    assert_eq!(
        decode_xlsx_escapes("_xZZZZ_ _x00D_ _x000D"),
        "_xZZZZ_ _x00D_ _x000D"
    );
    assert_eq!(decode_xlsx_escapes("_x000D__x000A_"), "\r\n");
    assert!(matches!(
        decode_xlsx_escapes("plain _x text"),
        Cow::Borrowed(_)
    ));
}

/// Excel writes CR LF as `_x000D_` + raw LF; the pair must collapse into a
/// single line break, not two.
#[test]
fn escaped_cr_before_raw_line_break_is_one_break() {
    let mut text = "LINE ONE _x000D_\r\nLINE TWO _x000D_\nLINE THREE".to_owned();
    normalize_cell_text(&mut text);
    assert_eq!(text, "LINE ONE \nLINE TWO \nLINE THREE");
}

#[test]
fn shared_and_inline_strings_decode_escapes() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/sharedStrings.xml",
            "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><si><t>E151 _x000D_\r\nLINE TWO</t></si><si><r><t>a_x0009_</t></r><r><rPr><b/></rPr><t>_x005F_x0009_</t></r></si></sst>",
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="inlineStr"><is><t>x_x000D_y</t></is></c><c r="D1"><f>"_x000D_"</f><v>_x000D_</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 3,
    };
    let result = sessions
        .read_range(&metadata.session_id, "sheet-1", &range)
        .unwrap();
    let text = |column: usize| {
        let cell = result
            .cells
            .iter()
            .find(|cell| cell.column == column)
            .unwrap();
        match &cell.value {
            Some(CellValue::String(text)) => text.clone(),
            other => panic!("unexpected {other:?}"),
        }
    };
    assert_eq!(text(0), "E151 \nLINE TWO");
    assert_eq!(text(1), "a\t_x0009_");
    assert_eq!(text(2), "x\ny");
    let rich = result.cells.iter().find(|cell| cell.column == 1).unwrap();
    let runs = rich.rich.as_ref().unwrap();
    assert_eq!(runs[0].text, "a\t");
    assert_eq!(runs[1].text, "_x0009_");
    let formula_cell = result.cells.iter().find(|cell| cell.column == 3).unwrap();
    assert_eq!(formula_cell.formula.as_deref(), Some("=\"_x000D_\""));
}

#[test]
fn text_nodes_without_preserve_drop_edge_whitespace() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/sharedStrings.xml",
            "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><si><t> </t></si><si><t xml:space=\"preserve\"> a </t></si><si><r><t>\n  Bold </t></r><r><rPr><b/></rPr><t xml:space=\"preserve\"> tail </t></r></si><si><t>&#160;</t></si></sst>",
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="inlineStr"><is><t> </t></is></c><c r="E1" t="inlineStr"><is><t xml:space="preserve"> </t></is></c><c r="F1" t="inlineStr"><is><t>	x&amp;y	</t></is></c><c r="G1" t="s"><v>3</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 6,
    };
    let result = sessions
        .read_range(&metadata.session_id, "sheet-1", &range)
        .unwrap();
    let text = |column: usize| {
        let cell = result
            .cells
            .iter()
            .find(|cell| cell.column == column)
            .unwrap();
        match &cell.value {
            Some(CellValue::String(text)) => text.clone(),
            other => panic!("unexpected {other:?}"),
        }
    };
    assert_eq!(text(0), "");
    assert_eq!(text(1), " a ");
    assert_eq!(text(2), "Bold tail ");
    assert_eq!(text(3), "");
    assert_eq!(text(4), " ");
    assert_eq!(text(5), "x&y");
    // A non-breaking space is not XML whitespace.
    assert_eq!(text(6), "\u{a0}");
    let rich = result.cells.iter().find(|cell| cell.column == 2).unwrap();
    let runs = rich.rich.as_ref().unwrap();
    assert_eq!(runs[0].text, "Bold");
    assert_eq!(runs[1].text, " tail ");
}

#[test]
fn strips_future_function_markers_outside_strings() {
    assert_eq!(
        strip_future_function_markers("_xlfn.MINIFS(C7:C10,C7:C10,\">0\")"),
        "MINIFS(C7:C10,C7:C10,\">0\")"
    );
    assert_eq!(
        strip_future_function_markers("_xlfn._xlws.SORT(A:A)"),
        "SORT(A:A)"
    );
    assert_eq!(
        strip_future_function_markers("CONCATENATE(\"_xlfn.MINIFS(\",A1)"),
        "CONCATENATE(\"_xlfn.MINIFS(\",A1)"
    );
    assert_eq!(strip_future_function_markers("SUM(A1:A3)"), "SUM(A1:A3)");
}

#[test]
fn shows_a_stored_spill_reference_as_typed() {
    for (stored, shown) in [
        ("SUM(_xlfn.ANCHORARRAY(K2))", "SUM(K2#)"),
        (
            "_xlfn.ANCHORARRAY('Sales (2)'!$B$2)&_xlfn.ANCHORARRAY(Other!C3)",
            "'Sales (2)'!$B$2#&Other!C3#",
        ),
        (
            "_xlfn._xlws.SORT(_xlfn.ANCHORARRAY( Prices ))",
            "SORT(Prices#)",
        ),
        // not one reference, so it has no short form here
        (
            "_xlfn.ANCHORARRAY(INDIRECT(\"A1\"))",
            "ANCHORARRAY(INDIRECT(\"A1\"))",
        ),
        ("\"_xlfn.ANCHORARRAY(K2)\"", "\"_xlfn.ANCHORARRAY(K2)\""),
    ] {
        assert_eq!(strip_future_function_markers(stored), shown);
    }
}

#[test]
fn preserves_future_function_markers_in_sheet_and_defined_names() {
    assert_eq!(
        strip_future_function_markers("='Data_xlfn.Total'!_xlfn.MINIFS(A1:A3,A1:A3,\">0\")"),
        "='Data_xlfn.Total'!MINIFS(A1:A3,A1:A3,\">0\")"
    );
    assert_eq!(
        strip_future_function_markers("'Owner''s_xlfn.Data'!A1"),
        "'Owner''s_xlfn.Data'!A1"
    );
    assert_eq!(
        strip_future_function_markers("Budget_xlfn.Total+A1"),
        "Budget_xlfn.Total+A1"
    );
    assert_eq!(
        strip_future_function_markers("Budget_xlfn.Total(A1)+_xlfn.MINIFS(A1,A1,\">0\")"),
        "Budget_xlfn.Total(A1)+MINIFS(A1,A1,\">0\")"
    );
    assert_eq!(
        strip_future_function_markers("Budget_xlfn._xlws.FILTER(A1)"),
        "Budget_xlfn._xlws.FILTER(A1)"
    );
    assert_eq!(
        strip_future_function_markers("'Data_xlfn.Total'!_xlfn._xlws.SORT(A1)"),
        "'Data_xlfn.Total'!SORT(A1)"
    );
}

#[test]
fn normalizes_worksheet_paths_with_forward_slashes() {
    assert_eq!(
        normalize_worksheet_path("worksheets/sheet1.xml").unwrap(),
        "xl/worksheets/sheet1.xml"
    );
    assert_eq!(
        normalize_worksheet_path("./worksheets/sheet1.xml").unwrap(),
        "xl/worksheets/sheet1.xml"
    );
    assert_eq!(
        normalize_worksheet_path("/xl/worksheets/sheet1.xml").unwrap(),
        "xl/worksheets/sheet1.xml"
    );
    assert_eq!(
        normalize_worksheet_path("xl/worksheets/../worksheets/sheet1.xml").unwrap(),
        "xl/worksheets/sheet1.xml"
    );
    assert!(normalize_worksheet_path("../../etc/passwd").is_err());
}

#[test]
fn resolves_encoded_internal_relationship_targets() {
    assert_eq!(
        normalize_worksheet_path("worksheets/sheet%201.xml").unwrap(),
        "xl/worksheets/sheet 1.xml"
    );
    assert_eq!(
        normalize_worksheet_path("worksheets/%E6%95%B0%E6%8D%AE.xml").unwrap(),
        "xl/worksheets/\u{6570}\u{636e}.xml"
    );
    assert_eq!(
        resolve_part_target("xl/worksheets/sheet.xml", "../drawings/drawing%201.xml").unwrap(),
        "xl/drawings/drawing 1.xml"
    );
    assert!(normalize_worksheet_path("worksheets/%ZZ.xml").is_err());
    assert!(normalize_worksheet_path("../../outside.xml").is_err());
    assert!(resolve_part_target("xl/worksheets/sheet.xml", "../../../outside.xml").is_err());

    let (_dir, path) = open_fixture(&[("xl/media/image 1.png", "image")]);
    let mut archive = zip::ZipArchive::new(File::open(&path).unwrap()).unwrap();
    assert!(crate::xml_util::zip_entry(&mut archive, "xl/media/image%201.png").is_ok());
}

#[test]
fn opens_percent_encoded_worksheet_target() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%201.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet 1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1"/><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets[0].name, "S");
    let result = sessions
        .read_range(
            &metadata.session_id,
            "sheet-1",
            &CellRange {
                start_row: 0,
                end_row: 0,
                start_column: 0,
                end_column: 0,
            },
        )
        .unwrap();
    assert!(
        result
            .cells
            .iter()
            .any(|cell| { matches!(&cell.value, Some(CellValue::Number(value)) if *value == 7.0) })
    );
}

#[test]
fn normal_view_zoom_follows_the_view_type() {
    // Normal view: zoomScale is the one to restore.
    assert_eq!(normal_view_zoom(None, Some(85), Some(85)), Some(85));
    assert_eq!(normal_view_zoom(Some("normal"), Some(85), None), Some(85));
    // Sheet saved in another view: only zoomScaleNormal applies.
    assert_eq!(
        normal_view_zoom(Some("pageBreakPreview"), Some(55), Some(70)),
        Some(70)
    );
    assert_eq!(
        normal_view_zoom(Some("pageBreakPreview"), Some(55), None),
        None
    );
    assert_eq!(
        normal_view_zoom(Some("pageLayout"), Some(55), Some(120)),
        Some(120)
    );
    // The 100% default serializes as nothing; out-of-range values clamp.
    assert_eq!(normal_view_zoom(None, Some(100), None), None);
    assert_eq!(normal_view_zoom(None, None, None), None);
    assert_eq!(normal_view_zoom(None, Some(500), None), Some(400));
    assert_eq!(normal_view_zoom(None, Some(5), None), Some(10));
}

#[test]
fn parses_excel_addresses() {
    assert_eq!(parse_address("A1").unwrap(), (0, 0));
    assert_eq!(parse_address("XFD1048576").unwrap(), (1_048_575, 16_383));
}

#[test]
fn rejects_oversized_ranges() {
    let sheet = SheetMetadata {
        id: "sheet-1".into(),
        name: "Sheet1".into(),
        row_count: 100_000,
        column_count: 100,
        source_xml_bytes: 1024,
        stored_cell_count: None,
        value_cell_count: None,
        value_row_count: None,
        value_column_count: None,
        column_widths: Vec::new(),
        default_row_height: None,
        default_row_height_fixed: false,
        default_column_width: None,
        base_column_width: None,
        freeze: None,
        hidden: false,
        very_hidden: false,
        tab_color: None,
        show_grid_lines: true,
        show_formulas: false,
        show_row_col_headers: true,
        right_to_left: false,
        zoom_scale: None,
        view_position: None,
        outline_level_row: 0,
        outline_level_col: 0,
        outline_summary_below: true,
        outline_summary_right: true,
        tables: Vec::new(),
        comments: Vec::new(),
        pivot_ranges: Vec::new(),
        pivot_tables: Vec::new(),
        sparklines: Vec::new(),
        print_area: None,
        print_titles: None,
        has_scoped_defined_names: false,
        cell_images: Vec::new(),
        progressive: false,
        protection: SheetProtectionMetadata::default(),
    };
    let range = CellRange {
        start_row: 0,
        end_row: 1_999,
        start_column: 0,
        end_column: 99,
    };
    assert!(range.validate(&sheet, None).is_err());
}

fn sparklines_from(xml: &str) -> Vec<SparklineGroupInfo> {
    let mut reader = Reader::from_reader(xml.as_bytes());
    parse_sparkline_groups(&mut reader).unwrap()
}

#[test]
fn reads_cdata_wrapped_sparkline_refs() {
    let xml = sparkline_ext(
        r#"<x14:sparklineGroup>
<x14:sparklines><x14:sparkline>
<xm:f><![CDATA[Sheet1!A2:C2]]></xm:f><xm:sqref><![CDATA[D2]]></xm:sqref>
</x14:sparkline></x14:sparklines>
</x14:sparklineGroup>"#,
    );
    let groups = sparklines_from(&xml);
    assert_eq!(groups.len(), 1);
    assert_eq!(groups[0].cells[0].source_ref, "Sheet1!A2:C2");
    assert_eq!(groups[0].cells[0].cell, "D2");
}

fn sparkline_ext(groups_xml: &str) -> String {
    format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<extLst>
<ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}"><x14:conditionalFormattings xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"/></ext>
<ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}">
<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">{groups_xml}</x14:sparklineGroups>
</ext>
</extLst>
</worksheet>"#
    )
}

#[test]
fn parses_sparkline_group_types_and_colors() {
    let xml = sparkline_ext(
        r#"<x14:sparklineGroup displayEmptyCellsAs="gap">
<x14:colorSeries rgb="FF376092"/><x14:colorNegative rgb="FFD00000"/>
<x14:sparklines><x14:sparkline><xm:f>Sheet1!A2:C2</xm:f><xm:sqref>D2</xm:sqref></x14:sparkline></x14:sparklines>
</x14:sparklineGroup>
<x14:sparklineGroup type="column">
<x14:colorSeries theme="4"/>
<x14:sparklines><x14:sparkline><xm:f>Sheet1!A3:C3</xm:f><xm:sqref>D3</xm:sqref></x14:sparkline></x14:sparklines>
</x14:sparklineGroup>
<x14:sparklineGroup type="stacked">
<x14:sparklines><x14:sparkline><xm:f>Sheet1!A4:C4</xm:f><xm:sqref>D4</xm:sqref></x14:sparkline></x14:sparklines>
</x14:sparklineGroup>
<x14:sparklineGroup type="bogus">
<x14:sparklines><x14:sparkline><xm:f>Sheet1!A5:C5</xm:f><xm:sqref>D5</xm:sqref></x14:sparkline></x14:sparklines>
</x14:sparklineGroup>"#,
    );
    let groups = sparklines_from(&xml);
    assert_eq!(groups.len(), 4);
    assert_eq!(groups[0].kind, "line");
    assert_eq!(groups[0].color.as_deref(), Some("#376092"));
    assert_eq!(groups[0].negative_color.as_deref(), Some("#D00000"));
    assert_eq!(groups[0].cells.len(), 1);
    assert_eq!(groups[0].cells[0].cell, "D2");
    assert_eq!(groups[0].cells[0].source_ref, "Sheet1!A2:C2");
    assert_eq!(groups[1].kind, "column");
    assert_eq!(groups[1].color, None);
    assert_eq!(groups[1].negative_color, None);
    assert_eq!(groups[2].kind, "stacked");
    assert_eq!(groups[3].kind, "line");
}

#[test]
fn parses_multiple_sparkline_cells_and_skips_empty_groups() {
    let xml = sparkline_ext(
        r#"<x14:sparklineGroup/>
<x14:sparklineGroup type="line">
<x14:sparklines>
<x14:sparkline><xm:f>Sheet1!A2:C2</xm:f><xm:sqref>D2</xm:sqref></x14:sparkline>
<x14:sparkline><xm:f>Sheet1!A3:C3</xm:f><xm:sqref>D3</xm:sqref></x14:sparkline>
<x14:sparkline><xm:f>Sheet1!A4:C4</xm:f><xm:sqref>D4</xm:sqref></x14:sparkline>
</x14:sparklines>
</x14:sparklineGroup>"#,
    );
    let groups = sparklines_from(&xml);
    assert_eq!(groups.len(), 1);
    let cells: Vec<_> = groups[0]
        .cells
        .iter()
        .map(|entry| entry.cell.as_str())
        .collect();
    assert_eq!(cells, ["D2", "D3", "D4"]);
}

#[test]
fn truncates_oversized_sparkline_groups() {
    let mut entries = String::new();
    for index in 0..(MAX_SPARKLINE_CELLS + 5) {
        entries.push_str(&format!(
                "<x14:sparkline><xm:f>Sheet1!A{row}:C{row}</xm:f><xm:sqref>D{row}</xm:sqref></x14:sparkline>",
                row = index + 1
            ));
    }
    let xml = sparkline_ext(&format!(
        "<x14:sparklineGroup><x14:sparklines>{entries}</x14:sparklines></x14:sparklineGroup>"
    ));
    let groups = sparklines_from(&xml);
    assert_eq!(groups[0].cells.len(), MAX_SPARKLINE_CELLS);

    let mut group_xml = String::new();
    for index in 0..(MAX_SPARKLINE_GROUPS + 3) {
        group_xml.push_str(&format!(
                "<x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Sheet1!A{row}:C{row}</xm:f><xm:sqref>D{row}</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>",
                row = index + 1
            ));
    }
    let groups = sparklines_from(&sparkline_ext(&group_xml));
    assert_eq!(groups.len(), MAX_SPARKLINE_GROUPS);
}

#[test]
fn ignores_worksheets_without_sparkline_ext() {
    let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><other/></ext></extLst>
</worksheet>"#;
    assert!(sparklines_from(xml).is_empty());
}

#[test]
fn open_reports_sparklines_that_follow_the_cells() {
    let xml = sparkline_ext(
        r#"<x14:sparklineGroup>
<x14:sparklines><x14:sparkline><xm:f>S!A1:A1</xm:f><xm:sqref>B1</xm:sqref></x14:sparkline></x14:sparklines>
</x14:sparklineGroup>"#,
    );
    let metadata = open_single_sheet(&xml);
    assert_eq!(metadata.sheets[0].sparklines.len(), 1);
    assert_eq!(metadata.sheets[0].sparklines[0].cells[0].cell, "B1");
    assert_eq!(
        metadata.sheets[0].sparklines[0].cells[0].source_ref,
        "S!A1:A1"
    );
}

#[test]
fn parallel_metadata_scan_preserves_sheet_protection_after_cell_data() {
    if !THREADS {
        return;
    }
    let first = "xl/worksheets/sheet1.xml";
    let middle = "xl/worksheets/sheet2.xml";
    let last = "xl/worksheets/sheet3.xml";
    let (_dir, path) = open_fixture(&[
        (
            first,
            r#"<x:worksheet xmlns:x="urn:test"><x:sheetData><x:row r="23"><x:c s="0" r="E23"/><x:c><x:v>1</x:v></x:c></x:row></x:sheetData><x:sheetProtection sheet="1"/></x:worksheet>"#,
        ),
        (middle, "<worksheet><sheetData/></worksheet>"),
        (
            last,
            r#"<worksheet><sheetData/><sheetProtection sheet="1" autoFilter="0"/></worksheet>"#,
        ),
    ]);
    // Exercise the large-sheet scheduling without putting huge parts in the test.
    let sources = [
        WorksheetOpenSource {
            path: first.into(),
            xml_bytes: 64 * 1024 * 1024,
        },
        WorksheetOpenSource {
            path: middle.into(),
            xml_bytes: 1,
        },
        WorksheetOpenSource {
            path: last.into(),
            xml_bytes: 64 * 1024 * 1024,
        },
    ];
    let mut scans = scan_worksheet_metadata_batch(
        &path,
        &sources,
        &[None, None, None],
        &[true, false, true],
        &ColorContext::default(),
        &AtomicBool::new(false),
    );
    let parse = |xml: String| {
        read_sheet_protection(&xml)
            .unwrap()
            .sheet_protection
            .unwrap()
    };
    let first = scans.pop_front().unwrap().unwrap().unwrap();
    let dimensions = first.dimensions.unwrap();
    assert_eq!((dimensions.row_count, dimensions.column_count), (23, 6));
    assert_eq!(dimensions.stored_cell_count, Some(2));
    assert_eq!(dimensions.value_cell_count, Some(1));
    let protection = parse(first.envelope);
    assert!(protection.protected && !protection.allow.auto_filter);
    assert!(scans.pop_front().unwrap().is_none());
    let last = parse(scans.pop_front().unwrap().unwrap().unwrap().envelope);
    assert!(last.protected && last.allow.auto_filter);
}

#[test]
fn progressive_open_prioritizes_the_active_sheet_and_prefetches_visible_sheets() {
    if !THREADS {
        return;
    }
    let sheet = format!(
        r#"<worksheet><dimension ref="A1:R1000"/><sheetData>
        <row r="1"><c r="A1" t="str"><v>Preview</v></c></row>
        <row r="257" hidden="1"><c r="B257"><v>42</v></c><c r="C257" s="0"/></row>
        {}</sheetData><sheetProtection sheet="1"/>
        <protectedRanges><protectedRange name="Input" sqref="A1"/></protectedRanges>
        <mergeCells><mergeCell ref="A1:B1"/></mergeCells></worksheet>"#,
        " ".repeat(32 * 1024 * 1024)
    );
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <bookViews><workbookView activeTab="1"/></bookViews><sheets>
              <sheet name="Other" sheetId="1" r:id="rId1"/>
              <sheet name="Active" sheetId="2" r:id="rId2"/>
              <sheet name="Hidden" sheetId="3" state="hidden" r:id="rId3"/>
              <sheet name="Next" sheetId="4" r:id="rId4"/>
              <sheet name="Distant" sheetId="5" r:id="rId5"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/>
               <Relationship Id="rId2" Target="worksheets/sheet2.xml"/>
               <Relationship Id="rId3" Target="worksheets/sheet3.xml"/>
               <Relationship Id="rId4" Target="worksheets/sheet4.xml"/>
               <Relationship Id="rId5" Target="worksheets/sheet5.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", &sheet),
        ("xl/worksheets/sheet2.xml", &sheet),
        ("xl/worksheets/sheet3.xml", &sheet),
        ("xl/worksheets/sheet4.xml", &sheet),
        ("xl/worksheets/sheet5.xml", &sheet),
    ]);
    let mut sessions = WorkbookSessions::new();
    let opened = sessions
        .open_with_options(&path, "en", None, true, &AtomicBool::new(false))
        .unwrap();
    assert_eq!(opened.active_tab, 1);
    assert!(opened.sheets[1].progressive);
    assert_eq!(opened.sheets[1].stored_cell_count, None);
    let session = &sessions.sessions[&opened.session_id];
    for index in 0..session.runtimes.len() {
        assert_eq!(
            session.scheduler.worker_state(index),
            (index == opened.active_tab, false)
        );
    }

    let first_cell = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    let preview = sessions
        .read_range(&opened.session_id, "sheet-2", &first_cell)
        .unwrap();
    assert_eq!(
        preview.cells[0].value,
        Some(CellValue::String("Preview".into()))
    );

    {
        let runtime = &sessions.sessions[&opened.session_id].runtimes[1];
        let (lock, ready) = &**runtime;
        let (index, _) = ready
            .wait_timeout_while(lock.lock().unwrap(), Duration::from_secs(10), |index| {
                !index.complete && index.error.is_none()
            })
            .unwrap();
        assert!(index.complete, "{:?}", index.error);
        assert!(index.decorations.is_some());
        assert!(!index.chunk_files.is_empty());
    }
    let hydrated = sessions
        .read_range(&opened.session_id, "sheet-2", &first_cell)
        .unwrap();
    assert!(hydrated.sheet_protection.is_some());
    assert!(hydrated.metadata_ready);
    assert_eq!(hydrated.protected_ranges[0].name, "Input");
    assert_eq!(hydrated.merges[0].end_column, 1);
    let counts = hydrated.cell_counts.unwrap();
    assert_eq!(counts.stored_cell_count, 3);
    assert_eq!(counts.value_cell_count, 2);
    assert_eq!(counts.value_row_count, 257);
    assert_eq!(counts.value_column_count, 2);
    let session = &sessions.sessions[&opened.session_id];
    for index in [0, 1, 3] {
        assert_eq!(session.scheduler.worker_state(index), (true, false));
    }
    assert_eq!(session.scheduler.worker_state(2), (false, false));
    assert_eq!(session.scheduler.worker_state(4), (true, true));

    // Simulate an independent scan failing to open its worksheet entry.
    // The range status must surface that failure until the index supplies
    // authoritative protection and the other sheet metadata.
    let session = &sessions.sessions[&opened.session_id];
    let error = read_worksheet_metadata(
        &path,
        "xl/worksheets/missing.xml",
        2,
        &ColorContext::default(),
        &session.runtimes[2],
        &AtomicBool::new(false),
    )
    .unwrap_err();
    record_metadata_scan_failure(&session.runtimes[2], 2, &error);
    let status = session
        .read_range(2, &first_cell, RangeReadMode::Status, None)
        .unwrap();
    assert!(status.metadata_scan_failed);
    assert!(!status.metadata_ready);
    assert!(!status.indexing_complete);
    let preview = session
        .read_range(2, &first_cell, RangeReadMode::Viewport, None)
        .unwrap();
    assert!(preview.metadata_scan_failed);
    assert!(preview.sheet_protection.is_none());

    // A budget below the size of any nonempty chunk must prevent a write
    // until the index is requested. The same worker then finishes normally.
    session.scheduler.with_budget(2, 1);
    let (lock, condition) = &*session.runtimes[2];
    let (index, _) = condition
        .wait_timeout_while(lock.lock().unwrap(), Duration::from_millis(100), |index| {
            index.chunk_files.is_empty() && index.error.is_none()
        })
        .unwrap();
    assert!(index.chunk_files.is_empty() && index.error.is_none());
    assert_eq!(index.prefetch_bytes_remaining, Some(1));
    drop(index);
    let outlined = sessions
        .read_row_outline(&opened.session_id, "sheet-3", true)
        .unwrap();
    let formulas = sessions
        .read_formula_cells(&opened.session_id, "sheet-3", true)
        .unwrap();
    assert!(!outlined.indexing_complete && !formulas.indexing_complete);
    let session = &sessions.sessions[&opened.session_id];
    assert_eq!(session.scheduler.worker_state(2), (true, true));
    session.scheduler.demand(2).unwrap();
    let (lock, condition) = &*session.runtimes[2];
    let (index, _) = condition
        .wait_timeout_while(lock.lock().unwrap(), Duration::from_secs(10), |index| {
            !index.complete && index.error.is_none()
        })
        .unwrap();
    assert!(index.complete, "{:?}", index.error);
    drop(index);
    let recovered = session
        .read_range(2, &first_cell, RangeReadMode::Viewport, None)
        .unwrap();
    assert!(recovered.indexing_complete && recovered.metadata_ready);
    assert!(!recovered.metadata_scan_failed);
    assert!(recovered.sheet_protection.is_some());
    sessions.close(&opened.session_id).unwrap();
}

#[test]
fn progressive_index_prioritizes_transitive_dependencies_without_visiting_their_tabs() {
    if !THREADS {
        return;
    }
    let names = [
        "Active",
        "Near 1",
        "Near 2",
        "Far",
        "Link",
        "Source Data",
        "Unused",
    ];
    let formulas = [
        "<f>InputCell</f>",
        "",
        "",
        "",
        "<f>'Source Data'!A1</f>",
        "<f>Active!A1</f>",
        "",
    ];
    let declarations: String = names
        .iter()
        .enumerate()
        .map(|(index, name)| {
            let i = index + 1;
            let state = if index >= 5 { r#" state="hidden""# } else { "" };
            format!(r#"<sheet name="{name}" sheetId="{i}" r:id="rId{i}"{state}/>"#)
        })
        .collect();
    let workbook = format!(
        r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <sheets>{declarations}</sheets><definedNames>
        <definedName name="InputCell">Link!A1</definedName></definedNames></workbook>"#
    );
    let relationships: String = (1..=names.len())
        .map(|i| format!(r#"<Relationship Id="rId{i}" Target="worksheets/sheet{i}.xml"/>"#))
        .collect();
    let relationships = format!("<Relationships>{relationships}</Relationships>");
    let worksheets: Vec<_> = formulas
        .iter()
        .enumerate()
        .map(|(index, formula)| {
            let (dimension, padding) = if index == 3 {
                ("A1:R1000", " ".repeat(32 * 1024 * 1024))
            } else {
                ("A1", String::new())
            };
            (
                format!("xl/worksheets/sheet{}.xml", index + 1),
                format!(
                    r#"<worksheet><dimension ref="{dimension}"/><sheetData>
         <row r="1"><c r="A1">{formula}<v>9</v></c></row>{padding}</sheetData></worksheet>"#
                ),
            )
        })
        .collect();
    let mut parts = vec![
        ("xl/workbook.xml", workbook.as_str()),
        ("xl/_rels/workbook.xml.rels", relationships.as_str()),
    ];
    parts.extend(
        worksheets
            .iter()
            .map(|(path, xml)| (path.as_str(), xml.as_str())),
    );
    let (_dir, path) = open_fixture(&parts);
    let mut sessions = WorkbookSessions::new();
    let opened = sessions
        .open_with_options(&path, "en", None, true, &AtomicBool::new(false))
        .unwrap();
    assert!(opened.sheets[3].progressive);
    let first_cell = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    let deadline = std::time::Instant::now() + Duration::from_secs(5);
    loop {
        let active = sessions
            .read_range(&opened.session_id, "sheet-1", &first_cell)
            .unwrap();
        if active.indexing_complete {
            assert_eq!(active.cells[0].value, Some(CellValue::Number(9.0)));
            break;
        }
        assert!(std::time::Instant::now() < deadline);
    }
    let session = &sessions.sessions[&opened.session_id];
    // The far tab is budgeted only once every dependency holds a slot, which
    // a dependency's thread arranges after it has marked its index complete.
    for sheet in [4, 5, 3] {
        let (lock, condition) = &*session.runtimes[sheet];
        let (state, _) = condition
            .wait_timeout_while(lock.lock().unwrap(), Duration::from_secs(10), |index| {
                !index.complete && index.error.is_none()
            })
            .unwrap();
        assert!(state.complete, "sheet {sheet}: {:?}", state.error);
        assert_eq!(state.prefetch_bytes_remaining.is_some(), sheet == 3);
    }
    assert_eq!(session.scheduler.worker_state(3), (true, true));
    assert_eq!(session.scheduler.worker_state(6), (false, false));
    sessions.close(&opened.session_id).unwrap();
}

#[test]
fn worksheet_envelope_hydrates_protection_without_indexing_cells() {
    let worksheet = "xl/worksheets/sheet1.xml";
    let xml = format!(
        r#"<worksheet><sheetData><row><c><v>1</v></c></row>{}</sheetData>
        <sheetProtection sheet="1"/><protectedRanges><protectedRange name="Révision" sqref="A1"/></protectedRanges>
        <mergeCells><mergeCell ref="A1:B1"/></mergeCells></worksheet>"#,
        " ".repeat(128 * 1024 - 20)
    );
    let encoded = |encoding| {
        let part = format!(r#"<?xml version="1.0" encoding="{encoding}"?>{xml}"#);
        encode_part(&part, encoding)
    };
    for bytes in [
        xml.as_bytes().to_vec(),
        format!("\u{feff}<?xml version=\"1.0\" encoding=\"UTF-8\"?>{xml}").into_bytes(),
        xml.replace("<row>", "<!-- </sheetData> --><row>")
            .into_bytes(),
        xml.replace("sheetData>", "s:sheetData>")
            .replace("<worksheet>", r#"<worksheet xmlns:s="urn:test">"#)
            .into_bytes(),
        encoded("UTF-16"),
        encoded("windows-1252"),
    ] {
        let (_dir, path) = open_fixture_bytes(&[(worksheet, &bytes)]);
        let state = Arc::new((Mutex::new(SheetIndex::default()), Condvar::new()));
        read_worksheet_metadata(
            &path,
            worksheet,
            0,
            &ColorContext::default(),
            &state,
            &AtomicBool::new(false),
        )
        .unwrap();
        let index = state.0.lock().unwrap();
        assert!(!index.complete);
        assert!(index.chunk_files.is_empty());
        let metadata = index.decorations.as_ref().unwrap();
        let protection = metadata.protection.as_ref().unwrap();
        assert!(protection.sheet_protection.as_ref().unwrap().protected);
        assert_eq!(protection.protected_ranges[0].name, "Révision");
        assert_eq!(metadata.merges[0].end_column, 1);
    }
}

#[test]
fn omits_empty_sparklines_field_from_metadata_json() {
    let sheet = SheetMetadata {
        id: "sheet-1".into(),
        name: "Sheet1".into(),
        row_count: 1,
        column_count: 1,
        source_xml_bytes: 1024,
        stored_cell_count: None,
        value_cell_count: None,
        value_row_count: None,
        value_column_count: None,
        column_widths: Vec::new(),
        default_row_height: None,
        default_row_height_fixed: false,
        default_column_width: None,
        base_column_width: None,
        freeze: None,
        hidden: false,
        very_hidden: false,
        tab_color: None,
        show_grid_lines: true,
        show_formulas: false,
        show_row_col_headers: true,
        right_to_left: false,
        zoom_scale: None,
        view_position: None,
        outline_level_row: 0,
        outline_level_col: 0,
        outline_summary_below: true,
        outline_summary_right: true,
        tables: Vec::new(),
        comments: Vec::new(),
        pivot_ranges: Vec::new(),
        pivot_tables: Vec::new(),
        sparklines: Vec::new(),
        print_area: None,
        print_titles: None,
        has_scoped_defined_names: false,
        cell_images: Vec::new(),
        progressive: false,
        protection: SheetProtectionMetadata::default(),
    };
    let json = serde_json::to_string(&sheet).unwrap();
    assert!(!json.contains("sparklines"));
}

fn rich_data_fixture_entries() -> Vec<(&'static str, &'static str)> {
    vec![
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/><Relationship Id="rId5" Type="http://schemas.microsoft.com/office/2022/10/relationships/richValueRel" Target="richData/richValueRel.xml"/><Relationship Id="rId6" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue" Target="richData/rdrichvalue.xml"/><Relationship Id="rId7" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure" Target="richData/rdrichvaluestructure.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="2"><c r="B2" t="e" vm="1"><v>#VALUE!</v></c><c r="C2" t="e"><v>#DIV/0!</v></c></row></sheetData>
</worksheet>"#,
        ),
        (
            "xl/metadata.xml",
            r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="1"><bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>"#,
        ),
        (
            "xl/richData/richValueRel.xml",
            r#"<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><rel r:id="rId1"/></richValueRels>"#,
        ),
        (
            "xl/richData/_rels/richValueRel.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>"#,
        ),
        (
            "xl/richData/rdrichvalue.xml",
            r#"<rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="1"><rv s="0"><v>0</v><v>5</v></rv></rvData>"#,
        ),
        (
            "xl/richData/rdrichvaluestructure.xml",
            r#"<rvStructures xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="1"><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>"#,
        ),
        ("xl/media/image1.png", "fake-png-bytes"),
    ]
}

#[test]
fn resolves_in_cell_rich_value_pictures() {
    let (_dir, path) = open_fixture(&rich_data_fixture_entries());
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let images = &metadata.sheets[0].cell_images;
    assert_eq!(images.len(), 1);
    assert_eq!(images[0].row, 1);
    assert_eq!(images[0].column, 1);
    assert_eq!(images[0].media_path, "xl/media/image1.png");

    // The media lookup accepts the cell-image id like a visual id.
    let media = sessions
        .read_media(&metadata.session_id, &images[0].id)
        .unwrap();
    assert_eq!(media.media_type, "image/png");

    // The cached #VALUE! stays out of the grid; unrelated error cells keep
    // their values.
    let range = CellRange {
        start_row: 0,
        end_row: 1,
        start_column: 0,
        end_column: 2,
    };
    let result = sessions
        .read_range(&metadata.session_id, "sheet-1", &range)
        .unwrap();
    assert!(
        !result
            .cells
            .iter()
            .any(|cell| cell.row == 1 && cell.column == 1 && cell.value.is_some())
    );
    assert!(result.cells.iter().any(|cell| {
        cell.row == 1
            && cell.column == 2
            && matches!(&cell.value, Some(CellValue::String(text)) if text == "#DIV/0!")
    }));

    // The wire payload carries only the lookup fields.
    let json = serde_json::to_string(&metadata.sheets[0]).unwrap();
    assert!(json.contains("cellImages"));
    assert!(!json.contains("mediaPath"));
}

fn wps_cell_image_fixture_entries() -> Vec<(&'static str, &'static str)> {
    let mut entries: Vec<_> = rich_data_fixture_entries()
        .into_iter()
        .filter(|(name, _)| matches!(*name, "xl/workbook.xml" | "xl/media/image1.png"))
        .collect();
    entries.extend([
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/cellimages.xml",
            r#"<etc:cellImages xmlns:etc="http://www.wps.cn/officeDocument/2017/etCustomData" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><etc:cellImage><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="1" name="ID_photo"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic></etc:cellImage></etc:cellImages>"#,
        ),
        (
            "xl/_rels/cellimages.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="A2"/><c r="B2" t="str"><f>_xlfn.DISPIMG(&quot;ID_photo&quot;,1)</f><v>cached image text</v></c><c r="C2" t="e"><f>DISPIMG("ID_photo",1)</f><v>#VALUE!</v></c><c r="D2" t="str"><f>DISPIMG("ID_missing",1)</f><v>missing image</v></c><c r="E2" t="str"><v>DISPIMG("ID_photo",1)</v></c></row><row r="4"><c r="A4" t="str"><f>=_xlfn.DISPIMG("ID_photo",1)</f><v>merged image text</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="A4:C5"/></mergeCells></worksheet>"#,
        ),
    ]);
    entries
}

#[test]
fn resolves_wps_cell_images_per_formula_cell_and_suppresses_cached_text() {
    let (_dir, path) = open_fixture(&wps_cell_image_fixture_entries());
    let original = fs::read(&path).unwrap();
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let images = &metadata.sheets[0].cell_images;
    assert_eq!(images.len(), 3);
    assert_eq!(
        images
            .iter()
            .map(|image| (image.row, image.column))
            .collect::<Vec<_>>(),
        [(1, 1), (1, 2), (3, 0)]
    );
    assert_ne!(images[0].id, images[1].id);
    for image in images {
        assert_eq!(image.media_path, "xl/media/image1.png");
        let media = sessions
            .read_media(&metadata.session_id, &image.id)
            .unwrap();
        assert_eq!(media.media_type, "image/png");
    }
    let result = sessions
        .read_range(
            &metadata.session_id,
            "sheet-1",
            &CellRange {
                start_row: 0,
                end_row: 3,
                start_column: 0,
                end_column: 4,
            },
        )
        .unwrap();
    for image in images {
        assert!(!result.cells.iter().any(|cell| {
            cell.row == image.row
                && cell.column == image.column
                && (cell.value.is_some() || cell.formula.is_some())
        }));
    }
    assert!(result.cells.iter().any(|cell| {
        cell.column == 3
            && matches!(&cell.value, Some(CellValue::String(text)) if text == "missing image")
    }));
    assert!(result.cells.iter().any(|cell| {
        cell.column == 4 && matches!(&cell.value, Some(CellValue::String(text)) if text == "DISPIMG(\"ID_photo\",1)")
    }));
    assert_eq!(fs::read(&path).unwrap(), original);
}

#[test]
fn missing_wps_media_keeps_cached_cell_values() {
    let entries: Vec<_> = wps_cell_image_fixture_entries()
        .into_iter()
        .filter(|(name, _)| *name != "xl/media/image1.png")
        .collect();
    let (_dir, path) = open_fixture(&entries);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert!(metadata.sheets[0].cell_images.is_empty());
    let result = sessions
        .read_range(
            &metadata.session_id,
            "sheet-1",
            &CellRange {
                start_row: 1,
                end_row: 1,
                start_column: 1,
                end_column: 1,
            },
        )
        .unwrap();
    let cell = &result.cells[0];
    assert!(matches!(&cell.value, Some(CellValue::String(text)) if text == "cached image text"));
    assert_eq!(cell.formula.as_deref(), Some("=DISPIMG(\"ID_photo\",1)"));
}

#[test]
fn caps_wps_pictures_without_hiding_unrendered_cells() {
    let cells: String = (1..=MAX_CELL_IMAGES + 1).map(|row| format!(
        "<row r=\"{row}\"><c r=\"A{row}\" t=\"str\"><f>DISPIMG(\"ID_photo\",1)</f><v>image placeholder</v></c></row>"
    )).collect();
    let sheet = format!(
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>{cells}</sheetData></worksheet>"
    );
    let entries: Vec<_> = wps_cell_image_fixture_entries()
        .into_iter()
        .map(|(name, value)| {
            (
                name,
                if name == "xl/worksheets/sheet1.xml" {
                    sheet.as_str()
                } else {
                    value
                },
            )
        })
        .collect();
    let (_dir, path) = open_fixture(&entries);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets[0].cell_images.len(), MAX_CELL_IMAGES);
    let result = sessions
        .read_range(
            &metadata.session_id,
            "sheet-1",
            &CellRange {
                start_row: MAX_CELL_IMAGES,
                end_row: MAX_CELL_IMAGES,
                start_column: 0,
                end_column: 0,
            },
        )
        .unwrap();
    assert!(
        matches!(&result.cells[0].value, Some(CellValue::String(text)) if text == "image placeholder")
    );
    assert!(result.cells[0].formula.is_some());
}

/// A valueMetadata bk may carry one rc per metadata type; XLRICHVALUE
/// still resolves when it is not the first record.
#[test]
fn resolves_rich_value_from_a_non_first_metadata_record() {
    let metadata = r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"><metadataTypes count="2"><metadataType name="XLDAPR" minSupportedVersion="120000"/><metadataType name="XLRICHVALUE" minSupportedVersion="120000"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="1"><bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="0"/></ext></extLst></bk></futureMetadata><valueMetadata count="1"><bk><rc t="1" v="7"/><rc t="2" v="0"/></bk></valueMetadata></metadata>"#;
    let entries: Vec<(&str, &str)> = rich_data_fixture_entries()
        .into_iter()
        .map(|(name, content)| {
            if name == "xl/metadata.xml" {
                (name, metadata)
            } else {
                (name, content)
            }
        })
        .collect();
    let (_dir, path) = open_fixture(&entries);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let images = &metadata.sheets[0].cell_images;
    assert_eq!(images.len(), 1);
    assert_eq!((images[0].row, images[0].column), (1, 1));
    assert_eq!(images[0].media_path, "xl/media/image1.png");
}

/// Past the per-sheet overlay cap the cell keeps its cached error: a
/// picture cell must render as the image or the error, never blank.
#[test]
fn over_cap_picture_cells_keep_the_cached_error() {
    let cells: String = (0..=MAX_CELL_IMAGES)
        .map(|index| {
            format!(
                r#"<c r="{}1" t="e" vm="1"><v>#VALUE!</v></c>"#,
                column_label(index)
            )
        })
        .collect();
    let worksheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1">{cells}</row></sheetData>
</worksheet>"#
    );
    let entries: Vec<(&str, &str)> = rich_data_fixture_entries()
        .into_iter()
        .map(|(name, content)| {
            if name == "xl/worksheets/sheet1.xml" {
                (name, worksheet.as_str())
            } else {
                (name, content)
            }
        })
        .collect();
    let (_dir, path) = open_fixture(&entries);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets[0].cell_images.len(), MAX_CELL_IMAGES);
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: MAX_CELL_IMAGES,
    };
    let result = sessions
        .read_range(&metadata.session_id, "sheet-1", &range)
        .unwrap();
    // Within the cap: suppressed. The one past it: error preserved.
    assert!(
        !result
            .cells
            .iter()
            .any(|cell| cell.column < MAX_CELL_IMAGES && cell.value.is_some())
    );
    assert!(result.cells.iter().any(|cell| {
        cell.column == MAX_CELL_IMAGES
            && matches!(&cell.value, Some(CellValue::String(text)) if text == "#VALUE!")
    }));
}

fn column_label(mut index: usize) -> String {
    let mut label = String::new();
    loop {
        label.insert(0, (b'A' + (index % 26) as u8) as char);
        if index < 26 {
            return label;
        }
        index = index / 26 - 1;
    }
}

#[test]
fn vm_without_rich_data_parts_keeps_the_cached_error() {
    let entries = rich_data_fixture_entries();
    let kept: Vec<(&str, &str)> = entries
        .into_iter()
        .filter(|(name, _)| !name.contains("richData") && *name != "xl/metadata.xml")
        .collect();
    let (_dir, path) = open_fixture(&kept);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert!(metadata.sheets[0].cell_images.is_empty());
    let range = CellRange {
        start_row: 0,
        end_row: 1,
        start_column: 0,
        end_column: 2,
    };
    let result = sessions
        .read_range(&metadata.session_id, "sheet-1", &range)
        .unwrap();
    assert!(result.cells.iter().any(|cell| {
        cell.row == 1
            && cell.column == 1
            && matches!(&cell.value, Some(CellValue::String(text)) if text == "#VALUE!")
    }));
}

#[test]
fn sheet_state_maps_hidden_and_very_hidden() {
    let sheet_xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#;
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="2"/></bookViews><sheets><sheet name="A" sheetId="1" r:id="rId1"/><sheet name="B" sheetId="2" state="hidden" r:id="rId2"/><sheet name="C" sheetId="3" state="veryHidden" r:id="rId3"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", sheet_xml),
        ("xl/worksheets/sheet2.xml", sheet_xml),
        ("xl/worksheets/sheet3.xml", sheet_xml),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let flags: Vec<(bool, bool)> = metadata
        .sheets
        .iter()
        .map(|sheet| (sheet.hidden, sheet.very_hidden))
        .collect();
    assert_eq!(flags, vec![(false, false), (true, false), (true, true)]);
    assert_eq!(metadata.active_tab, 2);
    let json = serde_json::to_string(&metadata.sheets[2]).unwrap();
    assert!(json.contains("\"veryHidden\":true"));
    let json = serde_json::to_string(&metadata.sheets[1]).unwrap();
    assert!(!json.contains("veryHidden"));
}

pub(crate) fn open_fixture(entries: &[(&str, &str)]) -> (tempfile::TempDir, PathBuf) {
    let entries: Vec<(&str, &[u8])> = entries
        .iter()
        .map(|(name, content)| (*name, content.as_bytes()))
        .collect();
    open_fixture_bytes(&entries)
}

pub(crate) fn open_fixture_bytes(entries: &[(&str, &[u8])]) -> (tempfile::TempDir, PathBuf) {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("fixture.xlsx");
    let mut writer = zip::ZipWriter::new(File::create(&path).unwrap());
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for (name, content) in entries {
        writer.start_file(*name, options).unwrap();
        writer.write_all(content).unwrap();
    }
    writer.finish().unwrap();
    (dir, path)
}

fn encode_part(xml: &str, label: &str) -> Vec<u8> {
    match label {
        "UTF-16" => {
            let mut bytes = vec![0xFF, 0xFE];
            bytes.extend(xml.encode_utf16().flat_map(u16::to_le_bytes));
            bytes
        }
        _ => xml
            .chars()
            .map(|c| u8::try_from(u32::from(c)).expect("latin-1 text"))
            .collect(),
    }
}

fn non_utf8_workbook_strings(label: &str) -> Vec<String> {
    let declaration = format!(r#"<?xml version="1.0" encoding="{label}"?>"#);
    let part = |body: &str| encode_part(&format!("{declaration}{body}"), label);
    let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let shared = part(
        r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>Crème brûlée</t></si></sst>"#,
    );
    let sheet = part(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is><t>Façade</t></is></c></row></sheetData></worksheet>"#,
    );
    let (_dir, path) = open_fixture_bytes(&[
        ("xl/workbook.xml", workbook.as_bytes()),
        ("xl/_rels/workbook.xml.rels", rels.as_bytes()),
        ("xl/sharedStrings.xml", &shared),
        ("xl/worksheets/sheet1.xml", &sheet),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 1,
    };
    let result = sessions
        .read_range(&metadata.session_id, "sheet-1", &range)
        .unwrap();
    let mut texts = Vec::new();
    for cell in &result.cells {
        match &cell.value {
            Some(CellValue::String(text)) => texts.push(text.clone()),
            other => panic!("unexpected {other:?}"),
        }
    }
    texts
}

#[test]
fn reads_utf16_parts_with_a_bom() {
    assert_eq!(
        non_utf8_workbook_strings("UTF-16"),
        ["Crème brûlée", "Façade"]
    );
}

#[test]
fn reads_parts_declared_as_a_legacy_code_page() {
    assert_eq!(
        non_utf8_workbook_strings("windows-1252"),
        ["Crème brûlée", "Façade"]
    );
}

/// Writers that never update `<dimension>` leave `ref="A1"` on sheets
/// with real data (POI SXSSF et al.); the extent must be measured, not
/// trusted, or every cell outside A1 is unreachable.
#[test]
fn stale_single_cell_dimension_is_remeasured() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1"/>
<sheetData><row r="3"><c r="C3"><v>7</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets[0].row_count, 3);
    assert_eq!(metadata.sheets[0].column_count, 3);
}

fn open_single_sheet(sheet_xml: &str) -> WorkbookMetadata {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", sheet_xml),
    ]);
    let mut sessions = WorkbookSessions::new();
    sessions.open(&path).unwrap()
}

/// The validation rules the sidecar reads out of a worksheet.
fn data_validations_of(sheet_xml: &str) -> Vec<DataValidationRule> {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", sheet_xml),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let range = CellRange {
        start_row: 0,
        end_row: 99,
        start_column: 0,
        end_column: 9,
    };
    let result = sessions
        .read_range(&metadata.session_id, "sheet-1", &range)
        .unwrap();
    result.data_validations
}

/// The x14 form of a rule only counts inside Excel's x14 data-validation
/// extension; in the conditional-formatting extension Excel ignores it, so
/// the reader does too.
#[test]
fn reads_x14_validations_only_from_the_data_validation_extension() {
    let rules = r#"<x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1">
<x14:dataValidation type="list"><x14:formula1><xm:f>Lookup!$A$1</xm:f></x14:formula1><xm:sqref>C1:C9</xm:sqref></x14:dataValidation>
</x14:dataValidations>"#;
    let in_dv_ext = data_validations_of(&format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:J100"/>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<extLst><ext uri="{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">{rules}</ext></extLst>
</worksheet>"#
    ));
    assert_eq!(in_dv_ext.len(), 1);
    assert_eq!(in_dv_ext[0].rule_type, "list");
    assert_eq!(in_dv_ext[0].formulas, vec!["Lookup!$A$1".to_owned()]);

    let in_cf_ext = data_validations_of(&format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:J100"/>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<extLst><ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">{rules}</ext></extLst>
</worksheet>"#
    ));
    assert!(in_cf_ext.is_empty());
}

/// A few far-apart cells make a huge bounding box; the host's load gates
/// need the stored count, not the box.
#[test]
fn sparse_sheet_reports_stored_cells_not_bounding_box() {
    let metadata = open_single_sheet(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:ZZ50000"/>
<sheetData>
<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="s"><v>0</v></c></row>
<row r="50000"><c r="ZZ50000"><f>A1+1</f><v>2</v></c></row>
</sheetData>
</worksheet>"#,
    );
    let sheet = &metadata.sheets[0];
    assert_eq!(sheet.row_count, 50_000);
    assert_eq!(sheet.column_count, 702);
    assert_eq!(sheet.stored_cell_count, Some(3));
}

/// Styled-only and inline-string cells are stored cells; empty `<c/>` and
/// `<c></c>` placeholders without a style are not.
#[test]
fn stored_cell_count_includes_style_only_cells() {
    let metadata = open_single_sheet(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:F2"/>
<sheetData>
<row r="1"><c r="A1" s="2"/><c r="B1"/><c r="C1" s="1"><v>3</v></c><c r="D1" t="inlineStr"><is><t>x</t></is></c><c r="E1"></c><c r="F1" s="3"></c></row>
<row r="2"><c r="A2"><f>1+1</f></c></row>
</sheetData>
</worksheet>"#,
    );
    let sheet = &metadata.sheets[0];
    assert_eq!(sheet.stored_cell_count, Some(5));
    assert_eq!(sheet.value_cell_count, Some(3));
    assert_eq!(
        (sheet.value_row_count, sheet.value_column_count),
        (Some(2), Some(4))
    );
}

/// Style-only blanks padding below the data and a stray formatted cell far
/// away inflate the stored count and the box, but not the value extent.
#[test]
fn value_extent_ignores_style_only_cells() {
    let metadata = open_single_sheet(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:C1048000"/>
<sheetData>
<row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"><v>2</v></c></row>
<row r="2"><c r="A2" s="1"/><c r="B2" s="1"/><c r="C2" s="1"/></row>
<row r="1048000"><c r="C1048000" s="1"/></row>
</sheetData>
</worksheet>"#,
    );
    let sheet = &metadata.sheets[0];
    assert_eq!((sheet.row_count, sheet.column_count), (1_048_000, 3));
    assert_eq!(sheet.stored_cell_count, Some(6));
    assert_eq!(sheet.value_cell_count, Some(2));
    assert_eq!(
        (sheet.value_row_count, sheet.value_column_count),
        (Some(1), Some(2))
    );
}

/// A trusted (large) dimension still yields the real stored count — the
/// walk only switches to count-only mode.
#[test]
fn trusted_dimension_still_counts_stored_cells() {
    let mut rows = String::new();
    for row in 1..=120 {
        rows.push_str(&format!(
            r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}" s="1"/></row>"#
        ));
    }
    let metadata = open_single_sheet(&format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:J1200"/>
<sheetData>{rows}</sheetData>
</worksheet>"#
    ));
    let sheet = &metadata.sheets[0];
    assert_eq!((sheet.row_count, sheet.column_count), (1_200, 10));
    assert_eq!(sheet.stored_cell_count, Some(240));
    assert_eq!(sheet.value_cell_count, Some(120));
    assert_eq!(
        (sheet.value_row_count, sheet.value_column_count),
        (Some(120), Some(1))
    );
}

/// Counting on trusted dimensions is paid for by one workbook-wide budget:
/// the sheet that exhausts it and every later sheet report no count.
#[test]
fn stored_cell_budget_is_shared_across_sheets() {
    let sheet = |cells: usize| {
        let row = (1..=cells)
            .map(|column| {
                format!(
                    r#"<c r="{}1"><v>1</v></c>"#,
                    (b'A' + column as u8 - 1) as char
                )
            })
            .collect::<String>();
        format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:Z1000"/><sheetData><row r="1">{row}</row></sheetData></worksheet>"#
        )
    };
    let (_dir, path) = open_fixture(&[
        ("xl/worksheets/sheet1.xml", &sheet(4)),
        ("xl/worksheets/sheet2.xml", &sheet(3)),
        ("xl/worksheets/sheet3.xml", &sheet(2)),
    ]);
    let mut archive = ZipArchive::new(File::open(&path).unwrap()).unwrap();
    let colors = ColorContext::default();
    let mut budget = 5usize;
    let first = read_sheet_dimensions(
        &mut archive,
        "xl/worksheets/sheet1.xml",
        &colors,
        &mut budget,
    )
    .unwrap();
    assert_eq!(first.stored_cell_count, Some(4));
    assert_eq!(budget, 1);
    let second = read_sheet_dimensions(
        &mut archive,
        "xl/worksheets/sheet2.xml",
        &colors,
        &mut budget,
    )
    .unwrap();
    assert_eq!(second.stored_cell_count, None);
    assert_eq!(second.value_cell_count, None);
    assert_eq!(second.value_extent, None);
    assert_eq!((second.row_count, second.column_count), (1_000, 26));
    assert_eq!(budget, 0);
    let third = read_sheet_dimensions(
        &mut archive,
        "xl/worksheets/sheet3.xml",
        &colors,
        &mut budget,
    )
    .unwrap();
    assert_eq!(third.stored_cell_count, None);
}

/// A malformed dimension ref degrades to "measure the sheet", not a
/// workbook-open failure.
#[test]
fn malformed_dimension_ref_is_ignored() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="1:20"/>
<sheetData><row r="2"><c r="B2"><v>1</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets[0].row_count, 2);
    assert_eq!(metadata.sheets[0].column_count, 2);
}

#[test]
fn parses_sheet_view_right_to_left() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="R" sheetId="1" r:id="rId1"/><sheet name="L" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
</worksheet>"#,
        ),
        (
            "xl/worksheets/sheet2.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetViews><sheetView workbookViewId="0"/></sheetViews>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert!(metadata.sheets[0].right_to_left);
    assert!(!metadata.sheets[1].right_to_left);
}

fn view_position_of(sheet_xml: &str) -> Option<SheetViewPosition> {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", sheet_xml),
    ]);
    let mut sessions = WorkbookSessions::new();
    sessions.open(&path).unwrap().sheets.remove(0).view_position
}

fn worksheet_with(views: &str, tail: &str) -> String {
    format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{views}<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>{tail}</worksheet>"#
    )
}

#[test]
fn reads_where_a_sheet_was_left() {
    let plain = view_position_of(&worksheet_with(
        r#"<sheetViews><sheetView tabSelected="1" topLeftCell="C41" workbookViewId="0"><selection activeCell="F46" sqref="F46:G48"/></sheetView></sheetViews>"#,
        "",
    ))
    .unwrap();
    assert_eq!(plain.top_left_cell.as_deref(), Some("C41"));
    assert_eq!(plain.active_cell.as_deref(), Some("F46"));
    assert_eq!(plain.sqref.as_deref(), Some("F46:G48"));
    assert!(plain.tab_selected);

    assert_eq!(
        view_position_of(&worksheet_with(
            r#"<sheetViews><sheetView workbookViewId="0"/></sheetViews>"#,
            ""
        )),
        None
    );
    assert_eq!(view_position_of(&worksheet_with("", "")), None);

    let long = vec!["A1"; 900].join(" ");
    let oversized = view_position_of(&worksheet_with(
        &format!(
            r#"<sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="{long}"/></sheetView></sheetViews>"#
        ),
        "",
    ))
    .unwrap();
    assert_eq!(oversized.active_cell.as_deref(), Some("A1"));
    assert_eq!(oversized.sqref, None);
}

#[test]
fn frozen_panes_give_the_scrolling_pane_and_its_selection() {
    let frozen = view_position_of(&worksheet_with(
        r#"<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="D30" activePane="bottomRight" state="frozen"/><selection pane="topRight" activeCell="B1" sqref="B1"/><selection pane="bottomLeft" activeCell="A3" sqref="A3"/><selection pane="bottomRight" activeCell="E35" sqref="E35:F36"/></sheetView></sheetViews>"#,
        "",
    ))
    .unwrap();
    assert_eq!(frozen.top_left_cell.as_deref(), Some("D30"));
    assert_eq!(frozen.active_cell.as_deref(), Some("E35"));
    assert_eq!(frozen.sqref.as_deref(), Some("E35:F36"));
    assert!(!frozen.tab_selected);

    // a split that is not frozen scrolls its top-left pane from the sheetView's own cell
    let split = view_position_of(&worksheet_with(
        r#"<sheetViews><sheetView topLeftCell="B7" workbookViewId="0"><pane ySplit="2000" topLeftCell="A40" activePane="bottomLeft" state="split"/><selection activeCell="B8" sqref="B8"/><selection pane="bottomLeft" activeCell="C44" sqref="C44"/></sheetView></sheetViews>"#,
        "",
    ))
    .unwrap();
    assert_eq!(split.top_left_cell.as_deref(), Some("B7"));
    assert_eq!(split.active_cell.as_deref(), Some("C44"));
}

#[test]
fn only_the_first_sheet_view_says_where_the_sheet_was_left() {
    let position = view_position_of(&worksheet_with(
        r#"<sheetViews><sheetView topLeftCell="A9" workbookViewId="0"/><sheetView topLeftCell="Z99" workbookViewId="1"><selection activeCell="Z99" sqref="Z99"/></sheetView></sheetViews>"#,
        r#"<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}"><pane ySplit="1" topLeftCell="A77" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A77" sqref="A77"/></customSheetView></customSheetViews>"#,
    ))
    .unwrap();
    assert_eq!(position.top_left_cell.as_deref(), Some("A9"));
    assert_eq!(position.active_cell, None);
    assert_eq!(position.sqref, None);
}

/// OpenXML-SDK writers leave a stale single-row dimension (A1:G1) behind;
/// trusting it hides every following data row.
#[test]
fn stale_single_row_dimension_is_remeasured() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:G1"/>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="4"><c r="I4"><v>2</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets[0].row_count, 4);
    assert_eq!(metadata.sheets[0].column_count, 9);
}

/// Small multi-row dimensions can be stale too (tdf113271 declares
/// A1:F5 over 462 rows); they are cheap to verify by scanning.
#[test]
fn stale_small_dimension_is_remeasured() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:F5"/>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="40"><c r="C40"><v>2</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets[0].row_count, 40);
    assert_eq!(metadata.sheets[0].column_count, 6);
}

/// A <dimension> reaching the last column (A1:XFD32, written by Yozo Office)
/// declares the whole sheet width; trusting it would give the grid 16384
/// columns and make every whole-sheet scan (Find) walk half a million cells.
#[test]
fn full_width_dimension_is_remeasured() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="A1:XFD32"/>
<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="K1"><v>2</v></c></row><row r="3"><c r="C3"><v>3</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets[0].row_count, 32);
    assert_eq!(metadata.sheets[0].column_count, 11);
}

/// Non-conformant packages (tdf131575, written by old .NET tooling) use
/// '\' entry separators, case-drifted names, and leading-'/' rel targets;
/// Excel opens them, so entry lookup must tolerate all three.
#[test]
fn opens_backslash_and_case_drifted_package() {
    let (_dir, path) = open_fixture(&[
        (
            r"xl\workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            r"xl\_rels\workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="/xl/sharedStrings.xml"/></Relationships>"#,
        ),
        (
            r"xl\sharedstrings.xml",
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>hello</t></si></sst>"#,
        ),
        (
            r"xl\worksheets\sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>7</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets.len(), 1);
    assert_eq!(metadata.sheets[0].row_count, 1);
    assert_eq!(metadata.sheets[0].column_count, 2);
}

/// genoffice#196: a producer wrote every entry as `/xl/...`. The names never
/// leave the archive, so they only need to stay inside the package root.
#[test]
fn opens_leading_slash_package() {
    let (_dir, path) = open_fixture(&[
        (
            "/xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "/xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "./xl//worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" state="frozen"/></sheetView></sheetViews><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="2"><c r="A2"><v>3</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets.len(), 1);
    assert_eq!(metadata.sheets[0].row_count, 2);
    assert_eq!(metadata.sheets[0].column_count, 2);
    let freeze = metadata.sheets[0].freeze.as_ref().unwrap();
    assert_eq!((freeze.frozen_rows, freeze.frozen_columns), (1, 1));
}

#[test]
fn rejects_entries_escaping_the_package() {
    let (_dir, path) = open_fixture(&[("xl/../../evil.xml", "<e/>")]);
    let error = WorkbookSessions::new().open(&path).unwrap_err();
    assert!(error.to_string().contains("unsafe ZIP path"));
}

/// Theme substitution keeps rendering on the theme latin face, but the
/// literal cached Normal-font name and the theme's minor <a:ea> face
/// still reach the wire — the renderer needs them for the column MDW.
#[test]
fn normal_font_name_survives_theme_substitution() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#,
        ),
        (
            "xl/theme/theme1.xml",
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Yu Gothic"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="ＭＳ Ｐゴシック"/><scheme val="minor"/></font></fonts><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.styles[0].font_family.as_deref(), Some("Calibri"));
    assert_eq!(
        metadata.normal_font_name.as_deref(),
        Some("ＭＳ Ｐゴシック")
    );
    let theme_fonts = metadata.theme_fonts.as_ref().unwrap();
    assert_eq!(theme_fonts.minor_ea.as_deref(), Some("Yu Gothic"));
    let json = serde_json::to_string(&metadata).unwrap();
    assert!(json.contains("\"normalFontName\""));
    assert!(json.contains("\"minorEa\""));
}

/// An empty <v/> on a t="s" cell degrades to a valueless styled cell;
/// erroring used to blank every cell of the sheet.
#[test]
fn empty_shared_string_value_keeps_sheet_readable() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/sharedStrings.xml",
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>Partner ID</t></si></sst>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v/></c><c r="C1" t="s"><v>99</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 2,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    assert_eq!(result.cells.len(), 1);
    assert!(
        matches!(&result.cells[0].value, Some(CellValue::String(text)) if text == "Partner ID")
    );
}

#[test]
fn reads_saved_print_settings_and_print_names() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'S'!$A$1:$C$4</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">'S'!$1:$2</definedName><definedName name="Visible">S!$A$1</definedName></definedNames></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
<customSheetViews><customSheetView guid="{1}"><pageSetup paperSize="1" orientation="landscape"/><headerFooter><oddHeader>decoy</oddHeader></headerFooter></customSheetView></customSheetViews>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<printOptions gridLines="1" headings="true"/>
<pageMargins left="0.25" right="0.3" top="0.75" bottom="0.8" header="0.3" footer="0.4"/>
<pageSetup paperSize="9" scale="65" fitToWidth="2" fitToHeight="0" orientation="landscape"/>
<headerFooter><oddHeader>&amp;CBudget &amp;A</oddHeader><oddFooter>&amp;CSeite &amp;P von &amp;N</oddFooter></headerFooter>
</worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(
        metadata.sheets[0].print_area.as_deref(),
        Some("'S'!$A$1:$C$4")
    );
    assert_eq!(
        metadata.sheets[0].print_titles.as_deref(),
        Some("'S'!$1:$2")
    );
    assert_eq!(metadata.defined_names.len(), 1);
    assert_eq!(metadata.defined_names[0].name, "Visible");
    // The _xlnm print names above are localSheetId-scoped even though the
    // modeled defined_names omit them — the duplicate gate keys off this.
    assert!(metadata.sheets[0].has_scoped_defined_names);
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let setup = result.page_setup.expect("page setup");
    assert_eq!(setup.orientation.as_deref(), Some("landscape"));
    assert_eq!(setup.paper_size, Some(9));
    assert_eq!(setup.scale, Some(65));
    assert_eq!(setup.fit_to_width, Some(2));
    assert_eq!(setup.fit_to_height, Some(0));
    assert!(setup.fit_to_page);
    assert!(setup.print_gridlines);
    assert!(setup.print_headings);
    let margins = setup.margins.expect("margins");
    assert_eq!(margins.left, 0.25);
    assert_eq!(margins.footer, 0.4);
    assert_eq!(setup.odd_header.as_deref(), Some("&CBudget &A"));
    assert_eq!(setup.odd_footer.as_deref(), Some("&CSeite &P von &N"));
}

/// differentOddEven/differentFirst plus all six section texts come
/// through, and `<legacyDrawingHF>` resolves its VML shapes to media
/// parts fetchable through read_media (a comment shape in the same VML
/// part and an oversized picture are ignored).
#[test]
fn reads_header_footer_variants_and_pictures() {
    let big_picture = "x".repeat(2 * 1024 * 1024 + 1);
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<headerFooter differentOddEven="1" differentFirst="true" scaleWithDoc="0"><oddHeader>&amp;L&amp;G&amp;COdd</oddHeader><oddFooter>&amp;P</oddFooter><evenHeader>&amp;CEven</evenHeader><evenFooter>&amp;R&amp;G</evenFooter><firstHeader>&amp;CFirst</firstHeader><firstFooter>&amp;L&amp;D</firstFooter></headerFooter>
<legacyDrawingHF r:id="rId7"/>
</worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing2.vml"/></Relationships>"#,
        ),
        (
            "xl/drawings/vmlDrawing2.vml",
            r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" path="m@4@5l@4@11@9@11@9@5xe"/>
<v:shape id="LH" o:spid="_x0000_s3073" type="#_x0000_t75" style='position:absolute;margin-left:0;margin-top:0;width:442.5pt;height:43.5pt;z-index:1'><v:imagedata o:relid="rId1" o:title="logo"/></v:shape>
<v:shape id="RFEVEN" type="#_x0000_t75" style='width:1in;height:0.5in'><v:imagedata o:relid="rId2"/></v:shape>
<v:shape id="CH" type="#_x0000_t75" style='width:100pt;height:50pt'><v:imagedata o:relid="rId3"/></v:shape>
<v:shape id="Comment_x0020_1" type="#_x0000_t202" style='width:100pt;height:50pt'><x:ClientData ObjectType="Note"/></v:shape>
</xml>"##,
        ),
        (
            "xl/drawings/_rels/vmlDrawing2.vml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.jpeg"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image3.png"/></Relationships>"#,
        ),
        ("xl/media/image1.png", "PNG-BYTES"),
        ("xl/media/image2.jpeg", "JPEG-BYTES"),
        ("xl/media/image3.png", big_picture.as_str()),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let setup = result.page_setup.expect("page setup");
    assert!(setup.different_odd_even);
    assert!(setup.different_first);
    assert!(setup.header_footer_fixed_size);
    assert_eq!(setup.odd_header.as_deref(), Some("&L&G&COdd"));
    assert_eq!(setup.odd_footer.as_deref(), Some("&P"));
    assert_eq!(setup.even_header.as_deref(), Some("&CEven"));
    assert_eq!(setup.even_footer.as_deref(), Some("&R&G"));
    assert_eq!(setup.first_header.as_deref(), Some("&CFirst"));
    assert_eq!(setup.first_footer.as_deref(), Some("&L&D"));
    let pictures = &setup.header_footer_pictures;
    assert_eq!(pictures.len(), 2, "{pictures:?}");
    assert_eq!(pictures[0].position, "LH");
    assert_eq!(pictures[0].width_pt, 442.5);
    assert_eq!(pictures[0].height_pt, 43.5);
    assert_eq!(pictures[0].media_type, "image/png");
    assert_eq!(pictures[1].position, "RFEVEN");
    assert_eq!(pictures[1].width_pt, 72.0);
    assert_eq!(pictures[1].height_pt, 36.0);
    assert_eq!(pictures[1].media_type, "image/jpeg");
    let media = sessions
        .read_media(&metadata.session_id, &pictures[0].id)
        .unwrap();
    assert_eq!(media.media_type, "image/png");
    assert_eq!(media.base64, {
        use base64::Engine;
        base64::engine::general_purpose::STANDARD.encode("PNG-BYTES")
    });
    let json = serde_json::to_string(&setup).unwrap();
    assert!(json.contains("\"differentOddEven\":true"));
    assert!(json.contains("\"headerFooterFixedSize\":true"));
    assert!(json.contains("\"headerFooterPictures\""));
    assert!(!json.contains("mediaPath"));
    assert!(
        sessions
            .read_media(&metadata.session_id, "hf-picture-0-ch")
            .is_err()
    );
}

/// The wire caps header/footer text at 500 UTF-16 code units (JS string
/// length); an emoji-laden header must come out within that bound or the
/// schema rejects the whole range read.
#[test]
fn caps_header_text_by_utf16_length() {
    let emoji_header = "😀".repeat(300);
    let worksheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<headerFooter><oddHeader>{emoji_header}</oddHeader></headerFooter>
</worksheet>"#
    );
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", worksheet.as_str()),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let header = result.page_setup.unwrap().odd_header.unwrap();
    assert_eq!(header.encode_utf16().count(), 500);
    assert!(header.chars().all(|character| character == '😀'));
}

/// Fully `x:`-prefixed table parts (common .NET writers) must still parse.
#[test]
fn prefixed_table_part_is_parsed() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row></x:sheetData><x:tableParts count="1"><x:tablePart r:id="rId2"/></x:tableParts></x:worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#,
        ),
        (
            "xl/tables/table1.xml",
            r#"<x:table xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="ReportTable" displayName="ReportTable" ref="A1:I4" headerRowCount="1"><x:tableColumns count="2"><x:tableColumn id="1" name="Unit"/><x:tableColumn id="2" name="Goal"/></x:tableColumns><x:tableStyleInfo name="TableStyleMedium1" showRowStripes="1"/></x:table>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let table = &metadata.sheets[0].tables[0];
    assert_eq!(table.name.as_deref(), Some("ReportTable"));
    assert_eq!(table.columns, vec!["Unit", "Goal"]);
    assert_eq!(table.range.end_row, 3);
    assert_eq!(table.range.end_column, 8);
    // Medium 1-7 stripe against a white body: no second band.
    assert!(table.second_row_stripe_fill.is_none());
}

/// Medium 8-14 fill both bands (Excel Medium9: accent tint 0.6
/// alternating with 0.8); dropping the second band left even data rows
/// white (50867_with_table).
#[test]
fn medium_full_color_styles_fill_both_row_bands() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1" t="str"><v>a</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId2"/></tableParts></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#,
        ),
        (
            "xl/tables/table1.xml",
            r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:C3"><tableColumns count="1"><tableColumn id="1" name="a"/></tableColumns><tableStyleInfo name="TableStyleMedium9" showRowStripes="1"/></table>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let table = &metadata.sheets[0].tables[0];
    let base = DEFAULT_ACCENTS[0];
    assert_eq!(
        table.stripe_fill.as_deref(),
        Some(visuals::tint_to_hex(base, 0.6).as_str())
    );
    assert_eq!(
        table.second_row_stripe_fill.as_deref(),
        Some(visuals::tint_to_hex(base, 0.8).as_str())
    );
    assert_eq!(
        table.total_row_fill.as_deref(),
        Some(rgb_hex(base).as_str())
    );
    assert_eq!(table.total_row_font_color.as_deref(), Some("#FFFFFF"));
}

/// Negative tints must reproduce Excel's HSL shading: the totals band of
/// the Dark block and the Light-block text were pixel-measured on the
/// classic theme's accent1 (#4F81BD). Excel quantizes HSL to 0-240, so
/// allow one 1/255 step per channel.
#[test]
fn tint_matches_excel_shades() {
    fn assert_close(actual: &str, expected: &str) {
        let channel =
            |hex: &str, at: usize| i32::from_str_radix(&hex[at..at + 2], 16).expect("hex channel");
        for at in [1, 3, 5] {
            assert!(
                (channel(actual, at) - channel(expected, at)).abs() <= 1,
                "{actual} != {expected}"
            );
        }
    }
    let accent1 = (0x4F, 0x81, 0xBD);
    assert_close(&visuals::tint_to_hex(accent1, -0.25), "#366092");
    assert_close(&visuals::tint_to_hex(accent1, -0.5), "#244062");
    assert_close(&visuals::tint_to_hex(accent1, 0.6), "#B8CCE4");
    assert_close(&visuals::tint_to_hex(accent1, 0.8), "#DCE6F1");
    assert_close(&visuals::tint_to_hex((0, 0, 0), 0.85), "#D9D9D9");
}

/// Built-in family rules, per the Excel calibration workbook
/// (genoffice-sample/sheets/calib): totals bands, dk1-gray Medium 15-21
/// stripes, tinted Medium 22-28, solid Dark bodies, paired Dark 8-11.
#[test]
fn builtin_palette_matches_calibration() {
    let colors = ColorContext::default();
    let accent1 = DEFAULT_ACCENTS[0];

    let light2 = builtin_table_palette(Some("TableStyleLight2"), &colors);
    assert!(light2.header_fill.is_none());
    assert_eq!(
        light2.header_font_color,
        Some(visuals::tint_to_hex(accent1, -0.25))
    );
    assert_eq!(light2.stripe_fill, Some(visuals::tint_to_hex(accent1, 0.8)));
    assert_eq!(light2.total_row_border_style.as_deref(), Some("thin"));
    assert_eq!(light2.total_row_border_color, Some(rgb_hex(accent1)));
    assert!(light2.total_row_fill.is_none());

    // Light 15-21 headers are plain dk1, not accent-colored, and the
    // whole table carries a thin accent grid (outline + inner rules).
    let light16 = builtin_table_palette(Some("TableStyleLight16"), &colors);
    assert_eq!(light16.header_font_color.as_deref(), Some("#000000"));
    assert_eq!(light16.total_row_border_style.as_deref(), Some("double"));
    assert_eq!(light16.whole_table_border_color, Some(rgb_hex(accent1)));
    assert_eq!(light16.whole_table_border_style.as_deref(), Some("thin"));
    assert_eq!(
        light16.inner_horizontal_border_color,
        Some(rgb_hex(accent1))
    );
    assert_eq!(light16.inner_vertical_border_color, Some(rgb_hex(accent1)));

    let medium2 = builtin_table_palette(Some("TableStyleMedium2"), &colors);
    assert_eq!(medium2.header_fill, Some(rgb_hex(accent1)));
    assert!(medium2.total_row_fill.is_none());
    assert_eq!(medium2.total_row_border_style.as_deref(), Some("double"));
    assert_eq!(medium2.total_row_border_color, Some(rgb_hex(accent1)));

    // Medium 15-21 stripe in dk1 gray and rule the totals band in dk1.
    let medium16 = builtin_table_palette(Some("TableStyleMedium16"), &colors);
    assert_eq!(medium16.header_fill, Some(rgb_hex(accent1)));
    assert_eq!(medium16.stripe_fill.as_deref(), Some("#D9D9D9"));
    assert_eq!(medium16.total_row_border_color.as_deref(), Some("#000000"));

    let medium23 = builtin_table_palette(Some("TableStyleMedium23"), &colors);
    assert_eq!(
        medium23.header_fill,
        Some(visuals::tint_to_hex(accent1, 0.8))
    );
    assert_eq!(medium23.header_font_color.as_deref(), Some("#000000"));
    assert_eq!(
        medium23.whole_table_fill,
        Some(visuals::tint_to_hex(accent1, 0.8))
    );
    assert_eq!(
        medium23.total_row_fill,
        Some(visuals::tint_to_hex(accent1, 0.8))
    );
    assert_eq!(medium23.total_row_border_style.as_deref(), Some("medium"));

    let dark2 = builtin_table_palette(Some("TableStyleDark2"), &colors);
    assert_eq!(dark2.header_fill.as_deref(), Some("#000000"));
    assert_eq!(dark2.whole_table_fill, Some(rgb_hex(accent1)));
    assert_eq!(
        dark2.stripe_fill,
        Some(visuals::tint_to_hex(accent1, -0.25))
    );
    assert_eq!(
        dark2.total_row_fill,
        Some(visuals::tint_to_hex(accent1, -0.5))
    );
    assert_eq!(dark2.body_font_color.as_deref(), Some("#FFFFFF"));
    assert_eq!(dark2.total_row_font_color.as_deref(), Some("#FFFFFF"));

    // Dark 10 pairs an accent4 header with accent3 bands.
    let dark10 = builtin_table_palette(Some("TableStyleDark10"), &colors);
    assert_eq!(dark10.header_fill, Some(rgb_hex(DEFAULT_ACCENTS[3])));
    assert_eq!(
        dark10.stripe_fill,
        Some(visuals::tint_to_hex(DEFAULT_ACCENTS[2], 0.6))
    );
    assert_eq!(dark10.total_row_border_color.as_deref(), Some("#000000"));

    // dk1 members tint 0.05 lighter than the accent members.
    let light1 = builtin_table_palette(Some("TableStyleLight1"), &colors);
    assert_eq!(light1.stripe_fill.as_deref(), Some("#D9D9D9"));

    // Out-of-range family numbers must not panic on accent lookup.
    let _ = builtin_table_palette(Some("TableStyleDark12"), &colors);
    assert!(builtin_table_palette(None, &colors).header_fill.is_none());
}

#[test]
fn parses_workbook_pr_date1904() {
    let sheet_xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#;
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="1"/><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", sheet_xml),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert!(metadata.date1904);
}

#[test]
fn parses_workbook_view_active_tab() {
    let sheet_xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#;
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="1"/></bookViews><sheets><sheet name="A" sheetId="1" r:id="rId1"/><sheet name="B" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", sheet_xml),
        ("xl/worksheets/sheet2.xml", sheet_xml),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.active_tab, 1);
}

/// POI writes explicit off-flags as non-self-closing <strike val="0">;
/// rich-run boolean properties must honor val, not mere presence.
#[test]
fn rich_run_bool_props_honor_val_zero() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/sharedStrings.xml",
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><r><rPr><b val="0"></b><i val="0"></i><strike val="0"></strike><u val="none"></u><sz val="10"/><rFont val="Arial"/></rPr><t>Last Run :</t></r><r><rPr><b/><strike/></rPr><t>on</t></r></si></sst>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let cell = &result.cells[0];
    let runs = cell.rich.as_ref().expect("rich runs");
    assert!(!runs[0].bold);
    assert!(!runs[0].italic);
    assert!(!runs[0].strikethrough);
    assert!(!runs[0].underline);
    assert!(runs[1].bold);
    assert!(runs[1].strikethrough);
}

/// rPr <vertAlign val="subscript|superscript"> must survive into the
/// wire; other values are dropped, and vertAlign alone qualifies a run
/// as formatted.
#[test]
fn rich_run_vert_align_reaches_the_wire() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/sharedStrings.xml",
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><r><t>Cr</t></r><r><rPr><vertAlign val="subscript"/></rPr><t>2</t></r><r><rPr><vertAlign val="superscript"/></rPr><t>3</t></r><r><rPr><vertAlign val="baseline"/></rPr><t>%</t></r></si></sst>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let runs = result.cells[0].rich.as_ref().expect("rich runs");
    assert_eq!(runs[0].vert_align, None);
    assert_eq!(runs[1].vert_align.as_deref(), Some("subscript"));
    assert_eq!(runs[2].vert_align.as_deref(), Some("superscript"));
    assert_eq!(runs[3].vert_align, None);
    let json = serde_json::to_value(&runs[1]).unwrap();
    assert_eq!(json["vertAlign"], "subscript");
}

/// A oneCellAnchor sizes by xdr:ext (encoded as offsets in the from
/// cell); dashes, caps, and flips ride along the shape metadata.
#[test]
fn parses_one_cell_anchor_ext_and_line_style() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rId2"/></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
        ),
        (
            "xl/drawings/drawing1.xml",
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:oneCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>342900</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>133349</xdr:rowOff></xdr:from><xdr:ext cx="1647825" cy="790576"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Line 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm flipV="1"><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="127000" cap="rnd"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="sysDot"/></a:ln></xdr:spPr></xdr:sp><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let shape = &metadata.visuals[0];
    assert_eq!(shape.kind, "shape");
    assert_eq!(shape.anchor.to_row, 8);
    assert_eq!(shape.anchor.to_column, 6);
    assert_eq!(shape.anchor.to_row_offset, 133349 + 790576);
    assert_eq!(shape.anchor.to_column_offset, 342900 + 1647825);
    assert_eq!(shape.line_dash.as_deref(), Some("sysDot"));
    assert_eq!(shape.line_cap.as_deref(), Some("rnd"));
    assert!(shape.flip_v);
    assert!(!shape.flip_h);
    assert_eq!(shape.line_width, Some(10.0));
}

/// A workbook whose first sheet is a chartsheet keeps that sheet in the
/// tab list (name and order preserved) and its absoluteAnchor-ed chart
/// flows through the visuals pipeline like a worksheet drawing.
#[test]
fn chartsheet_keeps_its_tab_and_renders_its_chart() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Chart1" sheetId="9" r:id="rId1"/><sheet name="Sheet1" sheetId="1" r:id="rId2"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/chartsheets/sheet1.xml",
            r#"<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr/><sheetViews><sheetView tabSelected="1" workbookViewId="0" zoomToFit="1"/></sheetViews><drawing r:id="rId1"/></chartsheet>"#,
        ),
        (
            "xl/chartsheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
        ),
        (
            "xl/drawings/drawing1.xml",
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9304587" cy="6077107"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#,
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#,
        ),
        (
            "xl/charts/chart1.xml",
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Bears</c:v></c:pt></c:strCache></c:strRef></c:tx><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>8</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>8</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let names: Vec<&str> = metadata
        .sheets
        .iter()
        .map(|sheet| sheet.name.as_str())
        .collect();
    assert_eq!(names, ["Chart1", "Sheet1"]);
    assert_eq!(metadata.sheets[0].id, "sheet-9");
    let chart = metadata
        .visuals
        .iter()
        .find(|visual| visual.sheet_id == "sheet-9")
        .expect("chartsheet chart visual");
    assert_eq!(chart.kind, "chart");
    assert_eq!(chart.chart_path.as_deref(), Some("xl/charts/chart1.xml"));
    let chart_types = &chart.chart.as_ref().expect("parsed chart").chart_types;
    assert_eq!(chart_types, &["barChart"]);
    // absoluteAnchor: top-left cell markers with the xdr:ext as offsets.
    assert_eq!(chart.anchor.from_row, 0);
    assert_eq!(chart.anchor.from_column, 0);
    assert_eq!(chart.anchor.from_row_offset, 0);
    assert_eq!(chart.anchor.from_column_offset, 0);
    assert_eq!(chart.anchor.to_row, 0);
    assert_eq!(chart.anchor.to_column, 0);
    assert_eq!(chart.anchor.to_row_offset, 6077107);
    assert_eq!(chart.anchor.to_column_offset, 9304587);
}

/// A bare `<oleObject>` with neither objectPr nor a VML shape still
/// surfaces as an OLE visual: the hidden drawing fallback lends its
/// anchor and is itself dropped so the object is not drawn twice.
#[test]
fn ole_object_without_anchor_borrows_the_drawing_fallback() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rId2"/><oleObjects><oleObject progId="Acrobat Document" shapeId="1025" r:id="rId3"/></oleObjects></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
        ),
        (
            "xl/drawings/drawing1.xml",
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="1025" name="Object 1" hidden="1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert!(metadata.visuals.iter().all(|visual| visual.kind != "shape"));
    let ole = metadata
        .visuals
        .iter()
        .find(|visual| visual.kind == "ole")
        .expect("ole visual");
    assert_eq!(ole.prog_id.as_deref(), Some("Acrobat Document"));
    assert!(ole.media_path.is_none());
    assert_eq!(
        (
            ole.anchor.from_row,
            ole.anchor.from_column,
            ole.anchor.to_row,
            ole.anchor.to_column
        ),
        (1, 1, 4, 3)
    );
    // Read-only: no drawing edit locator.
    assert!(ole.drawing_path.is_none() && ole.drawing_index.is_none());
}

/// A slicer graphicFrame ships as mc:AlternateContent with a text-box
/// fallback ("This shape represents a slicer..."). Excel renders the slicer,
/// so the fallback text must never surface; a read-only placeholder carrying
/// the slicer part's caption takes the frame's footprint.
#[test]
fn slicer_alternate_content_becomes_a_captioned_placeholder_not_the_fallback_text() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><drawing r:id="rId2"/></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2007/relationships/slicer" Target="../slicers/slicer1.xml"/></Relationships>"#,
        ),
        (
            "xl/slicers/slicer1.xml",
            r#"<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><slicer name="Week" cache="Slicer_Week" caption="Week of year" rowHeight="260350"/></slicers>"#,
        ),
        (
            "xl/drawings/drawing1.xml",
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>2</xdr:col><xdr:colOff>65314</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>162196</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>1397091</xdr:colOff><xdr:row>13</xdr:row><xdr:rowOff>176107</xdr:rowOff></xdr:to><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:Choice Requires="a14"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Week"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="Week"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback xmlns=""><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="598714" y="1795054"/><a:ext cx="1317172" cy="1263832"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>This shape represents a slicer. Slicers are supported in Excel 2010 or later.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor><xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="4" name="Note"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Real shape</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.visuals.len(), 2);
    let slicer = &metadata.visuals[0];
    assert_eq!(slicer.kind, "slicer");
    assert_eq!(slicer.name.as_deref(), Some("Week"));
    assert_eq!(slicer.text.as_deref(), Some("Week of year"));
    assert!(slicer.paragraphs.is_none());
    assert_eq!(
        (
            slicer.anchor.from_row,
            slicer.anchor.from_column,
            slicer.anchor.to_row,
            slicer.anchor.to_column
        ),
        (8, 2, 13, 2)
    );
    // Read-only, like OLE: no drawing edit locator.
    assert!(slicer.drawing_path.is_none() && slicer.drawing_index.is_none());
    // The neighbouring real shape is untouched and keeps its locator.
    let shape = &metadata.visuals[1];
    assert_eq!(shape.kind, "shape");
    assert_eq!(shape.text.as_deref(), Some("Real shape"));
    assert_eq!(shape.drawing_index, Some(1));
    assert!(metadata.visuals.iter().all(|visual| {
        !visual
            .text
            .as_deref()
            .unwrap_or("")
            .contains("This shape represents")
    }));
}

/// The OLE visual takes its fallback shape's place in the drawing so a
/// shape drawn after the object in Excel still paints on top of it.
#[test]
fn ole_object_keeps_the_fallback_shapes_z_order_slot() {
    let shape = |id: u32, name: &str, hidden: &str, row: u32| {
        format!(
            r#"<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{id}" name="{name}"{hidden}/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>"#,
            row + 3
        )
    };
    let drawing = format!(
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{}{}{}</xdr:wsDr>"#,
        shape(2, "Below", "", 0),
        shape(1025, "Object 1", r#" hidden="1""#, 1),
        shape(3, "Above", "", 2),
    );
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><drawing r:id="rId2"/><oleObjects><oleObject progId="Acrobat Document" shapeId="1025" r:id="rId3"/></oleObjects></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
        ),
        ("xl/drawings/drawing1.xml", drawing.as_str()),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let order: Vec<(&str, Option<&str>)> = metadata
        .visuals
        .iter()
        .map(|visual| (visual.kind.as_str(), visual.name.as_deref()))
        .collect();
    assert_eq!(
        order,
        vec![
            ("shape", Some("Below")),
            ("ole", None),
            ("shape", Some("Above"))
        ]
    );
    // The shapes keep the ids read_drawing gave them by anchor position.
    assert_eq!(metadata.visuals[0].id, "visual-1");
    assert_eq!(metadata.visuals[1].id, "ole-1");
    assert_eq!(metadata.visuals[2].id, "visual-3");
}

/// Excel 2010+ form: `mc:AlternateContent` repeats the object (x14 Choice
/// with objectPr, bare Fallback). The visual takes the objectPr anchor,
/// the preview picture behind `objectPr/@r:id`, and the hidden compat
/// fallback shape in the drawing part disappears.
#[test]
fn ole_object_with_object_pr_uses_its_anchor_and_preview() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><sheetData/><drawing r:id="rId2"/><legacyDrawing r:id="rId3"/><oleObjects><mc:AlternateContent><mc:Choice Requires="x14"><oleObject progId="Word.Document.12" shapeId="1025" r:id="rId4"><objectPr defaultSize="0" r:id="rId5"><anchor moveWithCells="1"><from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>4</xdr:col><xdr:colOff>384810</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>156210</xdr:rowOff></to></anchor></objectPr></oleObject></mc:Choice><mc:Fallback><oleObject progId="Word.Document.12" shapeId="1025" r:id="rId4"/></mc:Fallback></mc:AlternateContent></oleObjects></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/oleObject1.bin"/><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.emf"/></Relationships>"#,
        ),
        (
            "xl/drawings/drawing1.xml",
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>384810</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>156210</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="1025" name="Object 1" hidden="1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
        ),
        (
            "xl/drawings/vmlDrawing1.vml",
            r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" filled="f" stroked="f"/><v:shape id="_x0000_s1025" type="#_x0000_t75" style="position:absolute" filled="t" fillcolor="window [65]" stroked="t" strokecolor="windowText [64]"><v:imagedata o:relid="rId1" o:title=""/><x:ClientData ObjectType="Pict"><x:Anchor>1, 0, 1, 0, 4, 101, 3, 41</x:Anchor></x:ClientData></v:shape></xml>"##,
        ),
        (
            "xl/drawings/_rels/vmlDrawing1.vml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image9.emf"/></Relationships>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.visuals.len(), 1, "fallback shape must be dropped");
    let ole = &metadata.visuals[0];
    assert_eq!(ole.kind, "ole");
    assert_eq!(ole.prog_id.as_deref(), Some("Word.Document.12"));
    // objectPr wins over the VML picture for the preview.
    assert_eq!(ole.media_path.as_deref(), Some("xl/media/image1.emf"));
    assert_eq!(ole.media_type.as_deref(), Some("image/x-emf"));
    assert_eq!(ole.anchor.from_column, 1);
    assert_eq!(ole.anchor.to_column, 4);
    assert_eq!(ole.anchor.to_column_offset, 384_810);
    assert_eq!(ole.anchor.to_row_offset, 156_210);
    assert!(ole.anchor.explicit_to);
    // VML stroked/filled with system colours → Excel's black frame on white.
    assert_eq!(ole.line_color.as_deref(), Some("#000000"));
    assert_eq!(ole.fill_color.as_deref(), Some("#FFFFFF"));
}

/// Pre-2010 bare form with no drawing part at all: the legacy VML shape
/// (`_x0000_s<shapeId>`) supplies the anchor in pixel offsets and the
/// preview picture through the VML part's own relationships.
#[test]
fn bare_ole_object_falls_back_to_the_vml_shape() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><legacyDrawing r:id="rId2"/><oleObjects><oleObject progId="Worksheet" shapeId="1025" r:id="rId3"/><oleObject progId="Package" shapeId="1026" r:id="rId4"/></oleObjects></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/Microsoft_Office_Excel_97-2003_Worksheet1.xls"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/oleObject1.bin"/></Relationships>"#,
        ),
        (
            "xl/drawings/vmlDrawing1.vml",
            r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" filled="f" stroked="f"/><v:shape id="_x0000_s1025" type="#_x0000_t75" style="position:absolute"><v:imagedata o:relid="rId1" o:title=""/><x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>
    0, 0, 4, 0, 5, 1, 10, 1</x:Anchor><x:CF>Pict</x:CF></x:ClientData></v:shape><v:shape id="_x0000_s1026" type="#_x0000_t75" style="position:absolute" stroked="t" strokecolor="#1F4E79"><v:imagedata o:relid="rId2" o:title=""/><x:ClientData ObjectType="Pict"><x:Anchor>0, 0, 11, 0, 0, 42, 13, 3</x:Anchor></x:ClientData></v:shape></xml>"##,
        ),
        (
            "xl/drawings/_rels/vmlDrawing1.vml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.emf"/><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.emf"/></Relationships>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let ole: Vec<_> = metadata
        .visuals
        .iter()
        .filter(|visual| visual.kind == "ole")
        .collect();
    assert_eq!(ole.len(), 2);
    assert_eq!(ole[0].prog_id.as_deref(), Some("Worksheet"));
    assert_eq!(ole[0].media_path.as_deref(), Some("xl/media/image1.emf"));
    // "0, 0, 4, 0, 5, 1, 10, 1": columns 0..5, rows 4..10, px offsets → EMU.
    assert_eq!(
        (
            ole[0].anchor.from_column,
            ole[0].anchor.from_row,
            ole[0].anchor.to_column,
            ole[0].anchor.to_row
        ),
        (0, 4, 5, 10)
    );
    assert_eq!(ole[0].anchor.to_column_offset, 9525);
    assert_eq!(ole[0].anchor.to_row_offset, 9525);
    assert_eq!(ole[1].prog_id.as_deref(), Some("Package"));
    assert_eq!(ole[1].media_path.as_deref(), Some("xl/media/image2.emf"));
    assert_eq!(ole[1].anchor.to_column_offset, 42 * 9525);
    assert_eq!(ole[1].anchor.to_row_offset, 3 * 9525);
    assert_ne!(ole[0].id, ole[1].id);
    // Frame/fill inherit from the shapetype (both off) unless the shape
    // overrides; an explicit hex stroke colour passes through.
    assert_eq!(ole[0].line_color, None);
    assert_eq!(ole[0].fill_color, None);
    assert_eq!(ole[1].line_color.as_deref(), Some("#1F4E79"));
    assert_eq!(ole[1].fill_color, None);
    // neither part is in this file
    let out = tempfile::tempdir().unwrap();
    let sheet = sessions
        .ole_object(&metadata.session_id, &ole[0].id, out.path())
        .unwrap();
    assert_eq!(sheet.source, "none");
    assert_eq!(sheet.prog_id, "Worksheet");
}

/// What an object opens: a linked one names no part, and neither does one
/// whose relationship leaves the package or is not an object's.
#[test]
fn ole_object_without_an_embedded_part_says_so() {
    let anchor = |row: u32| {
        format!(
            r#"<objectPr><anchor><from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor></objectPr>"#,
            row + 3
        )
    };
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><sheetData/><oleObjects><oleObject progId="Word.Document.12" link="[1]!''''" shapeId="1025">{}</oleObject><oleObject progId="Word.Document.12" shapeId="1026" r:id="rId1">{}</oleObject><oleObject progId="Word.Document.12" shapeId="1027" r:id="rId2">{}</oleObject><oleObject progId="Word.Document.12" shapeId="1028" r:id="rId3">{}</oleObject></oleObjects></worksheet>"#,
        anchor(1),
        anchor(5),
        anchor(9),
        anchor(13)
    );
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", sheet.as_str()),
        ("xl/embeddings/Microsoft_Word_Document1.docx", "the document"),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../../../../outside.docx"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Word_Document1.docx"/></Relationships>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let out = tempfile::tempdir().unwrap();
    let sources: Vec<_> = metadata
        .visuals
        .iter()
        .map(|visual| {
            let object = sessions
                .ole_object(&metadata.session_id, &visual.id, out.path())
                .unwrap();
            let held = object.path.map(|path| std::fs::read(path).unwrap());
            (object.source, object.part, held)
        })
        .collect();
    assert_eq!(
        sources,
        vec![
            ("linked", None, None),
            ("none", None, None),
            ("none", None, None),
            (
                "embedded",
                Some("xl/embeddings/Microsoft_Word_Document1.docx".to_owned()),
                Some(b"the document".to_vec())
            ),
        ]
    );
    assert!(
        sessions
            .ole_object(&metadata.session_id, "ole-9", out.path())
            .is_err()
    );
}

/// Phonetic ruby annotations (<rPh>) must not leak into cell text.
#[test]
fn phonetic_runs_stay_out_of_shared_strings() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/sharedStrings.xml",
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>豊田</t><rPh sb="0" eb="1"><t>トヨ</t></rPh><rPh sb="1" eb="2"><t>タ</t></rPh><phoneticPr fontId="1"/></si></sst>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    assert!(
        matches!(&result.cells[0].value, Some(CellValue::String(text)) if text == "\u{8c4a}\u{7530}")
    );
}

/// A tableStyleInfo without a name is Excel's style "None": no palette.
#[test]
fn nameless_table_style_gets_no_palette() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId2" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></tableParts></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#,
        ),
        (
            "xl/tables/table1.xml",
            r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:C2"><tableColumns count="1"><tableColumn id="1" name="C1"/></tableColumns><tableStyleInfo showFirstColumn="0" showLastColumn="0" showRowStripes="0" showColumnStripes="0"/></table>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let table = &metadata.sheets[0].tables[0];
    assert!(table.style_name.is_none());
    assert!(table.header_fill.is_none());
    assert!(table.header_font_color.is_none());
    assert!(table.stripe_fill.is_none());
    assert!(table.border_color.is_none());
}

/// TableStyleLight1 draws its frame in the neutral dk1 color.
#[test]
fn light_table_style_carries_border_color() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId2" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></tableParts></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#,
        ),
        (
            "xl/tables/table1.xml",
            r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:C3"><tableColumns count="1"><tableColumn id="1" name="C1"/></tableColumns><tableStyleInfo name="TableStyleLight1" showRowStripes="1"/></table>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let table = &metadata.sheets[0].tables[0];
    assert_eq!(table.border_color.as_deref(), Some("#000000"));
    // Light 1-7: unfilled header, font in the base color.
    assert!(table.header_fill.is_none());
    assert_eq!(table.header_font_color.as_deref(), Some("#000000"));
}

/// The table part's own <autoFilter> criteria round-trip onto the table
/// metadata: checked values (with the blank flag), comparison criteria, and
/// table-relative colId offsets. A bare <filterColumn hiddenButton/> and a
/// color-filter-only column stay criteria-less, like the sheet level.
#[test]
fn reads_table_filter_column_criteria() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId2" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></tableParts></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#,
        ),
        (
            "xl/tables/table1.xml",
            r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:C9"><autoFilter ref="A1:C9"><filterColumn colId="0"><filters blank="1"><filter val="Tello &amp; Co"/><filter val="Café"/></filters></filterColumn><filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="5"/><customFilter operator="lessThanOrEqual" val="20"/></customFilters></filterColumn><filterColumn colId="2"><colorFilter dxfId="0"/></filterColumn><filterColumn colId="3" hiddenButton="1"/></autoFilter><tableColumns count="4"><tableColumn id="1" name="C1"/><tableColumn id="2" name="C2"/><tableColumn id="3" name="C3"/><tableColumn id="4" name="C4"/></tableColumns><tableStyleInfo showRowStripes="1"/></table>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let table = &metadata.sheets[0].tables[0];
    assert!(table.filter_active);
    assert_eq!(table.filter_columns.len(), 2);
    let first = &table.filter_columns[0];
    assert_eq!(first.col_id, 0);
    assert!(first.blank);
    assert_eq!(
        first.values.as_deref(),
        Some(&["Tello & Co".to_owned(), "Café".to_owned()][..])
    );
    assert!(first.customs.is_none());
    let second = &table.filter_columns[1];
    assert_eq!(second.col_id, 1);
    let customs = second.customs.as_ref().expect("custom criteria");
    assert!(customs.and);
    assert_eq!(customs.filters.len(), 2);
    assert_eq!(customs.filters[0].operator.as_deref(), Some("greaterThan"));
}

/// A table filter beyond what the wire accepts loses the offending entries,
/// as the sheet level does, and a column filtered by date groups stays
/// criteria-less with the table still marked filtered.
#[test]
fn caps_table_filter_column_criteria() {
    let values: String = (0..10_050)
        .map(|index| format!(r#"<filter val="v{index}"/>"#))
        .collect();
    let table = format!(
        r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:F9"><autoFilter ref="A1:F9"><filterColumn colId="0"><filters>{values}</filters></filterColumn><filterColumn colId="1"><customFilters><customFilter val="1"/><customFilter val="2"/><customFilter val="3"/></customFilters></filterColumn><filterColumn colId="2"><customFilters><customFilter operator="greaterThan"/></customFilters></filterColumn><filterColumn colId="3"><customFilters><customFilter operator="between" val="1"/></customFilters></filterColumn><filterColumn colId="4"><filters><filter val="kept out"/><dateGroupItem year="2024" dateTimeGrouping="year"/></filters></filterColumn><filterColumn colId="20000"><filters><filter val="x"/></filters></filterColumn></autoFilter><tableColumns count="1"><tableColumn id="1" name="C1"/></tableColumns></table>"#
    );
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId2" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></tableParts></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#,
        ),
        ("xl/tables/table1.xml", &table),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let table = &metadata.sheets[0].tables[0];
    assert!(table.filter_active);
    let col_ids: Vec<usize> = table.filter_columns.iter().map(|c| c.col_id).collect();
    assert_eq!(col_ids, [0, 1]);
    assert_eq!(
        table.filter_columns[0].values.as_ref().unwrap().len(),
        10_000
    );
    let customs = table.filter_columns[1].customs.as_ref().unwrap();
    assert_eq!(customs.filters.len(), 2);
}

/// A sheet-level column filtered by date groups stays criteria-less rather
/// than restoring as an empty value list.
#[test]
fn date_group_filter_column_stays_criteria_less() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><autoFilter ref="A1:B9"><filterColumn colId="0"><filters><dateGroupItem year="2024" month="3" dateTimeGrouping="month"/></filters></filterColumn><filterColumn colId="1"><filters><filter val="kept"/></filters></filterColumn></autoFilter></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    assert!(result.auto_filter.is_some());
    let col_ids: Vec<usize> = result
        .auto_filter_columns
        .iter()
        .map(|c| c.col_id)
        .collect();
    assert_eq!(col_ids, [1]);
}

/// pivotTableStyleInfo Light-family styles resolve a band fill.
#[test]
fn pivot_style_light_resolves_band_fill() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="8"><c r="A8" t="str"><v>Row Labels</v></c></row></sheetData></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>"#,
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            r#"<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="P" cacheId="1" rowGrandTotals="1"><location ref="A8:B11" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1"/></pivotTableDefinition>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let pivot = &metadata.sheets[0].pivot_tables[0];
    assert_eq!(pivot.output_ref, "A8:B11");
    assert_eq!(pivot.first_data_row, 1);
    assert!(pivot.row_grand_totals);
    // Light16 -> accent1 tint 0.8; no theme part, so the default accent.
    assert!(pivot.palette.header_fill.is_some());
    assert!(pivot.styled);
}

/// Light 1-7 with stripes off resolve no fills but stay styled, so the
/// renderer keeps the header/grand-total bands bold.
#[test]
fn pivot_light_low_stripes_off_stays_styled() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="8"><c r="A8" t="str"><v>Row Labels</v></c></row></sheetData></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>"#,
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            r#"<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="P" cacheId="1" rowGrandTotals="1"><location ref="A8:B11" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotTableStyleInfo name="PivotStyleLight2" showRowHeaders="1" showRowStripes="0"/></pivotTableDefinition>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let pivot = &metadata.sheets[0].pivot_tables[0];
    assert!(pivot.styled);
    assert!(pivot.palette.header_fill.is_none());
    assert!(pivot.palette.stripe_fill.is_none());
    assert!(pivot.palette.whole_table_fill.is_none());
    let json = serde_json::to_string(pivot).unwrap();
    assert!(json.contains("\"styled\":true"));
}

/// Excel-calibrated pivot palettes (genoffice-sample/sheets/calib/
/// pivot-style-truths.json, Office 2007 theme): one representative per
/// block of seven, exact RGB.
#[test]
fn pivot_style_palette_calibrated_bands() {
    let colors = calib_theme();
    let palette = |name: &str| pivot_style_palette(Some(name), &colors);
    let white = Some("#FFFFFF");

    // Light 1-7: no fills, accent-1 tint 0.8 first stripe, white total.
    let light2 = palette("PivotStyleLight2");
    assert!(light2.header_fill.is_none());
    assert!(light2.header_font_color.is_none());
    assert_eq!(light2.stripe_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(light2.column_stripe_fill.as_deref(), Some("#DCE6F2"));
    assert!(light2.second_row_stripe_fill.is_none());
    assert_eq!(light2.total_row_fill.as_deref(), white);
    assert_eq!(light2.subheading2_font_color.as_deref(), Some("#4F81BD"));
    assert_eq!(light2.subheading2_bold, Some(false));
    assert_eq!(palette("PivotStyleLight3").subheading2_bold, Some(true));

    // Light 8-14: shaded body text, tint-0.8 subheading / subtotal.
    let light9 = palette("PivotStyleLight9");
    assert!(light9.header_fill.is_none());
    assert_eq!(light9.whole_table_font_color.as_deref(), Some("#376092"));
    assert_eq!(light9.header_font_color.as_deref(), Some("#000000"));
    assert_eq!(light9.subheading_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(light9.subtotal_fill.as_deref(), Some("#DCE6F2"));
    assert!(light9.stripe_fill.is_none());

    // Light 15-21: tinted header / total, dk1-gray stripes.
    let light16 = palette("PivotStyleLight16");
    assert_eq!(light16.header_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(light16.total_row_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(light16.stripe_fill.as_deref(), Some("#D9D9D9"));
    assert_eq!(light16.header_bold, Some(true));

    // Medium 1-7: shaded header (white, regular), tint-0.4 subheading
    // and subtotal, bold first header cell.
    let medium2 = palette("PivotStyleMedium2");
    assert_eq!(medium2.header_fill.as_deref(), Some("#376092"));
    assert_eq!(medium2.header_font_color.as_deref(), white);
    assert_eq!(medium2.header_bold, Some(false));
    assert_eq!(medium2.first_header_cell_bold, Some(true));
    assert_eq!(medium2.subheading_fill.as_deref(), Some("#95B3D7"));
    assert_eq!(medium2.subheading2_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(medium2.subtotal_fill.as_deref(), Some("#95B3D7"));
    assert_eq!(medium2.subtotal_font_color.as_deref(), white);
    assert!(medium2.whole_table_fill.is_none());
    assert!(medium2.total_row_fill.is_none());

    // Medium 8-14: solid accent header with white bold text.
    let medium9 = palette("PivotStyleMedium9");
    assert_eq!(medium9.header_fill.as_deref(), Some("#4F81BD"));
    assert_eq!(medium9.header_font_color.as_deref(), white);
    assert_eq!(medium9.header_bold, Some(true));
    assert_eq!(medium9.subheading_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(medium9.subtotal_fill.as_deref(), Some("#B9CDE5"));
    assert!(medium9.stripe_fill.is_none());
    assert!(medium9.whole_table_fill.is_none());
    assert!(medium9.total_row_fill.is_none());

    // Medium 15-21: dk1 header and total over a tint-0.8 body.
    let medium16 = palette("PivotStyleMedium16");
    assert_eq!(medium16.header_fill.as_deref(), Some("#000000"));
    assert_eq!(medium16.header_font_color.as_deref(), white);
    assert_eq!(medium16.header_bold, Some(false));
    assert_eq!(medium16.whole_table_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(medium16.stripe_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(medium16.total_row_fill.as_deref(), Some("#000000"));
    assert_eq!(medium16.subheading2_font_color.as_deref(), Some("#808080"));
    // Neutral member: body 0.95, stripe 0.85.
    let medium15 = palette("PivotStyleMedium15");
    assert_eq!(medium15.whole_table_fill.as_deref(), Some("#F2F2F2"));
    assert_eq!(medium15.stripe_fill.as_deref(), Some("#D9D9D9"));

    // Medium 22-28: unfilled header over a tint-0.8 body, tint-0.6
    // row-label column and second stripes, shaded text.
    let medium23 = palette("PivotStyleMedium23");
    assert!(medium23.header_fill.is_none());
    assert_eq!(medium23.whole_table_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(medium23.whole_table_font_color.as_deref(), Some("#376092"));
    assert_eq!(medium23.second_row_stripe_fill.as_deref(), Some("#B9CDE5"));
    assert!(medium23.stripe_fill.is_none());
    assert_eq!(medium23.first_column_fill.as_deref(), Some("#B9CDE5"));
    assert_eq!(medium23.first_column_bold, Some(true));
    assert_eq!(medium23.subheading_font_color.as_deref(), Some("#000000"));

    // Dark 1-7: shade -0.5 header / total, 0.6 body, 0.4 second stripe.
    let dark2 = palette("PivotStyleDark2");
    assert_eq!(dark2.header_fill.as_deref(), Some("#254061"));
    assert_eq!(dark2.header_font_color.as_deref(), white);
    assert_eq!(dark2.whole_table_fill.as_deref(), Some("#B9CDE5"));
    assert_eq!(dark2.second_row_stripe_fill.as_deref(), Some("#95B3D7"));
    assert!(dark2.stripe_fill.is_none());
    assert_eq!(dark2.subheading_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(dark2.total_row_fill.as_deref(), Some("#254061"));
    // The neutral Dark1 (LO pivot_dark1): dk1 0.5 / 0.75 / 0.65 / 0.85.
    let dark1 = palette("PivotStyleDark1");
    assert_eq!(dark1.header_fill.as_deref(), Some("#808080"));
    assert_eq!(dark1.whole_table_fill.as_deref(), Some("#BFBFBF"));
    assert_eq!(dark1.second_row_stripe_fill.as_deref(), Some("#A6A6A6"));
    assert_eq!(dark1.subheading_fill.as_deref(), Some("#D9D9D9"));

    // Dark 8-14: dk1 tint 0.25 header / total, 0.8 body, 0.6 bands.
    let dark9 = palette("PivotStyleDark9");
    assert_eq!(dark9.header_fill.as_deref(), Some("#404040"));
    assert_eq!(dark9.whole_table_fill.as_deref(), Some("#DCE6F2"));
    assert_eq!(dark9.subheading_fill.as_deref(), Some("#B9CDE5"));
    assert_eq!(dark9.subtotal_fill.as_deref(), Some("#B9CDE5"));
    assert_eq!(dark9.total_row_fill.as_deref(), Some("#404040"));
    assert!(dark9.stripe_fill.is_none());

    // Dark 15-21: dk1 header / total, solid body with tint-0.8 text.
    let dark16 = palette("PivotStyleDark16");
    assert_eq!(dark16.header_fill.as_deref(), Some("#000000"));
    assert_eq!(dark16.whole_table_fill.as_deref(), Some("#4F81BD"));
    assert_eq!(dark16.whole_table_font_color.as_deref(), Some("#DCE6F2"));
    assert_eq!(dark16.subheading_fill.as_deref(), Some("#376092"));
    assert_eq!(dark16.subheading_font_color.as_deref(), white);
    assert_eq!(dark16.total_row_fill.as_deref(), Some("#000000"));
    assert_eq!(
        palette("PivotStyleDark15").whole_table_fill.as_deref(),
        Some("#8C8C8C")
    );

    // Dark 22-28: shaded header / row-label column over the solid body,
    // 0.4 second stripes, no grand-total fill.
    let dark23 = palette("PivotStyleDark23");
    assert_eq!(dark23.header_fill.as_deref(), Some("#376092"));
    assert_eq!(dark23.header_bold, Some(false));
    assert_eq!(dark23.first_header_cell_font_color.as_deref(), white);
    assert_eq!(dark23.first_header_cell_bold, Some(true));
    assert_eq!(dark23.whole_table_fill.as_deref(), Some("#4F81BD"));
    assert_eq!(dark23.whole_table_font_color.as_deref(), Some("#DCE6F2"));
    assert_eq!(dark23.second_row_stripe_fill.as_deref(), Some("#95B3D7"));
    assert_eq!(dark23.second_column_stripe_fill.as_deref(), Some("#95B3D7"));
    assert_eq!(dark23.first_column_fill.as_deref(), Some("#376092"));
    assert!(dark23.total_row_fill.is_none());
    assert_eq!(dark23.total_row_font_color.as_deref(), white);
    assert_eq!(dark23.subtotal_bold, Some(false));
    assert_eq!(palette("PivotStyleDark22").subtotal_bold, Some(true));
    assert_eq!(
        palette("PivotStyleDark22")
            .second_row_stripe_fill
            .as_deref(),
        Some("#8C8C8C")
    );

    // Unknown and custom names resolve to an empty palette.
    assert!(palette("PivotStyleCustom").header_fill.is_none());
    assert!(palette("PivotStyleDark29").header_fill.is_none());
}

/// The wire carries the flattened palette, row kinds and firstDataCol;
/// stripe fills are gated by showRowStripes / showColStripes.
#[test]
fn pivot_wire_carries_bands_and_row_kinds() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>"#,
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            r#"<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="P" cacheId="1"><location ref="A1:D11" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/><pivotFields><pivotField axis="axisRow"/><pivotField axis="axisRow"/><pivotField dataField="1"/></pivotFields><rowFields><field x="0"/><field x="1"/></rowFields><rowItems><i><x/></i><i r="1"><x/></i><i r="1"><x v="1"/></i><i t="default"><x/></i><i t="grand"><x/></i></rowItems><pivotTableStyleInfo name="PivotStyleDark2" showRowStripes="1" showColStripes="0"/></pivotTableDefinition>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let pivot = &metadata.sheets[0].pivot_tables[0];
    assert_eq!(pivot.first_data_row, 2);
    assert_eq!(pivot.first_data_col, 1);
    assert_eq!(pivot.row_kinds, "sddtg");
    // Default theme accent1 (#4472C4) tint 0.4 second stripe; column
    // stripes stay off.
    assert_eq!(
        pivot.palette.second_row_stripe_fill.as_deref(),
        Some("#8FAADC")
    );
    assert!(pivot.palette.second_column_stripe_fill.is_none());
    let json = serde_json::to_string(pivot).unwrap();
    assert!(json.contains("\"rowKinds\":\"sddtg\""));
    assert!(json.contains("\"firstDataCol\":1"));
    assert!(json.contains("\"secondRowStripeFill\":\"#8FAADC\""));
    assert!(json.contains("\"headerFontColor\":\"#FFFFFF\""));
    assert!(!json.contains("stripeFill\":null"));
}

/// Office 2007 theme used by the pivot calibration workbook.
fn calib_theme() -> ColorContext {
    ColorContext::with_theme(vec![
        (0xFF, 0xFF, 0xFF),
        (0x00, 0x00, 0x00),
        (0xEE, 0xEC, 0xE1),
        (0x1F, 0x49, 0x7D),
        (0x4F, 0x81, 0xBD),
        (0xC0, 0x50, 0x4D),
        (0x9B, 0xBB, 0x59),
        (0x80, 0x64, 0xA2),
        (0x4B, 0xAC, 0xC6),
        (0xF7, 0x96, 0x46),
        (0x00, 0x00, 0xFF),
        (0x80, 0x00, 0x80),
    ])
}

/// rowGrandTotals="0" must reach the renderer as an explicit false.
#[test]
fn pivot_disabled_grand_totals_serialize_false() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>"#,
        ),
        (
            "xl/pivotTables/pivotTable1.xml",
            r#"<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="P" cacheId="1" rowGrandTotals="0"><location ref="A1:B3" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotTableStyleInfo name="PivotStyleLight16"/></pivotTableDefinition>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let pivot = &metadata.sheets[0].pivot_tables[0];
    assert!(!pivot.row_grand_totals);
    let json = serde_json::to_string(pivot).unwrap();
    assert!(json.contains("\"rowGrandTotals\":false"));
}

/// The extLst twin <x14:table altText=…/> shares the local name "table";
/// matching by local name reset the parsed range and dropped the table.
#[test]
fn keeps_tables_with_x14_alt_text_ext() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId2" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></tableParts></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#,
        ),
        (
            "xl/tables/table1.xml",
            r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="tblIncome" displayName="tblIncome" ref="B4:C7"><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Amount"/></tableColumns><tableStyleInfo name="X" showRowStripes="1" showColumnStripes="0"/><extLst><ext uri="{504A1905-F514-4f6f-8877-14C23A59335A}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:table altText="Monthly Income"/></ext></extLst></table>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let table = &metadata.sheets[0].tables[0];
    assert_eq!(table.name.as_deref(), Some("tblIncome"));
    assert_eq!(table.columns, vec!["Item", "Amount"]);
    assert_eq!(table.range.start_row, 3);
    assert_eq!(table.range.end_row, 6);
}

/// A custom `<tableStyle>` resolves its band fills/fonts from the dxf
/// table instead of falling back to the built-in Medium2 approximation.
#[test]
fn custom_table_style_resolves_dxf_bands() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetData><row r="1"><c r="A1" t="str"><v>h</v></c></row></sheetData>
<tableParts count="1"><tablePart r:id="rId2"/></tableParts>
</worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#,
        ),
        (
            "xl/tables/table1.xml",
            r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1" displayName="T1" ref="A1:B4" totalsRowCount="1"><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns><tableStyleInfo name="MyStyle" showRowStripes="1" showColumnStripes="1"/></table>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font/></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border/></borders>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>
<dxfs count="3">
<dxf><font><color rgb="FFFF0000"/></font><fill><patternFill><bgColor rgb="FF5B9BD5"/></patternFill></fill></dxf>
<dxf><fill><patternFill><bgColor rgb="FFDEEBF7"/></patternFill></fill></dxf>
<dxf><fill><patternFill><bgColor rgb="FFFFC000"/></patternFill></fill></dxf>
</dxfs>
<tableStyles count="1"><tableStyle name="MyStyle" pivot="0" count="3">
<tableStyleElement type="headerRow" dxfId="0"/>
<tableStyleElement type="firstRowStripe" dxfId="1"/>
<tableStyleElement type="totalRow" dxfId="2"/>
</tableStyle></tableStyles>
</styleSheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let table = &metadata.sheets[0].tables[0];
    assert_eq!(table.header_fill.as_deref(), Some("#5B9BD5"));
    assert_eq!(table.header_font_color.as_deref(), Some("#FF0000"));
    assert_eq!(table.stripe_fill.as_deref(), Some("#DEEBF7"));
    assert_eq!(table.total_row_fill.as_deref(), Some("#FFC000"));
    assert_eq!(table.totals_row_count, 1);
}

/// Chart title semantics + per-side axes + scatter/series line parsing,
/// and text-box paragraphs with run styling, end to end through open().
#[test]
fn parses_chart_semantics_and_textbox_paragraphs() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rId2"/></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
        ),
        (
            "xl/drawings/drawing1.xml",
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr anchor="t"/><a:p><a:pPr algn="r"/><a:r><a:rPr lang="en" sz="1100" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>Hi</a:t></a:r></a:p><a:p><a:r><a:t>Second</a:t></a:r></a:p><a:p><a:pPr marL="228600" indent="-228600"><a:buAutoNum type="arabicParenR" startAt="3"/></a:pPr><a:r><a:rPr cap="all"/><a:t>Third</a:t></a:r></a:p><a:p><a:pPr marL="127000"><a:buChar char="-"/></a:pPr><a:r><a:rPr cap="none"/><a:t>Fourth</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>
</xdr:wsDr>"#,
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#,
        ),
        (
            "xl/charts/chart1.xml",
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title/><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>S!$A$1</c:f><c:strCache><c:pt idx="0"><c:v>Demo</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker><c:xVal><c:numRef><c:f>S!$A$2:$A$3</c:f><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:xVal><c:yVal><c:numRef><c:f>S!$B$2:$B$3</c:f><c:numCache><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt></c:numCache></c:numRef></c:yVal></c:ser></c:scatterChart><c:valAx><c:axId val="1"/><c:scaling><c:min val="-180"/><c:max val="180"/></c:scaling><c:axPos val="b"/><c:majorGridlines/><c:title><c:tx><c:rich><a:p><a:r><a:t>XT</a:t></a:r></a:p></c:rich></c:tx></c:title><c:numFmt formatCode="0&quot;X&quot;" sourceLinked="0"/><c:majorUnit val="60"/></c:valAx><c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:title/></c:valAx></c:plotArea></c:chart></c:chartSpace>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let chart = metadata
        .visuals
        .iter()
        .find(|visual| visual.kind == "chart")
        .and_then(|visual| visual.chart.as_ref())
        .expect("chart visual");
    // Present-but-empty <c:title> with a single series → the series name.
    assert_eq!(chart.title, "Demo");
    assert_eq!(chart.scatter_style.as_deref(), Some("lineMarker"));
    let x_axis = chart.x_axis.as_ref().expect("x axis");
    assert_eq!(x_axis.title.as_deref(), Some("XT"));
    assert_eq!(x_axis.min, Some(-180.0));
    assert_eq!(x_axis.max, Some(180.0));
    assert_eq!(x_axis.major_unit, Some(60.0));
    assert_eq!(x_axis.num_fmt.as_deref(), Some("0\"X\""));
    assert!(x_axis.major_gridlines);
    // Present-but-empty axis title → the "Axis Title" placeholder.
    let y_axis = chart.y_axis.as_ref().expect("y axis");
    assert_eq!(y_axis.title.as_deref(), Some("Axis Title"));
    let series = &chart.series[0];
    assert_eq!(series.line_color.as_deref(), Some("none"));
    assert_eq!(series.marker.as_deref(), Some("none"));
    let shape = metadata
        .visuals
        .iter()
        .find(|visual| visual.kind == "shape")
        .expect("shape visual");
    assert_eq!(shape.line_color.as_deref(), Some("#808080"));
    assert_eq!(shape.text_anchor.as_deref(), Some("t"));
    assert_eq!(shape.text.as_deref(), Some("Hi\nSecond\nThird\nFourth"));
    let paragraphs = shape.paragraphs.as_ref().expect("paragraphs");
    assert_eq!(paragraphs.len(), 4);
    assert_eq!(paragraphs[0].align.as_deref(), Some("r"));
    assert_eq!(paragraphs[0].runs[0].text, "Hi");
    assert!(paragraphs[0].runs[0].bold);
    assert_eq!(paragraphs[0].runs[0].color.as_deref(), Some("#FF0000"));
    assert_eq!(paragraphs[0].runs[0].caps, None);
    assert_eq!(paragraphs[1].margin_left, None);
    assert_eq!(paragraphs[1].bullet_scheme, None);
    assert_eq!(paragraphs[2].margin_left, Some(18.0));
    assert_eq!(paragraphs[2].indent, Some(-18.0));
    assert_eq!(paragraphs[2].bullet_scheme.as_deref(), Some("arabicParenR"));
    assert_eq!(paragraphs[2].bullet_start_at, Some(3));
    assert_eq!(paragraphs[2].bullet_char, None);
    assert_eq!(paragraphs[2].runs[0].caps.as_deref(), Some("all"));
    // The stored text keeps its casing; uppercase is a display transform.
    assert_eq!(paragraphs[2].runs[0].text, "Third");
    assert_eq!(paragraphs[3].margin_left, Some(10.0));
    assert_eq!(paragraphs[3].indent, None);
    assert_eq!(paragraphs[3].bullet_char.as_deref(), Some("-"));
    assert_eq!(paragraphs[3].bullet_scheme, None);
    assert_eq!(paragraphs[3].runs[0].caps, None);
    let json = serde_json::to_value(&paragraphs[2]).unwrap();
    assert_eq!(json["marginLeft"], 18.0);
    assert_eq!(json["bulletScheme"], "arabicParenR");
    assert_eq!(json["bulletStartAt"], 3);
    assert_eq!(json["runs"][0]["caps"], "all");
    assert!(json.get("bulletChar").is_none());
}

/// `defaultColWidth="0"` (Excel's all-hidden-sheet form) is
/// legal and means "no default"; it must not fail the whole workbook.
#[test]
fn zero_default_sizes_normalize_to_none() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="TTS" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetFormatPr defaultColWidth="0" defaultRowHeight="12.75" customHeight="1" zeroHeight="1"/>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets[0].default_column_width, None);
    assert_eq!(metadata.sheets[0].default_row_height, Some(12.75));
    assert!(metadata.sheets[0].default_row_height_fixed);
}

/// Shared-formula followers (`<f t="shared" si="N"/>`) must
/// inherit the master's formula with relative references shifted.
#[test]
fn expands_shared_formulas_into_followers() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            // Master E3 with self-closing (F3) and open-empty (G3)
            // followers, plus an unrelated second group whose master
            // mixes absolute and relative references.
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="3">
<c r="E3"><f t="shared" ref="E3:G3" si="0">D3+1</f><v>2</v></c>
<c r="F3"><f t="shared" si="0"/><v>3</v></c>
<c r="G3"><f t="shared" si="0"></f><v>4</v></c>
</row>
<row r="6"><c r="E6"><f t="shared" ref="E6:E7" si="1">SUM($A$1:B5)</f><v>9</v></c></row>
<row r="7"><c r="E7"><f t="shared" si="1"/><v>9</v></c></row>
</sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 6,
        start_column: 0,
        end_column: 6,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let formula_at = |row: usize, column: usize| {
        result
            .cells
            .iter()
            .find(|cell| cell.row == row && cell.column == column)
            .and_then(|cell| cell.formula.clone())
    };
    assert_eq!(formula_at(2, 4).as_deref(), Some("=D3+1")); // master E3
    assert_eq!(formula_at(2, 5).as_deref(), Some("=E3+1")); // follower F3
    assert_eq!(formula_at(2, 6).as_deref(), Some("=F3+1")); // follower G3
    assert_eq!(formula_at(5, 4).as_deref(), Some("=SUM($A$1:B5)")); // master E6
    assert_eq!(formula_at(6, 4).as_deref(), Some("=SUM($A$1:B6)")); // follower E7
    // The formula index lists masters only; followers come as groups.
    let formulas = sessions
        .read_formula_cells(&metadata.session_id, &sheet_id, false)
        .unwrap();
    assert_eq!(formulas.cells.len(), 2);
    assert_eq!(formulas.shared_groups.len(), 2);
    let group = &formulas.shared_groups[0];
    assert_eq!((group.si, group.row, group.column), (0, 2, 4));
    assert_eq!(group.formula, "=D3+1");
    let range = group.range.unwrap();
    assert_eq!(
        (
            range.start_row,
            range.end_row,
            range.start_column,
            range.end_column
        ),
        (2, 2, 4, 6)
    );
    assert!(group.cells.is_none());
}

/// Opens a one-sheet fixture and returns its formula index once complete.
fn formula_index_of(sheet_xml: &str) -> (WorkbookSessions, WorkbookMetadata, FormulaCellsResult) {
    let (dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", sheet_xml),
        (
            "xl/worksheets/sheet2.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    // The temp dir must outlive the session; leak it for the test's lifetime.
    std::mem::forget(dir);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let result = loop {
        let result = sessions
            .read_formula_cells(&metadata.session_id, &sheet_id, false)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    (sessions, metadata, result)
}

fn sheet_with_rows(rows: &str) -> String {
    format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{rows}</sheetData></worksheet>"#
    )
}

/// A shared group whose followers run across several 256-row chunks is one
/// index entry plus one span-only group; followers never count toward the
/// formula budget.
#[test]
fn shared_group_spanning_chunks_indexes_the_master_only() {
    let mut rows = String::new();
    for row in 1..=700 {
        let formula = if row == 1 {
            r#"<f t="shared" ref="B1:B700" si="0">A1*2</f>"#.to_owned()
        } else {
            r#"<f t="shared" si="0"/>"#.to_owned()
        };
        rows.push_str(&format!(
            r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c><c r="B{row}">{formula}<v>{}</v></c></row>"#,
            row * 2
        ));
    }
    let (mut sessions, metadata, result) = formula_index_of(&sheet_with_rows(&rows));
    assert!(!result.truncated);
    assert_eq!(result.cells.len(), 1);
    assert_eq!(result.cells[0].formula.as_deref(), Some("=A1*2"));
    assert_eq!(result.shared_groups.len(), 1);
    let range = result.shared_groups[0].range.unwrap();
    assert_eq!(
        (
            range.start_row,
            range.end_row,
            range.start_column,
            range.end_column
        ),
        (0, 699, 1, 1)
    );
    // Chunk reads still deliver the expanded follower text.
    let sheet_id = metadata.sheets[0].id.clone();
    let read = sessions
        .read_range(
            &metadata.session_id,
            &sheet_id,
            &CellRange {
                start_row: 600,
                end_row: 600,
                start_column: 1,
                end_column: 1,
            },
        )
        .unwrap();
    assert_eq!(read.cells[0].formula.as_deref(), Some("=A601*2"));
}

/// Array-formula anchors stay in the index with their `ref`; a shared group
/// nested next to them is reported separately, and a master without
/// followers is an ordinary index entry with no group.
#[test]
fn array_anchors_and_lonely_masters_stay_in_the_index() {
    let (_sessions, _metadata, result) = formula_index_of(&sheet_with_rows(
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:A3">ROW(1:3)</f><v>1</v></c><c r="C1"><f t="shared" ref="C1:C1" si="0">A1+1</f><v>2</v></c><c r="D1"><f t="shared" ref="D1:D2" si="1">C1*2</f><v>4</v></c></row>
<row r="2"><c r="A2"><v>2</v></c><c r="D2"><f t="shared" si="1"/><v>6</v></c></row>
<row r="3"><c r="A3"><v>3</v></c></row>"#,
    ));
    assert!(!result.truncated);
    let formulas: Vec<_> = result
        .cells
        .iter()
        .map(|cell| {
            (
                cell.row,
                cell.column,
                cell.formula.clone().unwrap(),
                cell.array_ref.clone(),
            )
        })
        .collect();
    assert_eq!(
        formulas,
        vec![
            (0, 0, "=ROW(1:3)".to_owned(), Some("A1:A3".to_owned())),
            (0, 2, "=A1+1".to_owned(), None),
            (0, 3, "=C1*2".to_owned(), None),
        ]
    );
    assert_eq!(result.shared_groups.len(), 1);
    assert_eq!(result.shared_groups[0].si, 1);
}

/// Cross-sheet references shift like local ones, and a span with a hole
/// (a cell inside `ref` carrying its own formula) falls back to listing
/// the followers explicitly.
#[test]
fn shared_groups_keep_cross_sheet_refs_and_list_followers_when_the_span_has_holes() {
    let (mut sessions, metadata, result) = formula_index_of(&sheet_with_rows(
        r#"<row r="1"><c r="B1"><f t="shared" ref="B1:B4" si="0">Other!A1+$A$1</f><v>8</v></c></row>
<row r="2"><c r="B2"><f t="shared" si="0"/><v>8</v></c></row>
<row r="3"><c r="B3"><f>SUM(A1:A2)</f><v>0</v></c></row>
<row r="4"><c r="B4"><f t="shared" si="0"/><v>8</v></c></row>"#,
    ));
    assert_eq!(result.cells.len(), 2);
    let group = &result.shared_groups[0];
    assert_eq!(group.formula, "=Other!A1+$A$1");
    assert!(group.range.is_none());
    assert_eq!(group.cells.as_deref(), Some(&[[1, 1], [3, 1]][..]));
    let sheet_id = metadata.sheets[0].id.clone();
    let read = sessions
        .read_range(
            &metadata.session_id,
            &sheet_id,
            &CellRange {
                start_row: 3,
                end_row: 3,
                start_column: 1,
                end_column: 1,
            },
        )
        .unwrap();
    assert_eq!(read.cells[0].formula.as_deref(), Some("=Other!A4+$A$1"));
}

/// 100k+ followers behind a single master must not trip the formula budget.
#[test]
fn shared_followers_do_not_count_toward_the_formula_budget() {
    let mut rows = String::with_capacity(8 << 20);
    for row in 1..=100_050 {
        let formula = if row == 1 {
            r#"<f t="shared" ref="A1:A100050" si="0">B1</f>"#
        } else {
            r#"<f t="shared" si="0"/>"#
        };
        rows.push_str(&format!(
            r#"<row r="{row}"><c r="A{row}">{formula}<v>1</v></c></row>"#
        ));
    }
    let (_sessions, _metadata, result) = formula_index_of(&sheet_with_rows(&rows));
    assert!(!result.truncated);
    assert_eq!(result.cells.len(), 1);
    assert_eq!(result.shared_groups.len(), 1);
    assert!(result.shared_groups[0].range.is_some());
}

/// Opens a one-sheet fixture and returns its conditional rules once the
/// sidecar has indexed the worksheet.
fn conditional_rules_of(sheet_xml: &str) -> Vec<ConditionalRule> {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        ("xl/worksheets/sheet1.xml", sheet_xml),
        (
            // Office theme: dk1 black, lt1 white, dk2 #1F497D, lt2 #EEECE1.
            "xl/theme/theme1.xml",
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2><a:accent3><a:srgbClr val="9BBB59"/></a:accent3><a:accent4><a:srgbClr val="8064A2"/></a:accent4><a:accent5><a:srgbClr val="4BACC6"/></a:accent5><a:accent6><a:srgbClr val="F79646"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme></a:themeElements></a:theme>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    // Fixtures only populate A1; the rules themselves are sheet-level.
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result.conditional_rules;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    }
}

/// Formula-typed thresholds keep their text verbatim (the renderer
/// evaluates them); a 2006-only dataBar reports the ECMA defaults 10/90.
#[test]
fn formula_cfvos_and_legacy_databar_extents() {
    let rules = conditional_rules_of(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<conditionalFormatting sqref="B2:B9"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="num" val="0"/><cfvo type="formula" val="AVERAGE($B$2:$B$9)*1.5"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>
<conditionalFormatting sqref="C2:C9"><cfRule type="dataBar" priority="2"><dataBar minLength="20" maxLength="80" showValue="0"><cfvo type="min"/><cfvo type="max"/><color rgb="FF63C384"/></dataBar></cfRule></conditionalFormatting>
<conditionalFormatting sqref="D2:D9"><cfRule type="iconSet" priority="3"><iconSet iconSet="3TrafficLights2"><cfvo type="percent" val="0"/><cfvo type="num" val="0"/><cfvo type="formula" val="$T$5"/></iconSet></cfRule></conditionalFormatting>
</worksheet>"#,
    );
    assert_eq!(rules.len(), 3);
    let bar = &rules[0];
    assert_eq!(bar.cfvos[1].kind, "formula");
    assert_eq!(
        bar.cfvos[1].value.as_deref(),
        Some("AVERAGE($B$2:$B$9)*1.5")
    );
    assert_eq!(bar.min_length, Some(10));
    assert_eq!(bar.max_length, Some(90));
    assert_eq!(bar.axis_position, None);
    assert_eq!(bar.axis_color, None);
    assert_eq!(bar.negative_same_as_positive, None);
    let explicit = &rules[1];
    assert_eq!(explicit.min_length, Some(20));
    assert_eq!(explicit.max_length, Some(80));
    assert!(!explicit.show_value);
    let icons = &rules[2];
    assert_eq!(icons.cfvos[2].kind, "formula");
    assert_eq!(icons.cfvos[2].value.as_deref(), Some("$T$5"));
    // Only dataBar rules carry extents.
    assert_eq!(icons.min_length, None);
    assert_eq!(icons.max_length, None);
}

/// The x14 twin overrides the 2006 extents (its defaults are 0/100) and
/// contributes the axis position and axis colour (rgb or theme+tint).
#[test]
fn x14_databar_twin_merges_axis_and_extents() {
    let rules = conditional_rules_of(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<conditionalFormatting sqref="B2:B5"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF0000FF"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{AAAA}</x14:id></ext></extLst></cfRule></conditionalFormatting>
<conditionalFormatting sqref="D2:D5"><cfRule type="dataBar" priority="2"><dataBar minLength="10" maxLength="90"><cfvo type="min"/><cfvo type="max"/><color rgb="FF00FF00"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{BBBB}</x14:id></ext></extLst></cfRule></conditionalFormatting>
<conditionalFormatting sqref="F2:F5"><cfRule type="dataBar" priority="3"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{CCCC}</x14:id></ext></extLst></cfRule></conditionalFormatting>
<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>
<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{AAAA}"><x14:dataBar axisPosition="middle" minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFFFF00"/><x14:axisColor rgb="FF000080"/></x14:dataBar></x14:cfRule><xm:sqref>B2:B5</xm:sqref></x14:conditionalFormatting>
<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{BBBB}"><x14:dataBar gradient="0"><x14:cfvo type="min"/><x14:cfvo type="max"/><x14:axisColor theme="3" tint="0.5"/></x14:dataBar></x14:cfRule><xm:sqref>D2:D5</xm:sqref></x14:conditionalFormatting>
<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{CCCC}"><x14:dataBar minLength="5" maxLength="95" axisPosition="sideways"><x14:cfvo type="min"/><x14:cfvo type="max"/></x14:dataBar></x14:cfRule><xm:sqref>F2:F5</xm:sqref></x14:conditionalFormatting>
</x14:conditionalFormattings></ext></extLst>
</worksheet>"#,
    );
    assert_eq!(rules.len(), 3);
    let middle = &rules[0];
    assert_eq!(middle.axis_position.as_deref(), Some("middle"));
    assert_eq!(middle.axis_color.as_deref(), Some("#000080"));
    assert_eq!(middle.negative_color.as_deref(), Some("#FFFF00"));
    assert_eq!(middle.min_length, Some(0));
    assert_eq!(middle.max_length, Some(100));
    assert_eq!(middle.cfvos[0].kind, "autoMin");
    assert_eq!(middle.cfvos[1].kind, "autoMax");
    // Twin without explicit extents: x14 defaults (0/100) replace the
    // 2006 element's explicit 10/90; a themed axis colour resolves.
    let themed = &rules[1];
    assert_eq!(themed.min_length, Some(0));
    assert_eq!(themed.max_length, Some(100));
    assert_eq!(themed.axis_position, None);
    assert_eq!(themed.gradient, Some(false));
    // dk2 #1F497D lightened by tint 0.5 (Excel's HLS tint).
    assert_eq!(themed.axis_color.as_deref(), Some("#71A1DC"));
    // Explicit x14 extents win; an unknown axisPosition reads as default.
    let explicit = &rules[2];
    assert_eq!(explicit.min_length, Some(5));
    assert_eq!(explicit.max_length, Some(95));
    assert_eq!(explicit.axis_position, None);
    assert_eq!(explicit.axis_color, None);
}

/// Excel writes ht on auto-fitted rows without customHeight="1"; those
/// heights must survive parsing (dropping them forced a re-measure with
/// substitute fonts, which clipped wrapped CJK rows on Windows).
#[test]
fn reports_row_heights_without_custom_height_flag() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            // Row 1: Excel auto-fit height (no customHeight); row 2: an
            // explicit user height; row 3: no height attributes at all.
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1" ht="38.25"><c r="A1"><v>1</v></c></row>
<row r="2" ht="56" customHeight="1"><c r="A2"><v>2</v></c></row>
<row r="3"><c r="A3"><v>3</v></c></row>
</sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    // No sheetFormatPr customHeight: the sheet default stays auto-fit.
    assert!(!metadata.sheets[0].default_row_height_fixed);
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 2,
        start_column: 0,
        end_column: 0,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let row_of = |row: usize| result.rows.iter().find(|property| property.row == row);
    assert_eq!(row_of(0).and_then(|property| property.height), Some(38.25));
    assert!(!row_of(0).unwrap().custom_height);
    assert_eq!(row_of(1).and_then(|property| property.height), Some(56.0));
    assert!(row_of(1).unwrap().custom_height);
    assert!(row_of(2).is_none());
}

#[test]
fn captures_array_formula_refs_on_master_cells() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            // A1 is a CSE master spanning A1:A2 (follower A2 has only the
            // dead cached value); C1 is a single-cell array formula.
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1">
<c r="A1"><f t="array" ref="A1:A2">TRANSPOSE(B1:C1)</f><v>7</v></c>
<c r="B1"><v>7</v></c>
<c r="C1" t="str"><f t="array" ref="C1">B1&amp;""</f><v>7</v></c>
</row>
<row r="2"><c r="A2"><v>8</v></c></row>
</sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 1,
        start_column: 0,
        end_column: 2,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let cell_at = |row: usize, column: usize| {
        result
            .cells
            .iter()
            .find(|cell| cell.row == row && cell.column == column)
            .unwrap()
    };
    let master = cell_at(0, 0);
    assert_eq!(master.formula.as_deref(), Some("=TRANSPOSE(B1:C1)"));
    assert_eq!(master.array_ref.as_deref(), Some("A1:A2"));
    let single = cell_at(0, 2);
    assert_eq!(single.formula.as_deref(), Some("=B1&\"\""));
    assert_eq!(single.array_ref.as_deref(), Some("C1"));
    // Followers stay plain cached values; plain cells carry no ref.
    assert_eq!(cell_at(1, 0).array_ref, None);
    assert_eq!(cell_at(1, 0).formula, None);
    assert_eq!(cell_at(0, 1).array_ref, None);
}

/// Value-less `<c s="…"/>` cells used to be dropped, losing
/// borders/fills on blank and merged cells; later widened to
/// any xf differing from the default (number format / font / alignment).
#[test]
fn keeps_value_less_cells_whose_style_paints_borders_or_fill() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            // xf1: bordered, xf2: filled, xf3: bold-only (kept since #169).
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font/><font><b/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFCC00"/></patternFill></fill></fills>
<borders count="2"><border/><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf borderId="1" applyBorder="1"/><xf fillId="2" applyFill="1"/><xf fontId="1" applyFont="1"/></cellXfs>
</styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"/><c r="C1" s="1"></c><c r="D1" s="0"/><c r="E1"/><c r="F1" s="3"/></row>
<row r="2"><c r="A2" s="2"/></row>
</sheetData>
<mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    // Merges are parsed after sheetData (OOXML order) and are sheet-wide
    // data that stays empty until worksheet indexing completes, while the
    // range wait only covers row indexing — poll until the index is
    // complete so the merge assertion is deterministic.
    let range = CellRange {
        start_row: 0,
        end_row: 1,
        start_column: 0,
        end_column: 5,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };

    let mut cells: Vec<(usize, usize, bool, Option<usize>)> = result
        .cells
        .iter()
        .map(|cell| {
            (
                cell.row,
                cell.column,
                cell.value.is_some(),
                cell.style_index,
            )
        })
        .collect();
    cells.sort();
    assert_eq!(
        cells,
        vec![
            // No s= resolves to cellXfs[0], exactly like s="0".
            (0, 0, true, Some(0)),
            // Self-closing and open-empty styled blanks both survive.
            (0, 1, false, Some(1)),
            (0, 2, false, Some(1)),
            // Font-only blank survives too: the format applies the moment
            // the user types into the cell (#169). D1 (s="0", the default
            // xf) and E1 (no style) stay dropped.
            (0, 5, false, Some(3)),
            // Filled blank anchoring the merged range survives.
            (1, 0, false, Some(2)),
        ]
    );
    assert_eq!(result.merges.len(), 1);
}

/// A <c> without s= is cellXfs[0] in Excel, so the record must carry that
/// index: leaving it unset made the host fall back to the renderer's own
/// default font, and columns mixing s-less and s="0" cells alternated
/// between Calibri and Arial row by row (a production workbook).
#[test]
fn unstyled_cells_resolve_to_the_default_xf() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyAlignment="1"><alignment horizontal="center"/></xf></cellXfs>
</styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1"><c r="A1" t="inlineStr"><is><t>plain</t></is></c><c r="B1" s="0"><v>1</v></c><c r="C1" s="1"><f>B1*2</f><v>2</v></c><c r="D1"/></row>
</sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 3,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let mut cells: Vec<(usize, Option<usize>)> = result
        .cells
        .iter()
        .map(|cell| (cell.column, cell.style_index))
        .collect();
    cells.sort();
    // A1 (no s=) and B1 (s="0") are indistinguishable; the value-less,
    // style-less D1 is still dropped.
    assert_eq!(cells, vec![(0, Some(0)), (1, Some(0)), (2, Some(1))]);
}

/// <row r=> and <c r=> are both optional (54288.xlsx omits r on all but
/// each row's first cell); implicit addresses continue from the
/// predecessor. Dimension inference must count them too.
#[test]
fn assigns_implicit_addresses_without_r() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            // No <dimension>: the extent must be inferred from implicit
            // addresses as well. Row 3 anchors at C3 then continues
            // implicitly (D3, E3); the second row has no r (row 4) and
            // starts at column A.
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="3" spans="3:5"><c r="C3"><v>1</v></c><c><v>2</v></c><c><v>3</v></c></row>
<row><c><v>9</v></c></row>
</sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.sheets[0].row_count, 4);
    assert_eq!(metadata.sheets[0].column_count, 5);
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 3,
        start_column: 0,
        end_column: 4,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let mut cells: Vec<(usize, usize, f64)> = result
        .cells
        .iter()
        .filter_map(|cell| match cell.value {
            Some(CellValue::Number(number)) => Some((cell.row, cell.column, number)),
            _ => None,
        })
        .collect();
    cells.sort_by(|a, b| a.partial_cmp(b).unwrap());
    assert_eq!(
        cells,
        vec![(2, 2, 1.0), (2, 3, 2.0), (2, 4, 3.0), (3, 0, 9.0)]
    );
}

/// <row s= customFormat="1"> and <col style=> carry the default xf for
/// cells without one of their own; both used to be dropped entirely.
#[test]
fn reports_row_and_column_default_styles() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF000080"/></patternFill></fill></fills>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="3"><xf numFmtId="0" fillId="0"/><xf fillId="2" applyFill="1"/><xf fillId="2" applyFill="1"/></cellXfs>
</styleSheet>"#,
        ),
        (
            // Row 1 styles via customFormat; row 2's s without customFormat
            // is noise Excel ignores. The style-only <col> used to be
            // dropped with it.
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cols><col min="2" max="3" style="2"/><col min="5" max="5" width="12" customWidth="1"/></cols>
<sheetData>
<row r="1" s="1" customFormat="1"><c r="A1"><v>1</v></c></row>
<row r="2" s="1"><c r="A2"><v>2</v></c></row>
</sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let widths = &metadata.sheets[0].column_widths;
    let styled = widths
        .iter()
        .find(|width| width.style_index.is_some())
        .expect("style-only <col> must be kept");
    assert_eq!(
        (styled.start_column, styled.end_column, styled.style_index),
        (1, 2, Some(2))
    );
    assert!(
        widths
            .iter()
            .any(|width| width.width == Some(12.0) && width.style_index.is_none())
    );
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 1,
        start_column: 0,
        end_column: 0,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let style_of = |row: usize| {
        result
            .rows
            .iter()
            .find(|property| property.row == row)
            .and_then(|property| property.style_index)
    };
    assert_eq!(style_of(0), Some(1));
    assert_eq!(style_of(1), None);
}

/// An empty cell under a styled row or column has a format of its own, the
/// default one included, so it must reach the grid or the row's/column's
/// format shows where the file says it does not.
#[test]
fn keeps_valueless_cells_under_row_and_column_default_styles() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="3"><xf numFmtId="0"/><xf applyAlignment="1"><alignment horizontal="center"/></xf><xf numFmtId="0"/></cellXfs>
</styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<cols><col min="2" max="3" style="1"/></cols>
<sheetData>
<row r="1"><c r="A1"><v>1</v></c><c r="B1"/><c r="C1" s="2"/><c r="D1" s="2"/></row>
<row r="3" s="1" customFormat="1"><c r="D3" s="0"/></row>
<row r="4" s="1"><c r="D4"/></row>
</sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 3,
        start_column: 0,
        end_column: 3,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let mut kept: Vec<(usize, usize, Option<usize>)> = result
        .cells
        .iter()
        .map(|cell| (cell.row, cell.column, cell.style_index))
        .collect();
    kept.sort();
    assert_eq!(
        kept,
        vec![
            (0, 0, Some(0)),
            (0, 1, Some(0)),
            (0, 2, Some(2)),
            (2, 3, Some(0)),
        ]
    );
}

/// zh Excel/WPS date cells reference locale-reserved builtin numFmtIds
/// (27-36, 50-58) that carry no formatCode in styles.xml; they used to
/// resolve to None and render as raw date serials (e.g. 46230).
#[test]
fn resolves_locale_reserved_builtin_number_formats() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            // xf1: zh date (58), xf2: accounting (44), xf3: an explicit
            // numFmt entry reusing a reserved id, which must win over
            // the builtin table.
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="57" formatCode="yyyy/m/d"/></numFmts>
<fonts count="1"><font/></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="9"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="58" applyNumberFormat="1"/><xf numFmtId="44" applyNumberFormat="1"/><xf numFmtId="57" applyNumberFormat="1"/><xf numFmtId="27" applyNumberFormat="1"/><xf numFmtId="30" applyNumberFormat="1"/><xf numFmtId="55" applyNumberFormat="1"/><xf numFmtId="20" applyNumberFormat="1"/><xf numFmtId="21" applyNumberFormat="1"/></cellXfs>
</styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1" s="1"><v>46230</v></c><c r="B1" s="4"><v>45651</v></c><c r="C1" s="5"><v>45343</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let format = |index: usize| metadata.styles[index].number_format.as_deref();
    // The zh-CN month/day date format (U+6708 month, U+65E5 day),
    // escaped to keep the source ASCII-only.
    assert_eq!(format(1), Some("m\"\u{6708}\"d\"\u{65e5}\""));
    assert_eq!(
        format(2),
        Some(r#"_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)"#),
    );
    assert_eq!(format(3), Some("yyyy/m/d"));
    // Id 55 is a date in Excel (ja: yyyy-mm), not the ECMA zh time
    // pattern — a ja month header rendered "0\u{65f6}00\u{5206}" (#049).
    assert_eq!(format(6), Some("yyyy/m/d"));
    // Time builtins carry a leading zero on the hour in Excel (09:30),
    // not the ECMA h:mm text.
    assert_eq!(format(7), Some("hh:mm"));
    assert_eq!(format(8), Some("hh:mm:ss"));

    // Locale-reserved ids must follow the UI locale. In Portuguese (and
    // other day-first locales), id 58 is a full date rather than the
    // zh-CN month/day pattern that previously leaked into every workbook.
    let mut portuguese_sessions = WorkbookSessions::new();
    let portuguese = portuguese_sessions
        .open_with_locale(&path, "pt", None, &AtomicBool::new(false))
        .unwrap();
    let portuguese_format = |index: usize| portuguese.styles[index].number_format.as_deref();
    assert_eq!(portuguese_format(1), Some("d/m/yyyy"));
    assert_eq!(portuguese_format(3), Some("yyyy/m/d"));
    assert_eq!(portuguese_format(4), Some("d/m/yyyy"));
    assert_eq!(portuguese_format(5), Some("d/m/yyyy"));
    assert_eq!(portuguese_format(6), Some("d/m/yyyy"));
}

/// Builtin 14/22 are Excel's OS-region short-date formats; the host
/// passes the system pattern, explicit formatCode entries still win.
#[test]
fn applies_system_short_date_to_builtin_date_formats() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="165" formatCode="yyyy/mm/dd"/></numFmts>
<fonts count="1"><font/></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="14" applyNumberFormat="1"/><xf numFmtId="22" applyNumberFormat="1"/><xf numFmtId="165" applyNumberFormat="1"/><xf numFmtId="55" applyNumberFormat="1"/></cellXfs>
</styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1" s="1"><v>42438</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions
        .open_with_locale(&path, "en", Some("yyyy/m/d"), &AtomicBool::new(false))
        .unwrap();
    let format = |index: usize| metadata.styles[index].number_format.as_deref();
    assert_eq!(format(1), Some("yyyy/m/d"));
    assert_eq!(format(2), Some("yyyy/m/d hh:mm"));
    assert_eq!(format(3), Some("yyyy/mm/dd"));
    assert_eq!(format(4), Some("yyyy/m/d"));
    assert_eq!(metadata.short_date_format.as_deref(), Some("yyyy/m/d"));

    let mut default_sessions = WorkbookSessions::new();
    let default_metadata = default_sessions.open(&path).unwrap();
    let default_format = |index: usize| default_metadata.styles[index].number_format.as_deref();
    assert_eq!(default_format(1), Some("m/d/yyyy"));
    assert_eq!(default_format(2), Some("m/d/yy hh:mm"));
    assert!(default_metadata.short_date_format.is_none());
}

/// Hancom exports wrap individual styles.xml entries in
/// mc:AlternateContent; a core consumer resolves mc:Fallback (or a lone
/// mc:Choice) instead of dropping the entry and shifting every later id.
#[test]
fn resolves_alternate_content_style_entries() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            // font 1 and xf 1 are Fallback-wrapped, numFmt 165 and dxf 0
            // Choice-only: dropping any of them shifts the later indexes.
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:hs="http://schemas.haansoft.com/office/spreadsheet/8.0" mc:Ignorable="hs">
<numFmts count="1"><mc:AlternateContent><mc:Choice Requires="hs"><numFmt numFmtId="165" formatCode="0.000"/></mc:Choice></mc:AlternateContent></numFmts>
<fonts count="3"><font><sz val="11"/></font><mc:AlternateContent><mc:Choice Requires="hs"><font><b/><sz val="20"/></font></mc:Choice><mc:Fallback><font><b/><sz val="18"/></font></mc:Fallback></mc:AlternateContent><font><sz val="9"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf/></cellStyleXfs>
<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><mc:AlternateContent><mc:Fallback><xf fontId="1" applyFont="1"><alignment horizontal="center"/></xf></mc:Fallback></mc:AlternateContent><xf numFmtId="165" fontId="2" applyNumberFormat="1" applyFont="1"/></cellXfs>
<dxfs count="2"><mc:AlternateContent><mc:Fallback><dxf><font><b/></font></dxf></mc:Fallback></mc:AlternateContent><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>
</styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1" s="1"><v>1</v></c><c r="B1" s="2"><v>2.5</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.styles.len(), 3);
    // Fallback wins over Choice for the wrapped font (18, not 20).
    assert!(metadata.styles[1].bold);
    assert_eq!(metadata.styles[1].font_size, Some(18.0));
    assert_eq!(
        metadata.styles[1].horizontal_alignment.as_deref(),
        Some("center")
    );
    // Entries after the wrappers keep their declared ids.
    assert_eq!(metadata.styles[2].font_size, Some(9.0));
    assert_eq!(metadata.styles[2].number_format.as_deref(), Some("0.000"));
    assert_eq!(metadata.dxf_styles.len(), 2);
    assert!(metadata.dxf_styles[0].bold);
    assert_eq!(
        metadata.dxf_styles[1].fill_color.as_deref(),
        Some("#FF0000")
    );
}

#[test]
fn parses_shrink_to_fit_alignment() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/></font></fonts>
<fills count="1"><fill><patternFill patternType="none"/></fill></fills>
<borders count="1"><border/></borders>
<cellXfs count="3"><xf/><xf applyAlignment="1"><alignment horizontal="center" shrinkToFit="1"/></xf><xf applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>
</styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1" s="1" t="str"><v>text</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert!(!metadata.styles[0].shrink_to_fit);
    assert!(metadata.styles[1].shrink_to_fit);
    assert!(!metadata.styles[2].shrink_to_fit);
    assert!(metadata.styles[2].wrap_text);
}

#[test]
fn blank_cell_keeps_shrink_to_fit_only_style() {
    let default = CellStyle::default();
    let mut style = CellStyle::default();
    style.shrink_to_fit = true;
    assert!(style.styles_blank_cell(&default));
    assert!(!default.styles_blank_cell(&default));
}

#[test]
fn serializes_sparklines_in_expected_shape() {
    let group = SparklineGroupInfo {
        kind: "line".into(),
        color: Some("#376092".into()),
        negative_color: None,
        cells: vec![SparklineCellInfo {
            cell: "D2".into(),
            source_ref: "Sheet1!A2:C2".into(),
        }],
    };
    let json = serde_json::to_value(&group).unwrap();
    assert_eq!(
        json,
        serde_json::json!({
            "type": "line",
            "color": "#376092",
            "cells": [{ "cell": "D2", "sourceRef": "Sheet1!A2:C2" }]
        })
    );
}

/// The autoFilter's filterColumn criteria round-trip through the range
/// result: checked values (with XML escapes and the blank flag), comparison
/// criteria, and colId offsets. Color-filter columns and customSheetViews
/// copies of the autoFilter are ignored.
#[test]
fn reads_auto_filter_column_criteria() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>h</t></is></c></row><row r="2" hidden="1"><c r="A2"><v>1</v></c></row></sheetData><autoFilter ref="A1:C9"><filterColumn colId="0"><filters blank="1"><filter val="Tello &amp; Co"/><filter val="Café"/></filters></filterColumn><filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="5"/><customFilter operator="lessThanOrEqual" val="20"/></customFilters></filterColumn><filterColumn colId="2"><colorFilter dxfId="0"/></filterColumn></autoFilter><customSheetViews><customSheetView guid="{1}"><autoFilter ref="A1:A2"><filterColumn colId="0"><filters><filter val="stale"/></filters></filterColumn></autoFilter></customSheetView></customSheetViews></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet_id = metadata.sheets[0].id.clone();
    let range = CellRange {
        start_row: 0,
        end_row: 1,
        start_column: 0,
        end_column: 0,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    let area = result.auto_filter.expect("autoFilter range");
    assert_eq!(
        (
            area.start_row,
            area.start_column,
            area.end_row,
            area.end_column
        ),
        (0, 0, 8, 2)
    );
    assert_eq!(result.auto_filter_columns.len(), 2);
    let first = &result.auto_filter_columns[0];
    assert_eq!(first.col_id, 0);
    assert!(first.blank);
    assert_eq!(
        first.values.as_deref(),
        Some(&["Tello & Co".to_owned(), "Café".to_owned()][..])
    );
    assert!(first.customs.is_none());
    let second = &result.auto_filter_columns[1];
    assert_eq!(second.col_id, 1);
    assert!(second.values.is_none());
    assert!(!second.blank);
    let customs = second.customs.as_ref().expect("custom criteria");
    assert!(customs.and);
    assert_eq!(customs.filters.len(), 2);
    assert_eq!(customs.filters[0].val, "5");
    assert_eq!(customs.filters[0].operator.as_deref(), Some("greaterThan"));
    assert_eq!(customs.filters[1].val, "20");
    assert_eq!(
        customs.filters[1].operator.as_deref(),
        Some("lessThanOrEqual")
    );
}

/// `c:numFmt sourceLinked="1"` follows the referenced cells' number format
/// (Excel ignores the attribute's own formatCode), and the dLbls txPr font
/// reaches the wire.
#[test]
fn source_linked_chart_formats_follow_the_cells() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data Sheet" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0.0"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs></styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1" s="2" t="inlineStr"><is><t>North</t></is></c><c r="B1" s="1"><v>12.5</v></c></row><row r="2"><c r="A2" s="2" t="inlineStr"><is><t>South</t></is></c><c r="B2" s="1"><v>7</v></c></row></sheetData><drawing r:id="rId2"/></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
        ),
        (
            "xl/drawings/drawing1.xml",
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#,
        ),
        (
            "xl/charts/chart1.xml",
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>'Data Sheet'!$A$1:$A$2</c:f><c:strCache><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>South</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>'Data Sheet'!$B$1:$B$2</c:f><c:numCache><c:pt idx="0"><c:v>12.5</c:v></c:pt><c:pt idx="1"><c:v>7</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:dLbls><c:numFmt formatCode="[$$-409]#,##0" sourceLinked="1"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr b="1" sz="1200"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr><c:showVal val="1"/></c:dLbls><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="1"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let chart = metadata
        .visuals
        .iter()
        .find(|visual| visual.kind == "chart")
        .and_then(|visual| visual.chart.as_ref())
        .expect("chart visual");
    let cells = Some("\"$\"#,##0.0");
    assert_eq!(chart.y_axis.as_ref().unwrap().num_fmt.as_deref(), cells);
    assert_eq!(chart.data_label_format.as_deref(), cells);
    assert_eq!(chart.series[0].number_format.as_deref(), cells);
    // Text categories: the strRef keeps the axis literal.
    assert_eq!(chart.category_axis_format.as_deref(), Some("General"));
    assert_eq!(chart.series[0].category_format, None);
    let style = chart.data_label_style.as_ref().expect("label style");
    assert_eq!(style.color.as_deref(), Some("#FFFFFF"));
    assert_eq!(style.size, Some(12.0));
    assert_eq!(style.bold, Some(true));
}

/// Each `sourceLinked` axis format is read from the first cell of the series'
/// range, so a workbook with many such series used to reopen the worksheet
/// part once per referenced cell and stream it from byte zero. Every
/// reference must now be resolved in a single pass per worksheet, with the
/// per-cell formats unchanged.
#[test]
fn source_linked_chart_formats_resolve_in_one_pass_per_worksheet() {
    // Six charts over one large sheet, each pointing at a different first
    // cell far down the rows.
    const CHARTS: [(u32, &str); 6] = [
        (10, "#,##0"),
        (20, "#,##0.00"),
        (30, "0.00%"),
        (40, "#,##0"),
        (50, "#,##0.00"),
        (60, "0.00%"),
    ];
    // cellXfs: 0 General, 1 -> numFmtId 3, 2 -> 4, 3 -> 10.
    let styles = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="0"/><cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="3"/><xf numFmtId="4"/><xf numFmtId="10"/></cellXfs></styleSheet>"#;
    let mut rows = String::new();
    for (index, (row, _)) in CHARTS.iter().enumerate() {
        rows.push_str(&format!(
            r#"<row r="{row}"><c r="A{row}" t="inlineStr"><is><t>label</t></is></c><c r="B{row}" s="{}"><v>1</v></c></row>"#,
            index % 3 + 1
        ));
    }
    // Padding rows after the referenced ones, so a per-cell prefix scan has
    // real work to redo.
    for row in 70..=400 {
        rows.push_str(&format!(
            r#"<row r="{row}"><c r="D{row}"><v>0</v></c></row>"#
        ));
    }
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{rows}</sheetData></worksheet>"#
    );
    let mut anchors = String::new();
    let mut chart_rels = String::new();
    let mut entries: Vec<(String, String)> = vec![
        (
            "xl/workbook.xml".into(),
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#.into(),
        ),
        (
            "xl/_rels/workbook.xml.rels".into(),
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#.into(),
        ),
        ("xl/styles.xml".into(), styles.into()),
        ("xl/worksheets/sheet1.xml".into(), sheet),
        (
            "xl/worksheets/_rels/sheet1.xml.rels".into(),
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#.into(),
        ),
    ];
    for (index, (row, _)) in CHARTS.iter().enumerate() {
        let number = index + 1;
        anchors.push_str(&format!(
            r#"<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="100" cy="100"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{number}" name="Chart {number}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId{number}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor>"#
        ));
        chart_rels.push_str(&format!(
            r#"<Relationship Id="rId{number}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{number}.xml"/>"#
        ));
        entries.push((
            format!("xl/charts/chart{number}.xml"),
            format!(
                r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:val><c:numRef><c:f>Data!$B${row}:$B${row}</c:f><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart><c:valAx><c:axPos val="l"/><c:numFmt formatCode="0.0" sourceLinked="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>"#
            ),
        ));
    }
    entries.push((
        "xl/drawings/drawing1.xml".into(),
        format!(
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{anchors}</xdr:wsDr>"#
        ),
    ));
    entries.push((
        "xl/drawings/_rels/drawing1.xml.rels".into(),
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{chart_rels}</Relationships>"#
        ),
    ));

    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("fixture.xlsx");
    {
        let mut writer = zip::ZipWriter::new(File::create(&path).unwrap());
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        for (name, content) in &entries {
            writer.start_file(name.as_str(), options).unwrap();
            writer.write_all(content.as_bytes()).unwrap();
        }
        writer.finish().unwrap();
    }

    reset_sheet_passes();
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(
        sheet_passes(),
        1,
        "every chart reference must resolve in one worksheet pass"
    );
    let mut seen = 0;
    for visual in &metadata.visuals {
        let Some(chart) = visual.chart.as_ref() else {
            continue;
        };
        let row = CHARTS[seen].0;
        let expected = CHARTS[seen].1;
        assert_eq!(
            chart
                .y_axis
                .as_ref()
                .expect("value axis")
                .num_fmt
                .as_deref(),
            Some(expected),
            "chart {seen} keeps the format of Data!B{row}"
        );
        seen += 1;
    }
    assert_eq!(seen, CHARTS.len(), "every chart visual was resolved");
}

/// Rewrites one entry's declared uncompressed size in its local and central
/// headers; CRC and payload stay intact so the entry still inflates fully.
fn forge_declared_size(path: &Path, entry: &str, declared: u32) {
    const LOCAL_HEADER: u32 = 0x0403_4b50;
    const CENTRAL_HEADER: u32 = 0x0201_4b50;
    let mut bytes = fs::read(path).unwrap();
    let mut patched = 0;
    for index in 0..bytes.len().saturating_sub(4) {
        let signature = u32::from_le_bytes(bytes[index..index + 4].try_into().unwrap());
        // size at +22 (local) / +24 (central); name after the 30 / 46 byte fixed block
        let (name_len_at, extra_len_at, size_at, name_at) = match signature {
            LOCAL_HEADER => (26, 28, 22, 30),
            CENTRAL_HEADER => (28, 30, 24, 46),
            _ => continue,
        };
        let length_at = |at: usize| {
            u16::from_le_bytes(bytes[index + at..index + at + 2].try_into().unwrap()) as usize
        };
        let start = index + name_at + length_at(name_len_at) + length_at(extra_len_at);
        if start > bytes.len() || &bytes[index + name_at..start] != entry.as_bytes() {
            continue;
        }
        bytes[index + size_at..index + size_at + 4].copy_from_slice(&declared.to_le_bytes());
        patched += 1;
    }
    assert_eq!(patched, 2, "entry {entry} was not found in both headers");
    fs::write(path, &bytes).unwrap();
}

#[test]
fn rejects_media_entry_that_inflates_past_its_declared_size() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("bomb.xlsx");
    {
        let mut writer = zip::ZipWriter::new(File::create(&path).unwrap());
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        writer.start_file("xl/media/image1.png", options).unwrap();
        writer.write_all(&vec![b'A'; 4 * 1024 * 1024]).unwrap();
        writer.finish().unwrap();
    }
    forge_declared_size(&path, "xl/media/image1.png", 12);

    let mut archive = zip::ZipArchive::new(File::open(&path).unwrap()).unwrap();
    let result = crate::visuals::read_media(&mut archive, "xl/media/image1.png");
    assert!(
        result.is_err(),
        "a 12-byte declaration must not authorize a 4 MiB inflate"
    );
}

#[test]
fn malformed_cell_address_does_not_make_the_workbook_unopenable() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
<row r="1"><c r="A1"><v>10</v></c><c r="!bogus"><v>20</v></c><c r="C1"><v>30</v></c></row>
<row r="2"><c r="A2"><v>40</v></c><c r="ZZZZZZZZZZZZZZZZZZZZ1"><v>50</v></c></row>
</sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions
        .open(&path)
        .expect("one malformed address must not close the workbook");
    let result = sessions
        .read_range(
            &metadata.session_id,
            "sheet-1",
            &CellRange {
                start_row: 0,
                end_row: 1,
                start_column: 0,
                end_column: 2,
            },
        )
        .unwrap();
    let value_at = |row: usize, column: usize| {
        result
            .cells
            .iter()
            .find(|cell| cell.row == row && cell.column == column)
            .and_then(|cell| cell.value.clone())
    };
    let number = |value: Option<CellValue>| match value {
        Some(CellValue::Number(number)) => number,
        other => panic!("expected a number, got {other:?}"),
    };
    assert_eq!(number(value_at(0, 0)), 10.0);
    assert_eq!(number(value_at(0, 1)), 20.0);
    assert_eq!(number(value_at(0, 2)), 30.0);
    assert_eq!(number(value_at(1, 0)), 40.0);
    assert_eq!(number(value_at(1, 1)), 50.0);
}

/// A picture inside a note comes back as an id the client fetches with
/// `read_media`, and the bytes that come back are the picture itself. Excel
/// paints it as a frame fill on the note shape; the `imagedata` spelling
/// some older producers write still resolves.
#[test]
fn reads_the_picture_a_note_is_showing() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r##"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"##,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r##"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"##,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r##"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>1</v></c></row></sheetData><legacyDrawing r:id="rId2"/></worksheet>"##,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r##"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>"##,
        ),
        (
            "xl/comments1.xml",
            r##"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Ada</author></authors><commentList><comment ref="A1" authorId="0"><text><t>the older spelling</t></text></comment><comment ref="$B$1" authorId="0"><text><t>the old photograph</t></text></comment></commentList></comments>"##,
        ),
        (
            "xl/drawings/vmlDrawing1.vml",
            r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;visibility:hidden" o:insetmode="auto"><v:imagedata r:id="rId1" o:relid="rId1"/><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape><v:shape id="_x0000_s1026" type="#_x0000_t202" style="position:absolute;visibility:hidden" o:insetmode="auto"><v:fill o:relid="rId2" o:title="photo.png" recolor="t" rotate="t" type="frame"/><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>"##,
        ),
        (
            "xl/drawings/_rels/vmlDrawing1.vml.rels",
            r##"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.png"/></Relationships>"##,
        ),
        ("xl/media/image1.png", "the older picture bytes"),
        ("xl/media/image2.png", "the picture bytes"),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let comments = &metadata.sheets[0].comments;
    assert_eq!(comments.len(), 2);
    let older = comments
        .iter()
        .find(|comment| comment.row == 0 && comment.column == 0)
        .expect("the A1 comment");
    let older_image = older
        .image
        .as_ref()
        .expect("the imagedata spelling resolves");
    assert_eq!(older_image.media_path, "xl/media/image1.png");
    let filled = comments
        .iter()
        .find(|comment| comment.row == 0 && comment.column == 1)
        .expect("the B1 comment");
    assert_eq!(filled.text, "the old photograph");
    let image = filled.image.as_ref().expect("the note has a picture");
    assert_eq!(image.media_path, "xl/media/image2.png");

    // The id the comment carries resolves through read_media like any other.
    let media = sessions
        .read_media(&metadata.session_id, &image.id)
        .unwrap();
    assert_eq!(media.media_type, "image/png");
    assert_eq!(
        base64::Engine::decode(&base64::engine::general_purpose::STANDARD, &media.base64,).unwrap(),
        b"the picture bytes"
    );
}

/// A note with no picture — the ordinary case — must not grow one, and neither
/// must a note whose shape points at a relationship the package does not have,
/// or one carrying the relationship-less `imagedata` placeholder WPS writes on
/// every note.
#[test]
fn a_note_without_a_working_picture_reports_none() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r##"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"##,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r##"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"##,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r##"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><legacyDrawing r:id="rId2"/></worksheet>"##,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r##"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>"##,
        ),
        (
            "xl/comments1.xml",
            r##"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Ada</author></authors><commentList><comment ref="A1" authorId="0"><text><t>just words</t></text></comment><comment ref="A3" authorId="0"><text><t>placeholder only</t></text></comment><comment ref="A5" authorId="0"><text><t>pointing nowhere</t></text></comment></commentList></comments>"##,
        ),
        (
            "xl/drawings/vmlDrawing1.vml",
            r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;visibility:hidden"><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape><v:shape id="_x0000_s1026" type="#_x0000_t202" style="position:absolute;visibility:hidden"><v:imagedata o:title=""/><x:ClientData ObjectType="Note"><x:Row>2</x:Row><x:Column>0</x:Column></x:ClientData></v:shape><v:shape id="_x0000_s1027" type="#_x0000_t202" style="position:absolute;visibility:hidden"><v:imagedata r:id="rIdGone"/><x:ClientData ObjectType="Note"><x:Row>4</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>"##,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let comments = &metadata.sheets[0].comments;
    assert_eq!(comments.len(), 3);
    for comment in comments {
        assert!(comment.image.is_none(), "{:?}", comment.image);
    }
    assert_eq!(comments[0].text, "just words");
    assert_eq!(comments[1].text, "placeholder only");
    assert_eq!(comments[2].text, "pointing nowhere");
}

/// A threaded comment shows its real body (root text plus replies) under
/// the person's display name, not the legacy mirror's boilerplate.
#[test]
fn reads_threaded_comment_body_instead_of_legacy_mirror() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/></Relationships>"#,
        ),
        (
            "xl/persons/person.xml",
            r#"<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Ada" id="{P1}" userId="ada" providerId="None"/></personList>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#,
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/><Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>"#,
        ),
        (
            "xl/comments1.xml",
            r#"<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>tc={R1}</author><author>Bob</author></authors><commentList><comment ref="A1" authorId="0"><text><t>[Threaded comment] boilerplate</t></text></comment><comment ref="B2" authorId="1"><text><t>plain note</t></text></comment></commentList></comments>"#,
        ),
        (
            "xl/threadedComments/threadedComment1.xml",
            r#"<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="A1" dT="2024-05-06T07:08:09.10" personId="{P1}" id="{R1}" done="1"><text>Root text</text></threadedComment><threadedComment ref="A1" personId="{P1}" id="{R2}" parentId="{R1}"><text>Reply text</text></threadedComment></ThreadedComments>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let comments = &metadata.sheets[0].comments;
    assert_eq!(comments.len(), 2);
    assert_eq!(comments[0].author, "Ada");
    assert_eq!(comments[0].text, "Root text\n\nReply text");
    let thread = comments[0].thread.as_ref().unwrap();
    assert_eq!(thread.id, "{R1}");
    assert_eq!(thread.person_id, "{P1}");
    assert_eq!(thread.text, "Root text");
    assert!(thread.done);
    assert_eq!(thread.d_t, "2024-05-06T07:08:09.10");
    assert_eq!(thread.replies.len(), 1);
    assert_eq!(thread.replies[0].id, "{R2}");
    assert_eq!(thread.replies[0].author, "Ada");
    assert_eq!(thread.replies[0].text, "Reply text");
    assert_eq!(comments[1].author, "Bob");
    assert_eq!(comments[1].text, "plain note");
    assert!(comments[1].thread.is_none());
}

/// Excel-parity protection surface: the sheet flags (lock-style attributes
/// default to 1, select/objects/scenarios default to 0), the hashed password
/// and the xf-level `protection locked="0"` unlock survive to the renderer,
/// and an unlocked blank cell is kept so the editor knows it is editable.
#[test]
fn reads_sheet_protection_flags_hash_and_unlocked_styles() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font/></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="2"><xf/><xf><protection locked="0"/></xf></cellStyleXfs>
<cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf applyProtection="1"><protection locked="0"/></xf><xf applyProtection="1"><protection hidden="1"/></xf><xf><protection locked="0"/></xf><xf xfId="1"/></cellXfs>
</styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
<row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"/><c r="C1" s="2"><f>A1</f><v>1</v></c></row>
</sheetData>
<sheetProtection algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="c2FsdA==" spinCount="100000" sheet="1" objects="1" scenarios="1" formatCells="0" sort="0" selectLockedCells="1"/>
<protectedRanges><protectedRange name="Input" sqref="B1"><securityDescriptor>acl</securityDescriptor></protectedRange></protectedRanges>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let sheet = &metadata.sheets[0];
    let sheet_id = sheet.id.clone();
    let early = sheet.protection.sheet_protection.as_ref().unwrap();
    assert!(early.protected && early.has_password);
    assert_eq!(sheet.protection.protected_ranges[0].name, "Input");
    assert!(sheet.protection.protected_ranges[0].has_password);
    assert_eq!(metadata.styles[1].locked, Some(false));
    assert_eq!(metadata.styles[1].hidden, None);
    assert_eq!(metadata.styles[2].locked, None);
    assert_eq!(metadata.styles[2].hidden, Some(true));
    // No applyProtection: the own child is ignored, the named style decides.
    assert_eq!(metadata.styles[3].locked, None);
    assert_eq!(metadata.styles[4].locked, Some(false));

    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 2,
    };
    let result = loop {
        let result = sessions
            .read_range(&metadata.session_id, &sheet_id, &range)
            .unwrap();
        if result.indexing_complete {
            break result;
        }
        std::thread::sleep(std::time::Duration::from_millis(5));
    };
    // The unlocked blank B1 is kept (Excel's classic input cell).
    assert!(
        result
            .cells
            .iter()
            .any(|cell| cell.row == 0 && cell.column == 1 && cell.style_index == Some(1))
    );

    let status = sessions
        .read_range_with_mode(
            &metadata.session_id,
            &sheet_id,
            &range,
            RangeReadMode::Status,
            None,
            false,
        )
        .unwrap();
    assert!(status.indexing_complete);
    assert_eq!(status.indexed_through_row, result.indexed_through_row);
    assert!(status.cells.is_empty());
    assert_eq!(result.protected_ranges[0].sqref, "B1");

    let protection = result.sheet_protection.expect("sheetProtection parsed");
    assert!(protection.protected);
    assert!(protection.has_password);
    assert_eq!(
        serde_json::to_value(&protection).unwrap()["password"],
        serde_json::json!({
            "algorithmName": "SHA-512",
            "hashValue": "aGFzaA==",
            "saltValue": "c2FsdA==",
            "spinCount": 100_000,
        })
    );
    match protection.password {
        Some(SheetPasswordHash::Hashed {
            algorithm_name,
            hash_value,
            salt_value,
            spin_count,
        }) => {
            assert_eq!(algorithm_name, "SHA-512");
            assert_eq!(hash_value, "aGFzaA==");
            assert_eq!(salt_value, "c2FsdA==");
            assert_eq!(spin_count, 100_000);
        }
        other => panic!("unexpected password hash: {other:?}"),
    }
    let allow = protection.allow;
    assert!(allow.format_cells);
    assert!(allow.sort);
    assert!(!allow.format_rows);
    assert!(!allow.insert_rows);
    assert!(!allow.objects);
    assert!(!allow.scenarios);
    assert!(!allow.select_locked_cells);
    assert!(allow.select_unlocked_cells);
}

#[test]
fn legacy_sheet_password_attribute_reads_as_legacy_hash() {
    let xml = br#"<sheetProtection password="CBEB" sheet="1"/>"#;
    let mut reader = Reader::from_reader(&xml[..]);
    let event = reader.read_event().unwrap();
    let Event::Empty(element) = event else {
        panic!("expected an empty element")
    };
    let info = parse_sheet_protection(&reader, &element).unwrap();
    assert!(info.protected && info.has_password);
    assert!(
        matches!(info.password, Some(SheetPasswordHash::Legacy { ref legacy }) if legacy == "CBEB")
    );
    assert!(info.allow.select_locked_cells && info.allow.objects && !info.allow.format_cells);
}

#[test]
fn unlocked_normal_style_marks_locked_xfs_explicitly() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf applyProtection="1"><protection locked="0"/></xf><xf/><xf applyProtection="1"><protection locked="1"/></xf></cellXfs></styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.styles[0].locked, Some(false));
    assert_eq!(metadata.styles[1].locked, Some(true));
    assert_eq!(metadata.styles[2].locked, Some(true));
}

#[test]
fn parses_cell_font_vert_align() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/styles.xml",
            r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="4"><font><sz val="11"/></font><font><sz val="11"/><vertAlign val="superscript"/></font><font><sz val="11"/><vertAlign val="subscript"/></font><font><sz val="11"/><vertAlign val="baseline"/></font></fonts>
<fills count="1"><fill><patternFill patternType="none"/></fill></fills>
<borders count="1"><border/></borders>
<cellXfs count="4"><xf fontId="0"/><xf fontId="1"/><xf fontId="2"/><xf fontId="3"/></cellXfs>
</styleSheet>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="A1" s="1"><v>2</v></c></row></sheetData>
</worksheet>"#,
        ),
    ]);

    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    assert_eq!(metadata.styles[0].vert_align, None);
    assert_eq!(
        metadata.styles[1].vert_align.as_deref(),
        Some("superscript")
    );
    assert_eq!(metadata.styles[2].vert_align.as_deref(), Some("subscript"));
    assert_eq!(metadata.styles[3].vert_align, None);
}

/// A cancel already in flight when the open is dispatched must abandon it
/// outright: the host has no session id to read-range or close against, so
/// a half-registered session would be unreachable garbage.
#[test]
fn cancelled_open_registers_no_session() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>hi</t></is></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let error = sessions
        .open_with_locale(&path, "zh", None, &AtomicBool::new(true))
        .unwrap_err();
    assert!(matches!(error, SidecarError::Cancelled), "{error:?}");
    assert_eq!(
        sessions.session_count(),
        0,
        "a cancelled open left a session a later read-range could hit"
    );
    // An uncancelled open of the same workbook still works, so the abort was
    // the flag and not a fixture the engine cannot read.
    assert_eq!(sessions.open(&path).unwrap().sheets.len(), 1);
}

/// The one abort that happens after the cache directory exists must reclaim
/// it. create_cache_directory owns the directory from the moment it is
/// created, so returning on a cancel removes it exactly as a committed one is
/// kept for Close to reclaim later.
#[test]
fn cancel_after_the_cache_directory_is_created_reclaims_it() {
    let session_id = Uuid::new_v4().to_string();
    let path = std::env::temp_dir().join(format!("genspark-ai-excel-{session_id}"));

    let error = create_cache_directory(&session_id, &AtomicBool::new(true)).unwrap_err();
    assert!(matches!(error, SidecarError::Cancelled), "{error:?}");
    assert!(
        !path.exists(),
        "the cancelled open leaked its cache directory {path:?}"
    );
}

/// The guard is what makes the abort path as clean as the success path: it
/// removes the directory on every exit until the open commits it, and keeps
/// it afterwards.
#[test]
fn cache_directory_outlives_the_open_only_once_committed() {
    let committed_id = Uuid::new_v4().to_string();
    let committed = std::env::temp_dir().join(format!("genspark-ai-excel-{committed_id}"));
    let mut directory = create_cache_directory(&committed_id, &AtomicBool::new(false)).unwrap();
    assert!(committed.exists());
    directory.commit();
    drop(directory);
    assert!(
        committed.exists(),
        "a committed cache directory must survive the open for Close to reclaim"
    );
    fs::remove_dir_all(&committed).unwrap();

    // Uncommitted, the guard reclaims it on drop.
    let abandoned_id = Uuid::new_v4().to_string();
    let abandoned = std::env::temp_dir().join(format!("genspark-ai-excel-{abandoned_id}"));
    drop(create_cache_directory(&abandoned_id, &AtomicBool::new(false)).unwrap());
    assert!(!abandoned.exists());
}

/// The per-stage polls are cooperative: an open that runs with the flag
/// clear must still succeed, so the checkpoints never fire on their own.
#[test]
fn an_uncancelled_open_completes_and_keeps_its_cache_directory() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:A1"/><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>hi</t></is></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions
        .open_with_locale(&path, "zh", None, &AtomicBool::new(false))
        .unwrap();
    let cache = std::env::temp_dir().join(format!("genspark-ai-excel-{}", metadata.session_id));
    assert!(cache.exists(), "a completed open lost its cache directory");
    assert_eq!(sessions.session_count(), 1);
    // Close still reclaims it.
    sessions.close(&metadata.session_id).unwrap();
    assert!(!cache.exists());
}

/// A workbook part that lies about its size inflates fully on the XML read path.
///
/// `read_media` is capped by `copy_entry_bounded`, and the docx/pptx hosts run
/// `@genoffice/zip-gate` before opening at all — but `read_zip_string` is a
/// plain `read_to_string`, and it is how nearly every workbook part is loaded.
/// `validate_entries` checks the entry *count* and the paths, never the bytes.
/// A workbook therefore gets a full unbounded allocation out of one crafted
/// entry, where every other ingest path in the product refuses it
/// (genoffice#781, genoffice#1386).
#[test]
fn rejects_xml_entry_that_inflates_past_its_declared_size() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("bomb.xlsx");
    {
        let mut writer = zip::ZipWriter::new(File::create(&path).unwrap());
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        writer
            .start_file("xl/worksheets/sheet1.xml", options)
            .unwrap();
        writer.write_all(&vec![b'A'; 4 * 1024 * 1024]).unwrap();
        writer.finish().unwrap();
    }
    forge_declared_size(&path, "xl/worksheets/sheet1.xml", 12);

    let mut archive = zip::ZipArchive::new(File::open(&path).unwrap()).unwrap();
    let result = crate::xml_util::read_zip_string(&mut archive, "xl/worksheets/sheet1.xml");
    assert!(
        result.is_err(),
        "an entry declaring 12 bytes inflated to 4 MiB and was read anyway"
    );
}

/// An honestly declared metadata part still has a ceiling: a highly
/// compressible `xl/workbook.xml` far past `MAX_METADATA_PART_BYTES` is refused
/// before it is materialised (genoffice#1002).
#[test]
fn rejects_oversized_metadata_part_that_declares_its_size() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("big-workbook.xlsx");
    let size = crate::xml_util::MAX_METADATA_PART_BYTES as usize + 1;
    {
        let mut writer = zip::ZipWriter::new(File::create(&path).unwrap());
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        writer.start_file("xl/workbook.xml", options).unwrap();
        writer.write_all(b"<workbook>").unwrap();
        let chunk = vec![b' '; 1 << 20];
        let mut written = 0;
        while written < size {
            writer.write_all(&chunk).unwrap();
            written += chunk.len();
        }
        writer.write_all(b"</workbook>").unwrap();
        writer.finish().unwrap();
    }
    assert!(std::fs::metadata(&path).unwrap().len() < 1024 * 1024);

    let mut archive = zip::ZipArchive::new(File::open(&path).unwrap()).unwrap();
    let error = crate::xml_util::read_zip_string(&mut archive, "xl/workbook.xml").unwrap_err();
    assert!(
        error.to_string().contains("metadata part limit"),
        "unexpected error: {error}"
    );
}

/// The same entry read honestly must still succeed: the cap is on the payload,
/// not on legitimate parts.
#[test]
fn reads_xml_entry_that_matches_its_declaration() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("ok.xlsx");
    {
        let mut writer = zip::ZipWriter::new(File::create(&path).unwrap());
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        writer
            .start_file("xl/worksheets/sheet1.xml", options)
            .unwrap();
        writer
            .write_all(br#"<worksheet><sheetData><row r="1"/></sheetData></worksheet>"#)
            .unwrap();
        writer.finish().unwrap();
    }
    let mut archive = zip::ZipArchive::new(File::open(&path).unwrap()).unwrap();
    let value = crate::xml_util::read_zip_string(&mut archive, "xl/worksheets/sheet1.xml").unwrap();
    assert!(value.contains("sheetData"));
}

/// A password-encrypted .xlsx is an OLE2 compound container, not a ZIP
/// package: the open must explain that instead of surfacing the zip
/// reader's "invalid Zip archive: Could not find EOCD" (genoffice#2076).
#[test]
fn encrypted_workbook_reports_password_protection() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("encrypted.xlsx");
    let mut bytes = vec![0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    bytes.extend_from_slice(&[0u8; 512]);
    std::fs::write(&path, &bytes).unwrap();

    let mut sessions = WorkbookSessions::new();
    let error = sessions.open(&path).unwrap_err();
    let message = error.to_string();
    assert!(
        message.contains("password-protected"),
        "expected a password-protection explanation, got: {message}"
    );
}

/// A rich run's rPr keeps the underline variant through the file read
/// (genoffice#2912): double and bare-single stay distinguishable for the renderer. A
/// foreign writer's token stays underlined but degrades to plain single —
/// passing it through would fail the preload's run validation and reject
/// the whole file.
#[test]
fn rich_run_underline_keeps_its_variant() {
    let (_dir, path) = open_fixture(&[
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/sharedStrings.xml",
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><rPr><u val="double"/></rPr><t>two</t></r><r><rPr><u/></rPr><t>one</t></r><r><rPr><u val="wavy"/></rPr><t>odd</t></r></si></sst>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>"#,
        ),
    ]);
    let mut sessions = WorkbookSessions::new();
    let metadata = sessions.open(&path).unwrap();
    let range = CellRange {
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column: 0,
    };
    let result = sessions
        .read_range(&metadata.session_id, "sheet-1", &range)
        .unwrap();
    let runs = result.cells[0].rich.as_ref().unwrap();
    assert!(runs[0].underline);
    assert_eq!(runs[0].underline_style.as_deref(), Some("double"));
    assert!(runs[1].underline);
    assert_eq!(runs[1].underline_style, None);
    assert!(runs[2].underline);
    assert_eq!(runs[2].underline_style, None);
}

#[test]
fn progressive_threshold_streams_moderate_workbooks() {
    let source = |xml_bytes| WorksheetOpenSource {
        path: "xl/worksheets/sheet1.xml".to_owned(),
        xml_bytes,
    };
    assert!(!source(4 * 1024 * 1024 - 1).should_stream());
    assert!(source(4 * 1024 * 1024).should_stream());
    assert!(!source(4 * 1024 * 1024).is_large());
    assert!(source(32 * 1024 * 1024).is_large());
}
