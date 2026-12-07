//! Blank cells that carry no value, the way Excel reads them.
//!
//! A `<c>` with no formula, no `<v>` text and no inline string holds nothing:
//! Excel shows it blank, COUNTA skips it, `=""` and ISBLANK hold. Writers
//! leave such cells wherever only a border or fill was set; openpyxl writes
//! them as `<c r="C72" s="39" t="n"></c>`, others as `<v></v>`. IronCalc
//! 0.9.1 imports the typed ones as the number 0, which changes every count
//! and blank test over them (an `IF(COUNTA($C72)=0,"",…)` numbering column
//! numbers every styled row). IronCalc is an external crate, so the repair
//! runs on our side of the import: after the model loads, those cells are
//! cleared and keep their style.

use std::fs::File;
use std::io::BufReader;
use std::path::Path;

use ironcalc::base::Model;
use ironcalc::base::expressions::types::Area;
use ironcalc::base::types::Cell;
use quick_xml::Reader;
use quick_xml::events::Event;
use zip::ZipArchive;

use crate::SidecarError;
use crate::workbook::{
    normalize_worksheet_path, read_sheet_declarations, read_workbook_relationships,
};
use crate::xml_util::{decode_text, zip_entry};

/// Clears every model cell whose worksheet XML carries no value and that the
/// import turned into content. Sheets the package cannot map are left as
/// imported: this pass only ever removes a phantom value.
pub(crate) fn blank_valueless_cells(model: &mut Model, path: &Path) -> Result<(), SidecarError> {
    let mut archive = ZipArchive::new(File::open(path)?)?;
    let (declarations, ..) = read_sheet_declarations(&mut archive)?;
    let relationships = read_workbook_relationships(&mut archive)?;
    for (sheet, declaration) in declarations.iter().enumerate() {
        if sheet >= model.workbook.worksheets.len() {
            break;
        }
        let Some(target) = relationships.get(&declaration.relationship_id) else {
            continue;
        };
        let Ok(part) = normalize_worksheet_path(target) else {
            continue;
        };
        let cells = match zip_entry(&mut archive, &part) {
            Ok(entry) => valueless_cells(BufReader::new(entry))?,
            Err(_) => continue,
        };
        clear_imported_values(model, sheet, &cells);
    }
    Ok(())
}

/// `(row, column)` (1-based, as IronCalc counts) of the cells in one
/// worksheet part that hold neither a formula, a `<v>` text nor an inline
/// string.
fn valueless_cells<R: std::io::BufRead>(source: R) -> Result<Vec<(i32, i32)>, SidecarError> {
    let mut reader = Reader::from_reader(source);
    let mut buffer = Vec::new();
    let mut found = Vec::new();
    // the cell being read: its position and whether anything filled it
    let mut current: Option<(i32, i32)> = None;
    let mut filled = false;
    let mut in_value = false;
    loop {
        match reader.read_event_into(&mut buffer)? {
            Event::Start(element) => match element.local_name().as_ref() {
                "c" => {
                    current = cell_position(&element);
                    filled = false;
                }
                "f" | "is" => filled = true,
                "v" => in_value = true,
                _ => {}
            },
            Event::Empty(element) => match element.local_name().as_ref() {
                // `<c r="A1" s="1"/>`: nothing inside, already blank on import
                "c" => current = None,
                "f" => filled = true,
                _ => {}
            },
            Event::Text(text) if in_value => {
                if !decode_text(&text)?.trim().is_empty() {
                    filled = true;
                }
            }
            Event::GeneralRef(_) if in_value => filled = true,
            Event::End(element) => match element.local_name().as_ref() {
                "v" => in_value = false,
                "c" => {
                    if let Some(position) = current.take()
                        && !filled
                    {
                        found.push(position);
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    Ok(found)
}

fn cell_position(element: &quick_xml::events::BytesStart<'_>) -> Option<(i32, i32)> {
    let reference = element
        .attributes()
        .with_checks(false)
        .flatten()
        .find(|attribute| attribute.key.local_name().as_ref() == "r")?;
    let (row, column) = parse_a1(&reference.value)?;
    Some((row as i32 + 1, column as i32 + 1))
}

/// `C72` → `(71, 2)`, 0-based.
fn parse_a1(reference: &str) -> Option<(u32, u32)> {
    let split = reference.find(|ch: char| ch.is_ascii_digit())?;
    let (letters, digits) = reference.split_at(split);
    if letters.is_empty() || letters.len() > 3 || digits.is_empty() {
        return None;
    }
    let mut column = 0u32;
    for ch in letters.chars() {
        let upper = ch.to_ascii_uppercase();
        if !upper.is_ascii_uppercase() {
            return None;
        }
        column = column * 26 + u32::from(upper as u8 - b'A') + 1;
    }
    let row = digits.parse::<u32>().ok()?;
    (row > 0).then(|| (row - 1, column - 1))
}

fn clear_imported_values(model: &mut Model, sheet: usize, cells: &[(i32, i32)]) {
    let Some(worksheet) = model.workbook.worksheets.get(sheet) else {
        return;
    };
    let phantom: Vec<(i32, i32)> = cells
        .iter()
        .copied()
        .filter(|&(row, column)| {
            worksheet
                .cell(row, column)
                .as_deref()
                .is_some_and(|cell| !matches!(cell, Cell::EmptyCell { .. }))
        })
        .collect();
    for (row, column) in phantom {
        // clears the content and keeps the style; a failure leaves the imported value
        let _ = model.range_clear_contents(&Area {
            sheet: sheet as u32,
            row,
            column,
            width: 1,
            height: 1,
        });
    }
}
