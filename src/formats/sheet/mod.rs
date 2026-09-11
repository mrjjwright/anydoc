//! Excel and OpenDocument spreadsheets via calamine.

use crate::error::ConvertError;
use crate::model::{
    Block, Cell, Document, DocumentWithSource, GridBuilder, Inline, SourceLocator, SourceMap,
    SourceMetadata, SourceNode, SourceNodeKind, SpreadsheetCellSource, SpreadsheetCellStyle,
    SpreadsheetColumnSource, SpreadsheetRowSource, SpreadsheetSheetVisibility,
    SpreadsheetValueType, TableKind,
};
use crate::package::Package;
use crate::package::relationships::{read_rels, rels_part_for};
use crate::shared::header::resolve_header_rows;
use crate::shared::text::clean_text;
use calamine::{Data, Dimensions, Reader, SheetVisible, Sheets, open_workbook_auto_from_rs};
use std::collections::{HashMap, HashSet};
use std::io::Cursor;

/// Run one calamine operation behind a panic barrier: the calamine fork can
/// panic on corrupt containers (pending an upstream fix), and a dependency
/// panic must degrade to a typed error - while bugs in this crate's own code
/// stay panics. `AssertUnwindSafe` is sound here because a caught panic
/// always propagates as an error, so the workbook is never used again.
fn contained<T>(op: &str, f: impl FnOnce() -> T) -> Result<T, ConvertError> {
    std::panic::catch_unwind(std::panic::AssertUnwindSafe(f)).map_err(|_| {
        log::warn!("spreadsheet parser panicked during {op} on malformed input");
        ConvertError::malformed("unreadable workbook (parser aborted)")
    })
}

pub fn parse(bytes: &[u8]) -> Result<Document, ConvertError> {
    Ok(parse_with_source(bytes)?.document)
}

/// Parse a workbook and retain workbook, sheet and cell source evidence.
pub fn parse_with_source(bytes: &[u8]) -> Result<DocumentWithSource, ConvertError> {
    parse_with_source_kind(bytes, false)
}

/// Parse an ODS workbook when the caller has already identified its format.
pub fn parse_ods_with_source(bytes: &[u8]) -> Result<DocumentWithSource, ConvertError> {
    parse_with_source_kind(bytes, true)
}

fn parse_with_source_kind(
    bytes: &[u8],
    force_ods: bool,
) -> Result<DocumentWithSource, ConvertError> {
    let mut workbook = if force_ods {
        contained("ODS workbook open", || calamine::Ods::new(Cursor::new(bytes)))?
            .map(Sheets::Ods)
            .map_err(|error| ConvertError::malformed(format!("unreadable ODS workbook: {error}")))?
    } else {
        contained("workbook open", || open_workbook_auto_from_rs(Cursor::new(bytes)))?
            .map_err(map_open_error)?
    };
    let source_format = match &workbook {
        Sheets::Xlsx(_) => "xlsx",
        Sheets::Xls(_) => "xls",
        Sheets::Xlsb(_) => "xlsb",
        Sheets::Ods(_) => "ods",
    };
    let sheet_names = contained("sheet listing", || workbook.sheet_names().to_owned())?;
    let sheet_metadata = workbook.sheets_metadata().to_vec();
    let xlsx_parts =
        if source_format == "xlsx" { xlsx_sheet_parts(bytes)? } else { HashMap::new() };
    let xlsx_styles = if source_format == "xlsx" { xlsx_styles(bytes)? } else { Vec::new() };
    let multi_sheet = sheet_names.len() > 1;
    let merged = merged_regions(&mut workbook, &sheet_names)?;

    let mut doc = Document::default();
    let mut source = SourceMap::default();
    source.nodes.push(SourceNode {
        locator: SourceLocator {
            format: source_format.into(),
            part: "workbook".into(),
            kind: SourceNodeKind::Workbook,
            native_id: None,
            native_name: None,
            path: vec![],
        },
        text: None,
        metadata: Some(SourceMetadata::Workbook {
            format: source_format.into(),
            capabilities: if source_format == "xlsx" {
                vec!["cell.setValue".into(), "cell.setFormula".into(), "cell.clear".into()]
            } else {
                Vec::new()
            },
        }),
    });
    if source_format == "xlsx" {
        append_xlsx_workbook_evidence(bytes, &mut source)?;
    }
    let mut failed = 0usize;
    for (sheet_index, name) in sheet_names.iter().enumerate() {
        let visibility = sheet_metadata
            .iter()
            .find(|sheet| sheet.name == *name)
            .map(|sheet| spreadsheet_visibility(sheet.visible))
            .unwrap_or(SpreadsheetSheetVisibility::Unknown);
        source.nodes.push(SourceNode {
            locator: SourceLocator {
                format: source_format.into(),
                part: xlsx_parts.get(name).cloned().unwrap_or_else(|| "workbook".into()),
                kind: SourceNodeKind::Sheet,
                native_id: Some(name.clone()),
                native_name: Some(name.clone()),
                path: vec![sheet_index as u32],
            },
            text: None,
            metadata: Some(SourceMetadata::Sheet {
                order: sheet_index as u32,
                name: name.clone(),
                visibility,
                protected: false,
                data_validation_count: 0,
                data_validations: Vec::new(),
                conditional_formats: Vec::new(),
                merges: Vec::new(),
                frozen_rows: 0,
                frozen_columns: 0,
                auto_filter: String::new(),
                tab_color: String::new(),
                show_grid_lines: true,
                default_row_height: None,
                default_column_width: None,
                notes: Vec::new(),
                comments: Vec::new(),
                drawings: Vec::new(),
                sparklines: Vec::new(),
            }),
        });
        let sheet_part = xlsx_parts.get(name).cloned().unwrap_or_else(|| name.clone());
        let range = match contained("worksheet read", || workbook.worksheet_range(name))? {
            Ok(range) => Some(range),
            Err(error) => {
                log::warn!("skipping unreadable sheet {name:?}: {error}");
                failed += 1;
                None
            }
        };
        // The used range is the bounding box of every cell holding a value,
        // and the only region cell evidence covers.
        let used = range.as_ref().filter(|range| !range.is_empty()).and_then(|range| {
            let start = range.start()?;
            Some((start, range.end()?))
        });
        // One parse of the worksheet part yields its row, column and table
        // evidence and the style index of every cell in the used range,
        // keyed by position. A worksheet can declare millions of
        // styled-but-empty cells outside it, so nothing here keeps a
        // per-cell address string and nothing indexes a cell the grid will
        // never ask about.
        let sheet_evidence = if source_format == "xlsx" {
            append_xlsx_sheet_evidence(
                bytes,
                &sheet_part,
                &name,
                sheet_index as u32,
                used,
                &mut source,
            )?
        } else {
            XlsxSheetEvidence::default()
        };
        let native_cells = sheet_evidence.cells;
        let Some(range) = range else { continue };
        if range.is_empty() {
            continue;
        }
        // A worksheet that declares no formula needs no formula pass over it.
        let formulas = if sheet_evidence.declares_formulas {
            match contained("worksheet formula read", || workbook.worksheet_formula(name))? {
                Ok(range) => Some(range),
                Err(error) => {
                    log::warn!("formula evidence unavailable for sheet {name:?}: {error}");
                    None
                }
            }
        } else {
            None
        };
        // Merged regions in range-relative coordinates: the top-left cell
        // becomes a spanning origin, the other positions are covered.
        let start = range.start().unwrap_or((0, 0));
        let (height, width) = (range.height(), range.width());
        let mut origins: HashMap<(usize, usize), (u32, u32)> = HashMap::new();
        let mut covered: HashSet<(usize, usize)> = HashSet::new();
        for d in merged.get(name.as_str()).map(Vec::as_slice).unwrap_or_default() {
            // Intersect the absolute merged region with the used range first:
            // a region wholly above or left of the range must not saturate
            // onto relative (0,0), and positions outside the range are never
            // materialized (a crafted region list must not force insertions
            // beyond the cells that actually exist).
            let (row0, col0) = (d.start.0.max(start.0), d.start.1.max(start.1));
            let row_end = (d.end.0 as u64 + 1).min(start.0 as u64 + height as u64);
            let col_end = (d.end.1 as u64 + 1).min(start.1 as u64 + width as u64);
            if (row0 as u64) >= row_end || (col0 as u64) >= col_end {
                continue;
            }
            // Translate the non-empty intersection to range-relative form.
            let r0 = (row0 - start.0) as usize;
            let c0 = (col0 - start.1) as usize;
            let r1 = (row_end - start.0 as u64) as usize;
            let c1 = (col_end - start.1 as u64) as usize;
            if r1 - r0 == 1 && c1 - c0 == 1 {
                continue;
            }
            origins.insert((r0, c0), ((c1 - c0) as u32, (r1 - r0) as u32));
            for r in r0..r1 {
                for c in c0..c1 {
                    if (r, c) != (r0, c0) {
                        covered.insert((r, c));
                    }
                }
            }
        }
        let mut builder = GridBuilder::new();
        for (r, row) in range.rows().enumerate() {
            builder.next_row();
            for (c, data) in row.iter().enumerate() {
                let absolute_row = start.0 + r as u32;
                let absolute_column = start.1 + c as u32;
                let formula = formulas
                    .as_ref()
                    .and_then(|formulas| formulas.get_value((absolute_row, absolute_column)))
                    .filter(|formula| !formula.is_empty())
                    .cloned();
                let native_cell = native_cells.get(&(absolute_row, absolute_column));
                if !matches!(data, Data::Empty) || formula.is_some() || native_cell.is_some() {
                    // Only a cell that earns evidence pays for its address.
                    let address = a1_address(absolute_row, absolute_column);
                    let raw_value = raw_data(data);
                    let displayed_value = format_data(data);
                    let style_index = native_cell.copied().flatten();
                    source.nodes.push(SourceNode {
                        locator: SourceLocator {
                            format: source_format.into(),
                            part: sheet_part.clone(),
                            kind: SourceNodeKind::Cell,
                            native_id: Some(address.clone()),
                            native_name: None,
                            path: vec![sheet_index as u32, absolute_row, absolute_column],
                        },
                        text: Some(raw_value.clone()),
                        metadata: Some(SourceMetadata::Cell(Box::new(SpreadsheetCellSource {
                            address: address.clone(),
                            raw_value: raw_value.clone(),
                            displayed_value,
                            value_type: spreadsheet_value_type(data),
                            formula: formula.clone(),
                            cached_value: formula
                                .and_then(|_| (!matches!(data, Data::Empty)).then_some(raw_value)),
                            style_index,
                            style: style_index
                                .and_then(|index| xlsx_styles.get(index as usize).cloned()),
                        }))),
                    });
                }
                if covered.contains(&(r, c)) {
                    builder.covered();
                    continue;
                }
                let text = format_data(data);
                let cell = if text.is_empty() {
                    Cell::default()
                } else {
                    Cell::from_inlines(vec![Inline::plain(text)])
                };
                match origins.get(&(r, c)) {
                    Some(&(col_span, row_span)) => {
                        builder.place(Cell::spanning(cell.blocks, col_span, row_span))?
                    }
                    None => builder.place(cell)?,
                }
            }
        }
        // A cell can hold something and still fall outside the used range: a
        // formula with no cached value reads as empty, so it never widens the
        // range calamine reports. Those cells are addressable, and the value
        // they would show is not known here.
        for ((row, column), style_index) in sheet_evidence.outside_used_range {
            let address = a1_address(row, column);
            source.nodes.push(SourceNode {
                locator: SourceLocator {
                    format: source_format.into(),
                    part: sheet_part.clone(),
                    kind: SourceNodeKind::Cell,
                    native_id: Some(address.clone()),
                    native_name: None,
                    path: vec![sheet_index as u32, row, column],
                },
                text: Some(String::new()),
                metadata: Some(SourceMetadata::Cell(Box::new(SpreadsheetCellSource {
                    address,
                    raw_value: String::new(),
                    displayed_value: String::new(),
                    value_type: SpreadsheetValueType::Empty,
                    formula: None,
                    cached_value: None,
                    style_index,
                    style: style_index.and_then(|index| xlsx_styles.get(index as usize).cloned()),
                }))),
            });
        }
        // A spreadsheet marks no header row, so the shape of the data decides.
        let mut table = builder.finish(TableKind::Data);
        if table.grid.is_empty() {
            continue;
        }
        table.header_rows = resolve_header_rows(&table, 0);
        if multi_sheet {
            doc.blocks.push(Block::heading(2, vec![Inline::plain(name.clone())]));
        }
        doc.blocks.push(Block::Table(table));
    }
    if !sheet_names.is_empty() && failed == sheet_names.len() {
        return Err(ConvertError::malformed("no sheet in the workbook could be read"));
    }
    Ok(DocumentWithSource { document: doc, source })
}

fn xlsx_sheet_parts(bytes: &[u8]) -> Result<HashMap<String, String>, ConvertError> {
    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let mut package = Package::open(bytes)?;
    let workbook_part = "xl/workbook.xml";
    let workbook = package.required_xml_part(workbook_part)?;
    let rels = read_rels(&mut package, &rels_part_for(workbook_part))?;
    let mut parts = HashMap::new();
    if let Some(sheets) = workbook.first_descendant(MAIN, "sheets") {
        for sheet in sheets.find_all(MAIN, "sheet") {
            let Some(name) = sheet.attr(MAIN, "name") else { continue };
            let Some(rel_id) = sheet.attr_qualified(crate::package::xml::ns::R, "id") else {
                continue;
            };
            let Some(target) = rels.internal_target(rel_id) else { continue };
            if let Ok(resolved) = crate::package::path::resolve(workbook_part, target) {
                parts.insert(name.to_string(), resolved.path);
            }
        }
    }
    Ok(parts)
}

fn xlsx_styles(bytes: &[u8]) -> Result<Vec<SpreadsheetCellStyle>, ConvertError> {
    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let mut package = Package::open(bytes)?;
    let Some(tree) = package.optional_xml_part("xl/styles.xml")? else { return Ok(Vec::new()) };
    let custom_formats: HashMap<u32, String> = tree
        .descendants(MAIN, "numFmt")
        .filter_map(|node| {
            Some((
                node.attr(MAIN, "numFmtId")?.parse().ok()?,
                node.attr(MAIN, "formatCode")?.into(),
            ))
        })
        .collect();
    let fonts: Vec<&crate::package::xml::Element> = tree
        .first_descendant(MAIN, "fonts")
        .map(|node| node.find_all(MAIN, "font").collect())
        .unwrap_or_default();
    let fills: Vec<&crate::package::xml::Element> = tree
        .first_descendant(MAIN, "fills")
        .map(|node| node.find_all(MAIN, "fill").collect())
        .unwrap_or_default();
    let borders: Vec<&crate::package::xml::Element> = tree
        .first_descendant(MAIN, "borders")
        .map(|node| node.find_all(MAIN, "border").collect())
        .unwrap_or_default();
    let Some(cell_xfs) = tree.first_descendant(MAIN, "cellXfs") else { return Ok(Vec::new()) };
    Ok(cell_xfs
        .find_all(MAIN, "xf")
        .map(|xf| {
            let id = |name: &str| xf.attr(MAIN, name).and_then(|value| value.parse::<usize>().ok());
            let font = id("fontId").and_then(|index| fonts.get(index).copied());
            let fill = id("fillId").and_then(|index| fills.get(index).copied());
            let border = id("borderId").and_then(|index| borders.get(index).copied());
            let alignment = xf.find(MAIN, "alignment");
            let protection = xf.find(MAIN, "protection");
            let num_fmt_id = id("numFmtId").unwrap_or(0) as u32;
            SpreadsheetCellStyle {
                number_format: custom_formats
                    .get(&num_fmt_id)
                    .cloned()
                    .unwrap_or_else(|| format!("builtin:{num_fmt_id}")),
                font_name: font
                    .and_then(|node| node.find(MAIN, "name"))
                    .and_then(|node| node.attr(MAIN, "val"))
                    .unwrap_or("")
                    .into(),
                font_size: font
                    .and_then(|node| node.find(MAIN, "sz"))
                    .and_then(|node| node.attr(MAIN, "val"))
                    .and_then(|value| value.parse().ok()),
                bold: font.is_some_and(|node| node.find(MAIN, "b").is_some()),
                italic: font.is_some_and(|node| node.find(MAIN, "i").is_some()),
                font_color: font
                    .and_then(|node| node.find(MAIN, "color"))
                    .map(|node| match (node.attr(MAIN, "rgb"), node.attr(MAIN, "theme")) {
                        (Some(rgb), _) => rgb.to_owned(),
                        (None, Some(theme)) => format!("theme:{theme}"),
                        _ => String::new(),
                    })
                    .unwrap_or_default(),
                underline: font
                    .and_then(|node| node.find(MAIN, "u"))
                    .map(|node| node.attr(MAIN, "val").unwrap_or("single").to_owned())
                    .unwrap_or_default(),
                strike: font.is_some_and(|node| node.find(MAIN, "strike").is_some()),
                fill: fill.map(xlsx_element_summary).unwrap_or_default(),
                border: border.map(xlsx_element_summary).unwrap_or_default(),
                horizontal_alignment: alignment
                    .and_then(|node| node.attr(MAIN, "horizontal"))
                    .unwrap_or("")
                    .into(),
                vertical_alignment: alignment
                    .and_then(|node| node.attr(MAIN, "vertical"))
                    .unwrap_or("")
                    .into(),
                wrap_text: alignment
                    .and_then(|node| node.attr(MAIN, "wrapText"))
                    .is_some_and(|value| value == "1" || value.eq_ignore_ascii_case("true")),
                shrink_to_fit: alignment
                    .and_then(|node| node.attr(MAIN, "shrinkToFit"))
                    .is_some_and(|value| value == "1" || value.eq_ignore_ascii_case("true")),
                text_rotation: alignment
                    .and_then(|node| node.attr(MAIN, "textRotation"))
                    .and_then(|value| value.parse().ok())
                    .unwrap_or(0),
                indent: alignment
                    .and_then(|node| node.attr(MAIN, "indent"))
                    .and_then(|value| value.parse().ok())
                    .unwrap_or(0),
                locked: protection.and_then(|node| xlsx_bool_attr(node, MAIN, "locked")),
                hidden: protection.and_then(|node| xlsx_bool_attr(node, MAIN, "hidden")),
            }
        })
        .collect())
}

fn xlsx_bool_attr(node: &crate::package::xml::Element, ns: &str, name: &str) -> Option<bool> {
    node.attr(ns, name).map(|value| value == "1" || value.eq_ignore_ascii_case("true"))
}

/// The same ST_OnOff reading as [`xlsx_bool_attr`], for a streamed element.
fn xlsx_stream_bool(
    element: &crate::package::xml::StreamElement<'_, '_>,
    ns: &str,
    name: &str,
) -> bool {
    element.attr(ns, name).is_some_and(|value| value == "1" || value.eq_ignore_ascii_case("true"))
}

fn xlsx_element_summary(node: &crate::package::xml::Element) -> String {
    node.descendant_elems()
        .filter_map(|child| {
            let attrs = child
                .attrs
                .iter()
                .map(|attr| format!("{}={}", attr.local, attr.value))
                .collect::<Vec<_>>()
                .join(",");
            (!attrs.is_empty()).then(|| format!("{}({attrs})", child.local))
        })
        .collect::<Vec<_>>()
        .join(";")
}

fn append_xlsx_workbook_evidence(bytes: &[u8], source: &mut SourceMap) -> Result<(), ConvertError> {
    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let mut package = Package::open(bytes)?;
    let workbook = package.required_xml_part("xl/workbook.xml")?;
    for (index, name) in workbook.descendants(MAIN, "definedName").enumerate() {
        let native_name = name.attr(MAIN, "name").unwrap_or("").to_string();
        source.nodes.push(SourceNode {
            locator: SourceLocator {
                format: "xlsx".into(),
                part: "xl/workbook.xml".into(),
                kind: SourceNodeKind::DefinedName,
                native_id: Some(native_name.clone()),
                native_name: Some(native_name.clone()),
                path: vec![index as u32],
            },
            text: Some(name.text()),
            metadata: Some(SourceMetadata::SpreadsheetDefinedName {
                name: native_name,
                formula: name.text(),
                local_sheet_id: name
                    .attr(MAIN, "localSheetId")
                    .and_then(|value| value.parse().ok()),
            }),
        });
    }
    let categories = [
        ("xl/charts/", "chart"),
        ("xl/drawings/", "drawing"),
        ("xl/comments", "comment"),
        ("xl/pivot", "pivot"),
        ("xl/externalLinks/", "externalLink"),
        ("xl/vbaProject.bin", "macro"),
    ];
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).map_err(|error| {
        ConvertError::malformed(format!("not a readable XLSX archive: {error}"))
    })?;
    for index in 0..archive.len() {
        let file =
            archive.by_index(index).map_err(|error| ConvertError::malformed(error.to_string()))?;
        let part = file.name().to_string();
        let Some((_, subject)) = categories.iter().find(|(prefix, _)| part.starts_with(prefix))
        else {
            continue;
        };
        source.nodes.push(SourceNode {
            locator: SourceLocator {
                format: "xlsx".into(),
                part: part.clone(),
                kind: SourceNodeKind::PackagePart,
                native_id: Some(part.clone()),
                native_name: None,
                path: vec![index as u32],
            },
            text: None,
            metadata: Some(SourceMetadata::SpreadsheetUnsupported {
                subject: (*subject).into(),
                relationship_type: part,
            }),
        });
    }
    Ok(())
}

/// What one streaming read of a worksheet part yields beyond the source
/// nodes it appends.
struct XlsxSheetEvidence {
    /// Style index per native cell position inside the used range, keyed
    /// numerically.
    cells: HashMap<(u32, u32), Option<u32>>,
    /// Cells that hold something - a value, an inline string or a formula -
    /// but sit outside the used range, in document order. A cell outside the
    /// range that holds nothing is formatting alone and is not listed: Excel
    /// writes one for every cell a sheet has ever styled, millions of them on
    /// a template sheet.
    outside_used_range: Vec<((u32, u32), Option<u32>)>,
    /// True when the part contains at least one `f` element. A container
    /// that is not xlsx defaults to true: only this reader can answer it,
    /// and an unanswered question is not an absence.
    declares_formulas: bool,
}

impl Default for XlsxSheetEvidence {
    fn default() -> Self {
        XlsxSheetEvidence {
            cells: HashMap::new(),
            outside_used_range: Vec::new(),
            declares_formulas: true,
        }
    }
}

/// Append one worksheet's row, column and table evidence, and return the
/// style index of every native cell inside `used` keyed by `(row, column)`,
/// both zero based.
///
/// The worksheet is read in one streaming pass. It is the only part whose
/// element count follows the declared grid rather than the content - Excel
/// writes a `<c>` for every cell a sheet has ever styled - so it is never
/// held as a tree.
/// The notes, comment threads and drawings one worksheet owns.
///
/// The parts are found through the worksheet's own relationships, read once
/// each, and reported as one line per object. Each of them is as small as the
/// objects on the sheet, so this costs what the sheet's furniture costs and
/// nothing per cell.
#[allow(clippy::type_complexity)]
fn read_sheet_objects(
    package: &mut Package,
    part: &str,
) -> Result<(Vec<String>, Vec<String>, Vec<String>), ConvertError> {
    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    const THREADED: &str =
        "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
    const SPREADSHEET_DRAWING: &str =
        "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    let base = part.trim_start_matches("xl/worksheets/").trim_end_matches(".xml");
    let rels_part = format!("xl/worksheets/_rels/{base}.xml.rels");
    let Some(rels) = package.part(&rels_part)? else {
        return Ok((Vec::new(), Vec::new(), Vec::new()));
    };
    let rels = crate::package::xml::parse_xml(&rels)?;
    let mut comments_part = String::new();
    let mut threaded_part = String::new();
    let mut drawing_part = String::new();
    for relationship in rels.descendants(RELS, "Relationship") {
        let kind = relationship.attr_any("Type").unwrap_or("");
        let target = relationship.attr_any("Target").unwrap_or("");
        let resolved = if let Some(rest) = target.strip_prefix("../") {
            format!("xl/{rest}")
        } else if target.starts_with('/') {
            target.trim_start_matches('/').to_string()
        } else {
            format!("xl/worksheets/{target}")
        };
        if kind.ends_with("/comments") {
            comments_part = resolved;
        } else if kind.ends_with("/threadedComment") {
            threaded_part = resolved;
        } else if kind.ends_with("/drawing") {
            drawing_part = resolved;
        }
    }

    // Which cells carry a thread rather than a plain note, and whether the
    // thread is resolved. One pass, keyed by cell.
    let mut threads: std::collections::HashMap<String, bool> = std::collections::HashMap::new();
    if !threaded_part.is_empty()
        && let Some(bytes) = package.part(&threaded_part)?
    {
        let root = crate::package::xml::parse_xml(&bytes)?;
        for comment in root.descendants(THREADED, "threadedComment") {
            let cell = comment.attr_any("ref").unwrap_or("").to_string();
            let done = comment.attr_any("done").is_some_and(|value| value == "1");
            let entry = threads.entry(cell).or_insert(false);
            *entry = *entry || done;
        }
    }

    let mut notes = Vec::new();
    let mut comments = Vec::new();
    if !comments_part.is_empty()
        && let Some(bytes) = package.part(&comments_part)?
    {
        let root = crate::package::xml::parse_xml(&bytes)?;
        let authors: Vec<String> =
            root.descendants(MAIN, "author").map(|node| node.text()).collect();
        for comment in root.descendants(MAIN, "comment") {
            let cell = comment.attr_any("ref").unwrap_or("").to_string();
            let author_id: usize =
                comment.attr_any("authorId").and_then(|value| value.parse().ok()).unwrap_or(0);
            let author = authors.get(author_id).cloned().unwrap_or_default();
            let text = comment.text().replace('\n', " / ");
            match threads.get(&cell) {
                Some(done) => comments.push(format!(
                    "{cell}|{author}|{}|{text}",
                    if *done { "done" } else { "open" }
                )),
                None => notes.push(format!("{cell}|{author}|{text}")),
            }
        }
    }

    let mut drawings = Vec::new();
    if !drawing_part.is_empty()
        && let Some(bytes) = package.part(&drawing_part)?
    {
        let root = crate::package::xml::parse_xml(&bytes)?;
        for (kind, element) in [("image", "pic"), ("shape", "sp"), ("chart", "graphicFrame")] {
            for object in root.descendants(SPREADSHEET_DRAWING, element) {
                let name = object
                    .descendants(SPREADSHEET_DRAWING, "cNvPr")
                    .next()
                    .and_then(|node| node.attr_any("name"))
                    .unwrap_or("")
                    .to_string();
                drawings.push(format!("{kind}|{name}"));
            }
        }
    }
    Ok((notes, comments, drawings))
}

fn append_xlsx_sheet_evidence(
    bytes: &[u8],
    part: &str,
    sheet_name: &str,
    sheet_index: u32,
    used: Option<((u32, u32), (u32, u32))>,
    source: &mut SourceMap,
) -> Result<XlsxSheetEvidence, ConvertError> {
    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let mut package = Package::open(bytes)?;
    let mut protected = false;
    let mut declares_formulas = false;
    let mut data_validation_count = 0u32;
    let mut data_validations: Vec<String> = Vec::new();
    let mut conditional_formats: Vec<String> = Vec::new();
    let mut conditional_sqref = String::new();
    let mut merges: Vec<String> = Vec::new();
    let mut frozen_rows = 0u32;
    let mut frozen_columns = 0u32;
    let mut auto_filter = String::new();
    let mut tab_color = String::new();
    let mut show_grid_lines = true;
    let mut default_row_height: Option<f64> = None;
    let mut default_column_width: Option<f64> = None;
    let mut first_sheet_view = true;
    // A validation's bounds and its list source are child elements, not
    // attributes, so the stream remembers which one it is inside and the text
    // visitor finishes the line the element visitor started.
    let mut inside_validation_formula = 0u8;
    let mut in_data_validation = false;
    // Sparklines live in the worksheet's own extension list, so they come out
    // of the same pass as the cells rather than costing a second one.
    const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    const XM: &str = "http://schemas.microsoft.com/office/excel/2006/main";
    let mut sparklines: Vec<String> = Vec::new();
    let mut sparkline_type = String::new();
    let mut sparkline_source = String::new();
    let mut sparkline_sqref = String::new();
    let mut inside_sparkline_field = 0u8;
    // Numeric keys, and only the used range: a cell that exists to carry a
    // fill colour must cost neither an owned address string nor a slot in
    // this index.
    let mut cells: HashMap<(u32, u32), Option<u32>> = HashMap::new();
    let mut columns: Vec<SpreadsheetColumnSource> = Vec::new();
    let mut outside_used_range: Vec<((u32, u32), Option<u32>)> = Vec::new();
    // A cell outside the used range earns a place in `outside_used_range` by
    // holding something, which shows as a child element (`v`, `is` or `f`).
    // The stream reports element starts, so the cell waits here until either
    // its first child arrives or the next cell begins.
    let mut awaiting_content: Option<((u32, u32), Option<u32>)> = None;
    crate::package::xml::for_each_element_and_text_with_ends(
        &package.required_part(part)?,
        &[b"formula1", b"formula2", b"dataValidation", b"f", b"sqref"],
        |node| {
            use crate::package::xml::StreamNode;
            let element = match node {
                StreamNode::Text(run) => {
                    if inside_validation_formula == 1
                        && let Some(line) = data_validations.last_mut()
                    {
                        line.push_str(&run.text());
                    } else if inside_sparkline_field == 1 {
                        sparkline_source.push_str(&run.text());
                    } else if inside_sparkline_field == 2 {
                        sparkline_sqref.push_str(&run.text());
                    }
                    return Ok(());
                }
                StreamNode::End(local) => {
                    if matches!(local, b"formula1" | b"formula2") {
                        inside_validation_formula = 0;
                    } else if local == b"dataValidation" {
                        in_data_validation = false;
                    } else if local == b"f" && inside_sparkline_field == 1 {
                        inside_sparkline_field = 0;
                    } else if local == b"sqref" && inside_sparkline_field == 2 {
                        inside_sparkline_field = 0;
                        sparklines
                            .push(format!("{sparkline_type}|{sparkline_source}|{sparkline_sqref}"));
                    }
                    return Ok(());
                }
                StreamNode::Element(element) => element,
            };
            if element.is(MAIN, "formula1") || element.is(MAIN, "formula2") {
                // Only a validation's own formula counts; a cfRule has them too.
                inside_validation_formula = if in_data_validation { 1 } else { 0 };
                if inside_validation_formula == 1
                    && let Some(line) = data_validations.last_mut()
                {
                    line.push('|');
                }
                return Ok(());
            }
            if element.is(XM, "f") {
                inside_sparkline_field = 1;
                sparkline_source.clear();
                return Ok(());
            }
            if element.is(XM, "sqref") {
                inside_sparkline_field = 2;
                sparkline_sqref.clear();
                return Ok(());
            }
            if element.is(X14, "sparklineGroup") {
                sparkline_type = element.attr(X14, "type").unwrap_or_else(|| "line".into());
            }
            if element.is(MAIN, "c") {
                awaiting_content = None;
                let Some((first, last)) = used else { return Ok(()) };
                let Some(reference) = element.attr_unqualified_bytes(b"r") else { return Ok(()) };
                let position = if reference.contains(&b'&') {
                    element
                        .attr(MAIN, "r")
                        .and_then(|value| parse_a1_address_bytes(value.as_bytes()).ok())
                } else {
                    parse_a1_address_bytes(&reference).ok()
                };
                let Some((row, column)) = position else { return Ok(()) };
                let style = element.attr_unqualified_bytes(b"s").and_then(|value| {
                    if value.contains(&b'&') {
                        element.attr(MAIN, "s")?.parse().ok()
                    } else {
                        std::str::from_utf8(&value).ok()?.parse().ok()
                    }
                });
                if row >= first.0 && row <= last.0 && column >= first.1 && column <= last.1 {
                    if style.is_some() {
                        cells.insert((row, column), style);
                    }
                } else {
                    awaiting_content = Some(((row, column), style));
                }
                return Ok(());
            }
            if let Some(cell) = awaiting_content.take()
                && !element.is(MAIN, "row")
            {
                outside_used_range.push(cell);
            }
            if element.is(MAIN, "row") {
                let row = SpreadsheetRowSource {
                    row: element
                        .attr_unqualified_bytes(b"r")
                        .and_then(|value| std::str::from_utf8(&value).ok()?.parse().ok())
                        .unwrap_or(0),
                    height: element.attr(MAIN, "ht").and_then(|value| value.parse().ok()),
                    hidden: xlsx_stream_bool(element, MAIN, "hidden"),
                    outline_level: element
                        .attr(MAIN, "outlineLevel")
                        .and_then(|value| value.parse().ok())
                        .unwrap_or(0),
                };
                let number = row.row;
                source.nodes.push(SourceNode {
                    locator: SourceLocator {
                        format: "xlsx".into(),
                        part: part.into(),
                        kind: SourceNodeKind::Row,
                        native_id: Some(number.to_string()),
                        native_name: None,
                        path: vec![sheet_index, number.saturating_sub(1)],
                    },
                    text: None,
                    metadata: Some(SourceMetadata::SpreadsheetRow(row)),
                });
            } else if element.is(MAIN, "col") {
                let min =
                    element.attr(MAIN, "min").and_then(|value| value.parse().ok()).unwrap_or(0);
                columns.push(SpreadsheetColumnSource {
                    min,
                    max: element
                        .attr(MAIN, "max")
                        .and_then(|value| value.parse().ok())
                        .unwrap_or(min),
                    width: element.attr(MAIN, "width").and_then(|value| value.parse().ok()),
                    hidden: xlsx_stream_bool(element, MAIN, "hidden"),
                    outline_level: element
                        .attr(MAIN, "outlineLevel")
                        .and_then(|value| value.parse().ok())
                        .unwrap_or(0),
                });
            } else if element.is(MAIN, "f") {
                declares_formulas = true;
            } else if element.is(MAIN, "sheetProtection") {
                protected = true;
            } else if element.is(MAIN, "dataValidation") {
                data_validation_count += 1;
                in_data_validation = true;
                // The rule is projected as one line rather than a tree: an author
                // reads it to check the rule landed, and the writer states it whole.
                data_validations.push(format!(
                    "{}|{}|{}",
                    element.attr(MAIN, "sqref").unwrap_or_default(),
                    element.attr(MAIN, "type").unwrap_or_default(),
                    element.attr(MAIN, "operator").unwrap_or_default(),
                ));
            } else if element.is(MAIN, "conditionalFormatting") {
                conditional_sqref = element.attr(MAIN, "sqref").unwrap_or_default();
            } else if element.is(MAIN, "cfRule") {
                conditional_formats.push(format!(
                    "{conditional_sqref}|{}|{}|{}|{}",
                    element.attr(MAIN, "type").unwrap_or_default(),
                    element.attr(MAIN, "operator").unwrap_or_default(),
                    element.attr(MAIN, "priority").unwrap_or_default(),
                    element.attr(MAIN, "text").unwrap_or_default(),
                ));
            } else if element.is(MAIN, "mergeCell") {
                if let Some(reference) = element.attr(MAIN, "ref") {
                    merges.push(reference);
                }
            } else if element.is(MAIN, "autoFilter") {
                auto_filter = element.attr(MAIN, "ref").unwrap_or_default();
            } else if element.is(MAIN, "tabColor") {
                if let Some(value) = element.attr(MAIN, "rgb") {
                    tab_color = value;
                }
            } else if element.is(MAIN, "sheetFormatPr") {
                default_row_height =
                    element.attr(MAIN, "defaultRowHeight").and_then(|value| value.parse().ok());
                default_column_width =
                    element.attr(MAIN, "defaultColWidth").and_then(|value| value.parse().ok());
            } else if element.is(MAIN, "sheetView") {
                if first_sheet_view {
                    first_sheet_view = false;
                    show_grid_lines = element
                        .attr(MAIN, "showGridLines")
                        .map(|value| matches!(value.as_ref(), "1" | "true"))
                        .unwrap_or(true);
                }
            } else if element.is(MAIN, "pane") {
                // Only a frozen pane names rows and columns the sheet holds still.
                if element.attr(MAIN, "state").is_some_and(|state| state.starts_with("frozen")) {
                    frozen_columns = element
                        .attr(MAIN, "xSplit")
                        .and_then(|value| value.parse().ok())
                        .unwrap_or(0);
                    frozen_rows = element
                        .attr(MAIN, "ySplit")
                        .and_then(|value| value.parse().ok())
                        .unwrap_or(0);
                }
            }
            Ok(())
        },
    )?;
    if let Some(node) = source
        .nodes
        .iter_mut()
        .rev()
        .find(|node| node.locator.kind == SourceNodeKind::Sheet && node.locator.part == part)
    {
        if let Some(SourceMetadata::Sheet {
            protected: sheet_protected,
            data_validation_count: validation_count,
            data_validations: sheet_validations,
            conditional_formats: sheet_conditional_formats,
            merges: sheet_merges,
            frozen_rows: sheet_frozen_rows,
            frozen_columns: sheet_frozen_columns,
            auto_filter: sheet_auto_filter,
            tab_color: sheet_tab_color,
            show_grid_lines: sheet_grid_lines,
            default_row_height: sheet_row_height,
            default_column_width: sheet_column_width,
            notes: sheet_notes,
            comments: sheet_comments,
            drawings: sheet_drawings,
            sparklines: sheet_sparklines,
            ..
        }) = &mut node.metadata
        {
            *sheet_protected = protected;
            *validation_count = data_validation_count;
            *sheet_validations = data_validations;
            *sheet_conditional_formats = conditional_formats;
            *sheet_merges = merges;
            *sheet_frozen_rows = frozen_rows;
            *sheet_frozen_columns = frozen_columns;
            *sheet_auto_filter = auto_filter;
            *sheet_tab_color = tab_color;
            *sheet_grid_lines = show_grid_lines;
            *sheet_sparklines = sparklines;
            let (found_notes, found_comments, found_drawings) =
                read_sheet_objects(&mut package, part)?;
            *sheet_notes = found_notes;
            *sheet_comments = found_comments;
            *sheet_drawings = found_drawings;
            *sheet_row_height = default_row_height;
            *sheet_column_width = default_column_width;
        }
    }
    for (index, column) in columns.into_iter().enumerate() {
        let (min, max) = (column.min, column.max);
        source.nodes.push(SourceNode {
            locator: SourceLocator {
                format: "xlsx".into(),
                part: part.into(),
                kind: SourceNodeKind::Column,
                native_id: Some(format!("{min}:{max}")),
                native_name: None,
                path: vec![sheet_index, index as u32],
            },
            text: None,
            metadata: Some(SourceMetadata::SpreadsheetColumn(column)),
        });
    }
    let rels = read_rels(&mut package, &rels_part_for(part))?;
    for (_, rel) in rels.iter() {
        if !rel.rel_type.ends_with("/table") {
            continue;
        }
        if rel.mode != crate::package::relationships::TargetMode::Internal {
            continue;
        }
        let resolved = crate::package::path::resolve(part, &rel.target)?;
        let table = package.required_xml_part(&resolved.path)?;
        let table_node = if table.is(MAIN, "table") {
            &table
        } else {
            table.first_descendant(MAIN, "table").unwrap_or(&table)
        };
        let name = table_node.attr_any("name").unwrap_or("").to_string();
        let columns: Vec<String> = table_node
            .descendants(MAIN, "tableColumn")
            .map(|column| column.attr_any("name").unwrap_or("").to_string())
            .collect();
        let count = |attr: &str, default: u32| {
            table_node.attr_any(attr).and_then(|value| value.parse::<u32>().ok()).unwrap_or(default)
        };
        source.nodes.push(SourceNode {
            locator: SourceLocator {
                format: "xlsx".into(),
                part: resolved.path.clone(),
                kind: SourceNodeKind::Table,
                native_id: table_node.attr_any("id").map(str::to_string),
                native_name: Some(name.clone()),
                path: vec![sheet_index],
            },
            text: None,
            metadata: Some(SourceMetadata::SpreadsheetTable {
                name,
                display_name: table_node.attr_any("displayName").unwrap_or("").into(),
                reference: table_node.attr_any("ref").unwrap_or("").into(),
                sheet_name: sheet_name.to_string(),
                style: table_node
                    .first_descendant(MAIN, "tableStyleInfo")
                    .and_then(|info| info.attr_any("name"))
                    .unwrap_or("")
                    .into(),
                show_headers: count("headerRowCount", 1) > 0,
                show_totals: count("totalsRowCount", 0) > 0,
                show_banded_columns: table_node
                    .first_descendant(MAIN, "tableStyleInfo")
                    .and_then(|info| info.attr_any("showColumnStripes"))
                    .map(|value| value != "0")
                    .unwrap_or(false),
                show_filter_button: table_node.first_descendant(MAIN, "autoFilter").is_some(),
                columns,
            }),
        });
    }
    Ok(XlsxSheetEvidence { cells, outside_used_range, declares_formulas })
}

fn spreadsheet_visibility(visibility: SheetVisible) -> SpreadsheetSheetVisibility {
    match visibility {
        SheetVisible::Visible => SpreadsheetSheetVisibility::Visible,
        SheetVisible::Hidden => SpreadsheetSheetVisibility::Hidden,
        SheetVisible::VeryHidden => SpreadsheetSheetVisibility::VeryHidden,
    }
}

fn spreadsheet_value_type(data: &Data) -> SpreadsheetValueType {
    match data {
        Data::Empty => SpreadsheetValueType::Empty,
        Data::String(_) => SpreadsheetValueType::String,
        Data::Float(_) => SpreadsheetValueType::Float,
        Data::Int(_) => SpreadsheetValueType::Integer,
        Data::Bool(_) => SpreadsheetValueType::Boolean,
        Data::Error(_) => SpreadsheetValueType::Error,
        Data::DateTime(_) => SpreadsheetValueType::DateTime,
        Data::DateTimeIso(_) => SpreadsheetValueType::DateTimeIso,
        Data::DurationIso(_) => SpreadsheetValueType::DurationIso,
    }
}

fn raw_data(data: &Data) -> String {
    match data {
        Data::Empty => String::new(),
        Data::String(value) => value.clone(),
        Data::Float(value) => value.to_string(),
        Data::Int(value) => value.to_string(),
        Data::Bool(value) => value.to_string(),
        Data::Error(value) => format!("{value:?}"),
        Data::DateTime(value) => value.as_f64().to_string(),
        Data::DateTimeIso(value) | Data::DurationIso(value) => value.clone(),
    }
}

fn a1_address(row: u32, column: u32) -> String {
    let mut number = column as u64 + 1;
    let mut letters = String::new();
    while number > 0 {
        let remainder = ((number - 1) % 26) as u8;
        letters.insert(0, char::from(b'A' + remainder));
        number = (number - 1) / 26;
    }
    format!("{letters}{}", row as u64 + 1)
}

fn parse_a1_address_bytes(address: &[u8]) -> Result<(u32, u32), ConvertError> {
    let split = address
        .iter()
        .position(u8::is_ascii_digit)
        .ok_or_else(|| ConvertError::malformed("invalid XLSX cell address"))?;
    let (letters, digits) = address.split_at(split);
    let mut column = 0u32;
    for &byte in letters {
        if !byte.is_ascii_alphabetic() {
            return Err(ConvertError::malformed("invalid XLSX cell address"));
        }
        column = column
            .checked_mul(26)
            .and_then(|value| value.checked_add(u32::from(byte.to_ascii_uppercase() - b'A' + 1)))
            .ok_or_else(|| ConvertError::malformed("XLSX column address overflow"))?;
    }
    let row: u32 = std::str::from_utf8(digits)
        .ok()
        .and_then(|value| value.parse().ok())
        .ok_or_else(|| ConvertError::malformed("invalid XLSX cell address"))?;
    if row == 0 || column == 0 {
        return Err(ConvertError::malformed("invalid XLSX cell address"));
    }
    Ok((row - 1, column - 1))
}

/// Merged regions per sheet, where the container format exposes them (xlsx
/// via each worksheet's mergeCells part, xls via BIFF MERGEDCELLS).
fn merged_regions<RS: std::io::Read + std::io::Seek>(
    workbook: &mut Sheets<RS>,
    sheet_names: &[String],
) -> Result<HashMap<String, Vec<Dimensions>>, ConvertError> {
    let mut out: HashMap<String, Vec<Dimensions>> = HashMap::new();
    for name in sheet_names {
        let regions = match workbook {
            Sheets::Xlsx(x) => {
                contained("merged-region listing", || x.merge_cells_by_sheet_name(name))?
                    .map_err(|e| e.to_string())
            }
            Sheets::Xls(x) => {
                contained("merged-cell listing", || x.merge_cells_by_sheet_name(name))?
                    .map_err(|e| e.to_string())
            }
            _ => continue,
        };
        match regions {
            Ok(dims) if !dims.is_empty() => {
                out.insert(name.clone(), dims);
            }
            Ok(_) => {}
            Err(e) => log::warn!("skipping unreadable merged-region list for {name:?}: {e}"),
        }
    }
    Ok(out)
}

fn map_open_error(e: calamine::Error) -> ConvertError {
    let text = e.to_string();
    if text.to_ascii_lowercase().contains("password") {
        ConvertError::Encrypted
    } else {
        ConvertError::malformed(format!("unreadable workbook: {text}"))
    }
}

fn format_data(data: &Data) -> String {
    match data {
        Data::Empty => String::new(),
        // Untrimmed: leading/trailing whitespace in a cell is source content.
        Data::String(s) => clean_text(s),
        Data::Float(f) => format_float(*f),
        Data::Int(i) => i.to_string(),
        Data::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        Data::Error(e) => format!("#{e:?}"),
        Data::DateTime(dt) if dt.is_duration() => format_duration_days(dt.as_f64()),
        // A serial below one whole day carries no date: it is a time of day.
        Data::DateTime(dt) if dt.as_f64().abs() < 1.0 => format_time_of_day(dt.as_f64()),
        Data::DateTime(dt) => match dt.as_datetime() {
            Some(d) => {
                let s = d.to_string();
                // Sub-second digits are noise from the serial's float.
                let s = s.split('.').next().unwrap_or(&s);
                s.strip_suffix(" 00:00:00").unwrap_or(s).to_string()
            }
            None => format_float(dt.as_f64()),
        },
        Data::DateTimeIso(s) | Data::DurationIso(s) => s.clone(),
    }
}

/// Float formatting at the 15 significant decimal digits a spreadsheet
/// stores and displays. Shortest round-trip formatting past that surfaces the
/// binary representation (`3554.7000000000003`); 15 digits still keeps small
/// values like 0.0000004 exact.
fn format_float(f: f64) -> String {
    match format!("{f:.14e}").parse::<f64>() {
        Ok(rounded) => format!("{rounded}"),
        Err(_) => format!("{f}"),
    }
}

/// Render a time-of-day serial (a fraction of a day) as `hh:mm:ss`.
fn format_time_of_day(days: f64) -> String {
    let total_secs = (days.abs() * 86_400.0).round() as u64 % 86_400;
    let (h, m, s) = (total_secs / 3600, (total_secs % 3600) / 60, total_secs % 60);
    format!("{h:02}:{m:02}:{s:02}")
}

/// Render an Excel duration (stored in days) as `[h]:mm:ss`.
fn format_duration_days(days: f64) -> String {
    let sign = if days < 0.0 { "-" } else { "" };
    let total_secs = (days.abs() * 86_400.0).round() as u64;
    let (h, m, s) = (total_secs / 3600, (total_secs % 3600) / 60, total_secs % 60);
    format!("{sign}{h}:{m:02}:{s:02}")
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    /// Minimal xlsx with a used range at D11:E12 and the given merged region.
    fn xlsx_with_merge(merge_ref: &str) -> Vec<u8> {
        let sheet = format!(
            r#"<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="11"><c r="D11" t="inlineStr"><is><t>x</t></is></c><c r="E11" t="inlineStr"><is><t>y</t></is></c></row><row r="12"><c r="D12" t="inlineStr"><is><t>z</t></is></c><c r="E12" t="inlineStr"><is><t>w</t></is></c></row></sheetData><mergeCells count="1"><mergeCell ref="{merge_ref}"/></mergeCells></worksheet>"#
        );
        let parts: &[(&str, &str)] = &[
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
            (
                "xl/workbook.xml",
                r#"<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
            ),
        ];
        let mut w = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for (name, body) in parts {
            w.start_file(*name, zip::write::SimpleFileOptions::default()).unwrap();
            w.write_all(body.as_bytes()).unwrap();
        }
        w.start_file("xl/worksheets/sheet1.xml", zip::write::SimpleFileOptions::default()).unwrap();
        w.write_all(sheet.as_bytes()).unwrap();
        w.finish().unwrap().into_inner()
    }

    fn provenance_xlsx() -> Vec<u8> {
        let sheet = r#"<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="2" width="22.5" hidden="1" outlineLevel="2"/></cols><sheetData><row r="1" ht="18.5" hidden="1" outlineLevel="3"><c r="A1"><f>SUM(1,2)</f><v>3</v></c></row><row r="3"><c r="C3" t="inlineStr"><is><t xml:space="preserve"> raw </t></is></c></row></sheetData><tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdTable"/></tableParts></worksheet>"#;
        let workbook = r#"<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Hidden facts" sheetId="9" state="veryHidden" r:id="rId1"/></sheets><definedNames><definedName name="Print_Area" localSheetId="0">'Hidden facts'!$A$1:$C$3</definedName></definedNames></workbook>"#;
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for (name, body) in [
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
            ("xl/workbook.xml", workbook),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
            ),
            ("xl/worksheets/sheet1.xml", sheet),
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                r#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdTable" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#,
            ),
            (
                "xl/tables/table1.xml",
                r#"<?xml version="1.0"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="FactsTable" displayName="FactsTable" ref="A1:C3"/>"#,
            ),
            ("xl/charts/chart1.xml", "chart"),
            ("xl/comments1.xml", "comments"),
            ("xl/pivotTables/pivotTable1.xml", "pivot"),
            ("xl/externalLinks/externalLink1.xml", "external"),
            ("xl/vbaProject.bin", "macro"),
        ] {
            writer.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        writer.finish().unwrap().into_inner()
    }

    fn covered_count(doc: &Document) -> usize {
        let Some(Block::Table(t)) = doc.blocks.first() else {
            panic!("expected a table, got {:?}", doc.blocks.first());
        };
        t.grid
            .iter()
            .flatten()
            .filter(|s| matches!(s, crate::model::CellSlot::Covered { .. }))
            .count()
    }

    #[test]
    fn merge_inside_the_used_range_covers_cells() {
        // Harness sanity: an in-range merge must actually load and apply.
        let doc = parse(&xlsx_with_merge("D11:E11")).unwrap();
        assert_eq!(covered_count(&doc), 1);
    }

    #[test]
    fn merge_outside_the_used_columns_is_ignored() {
        // M6: the merge overlaps the used rows but not the used columns; the
        // old relative saturation mapped it onto (0,0) and covered D12.
        let doc = parse(&xlsx_with_merge("A1:B12")).unwrap();
        assert_eq!(covered_count(&doc), 0, "out-of-range merge must not cover cells");
    }

    #[test]
    fn string_cells_are_not_trimmed() {
        assert_eq!(format_data(&Data::String("  padded  ".into())), "  padded  ");
    }

    #[test]
    fn tiny_floats_survive() {
        assert_eq!(format_float(0.0000004), "0.0000004");
        assert_eq!(format_float(12.0), "12");
        assert_eq!(format_float(1.5), "1.5");
    }

    #[test]
    fn time_of_day_serials_carry_no_date() {
        // 09:04:54 as a fraction of a day, with the float noise a serial
        // carries in practice.
        assert_eq!(format_time_of_day(32_694.184 / 86_400.0), "09:04:54");
        assert_eq!(format_time_of_day(0.0), "00:00:00");
    }

    #[test]
    fn floats_render_at_spreadsheet_precision() {
        assert_eq!(format_float(3554.7000000000003), "3554.7");
        assert_eq!(format_float(5649.5599999999995), "5649.56");
        assert_eq!(format_float(346_289_529.491_800_1), "346289529.4918");
        // Small values stay exact: 15 significant digits reaches far below 1.
        assert_eq!(format_float(0.0000004), "0.0000004");
        assert_eq!(format_float(1.0), "1");
    }

    #[test]
    fn durations_render_as_clock_time() {
        // 26h30m15s = 1.104340277... days
        let days = (26.0 * 3600.0 + 30.0 * 60.0 + 15.0) / 86_400.0;
        assert_eq!(format_duration_days(days), "26:30:15");
        assert_eq!(format_duration_days(-0.5), "-12:00:00");
    }

    #[test]
    fn workbook_sheet_and_cell_provenance_is_native_and_typed() {
        let parsed = parse_with_source(&provenance_xlsx()).unwrap();
        let nodes = &parsed.source.nodes;
        assert!(matches!(
            nodes[0].metadata,
            Some(SourceMetadata::Workbook { ref format, .. }) if format == "xlsx"
        ));
        let sheet_node =
            nodes.iter().find(|node| node.locator.kind == SourceNodeKind::Sheet).unwrap();
        assert_eq!(sheet_node.locator.native_id.as_deref(), Some("Hidden facts"));
        assert!(matches!(
            sheet_node.metadata,
            Some(SourceMetadata::Sheet {
                order: 0,
                visibility: SpreadsheetSheetVisibility::VeryHidden,
                ..
            })
        ));

        let formula =
            nodes.iter().find(|node| node.locator.native_id.as_deref() == Some("A1")).unwrap();
        assert_eq!(formula.locator.part, "xl/worksheets/sheet1.xml");
        assert_eq!(formula.locator.path, [0, 0, 0]);
        let Some(SourceMetadata::Cell(cell)) = &formula.metadata else { panic!() };
        assert_eq!(cell.raw_value, "3");
        assert_eq!(cell.value_type, SpreadsheetValueType::Float);
        assert_eq!(cell.formula.as_deref(), Some("SUM(1,2)"));
        assert_eq!(cell.displayed_value, "3");
        assert_eq!(cell.cached_value.as_deref(), Some("3"));

        let raw =
            nodes.iter().find(|node| node.locator.native_id.as_deref() == Some("C3")).unwrap();
        let Some(SourceMetadata::Cell(cell)) = &raw.metadata else { panic!() };
        assert_eq!(cell.raw_value, " raw ");
        assert_eq!(cell.value_type, SpreadsheetValueType::String);
        assert_eq!(cell.formula, None);
        assert_eq!(cell.cached_value, None);

        assert!(nodes.iter().any(|node| matches!(
            node.metadata,
            Some(SourceMetadata::SpreadsheetDefinedName { ref name, ref formula, local_sheet_id: Some(0) })
                if name == "Print_Area" && formula.contains("$A$1:$C$3")
        )));
        assert!(nodes.iter().any(|node| matches!(
            node.metadata,
            Some(SourceMetadata::SpreadsheetRow(SpreadsheetRowSource {
                row: 1,
                height: Some(18.5),
                hidden: true,
                outline_level: 3
            }))
        )));
        assert!(nodes.iter().any(|node| matches!(
            node.metadata,
            Some(SourceMetadata::SpreadsheetColumn(SpreadsheetColumnSource {
                min: 1,
                max: 2,
                width: Some(22.5),
                hidden: true,
                outline_level: 2
            }))
        )));
        assert!(nodes.iter().any(|node| matches!(
            node.metadata,
            Some(SourceMetadata::SpreadsheetTable { ref name, ref reference, .. })
                if name == "FactsTable" && reference == "A1:C3"
        )));
        let unsupported: HashSet<_> = nodes
            .iter()
            .filter_map(|node| match &node.metadata {
                Some(SourceMetadata::SpreadsheetUnsupported { subject, .. }) => {
                    Some(subject.as_str())
                }
                _ => None,
            })
            .collect();
        for subject in ["chart", "comment", "pivot", "externalLink", "macro"] {
            assert!(unsupported.contains(subject), "missing {subject}: {unsupported:?}");
        }
    }

    #[test]
    fn ods_reports_ods_capability_without_excel_claims() {
        let bytes = include_bytes!("../../../tests/fixtures/ods/sheet.ods");
        let parsed = parse_ods_with_source(bytes).unwrap();
        assert!(matches!(
            parsed.source.nodes[0].metadata,
            Some(SourceMetadata::Workbook { ref format, .. }) if format == "ods"
        ));
        assert!(parsed.source.nodes.iter().any(|node| node.locator.kind == SourceNodeKind::Sheet));
        assert!(parsed.source.nodes.iter().all(|node| node.locator.format == "ods"));
    }

    #[test]
    fn binary_xls_reports_only_its_own_parser_family() {
        let bytes = include_bytes!("../../../tests/fixtures/xls/sheet.xls");
        let parsed = parse_with_source(bytes).unwrap();
        assert!(matches!(
            parsed.source.nodes[0].metadata,
            Some(SourceMetadata::Workbook { ref format, .. }) if format == "xls"
        ));
        assert!(parsed.source.nodes.iter().all(|node| node.locator.format == "xls"));
    }
}

#[cfg(test)]
mod reading_cost_tests {
    //! Reading a worksheet costs what its content costs.
    //!
    //! The reader now sees text runs as well as elements, so that a
    //! validation's `<formula1>` can be read back, and every cell value in the
    //! workbook is a text run. These prove the run visitor stays free: cost
    //! grows with the cells and rules the sheet actually holds, and one large
    //! sheet reads inside a hard budget on a thread that is killed if it does
    //! not.

    use std::io::{Cursor, Write};
    use std::time::{Duration, Instant};

    const KILL: Duration = Duration::from_secs(20);
    const BUDGET: Duration = Duration::from_secs(3);

    fn fastest(label: &'static str, runs: u32, work: impl Fn() + Send + 'static) -> Duration {
        let (sender, receiver) = std::sync::mpsc::channel();
        std::thread::spawn(move || {
            let mut best = Duration::MAX;
            for _ in 0..runs {
                let started = Instant::now();
                work();
                best = best.min(started.elapsed());
            }
            let _ = sender.send(best);
        });
        match receiver.recv_timeout(KILL) {
            Ok(elapsed) => elapsed,
            Err(_) => {
                eprintln!("{label} did not finish within {KILL:?}; killing the run");
                std::process::exit(101);
            }
        }
    }

    /// One sheet of `cells` inline-string cells and `rules` list validations.
    fn workbook(cells: u32, rules: u32) -> Vec<u8> {
        let mut sheet = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData>"#,
        );
        let rows = cells.div_ceil(2);
        for row in 1..=rows {
            if row == 1 {
                sheet.push_str(
                    r#"<row r="1"><c r="A1" s="&#48;" t="inlineStr"><is><t>Status 1</t></is></c><c r="B1"><v>1</v></c></row>"#,
                );
            } else {
                sheet.push_str(&format!(
                    r#"<row r="{row}"><c r="A{row}" t="inlineStr"><is><t>Status {row}</t></is></c><c r="B{row}"><v>{row}</v></c></row>"#
                ));
            }
        }
        sheet.push_str("</sheetData>");
        if rules > 0 {
            sheet.push_str(&format!(r#"<dataValidations count="{rules}">"#));
            for row in 1..=rules {
                if row == 1 {
                    sheet.push_str(
                        r#"<dataValidation type="list" allowBlank="1" sqref="C1"><formula1>"Won&amp;<![CDATA[Lost]]>&#44;Open"</formula1>
                            <formula2><![CDATA[10]]>&#x2B;5</formula2></dataValidation>"#,
                    );
                } else {
                    sheet.push_str(&format!(
                        r#"<dataValidation type="list" allowBlank="1" sqref="C{row}"><formula1>"Won,Lost,Open"</formula1></dataValidation>"#
                    ));
                }
            }
            sheet.push_str("</dataValidations>");
        }
        sheet.push_str(
            r#"<extLst><ext><x14:sparklineGroups><x14:sparklineGroup type="column"><x14:sparklines><x14:sparkline>
                <xm:f>Data!A1&amp;<![CDATA[:A]]>&#50;</xm:f>
                <xm:sqref>D<![CDATA[4]]></xm:sqref>
            </x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"#,
        );
        sheet.push_str("</worksheet>");
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default();
        {
            let mut add = |name: &str, body: &[u8]| {
                writer.start_file(name, options).unwrap();
                writer.write_all(body).unwrap();
            };
            add("[Content_Types].xml", br#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#);
            add("_rels/.rels", br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#);
            add("xl/workbook.xml", br#"<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#);
            add("xl/_rels/workbook.xml.rels", br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#);
            add("xl/styles.xml", br#"<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><name val="Aptos"/><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>"#);
            add("xl/worksheets/sheet1.xml", sheet.as_bytes());
        }
        writer.finish().unwrap().into_inner()
    }

    #[test]
    fn a_validation_reads_its_list_source_back() {
        let bytes = workbook(4, 2);
        let read = super::parse_with_source(&bytes).expect("read");
        let sheet = read
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == crate::model::SourceNodeKind::Sheet)
            .expect("a sheet");
        let Some(crate::model::SourceMetadata::Sheet { data_validations, sparklines, .. }) =
            &sheet.metadata
        else {
            panic!("the sheet carries no metadata");
        };
        assert_eq!(data_validations.len(), 2);
        assert_eq!(data_validations[0], "C1|list||\"Won&Lost,Open\"|10+5");
        assert_eq!(sparklines, &["column|Data!A1&:A2|D4"]);
        let cell = read
            .source
            .nodes
            .iter()
            .find(|node| node.locator.native_id.as_deref() == Some("A1"))
            .expect("entity-encoded A1 cell");
        let Some(crate::model::SourceMetadata::Cell(cell)) = &cell.metadata else {
            panic!("A1 has no cell metadata");
        };
        assert_eq!(cell.style_index, Some(0));
    }

    #[test]
    fn reading_cost_stays_proportional_to_the_cells_and_rules() {
        let mut previous: Option<(u32, Duration)> = None;
        for cells in [2_000u32, 4_000, 8_000, 16_000] {
            let bytes = workbook(cells, cells / 100);
            let elapsed = fastest("reading", 3, move || {
                super::parse_with_source(&bytes).expect("read");
            });
            println!("{cells} cells: {elapsed:?}");
            if let Some((before, was)) = previous {
                let growth = elapsed.as_secs_f64() / was.as_secs_f64().max(1e-9);
                assert!(
                    growth < 3.0,
                    "doubling from {before} to {cells} cells multiplied reading by {growth:.1}x \
                     ({was:?} -> {elapsed:?}); the work is super-linear in the content"
                );
            }
            previous = Some((cells, elapsed));
        }
    }

    #[test]
    fn a_large_sheet_reads_within_a_bounded_time() {
        let bytes = workbook(120_000, 2_000);
        let elapsed = fastest("large sheet", 1, move || {
            super::parse_with_source(&bytes).expect("read");
        });
        assert!(
            elapsed < BUDGET,
            "reading 120,000 cells and 2,000 validations took {elapsed:?}, over the {BUDGET:?} budget"
        );
    }
}
