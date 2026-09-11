//! One ordered XLSX plan applied in a single archive pass.
//!
//! A caller states everything it wants changed — sheets, cells, formats, row
//! heights, column widths, merges and frozen panes — and this module opens the
//! package once, rewrites only the parts the plan touches, deduplicates every
//! style it needs into `xl/styles.xml`, and commits once. Nothing here reparses
//! the workbook between steps, and no worksheet is inflated unless the plan
//! names it.

use crate::error::ConvertError;
use crate::spreadsheet::{
    PreservationEntry, PreservationLedger, XlsxCellEdit, attribute, commit_open_archive_raw,
    numeric_attribute, parse_address, validate_sheet_name, write_cell, xml_error, xml_text,
    zip_error,
};
use crate::spreadsheet_drawing::{
    XlsxChart, XlsxComment, XlsxDrawingImage, XlsxDrawingShape, XlsxSparklineGroup, XlsxTheme,
};
use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::{Reader, Writer};
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::io::{Cursor, Read};

// ============================================================================
// THE PLAN
// ============================================================================

/// One structural change to the workbook's sheet list.
#[derive(Debug, Clone, PartialEq)]
pub enum XlsxSheetOp {
    /// Append an empty worksheet.
    Add {
        /// New sheet name.
        name: String,
    },
    /// Rename an existing worksheet.
    Rename {
        /// Current name.
        name: String,
        /// Replacement name.
        new_name: String,
    },
    /// Move a worksheet to a zero-based position in the workbook's sheet list.
    Move {
        /// Sheet to move.
        name: String,
        /// Zero-based destination.
        index: u32,
    },
    /// Remove a worksheet and its part.
    Delete {
        /// Sheet to remove.
        name: String,
    },
}

/// Sheet properties that live outside the worksheet's cell content.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxSheetProperties {
    /// Workbook `state`: visible when true, hidden when false.
    pub visible: Option<bool>,
    /// Tab colour as 8-digit ARGB.
    pub tab_color: Option<String>,
    /// Whether the sheet view draws grid lines.
    pub show_grid_lines: Option<bool>,
    /// Default row height in points.
    pub default_row_height: Option<f64>,
    /// Default column width in character units.
    pub default_column_width: Option<f64>,
}

/// One border edge.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxBorderEdge {
    /// OOXML border style name, or `none` to remove the edge.
    pub style: String,
    /// 8-digit ARGB, empty for the theme default.
    pub color: String,
}

/// Everything one cell format can state. Absent fields keep what the cell has.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxFormat {
    /// Solid fill as 8-digit ARGB, or `none` to clear the fill.
    pub fill: Option<String>,
    /// Font family name.
    pub font_name: Option<String>,
    /// Font size in points.
    pub font_size: Option<f64>,
    /// Bold.
    pub bold: Option<bool>,
    /// Italic.
    pub italic: Option<bool>,
    /// Underline: `none`, `single` or `double`.
    pub underline: Option<String>,
    /// Strike-through.
    pub strike: Option<bool>,
    /// Font colour as 8-digit ARGB.
    pub font_color: Option<String>,
    /// Number format code. `General` restores the default.
    pub number_format: Option<String>,
    /// `general`, `left`, `center`, `right`, `fill` or `justify`.
    pub horizontal_alignment: Option<String>,
    /// `top`, `center`, `bottom` or `justify`.
    pub vertical_alignment: Option<String>,
    /// Wrap text inside the cell.
    pub wrap_text: Option<bool>,
    /// Shrink text to fit the column.
    pub shrink_to_fit: Option<bool>,
    /// Text rotation in degrees.
    pub text_rotation: Option<i32>,
    /// Indent steps.
    pub indent: Option<u32>,
    /// Top edge.
    pub border_top: Option<XlsxBorderEdge>,
    /// Right edge.
    pub border_right: Option<XlsxBorderEdge>,
    /// Bottom edge.
    pub border_bottom: Option<XlsxBorderEdge>,
    /// Left edge.
    pub border_left: Option<XlsxBorderEdge>,
    /// Diagonal edge.
    pub border_diagonal: Option<XlsxBorderEdge>,
}

impl XlsxFormat {
    fn touches_font(&self) -> bool {
        self.font_name.is_some()
            || self.font_size.is_some()
            || self.bold.is_some()
            || self.italic.is_some()
            || self.underline.is_some()
            || self.strike.is_some()
            || self.font_color.is_some()
    }

    fn touches_borders(&self) -> bool {
        self.border_top.is_some()
            || self.border_right.is_some()
            || self.border_bottom.is_some()
            || self.border_left.is_some()
            || self.border_diagonal.is_some()
    }

    fn touches_alignment(&self) -> bool {
        self.horizontal_alignment.is_some()
            || self.vertical_alignment.is_some()
            || self.wrap_text.is_some()
            || self.shrink_to_fit.is_some()
            || self.text_rotation.is_some()
            || self.indent.is_some()
    }
}

/// One cell's place in the plan. A cell may carry a write, a format, or both.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxPlanCell {
    /// A1 address inside the owning sheet.
    pub address: String,
    /// Value, formula or clear. Absent when the plan only restyles the cell.
    pub write: Option<XlsxCellEdit>,
    /// Format merged onto whatever style the cell already resolves to.
    pub format: Option<XlsxFormat>,
    /// Drop the cell's style and restore the workbook default.
    pub clear_format: bool,
}

/// Frozen panes for one sheet. Both counts zero unfreezes the sheet.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct XlsxFreeze {
    /// Rows held at the top.
    pub rows: u32,
    /// Columns held at the left.
    pub columns: u32,
}

/// One cell-range rule Excel enforces as the person types.
///
/// An empty `kind` removes whatever validation the sheet holds at `sqref`
/// instead of stating a new one.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxValidation {
    /// One or more A1 ranges, space separated, exactly as OOXML stores them.
    pub sqref: String,
    /// `whole`, `decimal`, `list`, `date`, `time`, `textLength` or `custom`.
    /// Empty removes the rule at `sqref`.
    pub kind: String,
    /// `between`, `notBetween`, `equal`, `notEqual`, `lessThan`,
    /// `lessThanOrEqual`, `greaterThan` or `greaterThanOrEqual`.
    pub operator: String,
    /// First bound, a list source, or the custom formula. No leading `=`.
    pub formula1: String,
    /// Second bound, for `between` and `notBetween`.
    pub formula2: String,
    /// Let a blank cell pass.
    pub allow_blank: bool,
    /// Draw the list arrow. Only a `list` rule has one.
    pub in_cell_dropdown: bool,
    /// Title of the message shown when the cell is selected.
    pub prompt_title: String,
    /// Message shown when the cell is selected. Empty shows none.
    pub prompt: String,
    /// `stop`, `warning` or `information`.
    pub error_style: String,
    /// Title of the message shown when the entry is refused.
    pub error_title: String,
    /// Message shown when the entry is refused. Empty shows none.
    pub error: String,
}

/// One threshold in a colour scale, data bar or icon set.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxCfvo {
    /// `min`, `max`, `num`, `percent`, `percentile` or `formula`.
    pub kind: String,
    /// The number, percentage or formula the threshold sits at.
    pub value: String,
}

/// One conditional formatting rule over one or more ranges.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxConditionalFormat {
    /// One or more A1 ranges, space separated.
    pub sqref: String,
    /// The OOXML `cfRule` type: `cellIs`, `expression`, `colorScale`,
    /// `dataBar`, `iconSet`, `containsText`, `duplicateValues`, `top10` and
    /// the rest of `ST_CfType`.
    pub kind: String,
    /// Comparison for a `cellIs` rule.
    pub operator: String,
    /// The rule's formulas, in `cfRule` order. No leading `=`.
    pub formulas: Vec<String>,
    /// The literal a text rule looks for.
    pub text: String,
    /// The look applied when the rule holds, deduplicated into `dxfs`.
    pub format: Option<XlsxFormat>,
    /// Colours for a colour scale or the bar of a data bar, as 8-digit ARGB.
    pub colors: Vec<String>,
    /// Thresholds for a colour scale, data bar or icon set.
    pub cfvos: Vec<XlsxCfvo>,
    /// Icon set name, such as `3TrafficLights1`.
    pub icon_set: String,
    /// Show the cell's own value beside the bar or icon.
    pub show_value: bool,
    /// Reverse the icon order.
    pub reverse: bool,
    /// How many rows a `top10` rule takes.
    pub rank: u32,
    /// Read `rank` as a percentage.
    pub percent: bool,
    /// Take the bottom of the range rather than the top.
    pub bottom: bool,
    /// `aboveAverage` picks above when true, below when false.
    pub above_average: bool,
    /// The period a `timePeriod` rule covers, such as `lastWeek`.
    pub time_period: String,
    /// Evaluation order. Excel applies the lowest number first.
    pub priority: u32,
}

/// One change to a worksheet's tables.
#[derive(Debug, Clone, PartialEq)]
pub enum XlsxTableOp {
    /// Create a table over a range, with its own package part.
    Add {
        /// Table name, unique across the workbook.
        name: String,
        /// A1 range the table covers, header row included.
        reference: String,
        /// Whether the first row of the range is the header row.
        has_headers: bool,
        /// Built-in table style name, such as `TableStyleMedium2`.
        style: String,
        /// Column names, one per column of `reference`.
        columns: Vec<String>,
    },
    /// Change a table's name, style or header and totals rows.
    SetProperties {
        /// Table to change.
        name: String,
        /// Replacement name.
        new_name: Option<String>,
        /// Replacement style.
        style: Option<String>,
        /// Whether the header row shows.
        show_headers: Option<bool>,
        /// Whether the totals row shows.
        show_totals: Option<bool>,
        /// Stripe columns as well as rows.
        show_banded_columns: Option<bool>,
        /// Show the header filter buttons. False removes the autoFilter.
        show_filter_button: Option<bool>,
    },
    /// Move the table's range without touching its columns.
    Resize {
        /// Table to resize.
        name: String,
        /// New A1 range.
        reference: String,
    },
    /// Widen the table by one column.
    AddColumn {
        /// Table to widen.
        name: String,
        /// Name of the new column.
        column: String,
        /// Zero-based position, or the end when absent.
        index: Option<u32>,
    },
    /// Narrow the table by one column.
    DeleteColumn {
        /// Table to narrow.
        name: String,
        /// Name of the column to drop.
        column: String,
    },
    /// Remove the table, leaving its cells in place.
    Delete {
        /// Table to remove.
        name: String,
    },
}

/// One change to the workbook's defined names.
#[derive(Debug, Clone, PartialEq)]
pub struct XlsxDefinedNameOp {
    /// The name as Excel stores it.
    pub name: String,
    /// The reference or formula the name owns, without a leading `=`. Absent
    /// deletes the name.
    pub formula: Option<String>,
    /// Zero-based sheet index for a sheet-scoped name, absent for workbook
    /// scope.
    pub local_sheet_id: Option<u32>,
    /// The description Excel shows in the name manager.
    pub comment: String,
}

/// Everything one plan changes inside one worksheet.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxSheetPlan {
    /// Sheet name after every sheet operation in this plan has run.
    pub name: String,
    /// Cells to write or restyle.
    pub cells: Vec<XlsxPlanCell>,
    /// One-based row number and its height in points.
    pub row_heights: Vec<(u32, f64)>,
    /// One-based column number and its width in character units.
    pub column_widths: Vec<(u32, f64)>,
    /// One-based worksheet columns to remove. The remaining cells shift left.
    pub delete_columns: Vec<u32>,
    /// Replace the worksheet auto-filter range. An empty string removes it;
    /// absence leaves it unchanged.
    pub auto_filter: Option<String>,
    /// Regions to merge, as A1 ranges.
    pub merges: Vec<String>,
    /// Regions to unmerge, as A1 ranges.
    pub unmerges: Vec<String>,
    /// Frozen panes, when the plan changes them.
    pub freeze: Option<XlsxFreeze>,
    /// Sheet properties, when the plan changes them.
    pub properties: Option<XlsxSheetProperties>,
    /// Validation rules to state or, with an empty `kind`, to remove.
    pub validations: Vec<XlsxValidation>,
    /// Conditional formatting rules to add.
    pub conditional_formats: Vec<XlsxConditionalFormat>,
    /// Ranges whose conditional formatting is dropped first. One empty entry
    /// drops every rule on the sheet.
    pub clear_conditional_formats: Vec<String>,
    /// Table changes, applied in order.
    pub tables: Vec<XlsxTableOp>,
    /// Pictures to place or, with empty bytes, to remove by name.
    pub images: Vec<XlsxDrawingImage>,
    /// Shapes to draw or, with `remove`, to take off by name.
    pub shapes: Vec<XlsxDrawingShape>,
    /// Charts to draw or, with `remove`, to take off by name.
    pub charts: Vec<XlsxChart>,
    /// Sparkline groups. Stating any replaces every group the sheet holds.
    pub sparkline_groups: Vec<XlsxSparklineGroup>,
    /// Take every sparkline group off the sheet.
    pub clear_sparklines: bool,
    /// Notes and comment threads. One with no messages removes whatever sits
    /// on that cell.
    pub comments: Vec<XlsxComment>,
    /// What-if data tables on this sheet.
    pub data_tables: Vec<XlsxDataTable>,
}

/// One Excel what-if data table.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct XlsxDataTable {
    /// Result range, A1, including the formula cell at the top-left of the
    /// interior.
    pub range: String,
    /// Row-input cell. Empty for a column-only table.
    pub row_input: String,
    /// Column-input cell. Empty for a row-only table.
    pub column_input: String,
}

/// One ordered plan over one workbook.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct XlsxPlan {
    /// Sheet list changes, applied in order before anything else.
    pub sheet_ops: Vec<XlsxSheetOp>,
    /// Per-sheet content, keyed by the sheet's name after `sheet_ops`.
    pub sheets: Vec<XlsxSheetPlan>,
    /// Defined name changes.
    pub defined_names: Vec<XlsxDefinedNameOp>,
    /// Mark the workbook for a full recalculation when Excel opens it.
    pub full_calc_on_load: bool,
    /// Replace the workbook's theme.
    pub theme: Option<XlsxTheme>,
    /// Make this sheet the active tab. The name is after `sheet_ops`.
    pub active_sheet: Option<String>,
}

// ============================================================================
// ADDRESSES
// ============================================================================

/// `1` becomes `A`, `27` becomes `AA`.
pub(crate) fn column_letters(mut column: u32) -> String {
    let mut letters = Vec::new();
    while column > 0 {
        letters.push(b'A' + ((column - 1) % 26) as u8);
        column = (column - 1) / 26;
    }
    letters.reverse();
    String::from_utf8(letters).unwrap_or_default()
}

fn parse_region(reference: &str) -> Result<((u32, u32), (u32, u32)), ConvertError> {
    let plain = reference.replace('$', "");
    let mut corners = plain.split(':');
    let first =
        corners.next().ok_or_else(|| ConvertError::malformed("invalid XLSX range reference"))?;
    let start = parse_address(first)?;
    let end = match corners.next() {
        Some(second) => parse_address(second)?,
        None => start,
    };
    if corners.next().is_some() {
        return Err(ConvertError::malformed("invalid XLSX range reference"));
    }
    Ok(((start.0.min(end.0), start.1.min(end.1)), (start.0.max(end.0), start.1.max(end.1))))
}

fn region_text(start: (u32, u32), end: (u32, u32)) -> String {
    format!("{}{}:{}{}", column_letters(start.1), start.0, column_letters(end.1), end.0)
}

// ============================================================================
// STYLES — parsed once, appended once, deduplicated across the whole plan
// ============================================================================

/// A small XML subtree from `xl/styles.xml`, kept whole so nothing is lost when
/// one variant of it is derived.
#[derive(Debug, Clone, Default, PartialEq, Eq, PartialOrd, Ord)]
struct StyleElement {
    name: String,
    attrs: Vec<(String, String)>,
    children: Vec<StyleElement>,
}

impl StyleElement {
    fn new(name: &str) -> Self {
        StyleElement { name: name.into(), attrs: Vec::new(), children: Vec::new() }
    }

    fn with(name: &str, attrs: &[(&str, String)]) -> Self {
        StyleElement {
            name: name.into(),
            attrs: attrs.iter().map(|(key, value)| ((*key).to_string(), value.clone())).collect(),
            children: Vec::new(),
        }
    }

    fn set_child(&mut self, child: StyleElement) {
        match self.children.iter().position(|one| one.name == child.name) {
            Some(index) => self.children[index] = child,
            None => self.children.push(child),
        }
    }

    fn remove_child(&mut self, name: &str) {
        self.children.retain(|one| one.name != name);
    }

    fn write(&self, out: &mut String) {
        out.push('<');
        out.push_str(&self.name);
        for (key, value) in &self.attrs {
            out.push(' ');
            out.push_str(key);
            out.push_str("=\"");
            out.push_str(&xml_text(value));
            out.push('"');
        }
        if self.children.is_empty() {
            out.push_str("/>");
            return;
        }
        out.push('>');
        for child in &self.children {
            child.write(out);
        }
        out.push_str("</");
        out.push_str(&self.name);
        out.push('>');
    }

    fn to_xml(&self) -> String {
        let mut out = String::new();
        self.write(&mut out);
        out
    }
}

#[derive(Debug, Clone, Default, PartialEq, Eq, PartialOrd, Ord)]
struct AlignDef {
    horizontal: String,
    vertical: String,
    wrap: bool,
    shrink: bool,
    rotation: i32,
    indent: u32,
}

impl AlignDef {
    fn is_empty(&self) -> bool {
        *self == AlignDef::default()
    }

    fn to_xml(&self) -> String {
        let mut out = String::from("<alignment");
        if !self.horizontal.is_empty() {
            out.push_str(&format!(" horizontal=\"{}\"", xml_text(&self.horizontal)));
        }
        if !self.vertical.is_empty() {
            out.push_str(&format!(" vertical=\"{}\"", xml_text(&self.vertical)));
        }
        if self.wrap {
            out.push_str(" wrapText=\"1\"");
        }
        if self.shrink {
            out.push_str(" shrinkToFit=\"1\"");
        }
        if self.rotation != 0 {
            out.push_str(&format!(" textRotation=\"{}\"", self.rotation));
        }
        if self.indent != 0 {
            out.push_str(&format!(" indent=\"{}\"", self.indent));
        }
        out.push_str("/>");
        out
    }
}

/// One `cellXfs` entry, as much of it as deriving a variant needs.
#[derive(Debug, Clone, Default, PartialEq, Eq, PartialOrd, Ord)]
struct XfDef {
    num_fmt_id: u32,
    font_id: u32,
    fill_id: u32,
    border_id: u32,
    xf_id: u32,
    alignment: Option<AlignDef>,
}

impl XfDef {
    fn to_xml(&self) -> String {
        let alignment = self.alignment.as_ref().filter(|one| !one.is_empty());
        let mut out = format!(
            "<xf numFmtId=\"{}\" fontId=\"{}\" fillId=\"{}\" borderId=\"{}\" xfId=\"{}\" applyNumberFormat=\"1\" applyFont=\"1\" applyFill=\"1\" applyBorder=\"1\"",
            self.num_fmt_id, self.font_id, self.fill_id, self.border_id, self.xf_id
        );
        match alignment {
            Some(alignment) => {
                out.push_str(" applyAlignment=\"1\">");
                out.push_str(&alignment.to_xml());
                out.push_str("</xf>");
            }
            None => out.push_str("/>"),
        }
        out
    }
}

/// Number-format codes Excel already reserves an identifier for, so a plan that
/// asks for a common format adds nothing to the workbook.
const BUILTIN_NUMBER_FORMATS: [(&str, u32); 12] = [
    ("General", 0),
    ("0", 1),
    ("0.00", 2),
    ("#,##0", 3),
    ("#,##0.00", 4),
    ("0%", 9),
    ("0.00%", 10),
    ("0.00E+00", 11),
    ("mm-dd-yy", 14),
    ("h:mm:ss", 21),
    ("#,##0 ;(#,##0)", 37),
    ("@", 49),
];

const EMPTY_STYLES: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>"#;

/// The order `styleSheet` requires of its collections.
const STYLE_SECTIONS: [&str; 11] = [
    "numFmts",
    "fonts",
    "fills",
    "borders",
    "cellStyleXfs",
    "cellXfs",
    "cellStyles",
    "dxfs",
    "tableStyles",
    "colors",
    "extLst",
];

struct StyleTable {
    original: String,
    num_fmt_by_code: BTreeMap<String, u32>,
    next_num_fmt_id: u32,
    added_num_fmts: Vec<(u32, String)>,
    fonts: Vec<StyleElement>,
    font_index: BTreeMap<StyleElement, u32>,
    original_fonts: usize,
    fills: Vec<StyleElement>,
    fill_index: BTreeMap<StyleElement, u32>,
    original_fills: usize,
    borders: Vec<StyleElement>,
    border_index: BTreeMap<StyleElement, u32>,
    original_borders: usize,
    xfs: Vec<XfDef>,
    xf_index: BTreeMap<XfDef, u32>,
    original_xfs: usize,
    dxfs: Vec<StyleElement>,
    dxf_index: BTreeMap<StyleElement, u32>,
    original_dxfs: usize,
    /// Set when the workbook had no styles part at all.
    created: bool,
}

impl StyleTable {
    fn read(xml: Option<&[u8]>) -> Result<StyleTable, ConvertError> {
        let (text, created) = match xml {
            Some(bytes) => (
                std::str::from_utf8(bytes)
                    .map_err(|_| ConvertError::malformed("styles XML is not UTF-8"))?
                    .to_string(),
                false,
            ),
            None => (EMPTY_STYLES.to_string(), true),
        };
        let mut table = StyleTable {
            original: text,
            num_fmt_by_code: BUILTIN_NUMBER_FORMATS
                .iter()
                .map(|(code, id)| ((*code).to_string(), *id))
                .collect(),
            next_num_fmt_id: 164,
            added_num_fmts: Vec::new(),
            fonts: Vec::new(),
            font_index: BTreeMap::new(),
            original_fonts: 0,
            fills: Vec::new(),
            fill_index: BTreeMap::new(),
            original_fills: 0,
            borders: Vec::new(),
            border_index: BTreeMap::new(),
            original_borders: 0,
            xfs: Vec::new(),
            xf_index: BTreeMap::new(),
            original_xfs: 0,
            dxfs: Vec::new(),
            dxf_index: BTreeMap::new(),
            original_dxfs: 0,
            created,
        };
        table.parse()?;
        Ok(table)
    }

    /// Read every collection `styleSheet` holds in one pass.
    fn parse(&mut self) -> Result<(), ConvertError> {
        let source = std::mem::take(&mut self.original);
        let mut reader = Reader::from_reader(source.as_bytes());
        reader.config_mut().trim_text(false);
        let mut path: Vec<String> = Vec::new();
        let mut building: Vec<StyleElement> = Vec::new();
        loop {
            match reader.read_event().map_err(xml_error)? {
                Event::Eof => break,
                Event::Start(start) => {
                    let name = local_name(&start);
                    let element = element_of(&start, &name)?;
                    if !building.is_empty() || is_style_item(&path, &name) {
                        building.push(element);
                    }
                    path.push(name);
                }
                Event::Empty(start) => {
                    let name = local_name(&start);
                    let element = element_of(&start, &name)?;
                    if let Some(parent) = building.last_mut() {
                        parent.children.push(element);
                    } else if is_style_item(&path, &name) {
                        self.collect(&path, element);
                    }
                }
                Event::End(_) => {
                    let name = path.pop().unwrap_or_default();
                    if let Some(finished) = building.pop() {
                        match building.last_mut() {
                            Some(parent) => parent.children.push(finished),
                            None => self.collect(&path, finished),
                        }
                    }
                    let _ = name;
                }
                _ => {}
            }
        }
        self.original = source;
        self.original_fonts = self.fonts.len();
        self.original_fills = self.fills.len();
        self.original_borders = self.borders.len();
        self.original_xfs = self.xfs.len();
        self.original_dxfs = self.dxfs.len();
        for (index, dxf) in self.dxfs.iter().enumerate() {
            self.dxf_index.entry(dxf.clone()).or_insert(index as u32);
        }
        for (index, font) in self.fonts.iter().enumerate() {
            self.font_index.entry(font.clone()).or_insert(index as u32);
        }
        for (index, fill) in self.fills.iter().enumerate() {
            self.fill_index.entry(fill.clone()).or_insert(index as u32);
        }
        for (index, border) in self.borders.iter().enumerate() {
            self.border_index.entry(border.clone()).or_insert(index as u32);
        }
        for (index, xf) in self.xfs.iter().enumerate() {
            self.xf_index.entry(xf.clone()).or_insert(index as u32);
        }
        Ok(())
    }

    fn collect(&mut self, path: &[String], element: StyleElement) {
        let section = path.last().map(String::as_str).unwrap_or("");
        match (section, element.name.as_str()) {
            ("fonts", "font") => self.fonts.push(element),
            ("fills", "fill") => self.fills.push(element),
            ("borders", "border") => self.borders.push(element),
            ("dxfs", "dxf") => self.dxfs.push(element),
            ("cellXfs", "xf") => {
                let xf = xf_of(&element);
                self.xfs.push(xf);
            }
            ("numFmts", "numFmt") => {
                let id = element
                    .attrs
                    .iter()
                    .find(|(key, _)| key == "numFmtId")
                    .and_then(|(_, value)| value.parse::<u32>().ok())
                    .unwrap_or(0);
                let code = element
                    .attrs
                    .iter()
                    .find(|(key, _)| key == "formatCode")
                    .map(|(_, value)| value.clone())
                    .unwrap_or_default();
                self.num_fmt_by_code.insert(code, id);
                if id >= self.next_num_fmt_id {
                    self.next_num_fmt_id = id + 1;
                }
            }
            _ => {}
        }
    }

    fn intern_font(&mut self, font: StyleElement) -> u32 {
        if let Some(index) = self.font_index.get(&font) {
            return *index;
        }
        let index = self.fonts.len() as u32;
        self.font_index.insert(font.clone(), index);
        self.fonts.push(font);
        index
    }

    fn intern_fill(&mut self, fill: StyleElement) -> u32 {
        if let Some(index) = self.fill_index.get(&fill) {
            return *index;
        }
        let index = self.fills.len() as u32;
        self.fill_index.insert(fill.clone(), index);
        self.fills.push(fill);
        index
    }

    fn intern_border(&mut self, border: StyleElement) -> u32 {
        if let Some(index) = self.border_index.get(&border) {
            return *index;
        }
        let index = self.borders.len() as u32;
        self.border_index.insert(border.clone(), index);
        self.borders.push(border);
        index
    }

    fn intern_xf(&mut self, xf: XfDef) -> u32 {
        if let Some(index) = self.xf_index.get(&xf) {
            return *index;
        }
        let index = self.xfs.len() as u32;
        self.xf_index.insert(xf.clone(), index);
        self.xfs.push(xf);
        index
    }

    fn intern_number_format(&mut self, code: &str) -> u32 {
        if let Some(id) = self.num_fmt_by_code.get(code) {
            return *id;
        }
        let id = self.next_num_fmt_id;
        self.next_num_fmt_id += 1;
        self.num_fmt_by_code.insert(code.to_string(), id);
        self.added_num_fmts.push((id, code.to_string()));
        id
    }

    /// The style index a cell needs when `format` is merged onto `base`.
    fn derive(&mut self, base: u32, format: &XlsxFormat) -> u32 {
        let mut xf = self.xfs.get(base as usize).cloned().unwrap_or_default();
        if format.touches_font() {
            let mut font =
                self.fonts.get(xf.font_id as usize).cloned().unwrap_or_else(|| default_font());
            if let Some(name) = &format.font_name {
                font.set_child(StyleElement::with("name", &[("val", name.clone())]));
            }
            if let Some(size) = format.font_size {
                font.set_child(StyleElement::with("sz", &[("val", trim_number(size))]));
            }
            if let Some(bold) = format.bold {
                if bold {
                    font.set_child(StyleElement::new("b"));
                } else {
                    font.remove_child("b");
                }
            }
            if let Some(italic) = format.italic {
                if italic {
                    font.set_child(StyleElement::new("i"));
                } else {
                    font.remove_child("i");
                }
            }
            if let Some(strike) = format.strike {
                if strike {
                    font.set_child(StyleElement::new("strike"));
                } else {
                    font.remove_child("strike");
                }
            }
            if let Some(underline) = &format.underline {
                match underline.as_str() {
                    "none" => font.remove_child("u"),
                    "single" => font.set_child(StyleElement::new("u")),
                    other => font.set_child(StyleElement::with("u", &[("val", other.to_string())])),
                }
            }
            if let Some(color) = &format.font_color {
                font.set_child(StyleElement::with("color", &[("rgb", color.clone())]));
            }
            xf.font_id = self.intern_font(font);
        }
        if let Some(fill) = &format.fill {
            xf.fill_id = if fill.eq_ignore_ascii_case("none") {
                0
            } else {
                self.intern_fill(solid_fill(fill))
            };
        }
        if format.touches_borders() {
            let mut border =
                self.borders.get(xf.border_id as usize).cloned().unwrap_or_else(default_border);
            for (name, edge) in [
                ("left", &format.border_left),
                ("right", &format.border_right),
                ("top", &format.border_top),
                ("bottom", &format.border_bottom),
                ("diagonal", &format.border_diagonal),
            ] {
                let Some(edge) = edge else { continue };
                border.set_child(border_edge(name, edge));
            }
            xf.border_id = self.intern_border(border);
        }
        if let Some(code) = &format.number_format {
            xf.num_fmt_id = self.intern_number_format(code);
        }
        if format.touches_alignment() {
            let mut alignment = xf.alignment.clone().unwrap_or_default();
            if let Some(value) = &format.horizontal_alignment {
                alignment.horizontal =
                    if value == "general" { String::new() } else { value.clone() };
            }
            if let Some(value) = &format.vertical_alignment {
                alignment.vertical = value.clone();
            }
            if let Some(value) = format.wrap_text {
                alignment.wrap = value;
            }
            if let Some(value) = format.shrink_to_fit {
                alignment.shrink = value;
            }
            if let Some(value) = format.text_rotation {
                alignment.rotation = value;
            }
            if let Some(value) = format.indent {
                alignment.indent = value;
            }
            xf.alignment = if alignment.is_empty() { None } else { Some(alignment) };
        }
        self.intern_xf(xf)
    }

    /// The differential format a conditional rule applies, as a `dxfs` index.
    ///
    /// A `dxf` states only what the rule changes, so nothing is merged onto a
    /// base style here: the cell keeps its own look for everything the rule is
    /// silent about. Two rules asking for the same look share one entry.
    fn intern_dxf(&mut self, format: &XlsxFormat) -> u32 {
        let mut dxf = StyleElement::new("dxf");
        if format.touches_font() {
            let mut font = StyleElement::new("font");
            if format.bold == Some(true) {
                font.children.push(StyleElement::new("b"));
            }
            if format.italic == Some(true) {
                font.children.push(StyleElement::new("i"));
            }
            if format.strike == Some(true) {
                font.children.push(StyleElement::new("strike"));
            }
            match format.underline.as_deref() {
                None | Some("none") => {}
                Some("single") => font.children.push(StyleElement::new("u")),
                Some(other) => {
                    font.children.push(StyleElement::with("u", &[("val", other.to_string())]))
                }
            }
            if let Some(color) = &format.font_color {
                font.children.push(StyleElement::with("color", &[("rgb", color.clone())]));
            }
            if let Some(name) = &format.font_name {
                font.children.push(StyleElement::with("name", &[("val", name.clone())]));
            }
            if let Some(size) = format.font_size {
                font.children.push(StyleElement::with("sz", &[("val", trim_number(size))]));
            }
            dxf.children.push(font);
        }
        if let Some(code) = &format.number_format {
            let id = self.intern_number_format(code);
            dxf.children.push(StyleElement::with(
                "numFmt",
                &[("numFmtId", id.to_string()), ("formatCode", code.clone())],
            ));
        }
        if let Some(fill) = &format.fill
            && !fill.eq_ignore_ascii_case("none")
        {
            // A `dxf` fill states the colour as `bgColor`, not `fgColor`: the
            // pattern is inherited, so the background is the visible colour.
            let mut pattern = StyleElement::new("patternFill");
            pattern.children.push(StyleElement::with("bgColor", &[("rgb", fill.clone())]));
            let mut element = StyleElement::new("fill");
            element.children.push(pattern);
            dxf.children.push(element);
        }
        if format.touches_borders() {
            let mut border = StyleElement::new("border");
            for (name, edge) in [
                ("left", &format.border_left),
                ("right", &format.border_right),
                ("top", &format.border_top),
                ("bottom", &format.border_bottom),
            ] {
                let Some(edge) = edge else { continue };
                border.children.push(border_edge(name, edge));
            }
            dxf.children.push(border);
        }
        if let Some(index) = self.dxf_index.get(&dxf) {
            return *index;
        }
        let index = self.dxfs.len() as u32;
        self.dxf_index.insert(dxf.clone(), index);
        self.dxfs.push(dxf);
        index
    }

    fn changed(&self) -> bool {
        self.created
            || !self.added_num_fmts.is_empty()
            || self.fonts.len() > self.original_fonts
            || self.fills.len() > self.original_fills
            || self.borders.len() > self.original_borders
            || self.xfs.len() > self.original_xfs
            || self.dxfs.len() > self.original_dxfs
    }

    /// The styles part after this plan's additions, or nothing when it adds none.
    fn emit(&self) -> Result<Option<String>, ConvertError> {
        if !self.changed() {
            return Ok(None);
        }
        let mut text = self.original.clone();
        let num_fmts: String = self
            .added_num_fmts
            .iter()
            .map(|(id, code)| {
                format!("<numFmt numFmtId=\"{}\" formatCode=\"{}\"/>", id, xml_text(code))
            })
            .collect();
        append_section(
            &mut text,
            "numFmts",
            &num_fmts,
            self.num_fmt_by_code.len() - BUILTIN_NUMBER_FORMATS.len() + self.added_num_fmts.len(),
        )?;
        let fonts: String =
            self.fonts[self.original_fonts..].iter().map(|one| one.to_xml()).collect();
        append_section(&mut text, "fonts", &fonts, self.fonts.len())?;
        let fills: String =
            self.fills[self.original_fills..].iter().map(|one| one.to_xml()).collect();
        append_section(&mut text, "fills", &fills, self.fills.len())?;
        let borders: String =
            self.borders[self.original_borders..].iter().map(|one| one.to_xml()).collect();
        append_section(&mut text, "borders", &borders, self.borders.len())?;
        let xfs: String = self.xfs[self.original_xfs..].iter().map(XfDef::to_xml).collect();
        append_section(&mut text, "cellXfs", &xfs, self.xfs.len())?;
        let dxfs: String = self.dxfs[self.original_dxfs..].iter().map(|one| one.to_xml()).collect();
        append_section(&mut text, "dxfs", &dxfs, self.dxfs.len())?;
        Ok(Some(text))
    }
}

fn default_font() -> StyleElement {
    let mut font = StyleElement::new("font");
    font.children.push(StyleElement::with("sz", &[("val", "11".to_string())]));
    font.children.push(StyleElement::with("name", &[("val", "Calibri".to_string())]));
    font
}

fn default_border() -> StyleElement {
    let mut border = StyleElement::new("border");
    for name in ["left", "right", "top", "bottom", "diagonal"] {
        border.children.push(StyleElement::new(name));
    }
    border
}

fn border_edge(name: &str, edge: &XlsxBorderEdge) -> StyleElement {
    if edge.style.is_empty() || edge.style == "none" {
        return StyleElement::new(name);
    }
    let mut element = StyleElement::with(name, &[("style", edge.style.clone())]);
    if !edge.color.is_empty() {
        element.children.push(StyleElement::with("color", &[("rgb", edge.color.clone())]));
    }
    element
}

fn solid_fill(color: &str) -> StyleElement {
    let mut pattern = StyleElement::with("patternFill", &[("patternType", "solid".to_string())]);
    pattern.children.push(StyleElement::with("fgColor", &[("rgb", color.to_string())]));
    pattern.children.push(StyleElement::with("bgColor", &[("indexed", "64".to_string())]));
    let mut fill = StyleElement::new("fill");
    fill.children.push(pattern);
    fill
}

fn trim_number(value: f64) -> String {
    let text = format!("{value}");
    text
}

fn local_name(start: &BytesStart<'_>) -> String {
    let raw = start.name();
    let bytes = raw.as_ref();
    let local = bytes.iter().rposition(|byte| *byte == b':').map_or(bytes, |at| &bytes[at + 1..]);
    String::from_utf8_lossy(local).into_owned()
}

fn element_of(start: &BytesStart<'_>, name: &str) -> Result<StyleElement, ConvertError> {
    let mut element = StyleElement::new(name);
    for attr in start.attributes().flatten() {
        let key = String::from_utf8_lossy(attr.key.as_ref()).into_owned();
        let value = quick_xml::escape::unescape(&String::from_utf8_lossy(&attr.value))
            .map_err(|_| ConvertError::malformed("styles XML has an unreadable attribute"))?
            .into_owned();
        element.attrs.push((key, value));
    }
    Ok(element)
}

/// True when this element is one item of a styles collection.
fn is_style_item(path: &[String], name: &str) -> bool {
    let Some(section) = path.last() else { return false };
    matches!(
        (section.as_str(), name),
        ("fonts", "font")
            | ("fills", "fill")
            | ("borders", "border")
            | ("cellXfs", "xf")
            | ("numFmts", "numFmt")
            | ("dxfs", "dxf")
    )
}

fn xf_of(element: &StyleElement) -> XfDef {
    let number = |name: &str| -> u32 {
        element
            .attrs
            .iter()
            .find(|(key, _)| key == name)
            .and_then(|(_, value)| value.parse().ok())
            .unwrap_or(0)
    };
    let alignment = element.children.iter().find(|child| child.name == "alignment").map(|child| {
        let text = |name: &str| -> String {
            child
                .attrs
                .iter()
                .find(|(key, _)| key == name)
                .map(|(_, value)| value.clone())
                .unwrap_or_default()
        };
        let flag = |name: &str| -> bool { matches!(text(name).as_str(), "1" | "true") };
        AlignDef {
            horizontal: text("horizontal"),
            vertical: text("vertical"),
            wrap: flag("wrapText"),
            shrink: flag("shrinkToFit"),
            rotation: text("textRotation").parse().unwrap_or(0),
            indent: text("indent").parse().unwrap_or(0),
        }
    });
    XfDef {
        num_fmt_id: number("numFmtId"),
        font_id: number("fontId"),
        fill_id: number("fillId"),
        border_id: number("borderId"),
        xf_id: number("xfId"),
        alignment: alignment.filter(|one| !one.is_empty()),
    }
}

/// Find one collection's opening tag, so its count can be corrected in place.
fn find_open_tag(text: &str, name: &str) -> Option<(usize, usize, bool)> {
    let needle = format!("<{name}");
    let mut from = 0usize;
    while let Some(at) = text[from..].find(&needle) {
        let start = from + at;
        let after = start + needle.len();
        let next = text.as_bytes().get(after).copied();
        if matches!(next, Some(b' ') | Some(b'>') | Some(b'/')) {
            let end = text[start..].find('>').map(|offset| start + offset)? + 1;
            let self_closing = text.as_bytes().get(end - 2) == Some(&b'/');
            return Some((start, end, self_closing));
        }
        from = after;
    }
    None
}

/// Append items to one styles collection, creating it in schema order when the
/// workbook has none, and correcting its `count`.
fn append_section(
    text: &mut String,
    name: &str,
    additions: &str,
    count: usize,
) -> Result<(), ConvertError> {
    if additions.is_empty() {
        return Ok(());
    }
    match find_open_tag(text, name) {
        Some((start, end, true)) => {
            let replacement = format!("<{name} count=\"{count}\">{additions}</{name}>");
            text.replace_range(start..end, &replacement);
        }
        Some((start, end, false)) => {
            let close = format!("</{name}>");
            let at = text[end..]
                .find(&close)
                .map(|offset| end + offset)
                .ok_or_else(|| ConvertError::malformed(format!("styles XML has no {close}")))?;
            text.insert_str(at, additions);
            let opening = with_count(&text[start..end], count);
            text.replace_range(start..end, &opening);
        }
        None => {
            let block = format!("<{name} count=\"{count}\">{additions}</{name}>");
            let rank = STYLE_SECTIONS.iter().position(|one| *one == name).unwrap_or(0);
            let at = STYLE_SECTIONS
                .iter()
                .skip(rank + 1)
                .find_map(|later| find_open_tag(text, later).map(|(start, _, _)| start))
                .or_else(|| text.find("</styleSheet>"))
                .ok_or_else(|| ConvertError::malformed("styles XML has no styleSheet end"))?;
            text.insert_str(at, &block);
        }
    }
    Ok(())
}

/// The same opening tag with its `count` set, whether or not it had one.
fn with_count(tag: &str, count: usize) -> String {
    let Some(at) = tag.find("count=\"") else {
        let head = tag.trim_end_matches('>');
        return format!("{head} count=\"{count}\">");
    };
    let value_start = at + "count=\"".len();
    let value_end = tag[value_start..].find('"').map(|offset| value_start + offset);
    match value_end {
        Some(end) => format!("{}{}{}", &tag[..value_start], count, &tag[end..]),
        None => tag.to_string(),
    }
}

// ============================================================================
// WORKSHEETS
// ============================================================================

/// One cell as the worksheet writer needs it.
#[derive(Debug, Clone, Default)]
struct PreparedCell {
    address: String,
    column: u32,
    write: Option<XlsxCellEdit>,
    style: Option<u32>,
}

#[derive(Debug, Clone, Default)]
struct PreparedRow {
    row: u32,
    height: Option<f64>,
    cells: Vec<PreparedCell>,
}

/// One worksheet's whole share of the plan, ready to write in one pass.
#[derive(Debug, Clone, Default)]
struct PreparedSheet {
    /// The source bytes already carry a worksheet-wide structural edit.
    structure_changed: bool,
    rows: Vec<PreparedRow>,
    widths: BTreeMap<u32, f64>,
    merges: Vec<String>,
    freeze: Option<XlsxFreeze>,
    properties: XlsxSheetProperties,
    /// The dimension the worksheet should declare after the write.
    dimension: Option<String>,
    has_merges_element: bool,
    /// Validations to write, already rendered.
    validations: Vec<String>,
    /// Normalised `sqref`s whose existing validation is dropped or replaced.
    retired_validations: BTreeSet<String>,
    /// How many existing validations survive, for the block's `count`.
    kept_validations: usize,
    has_validations_element: bool,
    /// Conditional formatting blocks to write, already rendered.
    conditional_formats: Vec<String>,
    /// Normalised `sqref`s whose existing conditional formatting is dropped.
    retired_conditional_formats: BTreeSet<String>,
    /// Drop every conditional formatting block the sheet holds.
    clear_all_conditional_formats: bool,
    /// Relationship ids of tables to attach.
    added_table_rids: Vec<String>,
    /// Relationship ids of tables to detach.
    removed_table_rids: BTreeSet<String>,
    /// How many table parts the sheet ends with, for the block's `count`.
    table_part_count: usize,
    has_table_parts_element: bool,
    /// Relationship id of a drawing part the worksheet does not point at yet.
    drawing_rid: Option<String>,
    /// Relationship id of a legacy VML drawing the worksheet does not point at.
    legacy_rid: Option<String>,
    /// The sparkline extension to write, already rendered.
    sparkline_extension: String,
    /// Drop whatever sparkline groups the sheet already holds.
    replace_sparklines: bool,
}

impl PreparedSheet {
    fn touches_nothing(&self) -> bool {
        !self.structure_changed
            && self.rows.is_empty()
            && self.widths.is_empty()
            && self.freeze.is_none()
            && self.dimension.is_none()
            && !self.has_merges_element
            && self.merges.is_empty()
            && self.properties == XlsxSheetProperties::default()
            && self.validations.is_empty()
            && self.retired_validations.is_empty()
            && self.conditional_formats.is_empty()
            && self.retired_conditional_formats.is_empty()
            && !self.clear_all_conditional_formats
            && self.added_table_rids.is_empty()
            && self.removed_table_rids.is_empty()
            && self.drawing_rid.is_none()
            && self.legacy_rid.is_none()
            && !self.replace_sparklines
    }
}

/// What one pre-scan of a worksheet tells the style table and the writer.
#[derive(Debug, Clone, Default)]
struct WorksheetScan {
    cell_styles: BTreeMap<(u32, u32), u32>,
    row_styles: BTreeMap<u32, u32>,
    columns: Vec<(u32, u32, u32)>,
    merges: Vec<String>,
    has_merges_element: bool,
    dimension: Option<String>,
    /// The `sqref` of every validation the worksheet already holds.
    validation_sqrefs: Vec<String>,
    has_validations_element: bool,
    /// The `sqref` of every conditional formatting block already present.
    conditional_sqrefs: Vec<String>,
    /// The highest `cfRule` priority already used, so new rules sort after.
    highest_priority: u32,
    /// The relationship id of every table already attached to the sheet.
    table_rids: Vec<String>,
    has_table_parts_element: bool,
    /// Whether the worksheet already points at a drawing part.
    has_drawing_element: bool,
    /// Whether the worksheet already points at a legacy VML drawing.
    has_legacy_drawing_element: bool,
    /// Whether the worksheet already carries an extension list.
    has_ext_lst: bool,
}

impl WorksheetScan {
    /// The style a cell already resolves to: its own, else its row's, else its
    /// column's, else the workbook default.
    fn base_style(&self, row: u32, column: u32) -> u32 {
        if let Some(style) = self.cell_styles.get(&(row, column)) {
            return *style;
        }
        if let Some(style) = self.row_styles.get(&row) {
            return *style;
        }
        self.columns
            .iter()
            .find(|(min, max, _)| *min <= column && column <= *max)
            .map(|(_, _, style)| *style)
            .unwrap_or(0)
    }
}

/// Read the styles the plan's cells already resolve to, plus the sheet facts the
/// writer has to preserve. One pass, and nothing is allocated for a cell the
/// plan never names.
fn scan_worksheet(
    xml: &[u8],
    wanted: &BTreeSet<(u32, u32)>,
) -> Result<WorksheetScan, ConvertError> {
    let mut scan = WorksheetScan::default();
    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut in_merges = false;
    loop {
        let event = reader.read_event().map_err(xml_error)?;
        let start = match &event {
            Event::Eof => break,
            Event::Start(start) | Event::Empty(start) => start,
            Event::End(end) => {
                if end.name().as_ref() == b"mergeCells" {
                    in_merges = false;
                }
                continue;
            }
            _ => continue,
        };
        match start.name().as_ref() {
            b"dimension" => {
                scan.dimension =
                    attribute(start, b"ref").and_then(|value| String::from_utf8(value).ok());
            }
            b"col" => {
                if let (Some(min), Some(max)) =
                    (numeric_attribute(start, b"min"), numeric_attribute(start, b"max"))
                {
                    scan.columns.push((min, max, numeric_attribute(start, b"style").unwrap_or(0)));
                }
            }
            b"row" => {
                if let (Some(row), Some(style)) =
                    (numeric_attribute(start, b"r"), numeric_attribute(start, b"s"))
                {
                    scan.row_styles.insert(row, style);
                }
            }
            b"c" => {
                let Some(reference) = attribute(start, b"r") else { continue };
                let Ok(text) = String::from_utf8(reference) else { continue };
                let Ok(position) = parse_address(&text) else { continue };
                if wanted.contains(&position)
                    && let Some(style) = numeric_attribute(start, b"s")
                {
                    scan.cell_styles.insert(position, style);
                }
            }
            b"mergeCells" => {
                scan.has_merges_element = true;
                in_merges = true;
            }
            b"mergeCell" if in_merges => {
                if let Some(reference) =
                    attribute(start, b"ref").and_then(|value| String::from_utf8(value).ok())
                {
                    scan.merges.push(reference);
                }
            }
            b"drawing" => scan.has_drawing_element = true,
            b"legacyDrawing" => scan.has_legacy_drawing_element = true,
            b"extLst" => scan.has_ext_lst = true,
            b"dataValidations" => scan.has_validations_element = true,
            b"dataValidation" => {
                if let Some(sqref) =
                    attribute(start, b"sqref").and_then(|value| String::from_utf8(value).ok())
                {
                    scan.validation_sqrefs.push(sqref);
                }
            }
            b"conditionalFormatting" => {
                if let Some(sqref) =
                    attribute(start, b"sqref").and_then(|value| String::from_utf8(value).ok())
                {
                    scan.conditional_sqrefs.push(sqref);
                }
            }
            b"cfRule" => {
                scan.highest_priority =
                    scan.highest_priority.max(numeric_attribute(start, b"priority").unwrap_or(0));
            }
            b"tableParts" => scan.has_table_parts_element = true,
            b"tablePart" => {
                if let Some(rid) =
                    attribute(start, b"r:id").and_then(|value| String::from_utf8(value).ok())
                {
                    scan.table_rids.push(rid);
                }
            }
            _ => {}
        }
    }
    Ok(scan)
}

/// `CT_Worksheet`'s child order. A block written out of this order makes a
/// workbook Excel refuses to open.
const WORKSHEET_ORDER: [&str; 34] = [
    "sheetPr",
    "dimension",
    "sheetViews",
    "sheetFormatPr",
    "cols",
    "sheetData",
    "sheetCalcPr",
    "sheetProtection",
    "protectedRanges",
    "scenarios",
    "autoFilter",
    "sortState",
    "dataConsolidate",
    "customSheetViews",
    "mergeCells",
    "phoneticPr",
    "conditionalFormatting",
    "dataValidations",
    "hyperlinks",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "rowBreaks",
    "colBreaks",
    "customProperties",
    "cellWatches",
    "ignoredErrors",
    "smartTags",
    "drawing",
    "legacyDrawing",
    "picture",
    "tableParts",
    "extLst",
];

/// The extension list entry Excel keeps sparklines in.
const SPARKLINE_EXTENSION_URI: &str = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

fn worksheet_rank(name: &[u8]) -> usize {
    WORKSHEET_ORDER.iter().position(|one| one.as_bytes() == name).unwrap_or(WORKSHEET_ORDER.len())
}

fn deleted_columns(columns: &[u32]) -> Result<BTreeSet<u32>, ConvertError> {
    let mut deleted = BTreeSet::new();
    for column in columns {
        if *column == 0 || *column > 16_384 {
            return Err(ConvertError::malformed("an XLSX column number is between 1 and 16384"));
        }
        deleted.insert(*column);
    }
    Ok(deleted)
}

fn shifted_column(column: u32, deleted: &BTreeSet<u32>) -> Option<u32> {
    if deleted.contains(&column) {
        return None;
    }
    let before = deleted.range(..column).count() as u32;
    Some(column - before)
}

fn shifted_region(reference: &str, deleted: &BTreeSet<u32>) -> Option<String> {
    let ((first_row, first_column), (last_row, last_column)) = parse_region(reference).ok()?;
    let mut first = first_column;
    while first <= last_column && deleted.contains(&first) {
        first += 1;
    }
    let mut last = last_column;
    while last >= first && deleted.contains(&last) {
        last -= 1;
    }
    if first > last {
        return None;
    }
    Some(region_text(
        (first_row, shifted_column(first, deleted)?),
        (last_row, shifted_column(last, deleted)?),
    ))
}

fn shifted_sqref(reference: &str, deleted: &BTreeSet<u32>) -> Option<String> {
    let shifted = reference
        .split_whitespace()
        .filter_map(|one| shifted_region(one, deleted))
        .collect::<Vec<_>>()
        .join(" ");
    (!shifted.is_empty()).then_some(shifted)
}

fn shifted_column_spans(spans: &str, deleted: &BTreeSet<u32>) -> Option<String> {
    let shifted = spans
        .split_whitespace()
        .filter_map(|span| {
            let (first, last) = span.split_once(':')?;
            let first = first.parse::<u32>().ok()?;
            let last = last.parse::<u32>().ok()?;
            let reference = format!("{}1:{}1", column_letters(first), column_letters(last));
            let changed = shifted_region(&reference, deleted)?;
            let ((_, first), (_, last)) = parse_region(&changed).ok()?;
            Some(format!("{first}:{last}"))
        })
        .collect::<Vec<_>>()
        .join(" ");
    (!shifted.is_empty()).then_some(shifted)
}

fn shifted_formula(formula: &str, deleted: &BTreeSet<u32>) -> String {
    let bytes = formula.as_bytes();
    let mut output = String::with_capacity(formula.len());
    let mut at = 0usize;
    let mut quoted = false;
    while at < bytes.len() {
        if bytes[at] == b'"' {
            quoted = !quoted;
            output.push('"');
            at += 1;
            continue;
        }
        if quoted {
            output.push(bytes[at] as char);
            at += 1;
            continue;
        }
        let start = at;
        let absolute_column = bytes.get(at) == Some(&b'$');
        if absolute_column {
            at += 1;
        }
        let letters_start = at;
        while bytes.get(at).is_some_and(u8::is_ascii_alphabetic) {
            at += 1;
        }
        let letters_end = at;
        let absolute_row = bytes.get(at) == Some(&b'$');
        if absolute_row {
            at += 1;
        }
        let digits_start = at;
        while bytes.get(at).is_some_and(u8::is_ascii_digit) {
            at += 1;
        }
        let prior_is_name =
            start > 0 && (bytes[start - 1].is_ascii_alphanumeric() || bytes[start - 1] == b'_');
        let next_is_name =
            bytes.get(at).is_some_and(|one| one.is_ascii_alphanumeric() || *one == b'_');
        let looks_like_cell = letters_end > letters_start
            && digits_start < at
            && !prior_is_name
            && !next_is_name
            && bytes.get(at) != Some(&b'(');
        if looks_like_cell {
            let token = &formula[start..at];
            if let Ok((row, column)) = parse_address(token) {
                match shifted_column(column, deleted) {
                    Some(column) => {
                        if absolute_column {
                            output.push('$');
                        }
                        output.push_str(&column_letters(column));
                        if absolute_row {
                            output.push('$');
                        }
                        output.push_str(&row.to_string());
                    }
                    None => output.push_str("#REF!"),
                }
                continue;
            }
        }
        output.push_str(&formula[start..at.max(start + 1)]);
        if at == start {
            at += 1;
        }
    }
    output
}

/// Apply worksheet-wide structural changes before the ordinary cell plan.
/// This is one linear pass over the already-inflated worksheet part.
fn rewrite_worksheet_structure(
    xml: &[u8],
    columns: &[u32],
    auto_filter: Option<&str>,
) -> Result<Vec<u8>, ConvertError> {
    let deleted = deleted_columns(columns)?;
    if let Some(reference) = auto_filter
        && !reference.is_empty()
    {
        parse_region(reference)?;
    }
    if deleted.is_empty() && auto_filter.is_none() {
        return Ok(xml.to_vec());
    }

    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len()));
    let mut depth = 0usize;
    let mut filter_written = false;
    let mut in_formula = false;
    let filter_rank = worksheet_rank(b"autoFilter");

    loop {
        let event = reader.read_event().map_err(xml_error)?.into_owned();
        let opening = match &event {
            Event::Eof => break,
            Event::Start(start) => Some((start.clone(), true)),
            Event::Empty(start) => Some((start.clone(), false)),
            _ => None,
        };
        if let Some((start, is_start)) = opening {
            let level = depth;
            if is_start {
                depth += 1;
            }
            let name = start.name().as_ref().to_vec();
            if level == 1
                && !filter_written
                && auto_filter.is_some()
                && name.as_slice() != b"autoFilter"
                && worksheet_rank(&name) > filter_rank
            {
                if let Some(reference) = auto_filter.filter(|one| !one.is_empty()) {
                    write_raw(
                        &mut writer,
                        &format!("<autoFilter ref=\"{}\"/>", xml_text(reference)),
                    );
                }
                filter_written = true;
            }

            if name.as_slice() == b"autoFilter" && level == 1 && auto_filter.is_some() {
                if let Some(reference) = auto_filter.filter(|one| !one.is_empty()) {
                    write_raw(
                        &mut writer,
                        &format!("<autoFilter ref=\"{}\"/>", xml_text(reference)),
                    );
                }
                filter_written = true;
                if is_start {
                    crate::spreadsheet::skip_element(&mut reader)?;
                    depth -= 1;
                }
                continue;
            }

            if name.as_slice() == b"c" {
                let position = attribute(&start, b"r")
                    .and_then(|value| String::from_utf8(value).ok())
                    .and_then(|text| parse_address(&text).ok());
                if let Some((row, column)) = position {
                    let Some(column) = shifted_column(column, &deleted) else {
                        if is_start {
                            crate::spreadsheet::skip_element(&mut reader)?;
                            depth -= 1;
                        }
                        continue;
                    };
                    let address = format!("{}{}", column_letters(column), row);
                    writer.write_event(if is_start {
                        Event::Start(with_attribute(&start, "r", Some(&address)))
                    } else {
                        Event::Empty(with_attribute(&start, "r", Some(&address)))
                    })?;
                    continue;
                }
            }

            if name.as_slice() == b"f" && is_start {
                in_formula = true;
            }

            if name.as_slice() == b"col" {
                if let (Some(first), Some(last)) =
                    (numeric_attribute(&start, b"min"), numeric_attribute(&start, b"max"))
                {
                    let mut segment_start = first;
                    for removed in
                        deleted.range(first..=last).copied().chain(std::iter::once(last + 1))
                    {
                        if segment_start < removed {
                            let shifted_first =
                                shifted_column(segment_start, &deleted).unwrap_or(1);
                            let shifted_last =
                                shifted_column(removed - 1, &deleted).unwrap_or(shifted_first);
                            let changed =
                                with_attribute(&start, "min", Some(&shifted_first.to_string()));
                            let changed =
                                with_attribute(&changed, "max", Some(&shifted_last.to_string()));
                            writer.write_event(Event::Empty(changed))?;
                        }
                        segment_start = removed.saturating_add(1);
                    }
                    if is_start {
                        crate::spreadsheet::skip_element(&mut reader)?;
                        depth -= 1;
                    }
                    continue;
                }
            }

            let range_attribute = match name.as_slice() {
                b"dimension" | b"mergeCell" | b"autoFilter" | b"hyperlink" => Some("ref"),
                b"conditionalFormatting" | b"dataValidation" | b"ignoredError" => Some("sqref"),
                _ => None,
            };
            if let Some(attribute_name) = range_attribute {
                let original = attribute(&start, attribute_name.as_bytes())
                    .and_then(|value| String::from_utf8(value).ok());
                if let Some(original) = original {
                    let shifted = if attribute_name == "sqref" {
                        shifted_sqref(&original, &deleted)
                    } else {
                        shifted_region(&original, &deleted)
                    };
                    let Some(shifted) = shifted else {
                        if is_start {
                            crate::spreadsheet::skip_element(&mut reader)?;
                            depth -= 1;
                        }
                        continue;
                    };
                    writer.write_event(if is_start {
                        Event::Start(with_attribute(&start, attribute_name, Some(&shifted)))
                    } else {
                        Event::Empty(with_attribute(&start, attribute_name, Some(&shifted)))
                    })?;
                    continue;
                }
            }

            if name.as_slice() == b"row" {
                let spans = attribute(&start, b"spans")
                    .and_then(|value| String::from_utf8(value).ok())
                    .and_then(|value| shifted_column_spans(&value, &deleted));
                if attribute(&start, b"spans").is_some() {
                    writer.write_event(if is_start {
                        Event::Start(with_attribute(&start, "spans", spans.as_deref()))
                    } else {
                        Event::Empty(with_attribute(&start, "spans", spans.as_deref()))
                    })?;
                    continue;
                }
            }
            writer.write_event(event)?;
            continue;
        }

        if let Event::End(end) = &event {
            depth = depth.saturating_sub(1);
            if end.name().as_ref() == b"f" {
                in_formula = false;
            }
            if end.name().as_ref() == b"worksheet" && !filter_written && auto_filter.is_some() {
                if let Some(reference) = auto_filter.filter(|one| !one.is_empty()) {
                    write_raw(
                        &mut writer,
                        &format!("<autoFilter ref=\"{}\"/>", xml_text(reference)),
                    );
                }
                filter_written = true;
            }
        }
        if let Event::Text(text) = &event
            && in_formula
        {
            let encoded = String::from_utf8_lossy(text.as_ref());
            let decoded = quick_xml::escape::unescape(&encoded)
                .map_err(|_| ConvertError::malformed("worksheet formula text is not readable"))?;
            let shifted = shifted_formula(&decoded, &deleted);
            writer.write_event(Event::Text(BytesText::new(&shifted)))?;
            continue;
        }
        writer.write_event(event)?;
    }
    Ok(writer.into_inner())
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Pending {
    SheetPr,
    SheetViews,
    SheetFormatPr,
    Cols,
    MergeCells,
    ConditionalFormatting,
    DataValidations,
    TableParts,
    Drawing,
    LegacyDrawing,
    ExtLst,
}

impl Pending {
    fn element(self) -> &'static [u8] {
        match self {
            Pending::SheetPr => b"sheetPr",
            Pending::SheetViews => b"sheetViews",
            Pending::SheetFormatPr => b"sheetFormatPr",
            Pending::Cols => b"cols",
            Pending::MergeCells => b"mergeCells",
            Pending::ConditionalFormatting => b"conditionalFormatting",
            Pending::DataValidations => b"dataValidations",
            Pending::TableParts => b"tableParts",
            Pending::Drawing => b"drawing",
            Pending::LegacyDrawing => b"legacyDrawing",
            Pending::ExtLst => b"extLst",
        }
    }
}

fn freeze_pane_xml(freeze: XlsxFreeze) -> String {
    if freeze.rows == 0 && freeze.columns == 0 {
        return String::new();
    }
    let active = match (freeze.columns > 0, freeze.rows > 0) {
        (true, true) => "bottomRight",
        (true, false) => "topRight",
        _ => "bottomLeft",
    };
    let mut pane = String::from("<pane");
    if freeze.columns > 0 {
        pane.push_str(&format!(" xSplit=\"{}\"", freeze.columns));
    }
    if freeze.rows > 0 {
        pane.push_str(&format!(" ySplit=\"{}\"", freeze.rows));
    }
    pane.push_str(&format!(
        " topLeftCell=\"{}{}\" activePane=\"{active}\" state=\"frozen\"/>",
        column_letters(freeze.columns + 1),
        freeze.rows + 1
    ));
    pane
}

fn write_raw(writer: &mut Writer<Vec<u8>>, xml: &str) {
    writer.get_mut().extend_from_slice(xml.as_bytes());
}

/// The `sqref` written the one way the plan compares two of them.
fn sqref_text(sqref: &str) -> String {
    sqref
        .split_whitespace()
        .filter_map(|one| parse_region(one).ok())
        .map(|(start, end)| region_text(start, end))
        .collect::<Vec<_>>()
        .join(" ")
}

/// One `dataValidation` element, exactly as OOXML wants its attribute order.
fn validation_xml(rule: &XlsxValidation) -> String {
    let mut tag = String::with_capacity(
        100 + rule.kind.len()
            + rule.operator.len()
            + rule.sqref.len()
            + rule.formula1.len()
            + rule.formula2.len()
            + rule.prompt.len()
            + rule.prompt_title.len()
            + rule.error.len()
            + rule.error_title.len(),
    );
    tag.push_str("<dataValidation type=\"");
    write_escaped(&mut tag, &rule.kind);
    tag.push('"');
    if !rule.operator.is_empty() && rule.operator != "between" {
        tag.push_str(" operator=\"");
        write_escaped(&mut tag, &rule.operator);
        tag.push('"');
    } else if rule.operator == "between" {
        tag.push_str(" operator=\"between\"");
    }
    if rule.allow_blank {
        tag.push_str(" allowBlank=\"1\"");
    }
    if rule.kind == "list" && !rule.in_cell_dropdown {
        tag.push_str(" showDropDown=\"1\"");
    }
    if !rule.prompt.is_empty() || !rule.prompt_title.is_empty() {
        tag.push_str(" showInputMessage=\"1\"");
        if !rule.prompt_title.is_empty() {
            tag.push_str(" promptTitle=\"");
            write_escaped(&mut tag, &rule.prompt_title);
            tag.push('"');
        }
        tag.push_str(" prompt=\"");
        write_escaped(&mut tag, &rule.prompt);
        tag.push('"');
    }
    if !rule.error.is_empty() || !rule.error_title.is_empty() {
        tag.push_str(" showErrorMessage=\"1\"");
        if !rule.error_style.is_empty() && rule.error_style != "stop" {
            tag.push_str(&format!(" errorStyle=\"{}\"", xml_text(&rule.error_style)));
        }
        if !rule.error_title.is_empty() {
            tag.push_str(" errorTitle=\"");
            write_escaped(&mut tag, &rule.error_title);
            tag.push('"');
        }
        tag.push_str(" error=\"");
        write_escaped(&mut tag, &rule.error);
        tag.push('"');
    }
    tag.push_str(" sqref=\"");
    write_escaped(&mut tag, &rule.sqref);
    tag.push_str("\">");
    if !rule.formula1.is_empty() {
        tag.push_str("<formula1>");
        write_escaped(&mut tag, &rule.formula1);
        tag.push_str("</formula1>");
    }
    if !rule.formula2.is_empty() {
        tag.push_str("<formula2>");
        write_escaped(&mut tag, &rule.formula2);
        tag.push_str("</formula2>");
    }
    tag.push_str("</dataValidation>");
    tag
}

fn write_escaped(out: &mut String, value: &str) {
    let mut rest = value;
    while let Some(index) = rest.find(['&', '<', '>', '"', '\'']) {
        out.push_str(&rest[..index]);
        out.push_str(match rest.as_bytes()[index] {
            b'&' => "&amp;",
            b'<' => "&lt;",
            b'>' => "&gt;",
            b'"' => "&quot;",
            b'\'' => "&apos;",
            _ => unreachable!(),
        });
        rest = &rest[index + 1..];
    }
    out.push_str(rest);
}

fn cfvo_xml(cfvos: &[XlsxCfvo]) -> String {
    cfvos
        .iter()
        .map(|one| {
            if one.value.is_empty() {
                format!("<cfvo type=\"{}\"/>", xml_text(&one.kind))
            } else {
                format!("<cfvo type=\"{}\" val=\"{}\"/>", xml_text(&one.kind), xml_text(&one.value))
            }
        })
        .collect()
}

fn cf_colors_xml(colors: &[String]) -> String {
    colors.iter().map(|one| format!("<color rgb=\"{}\"/>", xml_text(one))).collect()
}

/// One `cfRule`, with its differential format already interned.
///
/// Everything the rule needs is stated here rather than left to Excel's
/// defaults, because a rule Excel cannot parse silently disappears from the
/// sheet instead of failing the open.
fn conditional_rule_xml(
    rule: &XlsxConditionalFormat,
    dxf_id: Option<u32>,
    priority: u32,
) -> String {
    let mut tag = format!("<cfRule type=\"{}\"", xml_text(&rule.kind));
    if let Some(id) = dxf_id {
        tag.push_str(&format!(" dxfId=\"{id}\""));
    }
    tag.push_str(&format!(" priority=\"{priority}\""));
    match rule.kind.as_str() {
        "cellIs" => tag.push_str(&format!(" operator=\"{}\"", xml_text(&rule.operator))),
        "containsText" | "notContainsText" | "beginsWith" | "endsWith" => {
            tag.push_str(&format!(
                " operator=\"{}\" text=\"{}\"",
                xml_text(&rule.kind),
                xml_text(&rule.text)
            ));
        }
        "top10" => {
            if rule.bottom {
                tag.push_str(" bottom=\"1\"");
            }
            if rule.percent {
                tag.push_str(" percent=\"1\"");
            }
            tag.push_str(&format!(" rank=\"{}\"", rule.rank.max(1)));
        }
        "aboveAverage" => {
            if !rule.above_average {
                tag.push_str(" aboveAverage=\"0\"");
            }
        }
        "timePeriod" => {
            tag.push_str(&format!(" timePeriod=\"{}\"", xml_text(&rule.time_period)));
        }
        _ => {}
    }
    let body: String = match rule.kind.as_str() {
        "colorScale" => format!(
            "<colorScale>{}{}</colorScale>",
            cfvo_xml(&rule.cfvos),
            cf_colors_xml(&rule.colors)
        ),
        "dataBar" => format!(
            "<dataBar showValue=\"{}\">{}{}</dataBar>",
            u8::from(rule.show_value),
            cfvo_xml(&rule.cfvos),
            cf_colors_xml(&rule.colors)
        ),
        "iconSet" => format!(
            "<iconSet iconSet=\"{}\" showValue=\"{}\" reverse=\"{}\">{}</iconSet>",
            xml_text(&rule.icon_set),
            u8::from(rule.show_value),
            u8::from(rule.reverse),
            cfvo_xml(&rule.cfvos)
        ),
        _ => rule
            .formulas
            .iter()
            .map(|one| format!("<formula>{}</formula>", xml_text(one)))
            .collect(),
    };
    if body.is_empty() {
        tag.push_str("/>");
        return tag;
    }
    tag.push('>');
    tag.push_str(&body);
    tag.push_str("</cfRule>");
    tag
}

fn column_xml(column: u32, width: f64) -> String {
    format!("<col min=\"{column}\" max=\"{column}\" width=\"{width}\" customWidth=\"1\"/>")
}

fn emit_pending(writer: &mut Writer<Vec<u8>>, pending: Pending, sheet: &PreparedSheet) {
    match pending {
        Pending::SheetPr => {
            let color = sheet.properties.tab_color.clone().unwrap_or_default();
            write_raw(
                writer,
                &format!("<sheetPr><tabColor rgb=\"{}\"/></sheetPr>", xml_text(&color)),
            );
        }
        Pending::SheetViews => {
            let grid = match sheet.properties.show_grid_lines {
                Some(false) => " showGridLines=\"0\"",
                _ => "",
            };
            let pane = sheet.freeze.map(freeze_pane_xml).unwrap_or_default();
            write_raw(
                writer,
                &format!(
                    "<sheetViews><sheetView{grid} workbookViewId=\"0\">{pane}</sheetView></sheetViews>"
                ),
            );
        }
        Pending::SheetFormatPr => {
            let mut tag = String::from("<sheetFormatPr");
            if let Some(width) = sheet.properties.default_column_width {
                tag.push_str(&format!(" defaultColWidth=\"{width}\""));
            }
            let height = sheet.properties.default_row_height.unwrap_or(15.0);
            tag.push_str(&format!(" defaultRowHeight=\"{height}\"/>"));
            write_raw(writer, &tag);
        }
        Pending::Cols => {
            if sheet.widths.is_empty() {
                return;
            }
            let mut block = String::from("<cols>");
            for (column, width) in &sheet.widths {
                block.push_str(&column_xml(*column, *width));
            }
            block.push_str("</cols>");
            write_raw(writer, &block);
        }
        Pending::MergeCells => {
            if sheet.merges.is_empty() {
                return;
            }
            let mut block = format!("<mergeCells count=\"{}\">", sheet.merges.len());
            for reference in &sheet.merges {
                block.push_str(&format!("<mergeCell ref=\"{}\"/>", xml_text(reference)));
            }
            block.push_str("</mergeCells>");
            write_raw(writer, &block);
        }
        Pending::ConditionalFormatting => {
            for block in &sheet.conditional_formats {
                write_raw(writer, block);
            }
        }
        Pending::DataValidations => {
            if sheet.validations.is_empty() {
                return;
            }
            let count = sheet.kept_validations + sheet.validations.len();
            write_raw(writer, &format!("<dataValidations count=\"{count}\">"));
            for rule in &sheet.validations {
                write_raw(writer, rule);
            }
            write_raw(writer, "</dataValidations>");
        }
        Pending::TableParts => {
            if sheet.table_part_count == 0 {
                return;
            }
            write_raw(writer, &format!("<tableParts count=\"{}\">", sheet.table_part_count));
            for rid in &sheet.added_table_rids {
                write_raw(writer, &format!("<tablePart r:id=\"{}\"/>", xml_text(rid)));
            }
            write_raw(writer, "</tableParts>");
        }
        Pending::Drawing => {
            if let Some(rid) = &sheet.drawing_rid {
                write_raw(writer, &format!("<drawing r:id=\"{}\"/>", xml_text(rid)));
            }
        }
        Pending::LegacyDrawing => {
            if let Some(rid) = &sheet.legacy_rid {
                write_raw(writer, &format!("<legacyDrawing r:id=\"{}\"/>", xml_text(rid)));
            }
        }
        Pending::ExtLst => {
            if sheet.sparkline_extension.is_empty() {
                return;
            }
            write_raw(writer, &format!("<extLst>{}</extLst>", sheet.sparkline_extension));
        }
    }
}

/// Write every block the worksheet does not already carry that must come before
/// `limit` in schema order.
fn flush_pending(
    writer: &mut Writer<Vec<u8>>,
    pending: &mut Vec<Pending>,
    limit: usize,
    sheet: &PreparedSheet,
) {
    let mut remaining = Vec::with_capacity(pending.len());
    for one in std::mem::take(pending) {
        if worksheet_rank(one.element()) < limit {
            emit_pending(writer, one, sheet);
        } else {
            remaining.push(one);
        }
    }
    *pending = remaining;
}

fn with_attribute(start: &BytesStart<'_>, name: &str, value: Option<&str>) -> BytesStart<'static> {
    let mut replacement =
        BytesStart::new(String::from_utf8_lossy(start.name().as_ref()).into_owned());
    for attr in start.attributes().flatten() {
        if attr.key.as_ref() != name.as_bytes() {
            replacement.push_attribute(attr);
        }
    }
    if let Some(value) = value {
        replacement.push_attribute((name, value));
    }
    replacement
}

fn new_cell_start(cell: &PreparedCell, inherited: u32) -> BytesStart<'static> {
    let mut start = BytesStart::new("c");
    start.push_attribute(("r", cell.address.as_str()));
    let style = cell.style.unwrap_or(inherited);
    if style != 0 {
        start.push_attribute(("s", style.to_string().as_str()));
    }
    start
}

fn write_new_cell(
    writer: &mut Writer<Vec<u8>>,
    cell: &PreparedCell,
    inherited: u32,
) -> Result<(), ConvertError> {
    let start = new_cell_start(cell, inherited);
    match &cell.write {
        Some(edit) => write_cell(writer, &start, &cell.address, edit)?,
        None => writer.write_event(Event::Empty(start))?,
    }
    Ok(())
}

fn row_start(
    row: u32,
    height: Option<f64>,
    original: Option<&BytesStart<'_>>,
) -> BytesStart<'static> {
    let mut start = BytesStart::new("row");
    match original {
        Some(original) => {
            for attr in original.attributes().flatten() {
                let key = attr.key.as_ref();
                if height.is_some() && (key == b"ht" || key == b"customHeight") {
                    continue;
                }
                start.push_attribute(attr);
            }
        }
        None => start.push_attribute(("r", row.to_string().as_str())),
    }
    if let Some(height) = height {
        start.push_attribute(("ht", height.to_string().as_str()));
        start.push_attribute(("customHeight", "1"));
    }
    start
}

/// Rewrite one worksheet, applying every part of the plan in one streaming pass.
fn rewrite_worksheet(
    xml: &[u8],
    sheet: &PreparedSheet,
    scan: &WorksheetScan,
) -> Result<Vec<u8>, ConvertError> {
    let mut pending: Vec<Pending> = Vec::new();
    if sheet.properties.tab_color.is_some() {
        pending.push(Pending::SheetPr);
    }
    if sheet.freeze.is_some() || sheet.properties.show_grid_lines.is_some() {
        pending.push(Pending::SheetViews);
    }
    if sheet.properties.default_row_height.is_some()
        || sheet.properties.default_column_width.is_some()
    {
        pending.push(Pending::SheetFormatPr);
    }
    if !sheet.widths.is_empty() {
        pending.push(Pending::Cols);
    }
    if !sheet.has_merges_element && !sheet.merges.is_empty() {
        pending.push(Pending::MergeCells);
    }
    // A conditional formatting block is not a container, so new blocks are
    // always appended after whatever the sheet already holds rather than
    // rewriting one element.
    if !sheet.conditional_formats.is_empty() {
        pending.push(Pending::ConditionalFormatting);
    }
    if !sheet.has_validations_element && !sheet.validations.is_empty() {
        pending.push(Pending::DataValidations);
    }
    if !sheet.has_table_parts_element && !sheet.added_table_rids.is_empty() {
        pending.push(Pending::TableParts);
    }
    if sheet.drawing_rid.is_some() && !scan.has_drawing_element {
        pending.push(Pending::Drawing);
    }
    if sheet.legacy_rid.is_some() && !scan.has_legacy_drawing_element {
        pending.push(Pending::LegacyDrawing);
    }
    if !sheet.sparkline_extension.is_empty() && !scan.has_ext_lst {
        pending.push(Pending::ExtLst);
    }

    let mut reader = Reader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len() + sheet.rows.len() * 128));

    let mut depth = 0usize;
    let mut in_sheet_data = false;
    let mut in_cols = false;
    let mut in_sheet_views = false;
    let mut view_written = false;
    let mut in_sheet_pr = false;
    let mut in_validations = false;
    let mut in_table_parts = false;
    let mut in_ext_lst = false;
    let mut current_row: Option<u32> = None;
    let mut row_has_plan = false;
    let mut written_widths: BTreeSet<u32> = BTreeSet::new();
    let mut cursor = 0usize;
    let mut cell_cursor = 0usize;

    // Rows the worksheet does not hold yet, written whole before the row that
    // would otherwise come next.
    macro_rules! write_rows_before {
        ($before:expr) => {{
            let before: Option<u32> = $before;
            while cursor < sheet.rows.len() && before.is_none_or(|row| sheet.rows[cursor].row < row)
            {
                let plan = &sheet.rows[cursor];
                let start = row_start(plan.row, plan.height, None);
                if plan.cells.is_empty() {
                    writer.write_event(Event::Empty(start))?;
                } else {
                    writer.write_event(Event::Start(start))?;
                    for cell in &plan.cells {
                        write_new_cell(&mut writer, cell, scan.base_style(plan.row, cell.column))?;
                    }
                    writer.write_event(Event::End(BytesEnd::new("row")))?;
                }
                cursor += 1;
            }
        }};
    }

    macro_rules! write_cells_before {
        ($column:expr) => {{
            let plan = &sheet.rows[cursor];
            let before: Option<u32> = $column;
            while cell_cursor < plan.cells.len()
                && before.is_none_or(|column| plan.cells[cell_cursor].column < column)
            {
                let cell = &plan.cells[cell_cursor];
                write_new_cell(&mut writer, cell, scan.base_style(plan.row, cell.column))?;
                cell_cursor += 1;
            }
        }};
    }

    loop {
        let event = reader.read_event().map_err(xml_error)?.into_owned();
        let opening = match &event {
            Event::Eof => break,
            Event::Start(start) => Some((start.clone(), true)),
            Event::Empty(start) => Some((start.clone(), false)),
            _ => None,
        };

        if let Some((start, is_start)) = opening {
            let level = depth;
            if is_start {
                depth += 1;
            }
            let name = start.name().as_ref().to_vec();
            if level == 1 {
                flush_pending(&mut writer, &mut pending, worksheet_rank(&name), sheet);
                // Every pending block but conditional formatting replaces the
                // element it names; that one is appended after the sheet's own.
                pending.retain(|one| {
                    one.element() != name.as_slice() || *one == Pending::ConditionalFormatting
                });
            }
            match name.as_slice() {
                // ── the sheet's own facts ───────────────────────────────────
                b"dimension" if level == 1 => match &sheet.dimension {
                    Some(reference) => {
                        let mut replacement = BytesStart::new("dimension");
                        replacement.push_attribute(("ref", reference.as_str()));
                        writer.write_event(Event::Empty(replacement))?;
                        if is_start {
                            crate::spreadsheet::skip_element(&mut reader)?;
                            depth -= 1;
                        }
                    }
                    None => writer.write_event(event)?,
                },
                b"sheetPr" if level == 1 && sheet.properties.tab_color.is_some() => {
                    let color = sheet.properties.tab_color.clone().unwrap_or_default();
                    writer.write_event(Event::Start(start.clone()))?;
                    write_raw(&mut writer, &format!("<tabColor rgb=\"{}\"/>", xml_text(&color)));
                    if is_start {
                        in_sheet_pr = true;
                    } else {
                        writer.write_event(Event::End(BytesEnd::new("sheetPr")))?;
                    }
                }
                b"tabColor" if in_sheet_pr => {
                    if is_start {
                        crate::spreadsheet::skip_element(&mut reader)?;
                        depth -= 1;
                    }
                }
                b"sheetViews"
                    if level == 1
                        && (sheet.freeze.is_some()
                            || sheet.properties.show_grid_lines.is_some()) =>
                {
                    if is_start {
                        in_sheet_views = true;
                        view_written = false;
                        writer.write_event(Event::Start(start.clone()))?;
                    } else {
                        emit_pending(&mut writer, Pending::SheetViews, sheet);
                    }
                }
                b"sheetView" if in_sheet_views && !view_written => {
                    view_written = true;
                    let grid =
                        sheet.properties.show_grid_lines.map(|on| if on { "1" } else { "0" });
                    let replacement = match grid {
                        Some(value) => with_attribute(&start, "showGridLines", Some(value)),
                        None => start.clone(),
                    };
                    let pane = sheet.freeze.map(freeze_pane_xml).unwrap_or_default();
                    if is_start || !pane.is_empty() {
                        writer.write_event(Event::Start(replacement))?;
                        write_raw(&mut writer, &pane);
                        if !is_start {
                            writer.write_event(Event::End(BytesEnd::new("sheetView")))?;
                        }
                    } else {
                        writer.write_event(Event::Empty(replacement))?;
                    }
                }
                b"pane" if in_sheet_views && sheet.freeze.is_some() => {
                    if is_start {
                        crate::spreadsheet::skip_element(&mut reader)?;
                        depth -= 1;
                    }
                }
                b"sheetFormatPr"
                    if level == 1
                        && (sheet.properties.default_row_height.is_some()
                            || sheet.properties.default_column_width.is_some()) =>
                {
                    let mut replacement = start.clone();
                    if let Some(height) = sheet.properties.default_row_height {
                        replacement = with_attribute(
                            &replacement,
                            "defaultRowHeight",
                            Some(&height.to_string()),
                        );
                        replacement = with_attribute(&replacement, "customHeight", Some("1"));
                    }
                    if let Some(width) = sheet.properties.default_column_width {
                        replacement = with_attribute(
                            &replacement,
                            "defaultColWidth",
                            Some(&width.to_string()),
                        );
                    }
                    writer.write_event(Event::Empty(replacement))?;
                    if is_start {
                        crate::spreadsheet::skip_element(&mut reader)?;
                        depth -= 1;
                    }
                }

                // ── column widths ───────────────────────────────────────────
                b"cols" if level == 1 => {
                    if is_start {
                        in_cols = true;
                        writer.write_event(Event::Start(start.clone()))?;
                    } else if sheet.widths.is_empty() {
                        writer.write_event(event)?;
                    } else {
                        writer.write_event(Event::Start(BytesStart::new("cols")))?;
                        for (column, width) in &sheet.widths {
                            write_raw(&mut writer, &column_xml(*column, *width));
                            written_widths.insert(*column);
                        }
                        writer.write_event(Event::End(BytesEnd::new("cols")))?;
                    }
                }
                b"col" if in_cols => {
                    let single = match (
                        numeric_attribute(&start, b"min"),
                        numeric_attribute(&start, b"max"),
                    ) {
                        (Some(min), Some(max)) if min == max => Some(min),
                        _ => None,
                    };
                    match single.and_then(|column| sheet.widths.get(&column).map(|w| (column, *w)))
                    {
                        Some((column, width)) => {
                            let mut replacement =
                                with_attribute(&start, "width", Some(&width.to_string()));
                            replacement = with_attribute(&replacement, "customWidth", Some("1"));
                            writer.write_event(Event::Empty(replacement))?;
                            written_widths.insert(column);
                            if is_start {
                                crate::spreadsheet::skip_element(&mut reader)?;
                                depth -= 1;
                            }
                        }
                        None => writer.write_event(event)?,
                    }
                }

                // ── cells ───────────────────────────────────────────────────
                b"sheetData" if level == 1 => {
                    if is_start {
                        in_sheet_data = true;
                        writer.write_event(Event::Start(start.clone()))?;
                    } else {
                        writer.write_event(Event::Start(BytesStart::new("sheetData")))?;
                        write_rows_before!(None);
                        writer.write_event(Event::End(BytesEnd::new("sheetData")))?;
                    }
                }
                b"row" if in_sheet_data => {
                    let row = numeric_attribute(&start, b"r").unwrap_or(0);
                    write_rows_before!(Some(row));
                    let has_plan = cursor < sheet.rows.len() && sheet.rows[cursor].row == row;
                    let height = if has_plan { sheet.rows[cursor].height } else { None };
                    let replacement = row_start(row, height, Some(&start));
                    cell_cursor = 0;
                    if is_start {
                        writer.write_event(Event::Start(replacement))?;
                        current_row = Some(row);
                        row_has_plan = has_plan;
                    } else if has_plan && !sheet.rows[cursor].cells.is_empty() {
                        writer.write_event(Event::Start(replacement))?;
                        write_cells_before!(None);
                        writer.write_event(Event::End(BytesEnd::new("row")))?;
                        cursor += 1;
                    } else {
                        writer.write_event(Event::Empty(replacement))?;
                        if has_plan {
                            cursor += 1;
                        }
                    }
                }
                b"c" if in_sheet_data && current_row.is_some() => {
                    let position = attribute(&start, b"r")
                        .and_then(|value| String::from_utf8(value).ok())
                        .and_then(|text| parse_address(&text).ok());
                    let Some((row, column)) = position else {
                        writer.write_event(event)?;
                        continue;
                    };
                    if row_has_plan {
                        write_cells_before!(Some(column));
                    }
                    let matched = row_has_plan
                        && cell_cursor < sheet.rows[cursor].cells.len()
                        && sheet.rows[cursor].cells[cell_cursor].column == column;
                    if !matched {
                        writer.write_event(event)?;
                        continue;
                    }
                    let cell = &sheet.rows[cursor].cells[cell_cursor];
                    let styled = match cell.style {
                        Some(0) => with_attribute(&start, "s", None),
                        Some(style) => with_attribute(&start, "s", Some(&style.to_string())),
                        None => start.clone(),
                    };
                    match &cell.write {
                        Some(edit) => {
                            write_cell(&mut writer, &styled, &cell.address, edit)?;
                            if is_start {
                                crate::spreadsheet::skip_element(&mut reader)?;
                                depth -= 1;
                            }
                        }
                        None if is_start => writer.write_event(Event::Start(styled))?,
                        None => writer.write_event(Event::Empty(styled))?,
                    }
                    cell_cursor += 1;
                    let _ = row;
                }

                // ── merges are rebuilt whole ────────────────────────────────
                b"mergeCells" if level == 1 => {
                    emit_pending(&mut writer, Pending::MergeCells, sheet);
                    if is_start {
                        crate::spreadsheet::skip_element(&mut reader)?;
                        depth -= 1;
                    }
                }

                // ── conditional formatting the plan retires ─────────────────
                b"conditionalFormatting"
                    if level == 1
                        && (sheet.clear_all_conditional_formats
                            || attribute(&start, b"sqref")
                                .and_then(|value| String::from_utf8(value).ok())
                                .is_some_and(|sqref| {
                                    sheet.retired_conditional_formats.contains(&sqref_text(&sqref))
                                })) =>
                {
                    if is_start {
                        crate::spreadsheet::skip_element(&mut reader)?;
                        depth -= 1;
                    }
                }

                // ── validations: the survivors, then the plan's ─────────────
                b"dataValidations" if level == 1 && !sheet.validations.is_empty() => {
                    let count = sheet.kept_validations + sheet.validations.len();
                    write_raw(&mut writer, &format!("<dataValidations count=\"{count}\">"));
                    if is_start {
                        in_validations = true;
                    } else {
                        for rule in &sheet.validations {
                            write_raw(&mut writer, rule);
                        }
                        write_raw(&mut writer, "</dataValidations>");
                    }
                }
                b"dataValidation" if in_validations => {
                    let retired = attribute(&start, b"sqref")
                        .and_then(|value| String::from_utf8(value).ok())
                        .is_some_and(|sqref| {
                            sheet.retired_validations.contains(&sqref_text(&sqref))
                        });
                    if retired {
                        if is_start {
                            crate::spreadsheet::skip_element(&mut reader)?;
                            depth -= 1;
                        }
                    } else {
                        writer.write_event(event)?;
                    }
                }

                // ── table parts: the survivors, then the plan's ─────────────
                b"tableParts"
                    if level == 1
                        && !(sheet.added_table_rids.is_empty()
                            && sheet.removed_table_rids.is_empty()) =>
                {
                    if sheet.table_part_count == 0 {
                        if is_start {
                            crate::spreadsheet::skip_element(&mut reader)?;
                            depth -= 1;
                        }
                        continue;
                    }
                    write_raw(
                        &mut writer,
                        &format!("<tableParts count=\"{}\">", sheet.table_part_count),
                    );
                    if is_start {
                        in_table_parts = true;
                    } else {
                        for rid in &sheet.added_table_rids {
                            write_raw(
                                &mut writer,
                                &format!("<tablePart r:id=\"{}\"/>", xml_text(rid)),
                            );
                        }
                        write_raw(&mut writer, "</tableParts>");
                    }
                }
                b"tablePart" if in_table_parts => {
                    let removed = attribute(&start, b"r:id")
                        .and_then(|value| String::from_utf8(value).ok())
                        .is_some_and(|rid| sheet.removed_table_rids.contains(&rid));
                    if removed {
                        if is_start {
                            crate::spreadsheet::skip_element(&mut reader)?;
                            depth -= 1;
                        }
                    } else {
                        writer.write_event(event)?;
                    }
                }

                // ── sparklines: the plan's groups are the sheet's groups ────
                b"extLst" if level == 1 && sheet.replace_sparklines => {
                    write_raw(&mut writer, "<extLst>");
                    write_raw(&mut writer, &sheet.sparkline_extension);
                    if is_start {
                        in_ext_lst = true;
                    } else {
                        write_raw(&mut writer, "</extLst>");
                    }
                }
                b"ext"
                    if in_ext_lst
                        && attribute(&start, b"uri")
                            .and_then(|value| String::from_utf8(value).ok())
                            .is_some_and(|uri| {
                                uri.eq_ignore_ascii_case(SPARKLINE_EXTENSION_URI)
                            }) =>
                {
                    if is_start {
                        crate::spreadsheet::skip_element(&mut reader)?;
                        depth -= 1;
                    }
                }

                _ => writer.write_event(event)?,
            }
            continue;
        }

        match event {
            Event::End(end) => {
                depth = depth.saturating_sub(1);
                match end.name().as_ref() {
                    b"sheetPr" if in_sheet_pr => {
                        in_sheet_pr = false;
                        writer.write_event(Event::End(end))?;
                    }
                    b"extLst" if in_ext_lst => {
                        in_ext_lst = false;
                        writer.write_event(Event::End(end))?;
                    }
                    b"sheetViews" if in_sheet_views => {
                        if !view_written {
                            let grid = match sheet.properties.show_grid_lines {
                                Some(false) => " showGridLines=\"0\"",
                                _ => "",
                            };
                            let pane = sheet.freeze.map(freeze_pane_xml).unwrap_or_default();
                            write_raw(
                                &mut writer,
                                &format!(
                                    "<sheetView{grid} workbookViewId=\"0\">{pane}</sheetView>"
                                ),
                            );
                        }
                        in_sheet_views = false;
                        writer.write_event(Event::End(end))?;
                    }
                    b"cols" if in_cols => {
                        for (column, width) in &sheet.widths {
                            if written_widths.insert(*column) {
                                write_raw(&mut writer, &column_xml(*column, *width));
                            }
                        }
                        in_cols = false;
                        writer.write_event(Event::End(end))?;
                    }
                    b"row" if in_sheet_data && current_row.is_some() => {
                        if row_has_plan {
                            write_cells_before!(None);
                            cursor += 1;
                        }
                        current_row = None;
                        row_has_plan = false;
                        writer.write_event(Event::End(end))?;
                    }
                    b"sheetData" if in_sheet_data => {
                        write_rows_before!(None);
                        in_sheet_data = false;
                        writer.write_event(Event::End(end))?;
                    }
                    b"dataValidations" if in_validations => {
                        for rule in &sheet.validations {
                            write_raw(&mut writer, rule);
                        }
                        in_validations = false;
                        writer.write_event(Event::End(end))?;
                    }
                    b"tableParts" if in_table_parts => {
                        for rid in &sheet.added_table_rids {
                            write_raw(
                                &mut writer,
                                &format!("<tablePart r:id=\"{}\"/>", xml_text(rid)),
                            );
                        }
                        in_table_parts = false;
                        writer.write_event(Event::End(end))?;
                    }
                    b"worksheet" => {
                        flush_pending(&mut writer, &mut pending, WORKSHEET_ORDER.len() + 1, sheet);
                        writer.write_event(Event::End(end))?;
                    }
                    _ => writer.write_event(Event::End(end))?,
                }
            }
            other => writer.write_event(other)?,
        }
    }

    if cursor != sheet.rows.len() {
        return Err(ConvertError::malformed("XLSX plan rows were not fully applied"));
    }
    Ok(writer.into_inner())
}

// ============================================================================
// THE WORKBOOK PART — the sheet list, its relationships and its content types
// ============================================================================

#[derive(Debug, Clone)]
struct SheetEntry {
    name: String,
    sheet_id: u32,
    rid: String,
    state: String,
    part: String,
}

// The relationship namespace is declared up front so a table part attached to
// a sheet this plan created has a namespace for its `r:id`.
const WORKSHEET_TEMPLATE: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/></worksheet>"#;

const WORKSHEET_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

const WORKSHEET_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";

/// Read the workbook's sheet list with each sheet's package part resolved.
fn read_sheet_list(workbook: &[u8], rels: &[u8]) -> Result<Vec<SheetEntry>, ConvertError> {
    let mut targets: BTreeMap<String, String> = BTreeMap::new();
    let mut reader = Reader::from_reader(rels);
    reader.config_mut().trim_text(false);
    loop {
        let event = reader.read_event().map_err(xml_error)?;
        let start = match &event {
            Event::Eof => break,
            Event::Start(start) | Event::Empty(start) => start,
            _ => continue,
        };
        if start.name().as_ref() != b"Relationship" {
            continue;
        }
        let id = attribute(start, b"Id").and_then(|value| String::from_utf8(value).ok());
        let target = attribute(start, b"Target").and_then(|value| String::from_utf8(value).ok());
        if let (Some(id), Some(target)) = (id, target) {
            targets.insert(id, target);
        }
    }

    let mut sheets = Vec::new();
    let mut reader = Reader::from_reader(workbook);
    reader.config_mut().trim_text(false);
    let mut in_sheets = false;
    loop {
        let event = reader.read_event().map_err(xml_error)?;
        match &event {
            Event::Eof => break,
            Event::End(end) if end.name().as_ref() == b"sheets" => in_sheets = false,
            Event::Start(start) | Event::Empty(start) => {
                if start.name().as_ref() == b"sheets" {
                    in_sheets = true;
                    continue;
                }
                if !in_sheets || start.name().as_ref() != b"sheet" {
                    continue;
                }
                let text = |name: &[u8]| {
                    attribute(start, name).and_then(|value| String::from_utf8(value).ok())
                };
                let rid = text(b"r:id").or_else(|| text(b"id")).unwrap_or_default();
                let target = targets.get(&rid).cloned().unwrap_or_default();
                let part = if target.starts_with('/') {
                    target.trim_start_matches('/').to_string()
                } else if target.starts_with("xl/") {
                    target.clone()
                } else {
                    format!("xl/{target}")
                };
                sheets.push(SheetEntry {
                    name: text(b"name").unwrap_or_default(),
                    sheet_id: text(b"sheetId").and_then(|v| v.parse().ok()).unwrap_or(0),
                    rid,
                    state: text(b"state").unwrap_or_default(),
                    part,
                });
            }
            _ => {}
        }
    }
    Ok(sheets)
}

fn sheets_block(sheets: &[SheetEntry]) -> String {
    let mut block = String::from("<sheets>");
    for sheet in sheets {
        block.push_str(&format!(
            "<sheet name=\"{}\" sheetId=\"{}\"",
            xml_text(&sheet.name),
            sheet.sheet_id
        ));
        if !sheet.state.is_empty() {
            block.push_str(&format!(" state=\"{}\"", xml_text(&sheet.state)));
        }
        block.push_str(&format!(" r:id=\"{}\"/>", xml_text(&sheet.rid)));
    }
    block.push_str("</sheets>");
    block
}

/// Replace one element and everything inside it.
fn replace_element(text: &mut String, name: &str, replacement: &str) -> Result<(), ConvertError> {
    let (start, open_end, self_closing) = find_open_tag(text, name)
        .ok_or_else(|| ConvertError::malformed(format!("XLSX part has no <{name}>")))?;
    let end = if self_closing {
        open_end
    } else {
        let close = format!("</{name}>");
        text[open_end..]
            .find(&close)
            .map(|offset| open_end + offset + close.len())
            .ok_or_else(|| ConvertError::malformed(format!("XLSX part has no </{name}>")))?
    };
    text.replace_range(start..end, replacement);
    Ok(())
}

/// Drop every `Relationship` whose id is retired and append the new ones.
fn rewrite_relationships(
    rels: &str,
    removed: &BTreeSet<String>,
    added: &[(String, String, &'static str)],
) -> Result<String, ConvertError> {
    let mut out = String::with_capacity(rels.len() + added.len() * 160);
    let mut reader = Reader::from_reader(rels.as_bytes());
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(rels.len()));
    loop {
        let event = reader.read_event().map_err(xml_error)?;
        match &event {
            Event::Eof => break,
            Event::Start(start) | Event::Empty(start)
                if start.name().as_ref() == b"Relationship" =>
            {
                let id = attribute(start, b"Id")
                    .and_then(|value| String::from_utf8(value).ok())
                    .unwrap_or_default();
                if !removed.contains(&id) {
                    writer.write_event(event.clone())?;
                }
            }
            Event::End(end) if end.name().as_ref() == b"Relationships" => {
                for (id, target, kind) in added {
                    write_raw(
                        &mut writer,
                        &format!(
                            "<Relationship Id=\"{}\" Type=\"{kind}\" Target=\"{}\"/>",
                            xml_text(id),
                            xml_text(target)
                        ),
                    );
                }
                writer.write_event(event.clone())?;
            }
            _ => writer.write_event(event.clone())?,
        }
    }
    out.push_str(
        std::str::from_utf8(&writer.into_inner())
            .map_err(|_| ConvertError::malformed("workbook relationships are not UTF-8"))?,
    );
    Ok(out)
}

/// Retire the content-type overrides of removed parts and declare the new ones.
fn rewrite_content_types(
    types: &str,
    removed: &BTreeSet<String>,
    added: &[(String, &'static str)],
    defaults: &BTreeMap<String, &'static str>,
) -> Result<String, ConvertError> {
    let mut reader = Reader::from_reader(types.as_bytes());
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(types.len()));
    let mut declared: BTreeSet<String> = BTreeSet::new();
    loop {
        let event = reader.read_event().map_err(xml_error)?;
        match &event {
            Event::Eof => break,
            Event::Start(start) | Event::Empty(start) if start.name().as_ref() == b"Default" => {
                if let Some(extension) =
                    attribute(start, b"Extension").and_then(|value| String::from_utf8(value).ok())
                {
                    declared.insert(extension.to_ascii_lowercase());
                }
                writer.write_event(event.clone())?;
            }
            Event::Start(start) | Event::Empty(start) if start.name().as_ref() == b"Override" => {
                let part = attribute(start, b"PartName")
                    .and_then(|value| String::from_utf8(value).ok())
                    .unwrap_or_default();
                if !removed.contains(part.trim_start_matches('/')) {
                    writer.write_event(event.clone())?;
                }
            }
            Event::End(end) if end.name().as_ref() == b"Types" => {
                for (extension, content_type) in defaults {
                    if declared.contains(&extension.to_ascii_lowercase()) {
                        continue;
                    }
                    write_raw(
                        &mut writer,
                        &format!(
                            "<Default Extension=\"{}\" ContentType=\"{content_type}\"/>",
                            xml_text(extension)
                        ),
                    );
                }
                for (part, content_type) in added {
                    write_raw(
                        &mut writer,
                        &format!(
                            "<Override PartName=\"/{}\" ContentType=\"{content_type}\"/>",
                            xml_text(part)
                        ),
                    );
                }
                writer.write_event(event.clone())?;
            }
            _ => writer.write_event(event.clone())?,
        }
    }
    String::from_utf8(writer.into_inner())
        .map_err(|_| ConvertError::malformed("content types are not UTF-8"))
}

// ============================================================================
// TABLES — one part each, wired to the sheet that owns their range
// ============================================================================

const TABLE_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

const TABLE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";

/// One table already attached to a sheet, as the plan needs to see it.
#[derive(Debug, Clone)]
struct TableEntry {
    name: String,
    rid: String,
    part: String,
    xml: String,
}

/// A fresh `xl/tables/tableN.xml` over one range.
fn table_part_xml(
    id: u32,
    name: &str,
    reference: &str,
    has_headers: bool,
    style: &str,
    columns: &[String],
) -> String {
    let columns_xml: String = columns
        .iter()
        .enumerate()
        .map(|(index, column)| {
            format!("<tableColumn id=\"{}\" name=\"{}\"/>", index + 1, xml_text(column))
        })
        .collect();
    let header = if has_headers { "" } else { " headerRowCount=\"0\"" };
    let style_name = if style.is_empty() { "TableStyleMedium2" } else { style };
    format!(
        concat!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
            r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
            r#"id="{id}" name="{name}" displayName="{name}" ref="{reference}"{header} totalsRowShown="0">"#,
            r#"<autoFilter ref="{reference}"/>"#,
            r#"<tableColumns count="{count}">{columns}</tableColumns>"#,
            r#"<tableStyleInfo name="{style}" showFirstColumn="0" showLastColumn="0" "#,
            r#"showRowStripes="1" showColumnStripes="0"/></table>"#
        ),
        id = id,
        name = xml_text(name),
        reference = xml_text(reference),
        header = header,
        count = columns.len(),
        columns = columns_xml,
        style = xml_text(style_name)
    )
}

/// What one edit changes about a table that already exists.
#[derive(Debug, Clone, Default)]
struct TableEdit {
    new_name: Option<String>,
    style: Option<String>,
    show_headers: Option<bool>,
    show_totals: Option<bool>,
    show_banded_columns: Option<bool>,
    show_filter_button: Option<bool>,
    reference: Option<String>,
    add_column: Option<(String, Option<u32>)>,
    delete_column: Option<String>,
}

impl TableEdit {
    fn is_empty(&self) -> bool {
        self.new_name.is_none()
            && self.style.is_none()
            && self.show_headers.is_none()
            && self.show_totals.is_none()
            && self.show_banded_columns.is_none()
            && self.show_filter_button.is_none()
            && self.reference.is_none()
            && self.add_column.is_none()
            && self.delete_column.is_none()
    }
}

/// Rewrite one table part in a single streaming pass.
///
/// Everything the edit does not name is copied through, so a table Excel wrote
/// keeps its calculated columns, its filters and its extensions.
fn rewrite_table(xml: &str, edit: &TableEdit) -> Result<String, ConvertError> {
    let mut reader = Reader::from_reader(xml.as_bytes());
    reader.config_mut().trim_text(false);
    let mut writer = Writer::new(Vec::with_capacity(xml.len() + 128));
    let mut in_columns = false;
    let mut kept_columns = 0usize;
    let mut next_id = 1u32;
    let mut inserted = false;
    let mut depth = 0usize;
    loop {
        let event = reader.read_event().map_err(xml_error)?.into_owned();
        let opening = match &event {
            Event::Eof => break,
            Event::Start(start) => Some((start.clone(), true)),
            Event::Empty(start) => Some((start.clone(), false)),
            _ => None,
        };
        if let Some((start, is_start)) = opening {
            if is_start {
                depth += 1;
            }
            match start.name().as_ref() {
                b"table" => {
                    let mut replacement = start.clone();
                    if let Some(name) = &edit.new_name {
                        replacement = with_attribute(&replacement, "name", Some(name));
                        replacement = with_attribute(&replacement, "displayName", Some(name));
                    }
                    if let Some(reference) = &edit.reference {
                        replacement = with_attribute(&replacement, "ref", Some(reference));
                    }
                    if let Some(headers) = edit.show_headers {
                        replacement = with_attribute(
                            &replacement,
                            "headerRowCount",
                            Some(if headers { "1" } else { "0" }),
                        );
                    }
                    if let Some(totals) = edit.show_totals {
                        replacement = with_attribute(
                            &replacement,
                            "totalsRowCount",
                            Some(if totals { "1" } else { "0" }),
                        );
                        replacement = with_attribute(
                            &replacement,
                            "totalsRowShown",
                            Some(if totals { "1" } else { "0" }),
                        );
                    }
                    writer.write_event(if is_start {
                        Event::Start(replacement)
                    } else {
                        Event::Empty(replacement)
                    })?;
                }
                b"autoFilter"
                    if edit.reference.is_some() && edit.show_filter_button != Some(false) =>
                {
                    let reference = edit.reference.clone().unwrap_or_default();
                    let replacement = with_attribute(&start, "ref", Some(&reference));
                    writer.write_event(Event::Empty(replacement))?;
                    if is_start {
                        crate::spreadsheet::skip_element(&mut reader)?;
                        depth -= 1;
                    }
                }
                b"tableColumns" => {
                    in_columns = true;
                    writer.write_event(Event::Start(BytesStart::new("tableColumns")))?;
                    if !is_start {
                        in_columns = false;
                        writer.write_event(Event::End(BytesEnd::new("tableColumns")))?;
                    }
                }
                b"tableColumn" if in_columns => {
                    let name = attribute(&start, b"name")
                        .and_then(|value| String::from_utf8(value).ok())
                        .unwrap_or_default();
                    if edit.delete_column.as_deref() == Some(name.as_str()) {
                        if is_start {
                            crate::spreadsheet::skip_element(&mut reader)?;
                            depth -= 1;
                        }
                        continue;
                    }
                    if let Some((column, Some(index))) = &edit.add_column
                        && !inserted
                        && kept_columns as u32 == *index
                    {
                        inserted = true;
                        kept_columns += 1;
                        next_id += 1;
                        write_raw(
                            &mut writer,
                            &format!(
                                "<tableColumn id=\"{next_id}\" name=\"{}\"/>",
                                xml_text(column)
                            ),
                        );
                    }
                    kept_columns += 1;
                    next_id = next_id.max(numeric_attribute(&start, b"id").unwrap_or(0) + 1);
                    writer.write_event(event)?;
                }
                b"tableStyleInfo" if edit.style.is_some() || edit.show_banded_columns.is_some() => {
                    let mut replacement = start.clone();
                    if let Some(style) = &edit.style {
                        replacement = with_attribute(&replacement, "name", Some(style));
                    }
                    if let Some(banded) = edit.show_banded_columns {
                        replacement = with_attribute(
                            &replacement,
                            "showColumnStripes",
                            Some(if banded { "1" } else { "0" }),
                        );
                    }
                    writer.write_event(Event::Empty(replacement))?;
                    if is_start {
                        crate::spreadsheet::skip_element(&mut reader)?;
                        depth -= 1;
                    }
                }
                name if edit.show_filter_button == Some(false)
                    && (name == b"autoFilter" || name.ends_with(b"autoFilter")) =>
                {
                    if is_start {
                        crate::spreadsheet::skip_element(&mut reader)?;
                        depth -= 1;
                    }
                }
                _ => writer.write_event(event)?,
            }
            continue;
        }
        match event {
            Event::End(end) => {
                depth = depth.saturating_sub(1);
                if end.name().as_ref() == b"tableColumns" && in_columns {
                    if let Some((column, _)) = &edit.add_column
                        && !inserted
                    {
                        kept_columns += 1;
                        write_raw(
                            &mut writer,
                            &format!(
                                "<tableColumn id=\"{next_id}\" name=\"{}\"/>",
                                xml_text(column)
                            ),
                        );
                    }
                    in_columns = false;
                }
                writer.write_event(Event::End(end))?;
            }
            other => writer.write_event(other)?,
        }
    }
    let text = String::from_utf8(writer.into_inner())
        .map_err(|_| ConvertError::malformed("table XML is not UTF-8"))?;
    if kept_columns == 0 {
        return Err(ConvertError::malformed("an XLSX table must keep a column"));
    }
    // The count has to follow the columns that are actually there, and the
    // streaming pass only knows it at the end.
    Ok(text.replacen("<tableColumns>", &format!("<tableColumns count=\"{kept_columns}\">"), 1))
}

fn relationship_target_by_id(rels: &str, rid: &str) -> Option<String> {
    let needle = format!("Id=\"{rid}\"");
    let at = rels.find(&needle)?;
    let window = &rels[at.saturating_sub(80)..(at + 160).min(rels.len())];
    let start = window.find("Target=\"")?;
    let rest = &window[start + 8..];
    let end = rest.find('"')?;
    Some(rest[..end].to_string())
}

/// Every relationship of one type in a relationships part, as id and target.
fn read_relationship_targets(
    rels: &str,
    kind: &str,
) -> Result<Vec<(String, String)>, ConvertError> {
    let mut found = Vec::new();
    let mut reader = Reader::from_reader(rels.as_bytes());
    reader.config_mut().trim_text(false);
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Eof => break,
            Event::Start(start) | Event::Empty(start)
                if start.name().as_ref() == b"Relationship" =>
            {
                let is_kind = attribute(&start, b"Type")
                    .and_then(|value| String::from_utf8(value).ok())
                    .is_some_and(|value| value == kind);
                if !is_kind {
                    continue;
                }
                let id = attribute(&start, b"Id")
                    .and_then(|value| String::from_utf8(value).ok())
                    .unwrap_or_default();
                let target = attribute(&start, b"Target")
                    .and_then(|value| String::from_utf8(value).ok())
                    .unwrap_or_default();
                found.push((id, target));
            }
            _ => {}
        }
    }
    Ok(found)
}

fn relationship_ids(rels: &str) -> Result<HashSet<String>, ConvertError> {
    let mut ids = HashSet::new();
    let mut reader = Reader::from_reader(rels.as_bytes());
    reader.config_mut().trim_text(false);
    loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Eof => break,
            Event::Start(start) | Event::Empty(start)
                if start.name().as_ref() == b"Relationship" =>
            {
                if let Some(id) =
                    attribute(&start, b"Id").and_then(|value| String::from_utf8(value).ok())
                {
                    ids.insert(id);
                }
            }
            _ => {}
        }
    }
    Ok(ids)
}

/// A relationship target resolved against the worksheet that states it.
fn resolve_sheet_target(part: &str, target: &str) -> String {
    if let Some(absolute) = target.strip_prefix('/') {
        return absolute.to_string();
    }
    let mut segments: Vec<&str> = part.split('/').collect();
    segments.pop();
    for step in target.split('/') {
        match step {
            "." | "" => {}
            ".." => {
                segments.pop();
            }
            other => segments.push(other),
        }
    }
    segments.join("/")
}

/// The relationships part that holds one worksheet's own relationships.
fn sheet_rels_part(part: &str) -> String {
    match part.rfind('/') {
        Some(at) => format!("{}/_rels/{}.rels", &part[..at], &part[at + 1..]),
        None => format!("_rels/{part}.rels"),
    }
}

const EMPTY_RELATIONSHIPS: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    r#"</Relationships>"#
);

// ============================================================================
// DEFINED NAMES
// ============================================================================

/// Rewrite the workbook's `definedNames`, keeping every name the plan is
/// silent about and putting the block in schema order when there is none.
fn apply_defined_names(
    workbook: &mut String,
    operations: &[XlsxDefinedNameOp],
) -> Result<(), ConvertError> {
    // Existing names first, in their own order, then the ones the plan adds.
    let mut existing: Vec<(String, Option<u32>, String)> = Vec::new();
    if let Some((start, _, self_closing)) = find_open_tag(workbook, "definedNames")
        && !self_closing
    {
        let close = workbook[start..]
            .find("</definedNames>")
            .map(|offset| start + offset + "</definedNames>".len())
            .ok_or_else(|| ConvertError::malformed("workbook XML has no definedNames end"))?;
        let block = workbook[start..close].to_string();
        let mut reader = Reader::from_reader(block.as_bytes());
        reader.config_mut().trim_text(false);
        let mut current: Option<(String, Option<u32>)> = None;
        loop {
            match reader.read_event().map_err(xml_error)? {
                Event::Eof => break,
                Event::Start(start) if start.name().as_ref() == b"definedName" => {
                    current = Some((
                        attribute(&start, b"name")
                            .and_then(|value| String::from_utf8(value).ok())
                            .unwrap_or_default(),
                        numeric_attribute(&start, b"localSheetId"),
                    ));
                }
                Event::Text(text) => {
                    if let Some((name, scope)) = current.take() {
                        let formula =
                            quick_xml::escape::unescape(&String::from_utf8_lossy(text.as_ref()))
                                .map(|value| value.into_owned())
                                .unwrap_or_default();
                        existing.push((name, scope, formula));
                    }
                }
                Event::End(end) if end.name().as_ref() == b"definedName" => {
                    if let Some((name, scope)) = current.take() {
                        existing.push((name, scope, String::new()));
                    }
                }
                _ => {}
            }
        }
    }
    let mut names: Vec<(String, Option<u32>, String)> = Vec::new();
    let stated = |name: &str, scope: Option<u32>| {
        operations.iter().any(|one| one.name == name && one.local_sheet_id == scope)
    };
    for (name, scope, formula) in existing {
        if !stated(&name, scope) {
            names.push((name, scope, formula));
        }
    }
    for operation in operations {
        let Some(formula) = &operation.formula else { continue };
        if operation.name.trim().is_empty() {
            return Err(ConvertError::malformed("a defined name needs a name"));
        }
        names.push((operation.name.clone(), operation.local_sheet_id, formula.clone()));
    }
    let block = if names.is_empty() {
        String::new()
    } else {
        let body: String = names
            .iter()
            .map(|(name, scope, formula)| {
                let scoped = scope.map(|id| format!(" localSheetId=\"{id}\"")).unwrap_or_default();
                format!(
                    "<definedName name=\"{}\"{scoped}>{}</definedName>",
                    xml_text(name),
                    xml_text(formula)
                )
            })
            .collect();
        format!("<definedNames>{body}</definedNames>")
    };
    if find_open_tag(workbook, "definedNames").is_some() {
        replace_element(workbook, "definedNames", &block)?;
        return Ok(());
    }
    if block.is_empty() {
        return Ok(());
    }
    // `definedNames` sits after the sheet list and before `calcPr`.
    let at = find_open_tag(workbook, "calcPr")
        .map(|(start, _, _)| start)
        .or_else(|| workbook.find("</workbook>"))
        .ok_or_else(|| ConvertError::malformed("workbook XML has no workbook end"))?;
    workbook.insert_str(at, &block);
    Ok(())
}

/// Set `fullCalcOnLoad` so Excel recalculates every formula when it opens.
fn set_full_calc_on_load(workbook: &mut String) -> Result<(), ConvertError> {
    if find_open_tag(workbook, "calcPr").is_some() {
        replace_element(workbook, "calcPr", "<calcPr calcId=\"0\" fullCalcOnLoad=\"1\"/>")?;
        return Ok(());
    }
    let at = workbook
        .find("</workbook>")
        .ok_or_else(|| ConvertError::malformed("workbook XML has no workbook end"))?;
    workbook.insert_str(at, "<calcPr calcId=\"0\" fullCalcOnLoad=\"1\"/>");
    Ok(())
}

fn set_active_tab(
    workbook: &mut String,
    sheets: &[SheetEntry],
    name: &str,
) -> Result<(), ConvertError> {
    let index = sheets.iter().position(|one| one.name == name).ok_or_else(|| {
        ConvertError::malformed(format!("the workbook has no sheet called {name}"))
    })?;
    let value = index.to_string();
    if let Some((start, end, self_closing)) = find_open_tag(workbook, "workbookView") {
        let original = workbook[start..end].to_string();
        let replaced = if original.contains("activeTab=\"") {
            let from = original.find("activeTab=\"").unwrap() + "activeTab=\"".len();
            let to = original[from..].find('"').map(|offset| from + offset).unwrap_or(from);
            format!("{}{}{}", &original[..from], value, &original[to..])
        } else if self_closing {
            format!("{} activeTab=\"{}\"/>", original.trim_end_matches("/>").trim_end(), value)
        } else {
            format!("{} activeTab=\"{}\">", original.trim_end_matches('>'), value)
        };
        workbook.replace_range(start..end, &replaced);
        return Ok(());
    }
    let at = find_open_tag(workbook, "sheets")
        .map(|(start, _, _)| start)
        .ok_or_else(|| ConvertError::malformed("workbook XML has no sheets"))?;
    workbook
        .insert_str(at, &format!("<bookViews><workbookView activeTab=\"{value}\"/></bookViews>"));
    Ok(())
}

// ============================================================================
// APPLY
// ============================================================================

/// Apply one ordered plan to an XLSX package in a single pass.
///
/// The archive is opened once, only the parts the plan names are inflated,
/// every style the plan needs is deduplicated into one append to
/// `xl/styles.xml`, and the package is committed once with every untouched
/// entry raw-copied.
// ============================================================================
// DRAWINGS, COMMENTS AND THE THEME — the parts that hang off a sheet
// ============================================================================

const DRAWING_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
const DRAWING_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const IMAGE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const CHART_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
const CHART_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const COMMENTS_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const COMMENTS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const VML_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
const THREADED_RELATIONSHIP: &str =
    "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
const THREADED_CONTENT_TYPE: &str = "application/vnd.ms-excel.threadedcomments+xml";
const PERSON_RELATIONSHIP: &str =
    "http://schemas.microsoft.com/office/2017/10/relationships/person";
const PERSON_CONTENT_TYPE: &str = "application/vnd.ms-excel.person+xml";
const THEME_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.theme+xml";
/// One person id, stable across runs so a second plan does not invent another.
const PERSON_ID: &str = "{9E2C1E1E-0000-4000-8000-00000000GLIN}";

/// The notes and threads a comments part already holds.
///
/// One pass over a part that is as small as the comments on the sheet. Only
/// the facts the plan can restate come back: the cell, the author and the
/// text.
fn read_comments(xml: &str) -> Vec<XlsxComment> {
    let mut authors: Vec<String> = Vec::new();
    let mut found: Vec<XlsxComment> = Vec::new();
    let mut reader = Reader::from_reader(xml.as_bytes());
    reader.config_mut().trim_text(false);
    let mut in_author = false;
    let mut text = String::new();
    let mut current: Option<XlsxComment> = None;
    let mut author_ids: Vec<usize> = Vec::new();
    loop {
        let Ok(event) = reader.read_event() else { break };
        match event {
            Event::Eof => break,
            Event::Start(start) if start.name().as_ref() == b"author" => in_author = true,
            Event::Start(start) | Event::Empty(start) if start.name().as_ref() == b"comment" => {
                let cell = attribute(&start, b"ref")
                    .and_then(|value| String::from_utf8(value).ok())
                    .unwrap_or_default();
                let author_id = numeric_attribute(&start, b"authorId").unwrap_or(0) as usize;
                author_ids.push(author_id);
                current = Some(XlsxComment { cell, ..Default::default() });
                text.clear();
            }
            Event::Text(run) => {
                let value = String::from_utf8_lossy(run.as_ref()).into_owned();
                if in_author {
                    authors.push(value);
                } else if current.is_some() {
                    text.push_str(&value);
                }
            }
            Event::End(end) if end.name().as_ref() == b"author" => in_author = false,
            Event::End(end) if end.name().as_ref() == b"comment" => {
                if let Some(mut comment) = current.take() {
                    let author_id = author_ids.pop().unwrap_or(0);
                    comment.author = authors.get(author_id).cloned().unwrap_or_default();
                    comment.messages = text
                        .split('\n')
                        .map(str::to_string)
                        .filter(|one| !one.is_empty())
                        .collect();
                    found.push(comment);
                }
                text.clear();
            }
            _ => {}
        }
    }
    found
}

/// Apply one ordered plan to one workbook in a single archive pass.
///
/// The package opens once. Only the parts the plan names are rewritten, every
/// style it needs is deduplicated into one append to `xl/styles.xml`, and the
/// archive commits once with every other entry raw-copied.
pub fn xlsx_apply_plan(
    bytes: &[u8],
    plan: &XlsxPlan,
) -> Result<(Vec<u8>, PreservationLedger), ConvertError> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).map_err(|error| {
        ConvertError::malformed(format!("not a readable XLSX archive: {error}"))
    })?;
    let mut names: Vec<String> = Vec::with_capacity(archive.len());
    for index in 0..archive.len() {
        let file = archive.by_index_raw(index).map_err(zip_error)?;
        if !file.is_dir() {
            names.push(file.name().to_string());
        }
    }
    names.sort();
    let present: BTreeSet<&str> = names.iter().map(String::as_str).collect();

    let mut read = |name: &str| -> Result<Option<Vec<u8>>, ConvertError> {
        if !present.contains(name) {
            return Ok(None);
        }
        let mut file = archive.by_name(name).map_err(zip_error)?;
        let mut body = Vec::new();
        file.read_to_end(&mut body)?;
        Ok(Some(body))
    };

    let workbook_bytes = read("xl/workbook.xml")?
        .ok_or_else(|| ConvertError::MissingPart { part: "xl/workbook.xml".into() })?;
    let rels_bytes = read("xl/_rels/workbook.xml.rels")?
        .ok_or_else(|| ConvertError::MissingPart { part: "xl/_rels/workbook.xml.rels".into() })?;
    let types_bytes = read("[Content_Types].xml")?
        .ok_or_else(|| ConvertError::MissingPart { part: "[Content_Types].xml".into() })?;
    let styles_bytes = read("xl/styles.xml")?;

    let mut sheets = read_sheet_list(&workbook_bytes, &rels_bytes)?;
    let mut added_rels: Vec<(String, String, &'static str)> = Vec::new();
    let mut added_types: Vec<(String, &'static str)> = Vec::new();
    let mut removed_rels: BTreeSet<String> = BTreeSet::new();
    let mut removed_parts: BTreeSet<String> = BTreeSet::new();
    let mut new_parts: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut next_sheet_number = 1u32;
    let mut sheet_list_changed = false;

    for operation in &plan.sheet_ops {
        match operation {
            XlsxSheetOp::Add { name } => {
                validate_sheet_name(name)?;
                if sheets.iter().any(|sheet| sheet.name == *name) {
                    return Err(ConvertError::malformed(format!(
                        "the workbook already has a sheet called {name}"
                    )));
                }
                while present
                    .contains(format!("xl/worksheets/sheet{next_sheet_number}.xml").as_str())
                    || new_parts
                        .contains_key(&format!("xl/worksheets/sheet{next_sheet_number}.xml"))
                {
                    next_sheet_number += 1;
                }
                let part = format!("xl/worksheets/sheet{next_sheet_number}.xml");
                let rid = format!("rIdGlinda{next_sheet_number}");
                let sheet_id = sheets.iter().map(|sheet| sheet.sheet_id).max().unwrap_or(0) + 1;
                added_rels.push((
                    rid.clone(),
                    format!("worksheets/sheet{next_sheet_number}.xml"),
                    WORKSHEET_RELATIONSHIP,
                ));
                added_types.push((part.clone(), WORKSHEET_CONTENT_TYPE));
                new_parts.insert(part.clone(), WORKSHEET_TEMPLATE.as_bytes().to_vec());
                sheets.push(SheetEntry {
                    name: name.clone(),
                    sheet_id,
                    rid,
                    state: String::new(),
                    part,
                });
                sheet_list_changed = true;
            }
            XlsxSheetOp::Rename { name, new_name } => {
                validate_sheet_name(new_name)?;
                let sheet =
                    sheets.iter_mut().find(|sheet| sheet.name == *name).ok_or_else(|| {
                        ConvertError::malformed(format!("the workbook has no sheet called {name}"))
                    })?;
                sheet.name = new_name.clone();
                sheet_list_changed = true;
            }
            XlsxSheetOp::Move { name, index } => {
                let from =
                    sheets.iter().position(|sheet| sheet.name == *name).ok_or_else(|| {
                        ConvertError::malformed(format!("the workbook has no sheet called {name}"))
                    })?;
                let sheet = sheets.remove(from);
                let to = (*index as usize).min(sheets.len());
                sheets.insert(to, sheet);
                sheet_list_changed = true;
            }
            XlsxSheetOp::Delete { name } => {
                let at = sheets.iter().position(|sheet| sheet.name == *name).ok_or_else(|| {
                    ConvertError::malformed(format!("the workbook has no sheet called {name}"))
                })?;
                if sheets.len() == 1 {
                    return Err(ConvertError::malformed("a workbook must keep at least one sheet"));
                }
                let sheet = sheets.remove(at);
                removed_rels.insert(sheet.rid);
                removed_parts.insert(sheet.part);
                sheet_list_changed = true;
            }
        }
    }

    // ── read every worksheet the plan touches, once ────────────────────────
    let mut sources: Vec<(String, Vec<u8>)> = Vec::new();
    for sheet_plan in &plan.sheets {
        let entry =
            sheets.iter_mut().find(|sheet| sheet.name == sheet_plan.name).ok_or_else(|| {
                ConvertError::malformed(format!(
                    "the workbook has no sheet called {}",
                    sheet_plan.name
                ))
            })?;
        if let Some(properties) = &sheet_plan.properties
            && let Some(visible) = properties.visible
        {
            entry.state = if visible { String::new() } else { "hidden".into() };
            sheet_list_changed = true;
        }
        let part = entry.part.clone();
        let body = match new_parts.get(&part) {
            Some(body) => body.clone(),
            None => read(&part)?.ok_or_else(|| ConvertError::MissingPart { part: part.clone() })?,
        };
        let body = rewrite_worksheet_structure(
            &body,
            &sheet_plan.delete_columns,
            sheet_plan.auto_filter.as_deref(),
        )?;
        sources.push((part, body));
    }

    // ── tables: one part each, wired to the sheet that owns the range ──────
    //
    // Every table the plan touches is read once here, edited in memory, and
    // written back with the rest of the changed parts. Nothing reopens the
    // archive per table.
    let mut table_wiring: Vec<TableWiring> = vec![TableWiring::default(); plan.sheets.len()];
    let mut drawing_wiring: Vec<DrawingWiring> = vec![DrawingWiring::default(); plan.sheets.len()];
    let mut changed_tables: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    // One sheet's relationships are rewritten once, however many of its
    // tables, drawings and comments the plan touches.
    let mut sheet_rels_text: Vec<Option<String>> = vec![None; plan.sheets.len()];
    let mut sheet_rels_added: Vec<Vec<(String, String, &'static str)>> =
        vec![Vec::new(); plan.sheets.len()];
    let mut sheet_rels_removed: Vec<BTreeSet<String>> = vec![BTreeSet::new(); plan.sheets.len()];
    let mut next_table_number = 1u32;
    for (index, sheet_plan) in plan.sheets.iter().enumerate() {
        if sheet_plan.tables.is_empty() {
            continue;
        }
        let part = sources[index].0.clone();
        let rels_part = sheet_rels_part(&part);
        if sheet_rels_text[index].is_none() {
            sheet_rels_text[index] = Some(match read(&rels_part)? {
                Some(bytes) => String::from_utf8(bytes).map_err(|_| {
                    ConvertError::malformed("worksheet relationships are not UTF-8")
                })?,
                None => EMPTY_RELATIONSHIPS.to_string(),
            });
        }
        let rels_text = sheet_rels_text[index].clone().unwrap_or_default();
        let mut existing: Vec<TableEntry> = Vec::new();
        for (rid, target) in read_relationship_targets(&rels_text, TABLE_RELATIONSHIP)? {
            let resolved = resolve_sheet_target(&part, &target);
            let Some(bytes) = read(&resolved)? else { continue };
            let xml = String::from_utf8(bytes)
                .map_err(|_| ConvertError::malformed("table XML is not UTF-8"))?;
            let name = find_open_tag(&xml, "table")
                .map(|(start, end, _)| xml[start..end].to_string())
                .and_then(|tag| {
                    tag.find("name=\"").map(|at| {
                        let from = at + "name=\"".len();
                        tag[from..].find('"').map(|to| tag[from..from + to].to_string())
                    })
                })
                .flatten()
                .unwrap_or_default();
            existing.push(TableEntry { name, rid, part: resolved, xml });
        }
        let mut added: Vec<(String, String, &'static str)> = Vec::new();
        let mut removed: BTreeSet<String> = BTreeSet::new();
        let mut edits: BTreeMap<String, TableEdit> = BTreeMap::new();
        let find = |existing: &[TableEntry], name: &str| -> Result<usize, ConvertError> {
            existing.iter().position(|one| one.name == name).ok_or_else(|| {
                ConvertError::malformed(format!("the sheet has no table called {name}"))
            })
        };
        for operation in &sheet_plan.tables {
            match operation {
                XlsxTableOp::Add { name, reference, has_headers, style, columns } => {
                    if existing.iter().any(|one| one.name == *name) {
                        return Err(ConvertError::malformed(format!(
                            "the sheet already has a table called {name}"
                        )));
                    }
                    if columns.is_empty() {
                        return Err(ConvertError::malformed("a table needs at least one column"));
                    }
                    while present
                        .contains(format!("xl/tables/table{next_table_number}.xml").as_str())
                        || changed_tables
                            .contains_key(&format!("xl/tables/table{next_table_number}.xml"))
                    {
                        next_table_number += 1;
                    }
                    let table_part = format!("xl/tables/table{next_table_number}.xml");
                    let rid = format!("rIdGlindaTable{next_table_number}");
                    let (start, end) = parse_region(reference)?;
                    let xml = table_part_xml(
                        next_table_number,
                        name,
                        &region_text(start, end),
                        *has_headers,
                        style,
                        columns,
                    );
                    changed_tables.insert(table_part.clone(), xml.clone().into_bytes());
                    added_types.push((table_part.clone(), TABLE_CONTENT_TYPE));
                    added.push((
                        rid.clone(),
                        format!("../tables/table{next_table_number}.xml"),
                        TABLE_RELATIONSHIP,
                    ));
                    table_wiring[index].added_rids.push(rid.clone());
                    existing.push(TableEntry { name: name.clone(), rid, part: table_part, xml });
                    next_table_number += 1;
                }
                XlsxTableOp::Delete { name } => {
                    let at = find(&existing, name)?;
                    let entry = existing.remove(at);
                    removed.insert(entry.rid.clone());
                    table_wiring[index].removed_rids.insert(entry.rid);
                    removed_parts.insert(entry.part.clone());
                    edits.remove(name);
                }
                XlsxTableOp::SetProperties {
                    name,
                    new_name,
                    style,
                    show_headers,
                    show_totals,
                    show_banded_columns,
                    show_filter_button,
                } => {
                    let at = find(&existing, name)?;
                    let key = if let Some(renamed) = new_name {
                        if let Some(pending) = edits.remove(name) {
                            edits.insert(renamed.clone(), pending);
                        }
                        existing[at].name = renamed.clone();
                        renamed.clone()
                    } else {
                        name.clone()
                    };
                    let edit = edits.entry(key).or_default();
                    if new_name.is_some() {
                        edit.new_name.clone_from(new_name);
                    }
                    if style.is_some() {
                        edit.style.clone_from(style);
                    }
                    if show_headers.is_some() {
                        edit.show_headers = *show_headers;
                    }
                    if show_totals.is_some() {
                        edit.show_totals = *show_totals;
                    }
                    if show_banded_columns.is_some() {
                        edit.show_banded_columns = *show_banded_columns;
                    }
                    if show_filter_button.is_some() {
                        edit.show_filter_button = *show_filter_button;
                    }
                }
                XlsxTableOp::Resize { name, reference } => {
                    find(&existing, name)?;
                    let (start, end) = parse_region(reference)?;
                    edits.entry(name.clone()).or_default().reference =
                        Some(region_text(start, end));
                }
                XlsxTableOp::AddColumn { name, column, index: at } => {
                    find(&existing, name)?;
                    edits.entry(name.clone()).or_default().add_column = Some((column.clone(), *at));
                }
                XlsxTableOp::DeleteColumn { name, column } => {
                    find(&existing, name)?;
                    edits.entry(name.clone()).or_default().delete_column = Some(column.clone());
                }
            }
        }
        for (name, edit) in &edits {
            if edit.is_empty() {
                continue;
            }
            let at = find(&existing, name)?;
            let entry = &existing[at];
            changed_tables
                .insert(entry.part.clone(), rewrite_table(&entry.xml, edit)?.into_bytes());
        }
        sheet_rels_added[index].extend(added);
        sheet_rels_removed[index].extend(removed);
    }

    // ── drawings, comments and sparklines ──────────────────────────────────
    //
    // Images, shapes and charts share one drawing part per sheet; notes and
    // threads share one comments part and the legacy VML beside it. Each is
    // read once, edited in memory, and written with everything else.
    let mut new_media: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut changed_drawings: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    let mut added_defaults: BTreeMap<String, &'static str> = BTreeMap::new();
    let mut next_drawing_number = 1u32;
    let mut next_chart_number = 1u32;
    let mut next_media_number = 1u32;
    let mut next_comments_number = 1u32;
    let mut wrote_threads = false;
    for (index, sheet_plan) in plan.sheets.iter().enumerate() {
        if !sheet_plan.sparkline_groups.is_empty() || sheet_plan.clear_sparklines {
            drawing_wiring[index].replace_sparklines = true;
            drawing_wiring[index].sparkline_extension =
                crate::spreadsheet_drawing::sparkline_extension(&sheet_plan.sparkline_groups);
        }
        let wants_drawing = !sheet_plan.images.is_empty()
            || !sheet_plan.shapes.is_empty()
            || !sheet_plan.charts.is_empty();
        let wants_comments = !sheet_plan.comments.is_empty();
        if !wants_drawing && !wants_comments {
            continue;
        }
        let part = sources[index].0.clone();
        let rels_part = sheet_rels_part(&part);
        if sheet_rels_text[index].is_none() {
            sheet_rels_text[index] = Some(match read(&rels_part)? {
                Some(bytes) => String::from_utf8(bytes).map_err(|_| {
                    ConvertError::malformed("worksheet relationships are not UTF-8")
                })?,
                None => EMPTY_RELATIONSHIPS.to_string(),
            });
        }
        let rels_text = sheet_rels_text[index].clone().unwrap_or_default();
        let mut sheet_relationship_ids = relationship_ids(&rels_text)?;

        if wants_drawing {
            let existing =
                read_relationship_targets(&rels_text, DRAWING_RELATIONSHIP)?.into_iter().next();
            let (drawing_part_name, mut anchors, mut next_id) = match existing {
                Some((_, target)) => {
                    let resolved = resolve_sheet_target(&part, &target);
                    let xml = match changed_drawings.get(&resolved) {
                        Some(body) => String::from_utf8_lossy(body).into_owned(),
                        None => read(&resolved)?
                            .map(|body| String::from_utf8_lossy(&body).into_owned())
                            .unwrap_or_else(crate::spreadsheet_drawing::empty_drawing),
                    };
                    let next = crate::spreadsheet_drawing::highest_drawing_id(&xml) + 1;
                    (resolved, crate::spreadsheet_drawing::split_anchors(&xml), next)
                }
                None => {
                    while sheet_relationship_ids
                        .contains(&format!("rIdGlindaDrawing{next_drawing_number}"))
                        || present.contains(
                            format!("xl/drawings/drawing{next_drawing_number}.xml").as_str(),
                        )
                        || changed_drawings
                            .contains_key(&format!("xl/drawings/drawing{next_drawing_number}.xml"))
                    {
                        next_drawing_number += 1;
                    }
                    let name = format!("xl/drawings/drawing{next_drawing_number}.xml");
                    let rid = format!("rIdGlindaDrawing{next_drawing_number}");
                    sheet_relationship_ids.insert(rid.clone());
                    sheet_rels_added[index].push((
                        rid.clone(),
                        format!("../drawings/drawing{next_drawing_number}.xml"),
                        DRAWING_RELATIONSHIP,
                    ));
                    added_types.push((name.clone(), DRAWING_CONTENT_TYPE));
                    drawing_wiring[index].drawing_rid = Some(rid);
                    (name, Vec::new(), 2u32)
                }
            };
            let base =
                drawing_part_name.trim_start_matches("xl/drawings/").trim_end_matches(".xml");
            let drawing_rels_part = format!("xl/drawings/_rels/{base}.xml.rels");
            let drawing_rels_text = match changed_drawings.get(&drawing_rels_part) {
                Some(body) => String::from_utf8_lossy(body).into_owned(),
                None => match read(&drawing_rels_part)? {
                    Some(bytes) => String::from_utf8_lossy(&bytes).into_owned(),
                    None => EMPTY_RELATIONSHIPS.to_string(),
                },
            };
            let mut drawing_relationship_ids = relationship_ids(&drawing_rels_text)?;
            let mut drawing_rels_added: Vec<(String, String, &'static str)> = Vec::new();

            let last_image_by_name: HashMap<&str, usize> = sheet_plan
                .images
                .iter()
                .enumerate()
                .map(|(index, image)| (image.name.as_str(), index))
                .collect();
            let replaced_image_names: HashSet<&str> = last_image_by_name.keys().copied().collect();
            anchors.retain(|(name, _)| !replaced_image_names.contains(name.as_str()));
            for (index, image) in sheet_plan.images.iter().enumerate() {
                if last_image_by_name.get(image.name.as_str()) != Some(&index) {
                    continue;
                }
                if image.bytes.is_empty() {
                    continue;
                }
                let extension = match image.extension.to_ascii_lowercase().as_str() {
                    "png" => "png",
                    "jpg" | "jpeg" => "jpeg",
                    other => {
                        return Err(ConvertError::malformed(format!(
                            "a worksheet image must be PNG or JPEG, not {other}"
                        )));
                    }
                };
                while drawing_relationship_ids
                    .contains(&format!("rIdGlindaMedia{next_media_number}"))
                    || present
                        .contains(format!("xl/media/image{next_media_number}.{extension}").as_str())
                    || new_media
                        .contains_key(&format!("xl/media/image{next_media_number}.{extension}"))
                {
                    next_media_number += 1;
                }
                let media = format!("xl/media/image{next_media_number}.{extension}");
                new_media.insert(media, image.bytes.clone());
                added_defaults.insert(
                    extension.to_string(),
                    if extension == "png" { "image/png" } else { "image/jpeg" },
                );
                let rid = format!("rIdGlindaMedia{next_media_number}");
                drawing_relationship_ids.insert(rid.clone());
                drawing_rels_added.push((
                    rid.clone(),
                    format!("../media/image{next_media_number}.{extension}"),
                    IMAGE_RELATIONSHIP,
                ));
                next_media_number += 1;
                anchors.push((
                    image.name.clone(),
                    crate::spreadsheet_drawing::image_anchor(image, next_id, &rid),
                ));
                next_id += 1;
            }
            let last_shape_by_name: HashMap<&str, usize> = sheet_plan
                .shapes
                .iter()
                .enumerate()
                .map(|(index, shape)| (shape.name.as_str(), index))
                .collect();
            let replaced_shape_names: HashSet<&str> = last_shape_by_name.keys().copied().collect();
            anchors.retain(|(name, _)| !replaced_shape_names.contains(name.as_str()));
            for (index, shape) in sheet_plan.shapes.iter().enumerate() {
                if last_shape_by_name.get(shape.name.as_str()) != Some(&index) {
                    continue;
                }
                if shape.remove {
                    continue;
                }
                anchors.push((
                    shape.name.clone(),
                    crate::spreadsheet_drawing::shape_anchor(shape, next_id),
                ));
                next_id += 1;
            }
            let last_chart_by_name: HashMap<&str, usize> = sheet_plan
                .charts
                .iter()
                .enumerate()
                .map(|(index, chart)| (chart.name.as_str(), index))
                .collect();
            let replaced_chart_names: HashSet<&str> = last_chart_by_name.keys().copied().collect();
            let previous_charts: HashMap<String, (String, String)> = anchors
                .iter()
                .filter(|(name, _)| replaced_chart_names.contains(name.as_str()))
                .map(|anchor| (anchor.0.clone(), anchor.clone()))
                .collect();
            anchors.retain(|(name, _)| !replaced_chart_names.contains(name.as_str()));
            for (index, chart) in sheet_plan.charts.iter().enumerate() {
                if last_chart_by_name.get(chart.name.as_str()) != Some(&index) {
                    continue;
                }
                let previous = previous_charts.get(&chart.name);
                if chart.remove {
                    continue;
                }
                let reused = previous.and_then(|(_, xml)| {
                    let start = xml.find("r:id=\"")?;
                    let rest = &xml[start + "r:id=\"".len()..];
                    let end = rest.find('"')?;
                    let rid = rest[..end].to_string();
                    let target = relationship_target_by_id(&drawing_rels_text, &rid)?;
                    Some((rid, resolve_sheet_target(&drawing_part_name, &target)))
                });
                let (rid, chart_part_name) = match reused {
                    Some(pair) => pair,
                    None => {
                        while drawing_relationship_ids
                            .contains(&format!("rIdGlindaChart{next_chart_number}"))
                            || present.contains(
                                format!("xl/charts/chart{next_chart_number}.xml").as_str(),
                            )
                            || changed_drawings
                                .contains_key(&format!("xl/charts/chart{next_chart_number}.xml"))
                        {
                            next_chart_number += 1;
                        }
                        let chart_part_name = format!("xl/charts/chart{next_chart_number}.xml");
                        added_types.push((chart_part_name.clone(), CHART_CONTENT_TYPE));
                        let rid = format!("rIdGlindaChart{next_chart_number}");
                        drawing_relationship_ids.insert(rid.clone());
                        drawing_rels_added.push((
                            rid.clone(),
                            format!("../charts/chart{next_chart_number}.xml"),
                            CHART_RELATIONSHIP,
                        ));
                        next_chart_number += 1;
                        (rid, chart_part_name)
                    }
                };
                changed_drawings.insert(
                    chart_part_name,
                    crate::spreadsheet_drawing::chart_part(chart)?.into_bytes(),
                );
                anchors.push((
                    chart.name.clone(),
                    crate::spreadsheet_drawing::chart_anchor(chart, next_id, &rid),
                ));
                next_id += 1;
            }
            let bodies: Vec<String> = anchors.into_iter().map(|(_, xml)| xml).collect();
            changed_drawings.insert(
                drawing_part_name,
                crate::spreadsheet_drawing::drawing_part(&bodies).into_bytes(),
            );
            if !drawing_rels_added.is_empty() {
                changed_drawings.insert(
                    drawing_rels_part,
                    rewrite_relationships(
                        &drawing_rels_text,
                        &BTreeSet::new(),
                        &drawing_rels_added,
                    )?
                    .into_bytes(),
                );
            }
        }

        if wants_comments {
            let existing =
                read_relationship_targets(&rels_text, COMMENTS_RELATIONSHIP)?.into_iter().next();
            let (comments_part_name, mut comments) = match existing {
                Some((_, target)) => {
                    let resolved = resolve_sheet_target(&part, &target);
                    let xml = read(&resolved)?
                        .map(|body| String::from_utf8_lossy(&body).into_owned())
                        .unwrap_or_default();
                    (resolved, read_comments(&xml))
                }
                None => {
                    while present
                        .contains(format!("xl/comments{next_comments_number}.xml").as_str())
                        || changed_drawings
                            .contains_key(&format!("xl/comments{next_comments_number}.xml"))
                    {
                        next_comments_number += 1;
                    }
                    let name = format!("xl/comments{next_comments_number}.xml");
                    sheet_rels_added[index].push((
                        format!("rIdGlindaComments{next_comments_number}"),
                        format!("../comments{next_comments_number}.xml"),
                        COMMENTS_RELATIONSHIP,
                    ));
                    added_types.push((name.clone(), COMMENTS_CONTENT_TYPE));
                    (name, Vec::new())
                }
            };
            let last_comment_by_cell: HashMap<&str, usize> = sheet_plan
                .comments
                .iter()
                .enumerate()
                .map(|(index, comment)| (comment.cell.as_str(), index))
                .collect();
            let replaced_comment_cells: HashSet<&str> =
                last_comment_by_cell.keys().copied().collect();
            comments.retain(|comment| !replaced_comment_cells.contains(comment.cell.as_str()));
            for (index, stated) in sheet_plan.comments.iter().enumerate() {
                if last_comment_by_cell.get(stated.cell.as_str()) != Some(&index) {
                    continue;
                }
                if stated.messages.is_empty() {
                    continue;
                }
                comments.push(stated.clone());
            }
            comments.sort_by_key(|one| parse_address(&one.cell).unwrap_or((0, 0)));
            // Excel shows nothing at all without the legacy VML beside it.
            let vml_existing =
                read_relationship_targets(&rels_text, VML_RELATIONSHIP)?.into_iter().next();
            let vml_part_name = match vml_existing {
                Some((_, target)) => resolve_sheet_target(&part, &target),
                None => {
                    let mut number = 1u32;
                    while present.contains(format!("xl/drawings/vmlDrawing{number}.vml").as_str())
                        || changed_drawings
                            .contains_key(&format!("xl/drawings/vmlDrawing{number}.vml"))
                    {
                        number += 1;
                    }
                    let name = format!("xl/drawings/vmlDrawing{number}.vml");
                    let rid = format!("rIdGlindaVml{number}");
                    sheet_rels_added[index].push((
                        rid.clone(),
                        format!("../drawings/vmlDrawing{number}.vml"),
                        VML_RELATIONSHIP,
                    ));
                    added_defaults.insert(
                        "vml".into(),
                        "application/vnd.openxmlformats-officedocument.vmlDrawing",
                    );
                    drawing_wiring[index].legacy_rid = Some(rid);
                    name
                }
            };
            changed_drawings.insert(
                comments_part_name,
                crate::spreadsheet_drawing::comments_part(&comments).into_bytes(),
            );
            changed_drawings.insert(
                vml_part_name,
                crate::spreadsheet_drawing::comment_vml(&comments).into_bytes(),
            );

            if comments.iter().any(|one| one.threaded) {
                let threaded_existing =
                    read_relationship_targets(&rels_text, THREADED_RELATIONSHIP)?
                        .into_iter()
                        .next();
                let threaded_part_name = match threaded_existing {
                    Some((_, target)) => resolve_sheet_target(&part, &target),
                    None => {
                        let mut number = 1u32;
                        while present.contains(
                            format!("xl/threadedComments/threadedComment{number}.xml").as_str(),
                        ) {
                            number += 1;
                        }
                        let name = format!("xl/threadedComments/threadedComment{number}.xml");
                        sheet_rels_added[index].push((
                            format!("rIdGlindaThread{number}"),
                            format!("../threadedComments/threadedComment{number}.xml"),
                            THREADED_RELATIONSHIP,
                        ));
                        added_types.push((name.clone(), THREADED_CONTENT_TYPE));
                        name
                    }
                };
                let author = comments
                    .iter()
                    .find(|one| one.threaded)
                    .map(|one| one.author.clone())
                    .unwrap_or_default();
                changed_drawings.insert(
                    threaded_part_name,
                    crate::spreadsheet_drawing::threaded_comments_part(&comments, PERSON_ID)
                        .into_bytes(),
                );
                if !wrote_threads {
                    wrote_threads = true;
                    changed_drawings.insert(
                        "xl/persons/person.xml".into(),
                        crate::spreadsheet_drawing::persons_part(&author, PERSON_ID).into_bytes(),
                    );
                    if !present.contains("xl/persons/person.xml") {
                        added_rels.push((
                            "rIdGlindaPersons".into(),
                            "persons/person.xml".into(),
                            PERSON_RELATIONSHIP,
                        ));
                        added_types.push(("xl/persons/person.xml".into(), PERSON_CONTENT_TYPE));
                    }
                }
            }
        }
    }

    let mut changed_sheet_rels: BTreeMap<String, String> = BTreeMap::new();
    for (index, text) in sheet_rels_text.iter().enumerate() {
        let Some(text) = text else { continue };
        if sheet_rels_added[index].is_empty() && sheet_rels_removed[index].is_empty() {
            continue;
        }
        changed_sheet_rels.insert(
            sheet_rels_part(&sources[index].0),
            rewrite_relationships(text, &sheet_rels_removed[index], &sheet_rels_added[index])?,
        );
    }

    // ── one style table for the whole plan ─────────────────────────────────
    let mut styles = StyleTable::read(styles_bytes.as_deref())?;
    let mut prepared: Vec<(String, PreparedSheet, WorksheetScan)> = Vec::new();
    for (index, (sheet_plan, (part, body))) in plan.sheets.iter().zip(sources.iter()).enumerate() {
        let mut wanted: BTreeSet<(u32, u32)> = BTreeSet::new();
        for cell in &sheet_plan.cells {
            wanted.insert(parse_address(&cell.address)?);
        }
        let scan = scan_worksheet(body, &wanted)?;
        let sheet = prepare_sheet(
            sheet_plan,
            &scan,
            &mut styles,
            &table_wiring[index],
            &drawing_wiring[index],
        )?;
        prepared.push((part.clone(), sheet, scan));
    }

    // ── rewrite the parts the plan touches ─────────────────────────────────
    let mut changed: BTreeMap<String, Vec<u8>> = BTreeMap::new();
    for ((part, sheet, scan), (_, body)) in prepared.iter().zip(sources.iter()) {
        if sheet.touches_nothing() {
            continue;
        }
        changed.insert(part.clone(), rewrite_worksheet(body, sheet, scan)?);
    }
    for (part, body) in &new_parts {
        changed.entry(part.clone()).or_insert_with(|| body.clone());
    }
    for (part, body) in changed_tables {
        changed.insert(part, body);
    }
    for (part, text) in changed_sheet_rels {
        changed.insert(part, text.into_bytes());
    }
    for (part, body) in changed_drawings {
        changed.insert(part, body);
    }
    for (part, body) in new_media {
        changed.insert(part, body);
    }
    if let Some(theme) = &plan.theme {
        // A workbook has one theme part, and it is written whole.
        let part = names
            .iter()
            .find(|name| name.starts_with("xl/theme/") && name.ends_with(".xml"))
            .cloned()
            .unwrap_or_else(|| "xl/theme/theme1.xml".to_string());
        if !present.contains(part.as_str()) {
            added_rels.push((
                "rIdGlindaTheme".into(),
                "theme/theme1.xml".into(),
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
            ));
            added_types.push((part.clone(), THEME_CONTENT_TYPE));
        }
        changed.insert(part, crate::spreadsheet_drawing::theme_part(theme).into_bytes());
    }
    if let Some(text) = styles.emit()? {
        changed.insert("xl/styles.xml".into(), text.into_bytes());
    }

    let mut workbook_text = String::from_utf8(workbook_bytes)
        .map_err(|_| ConvertError::malformed("workbook XML is not UTF-8"))?;
    if sheet_list_changed {
        replace_element(&mut workbook_text, "sheets", &sheets_block(&sheets))?;
    }
    if !plan.defined_names.is_empty() {
        apply_defined_names(&mut workbook_text, &plan.defined_names)?;
    }
    if plan.full_calc_on_load {
        set_full_calc_on_load(&mut workbook_text)?;
    }
    if let Some(name) = &plan.active_sheet {
        set_active_tab(&mut workbook_text, &sheets, name)?;
    }
    if sheet_list_changed
        || plan.full_calc_on_load
        || !plan.defined_names.is_empty()
        || plan.active_sheet.is_some()
    {
        changed.insert("xl/workbook.xml".into(), workbook_text.into_bytes());
    }
    if !added_rels.is_empty() || !removed_rels.is_empty() {
        let rels = std::str::from_utf8(&rels_bytes)
            .map_err(|_| ConvertError::malformed("workbook relationships are not UTF-8"))?;
        changed.insert(
            "xl/_rels/workbook.xml.rels".into(),
            rewrite_relationships(rels, &removed_rels, &added_rels)?.into_bytes(),
        );
    }
    if styles_bytes.is_none() && changed.contains_key("xl/styles.xml") {
        added_types.push((
            "xl/styles.xml".into(),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
        ));
    }
    if !added_types.is_empty() || !removed_parts.is_empty() || !added_defaults.is_empty() {
        let types = std::str::from_utf8(&types_bytes)
            .map_err(|_| ConvertError::malformed("content types are not UTF-8"))?;
        changed.insert(
            "[Content_Types].xml".into(),
            rewrite_content_types(types, &removed_parts, &added_types, &added_defaults)?
                .into_bytes(),
        );
    }

    let additions: Vec<(&str, &[u8])> = changed
        .iter()
        .filter(|(part, _)| !present.contains(part.as_str()))
        .map(|(part, body)| (part.as_str(), body.as_slice()))
        .collect();
    let replacements: BTreeMap<&str, &[u8]> = changed
        .iter()
        .filter(|(part, _)| present.contains(part.as_str()))
        .map(|(part, body)| (part.as_str(), body.as_slice()))
        .collect();
    drop(read);
    let output = if removed_parts.is_empty() {
        commit_open_archive_raw(&mut archive, &replacements, &additions)?
    } else {
        commit_without(bytes, &replacements, &additions, &removed_parts)?
    };

    let entries = names
        .into_iter()
        .filter(|part| !removed_parts.contains(part))
        .map(|part| {
            let touched = changed.contains_key(&part);
            PreservationEntry {
                byte_identical: !touched,
                reason: if touched { "spreadsheet plan".into() } else { String::new() },
                part,
            }
        })
        .chain(additions.iter().map(|(part, _)| PreservationEntry {
            part: (*part).to_string(),
            byte_identical: false,
            reason: "spreadsheet plan".into(),
        }))
        .collect();
    Ok((output, PreservationLedger { entries }))
}

/// Commit while dropping retired parts, raw-copying everything else.
fn commit_without(
    bytes: &[u8],
    replacements: &BTreeMap<&str, &[u8]>,
    additions: &[(&str, &[u8])],
    removed: &BTreeSet<String>,
) -> Result<Vec<u8>, ConvertError> {
    use std::io::Write;
    let mut input = zip::ZipArchive::new(Cursor::new(bytes)).map_err(zip_error)?;
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..input.len() {
        let file = input.by_index_raw(index).map_err(zip_error)?;
        if removed.contains(file.name()) {
            continue;
        }
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(file.compression())
            .last_modified_time(file.last_modified().unwrap_or_default());
        let replacement = replacements.get(file.name()).copied();
        if file.is_dir() {
            let name = file.name().to_string();
            drop(file);
            output.add_directory(name, options).map_err(zip_error)?;
            continue;
        }
        match replacement {
            Some(body) => {
                let name = file.name().to_string();
                drop(file);
                output.start_file(name, options).map_err(zip_error)?;
                output.write_all(body)?;
            }
            None => output.raw_copy_file(file).map_err(zip_error)?,
        }
    }
    for (name, body) in additions {
        output.start_file(*name, zip::write::SimpleFileOptions::default()).map_err(zip_error)?;
        output.write_all(body)?;
    }
    Ok(output.finish().map_err(zip_error)?.into_inner())
}

/// Which tables one sheet gains and loses, worked out once by the apply pass.
#[derive(Debug, Clone, Default)]
struct TableWiring {
    added_rids: Vec<String>,
    removed_rids: BTreeSet<String>,
}

/// Turn one sheet's plan into the rows, widths and merges the writer applies.
fn prepare_sheet(
    plan: &XlsxSheetPlan,
    scan: &WorksheetScan,
    styles: &mut StyleTable,
    tables: &TableWiring,
    drawings: &DrawingWiring,
) -> Result<PreparedSheet, ConvertError> {
    let mut rows: BTreeMap<u32, PreparedRow> = BTreeMap::new();
    let mut lowest = (u32::MAX, u32::MAX);
    let mut highest = (0u32, 0u32);
    for cell in &plan.cells {
        let (row, column) = parse_address(&cell.address)?;
        lowest = (lowest.0.min(row), lowest.1.min(column));
        highest = (highest.0.max(row), highest.1.max(column));
        let style = if cell.clear_format {
            Some(0)
        } else {
            cell.format.as_ref().map(|format| styles.derive(scan.base_style(row, column), format))
        };
        let entry =
            rows.entry(row).or_insert_with(|| PreparedRow { row, ..PreparedRow::default() });
        // The last statement about one address wins, which is what a program
        // that writes a rectangle and then colours part of it means.
        match entry.cells.iter_mut().find(|one| one.column == column) {
            Some(existing) => {
                if cell.write.is_some() {
                    existing.write = cell.write.clone();
                }
                if style.is_some() {
                    existing.style = style;
                }
            }
            None => entry.cells.push(PreparedCell {
                address: cell.address.to_ascii_uppercase(),
                column,
                write: cell.write.clone(),
                style,
            }),
        }
    }
    for table in &plan.data_tables {
        let (row, column) = parse_address(table.range.split(':').next().unwrap_or(&table.range))?;
        let entry =
            rows.entry(row).or_insert_with(|| PreparedRow { row, ..PreparedRow::default() });
        let write = Some(XlsxCellEdit::SetDataTable {
            range: table.range.clone(),
            row_input: table.row_input.clone(),
            column_input: table.column_input.clone(),
        });
        match entry.cells.iter_mut().find(|one| one.column == column) {
            Some(existing) => existing.write = write,
            None => entry.cells.push(PreparedCell {
                address: table.range.split(':').next().unwrap_or(&table.range).to_ascii_uppercase(),
                column,
                write,
                style: None,
            }),
        }
    }
    for (row, height) in &plan.row_heights {
        if *row == 0 || *row > 1_048_576 || !height.is_finite() || *height < 0.0 {
            return Err(ConvertError::malformed("invalid XLSX row height"));
        }
        rows.entry(*row)
            .or_insert_with(|| PreparedRow { row: *row, ..PreparedRow::default() })
            .height = Some(*height);
    }
    let mut widths = BTreeMap::new();
    for (column, width) in &plan.column_widths {
        if *column == 0 || *column > 16_384 || !width.is_finite() || *width <= 0.0 {
            return Err(ConvertError::malformed("invalid XLSX column width"));
        }
        widths.insert(*column, *width);
    }

    let mut merges: Vec<String> = Vec::new();
    let mut seen: BTreeSet<String> = BTreeSet::new();
    let mut retired: BTreeSet<String> = BTreeSet::new();
    for reference in &plan.unmerges {
        let (start, end) = parse_region(reference)?;
        retired.insert(region_text(start, end));
    }
    for reference in scan.merges.iter().chain(plan.merges.iter()) {
        let (start, end) = parse_region(reference)?;
        let text = region_text(start, end);
        if retired.contains(&text) || !seen.insert(text.clone()) {
            continue;
        }
        merges.push(text);
    }

    let dimension = if lowest.0 == u32::MAX {
        None
    } else {
        let existing = scan.dimension.as_deref().and_then(|reference| parse_region(reference).ok());
        let (start, end) = match existing {
            Some((existing_start, existing_end)) => (
                (lowest.0.min(existing_start.0), lowest.1.min(existing_start.1)),
                (highest.0.max(existing_end.0), highest.1.max(existing_end.1)),
            ),
            None => (lowest, highest),
        };
        Some(region_text(start, end))
    };

    // A validation the plan states replaces whatever sits at the same ranges;
    // one with no type removes it and states nothing.
    let mut retired_validations: BTreeSet<String> = BTreeSet::new();
    let mut validations: Vec<String> = Vec::new();
    for rule in &plan.validations {
        retired_validations.insert(sqref_text(&rule.sqref));
        if !rule.kind.is_empty() {
            validations.push(validation_xml(rule));
        }
    }
    let kept_validations = scan
        .validation_sqrefs
        .iter()
        .filter(|sqref| !retired_validations.contains(&sqref_text(sqref)))
        .count();

    let mut retired_conditional_formats: BTreeSet<String> = BTreeSet::new();
    let mut clear_all_conditional_formats = false;
    for sqref in &plan.clear_conditional_formats {
        if sqref.is_empty() {
            clear_all_conditional_formats = true;
        } else {
            retired_conditional_formats.insert(sqref_text(sqref));
        }
    }
    let mut priority = if clear_all_conditional_formats { 0 } else { scan.highest_priority };
    let mut conditional_formats: Vec<String> = Vec::new();
    let mut last_dxf: Option<(&XlsxFormat, u32)> = None;
    for rule in &plan.conditional_formats {
        // A colour scale, data bar or icon set draws itself; the rest need a
        // differential format, and one with nothing in it would style nothing.
        let dxf_id = match rule.kind.as_str() {
            "colorScale" | "dataBar" | "iconSet" => None,
            _ => rule.format.as_ref().map(|format| {
                if let Some((previous, id)) = last_dxf
                    && previous == format
                {
                    return id;
                }
                let id = styles.intern_dxf(format);
                last_dxf = Some((format, id));
                id
            }),
        };
        let stated = if rule.priority > 0 {
            rule.priority
        } else {
            priority += 1;
            priority
        };
        conditional_formats.push(format!(
            "<conditionalFormatting sqref=\"{}\">{}</conditionalFormatting>",
            xml_text(&rule.sqref),
            conditional_rule_xml(rule, dxf_id, stated)
        ));
    }

    let table_part_count =
        scan.table_rids.iter().filter(|rid| !tables.removed_rids.contains(*rid)).count()
            + tables.added_rids.len();

    let mut ordered: Vec<PreparedRow> = rows.into_values().collect();
    for row in &mut ordered {
        row.cells.sort_by_key(|cell| cell.column);
    }
    Ok(PreparedSheet {
        structure_changed: !plan.delete_columns.is_empty() || plan.auto_filter.is_some(),
        rows: ordered,
        widths,
        merges,
        freeze: plan.freeze,
        properties: plan.properties.clone().unwrap_or_default(),
        dimension,
        has_merges_element: scan.has_merges_element,
        validations,
        retired_validations,
        kept_validations,
        has_validations_element: scan.has_validations_element,
        conditional_formats,
        retired_conditional_formats,
        clear_all_conditional_formats,
        added_table_rids: tables.added_rids.clone(),
        removed_table_rids: tables.removed_rids.clone(),
        table_part_count,
        has_table_parts_element: scan.has_table_parts_element,
        drawing_rid: drawings.drawing_rid.clone(),
        legacy_rid: drawings.legacy_rid.clone(),
        sparkline_extension: drawings.sparkline_extension.clone(),
        replace_sparklines: drawings.replace_sparklines,
    })
}

/// What one sheet's drawings, comments and sparklines need from the worksheet.
#[derive(Debug, Clone, Default)]
struct DrawingWiring {
    /// A drawing relationship the worksheet does not point at yet.
    drawing_rid: Option<String>,
    /// A legacy VML relationship the worksheet does not point at yet.
    legacy_rid: Option<String>,
    /// The rendered sparkline extension, empty when the plan clears them.
    sparkline_extension: String,
    /// Whether the sheet's sparkline groups are being replaced at all.
    replace_sparklines: bool,
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::spreadsheet::{
        XlsxBuildSheet, XlsxBuildWorkbook, XlsxValue, archive_parts, commit_archive_raw, xlsx_build,
    };

    fn text_cell(value: &str) -> crate::spreadsheet::XlsxBuildCell {
        crate::spreadsheet::XlsxBuildCell {
            value: Some(XlsxValue::String(value.into())),
            ..Default::default()
        }
    }

    fn workbook() -> Vec<u8> {
        xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet {
                name: "Data".into(),
                rows: vec![
                    vec![text_cell("Status"), text_cell("Owner")],
                    vec![text_cell("Won"), text_cell("Ana")],
                ],
                ..Default::default()
            }],
            styles: vec![],
        })
        .unwrap()
    }

    fn part(bytes: &[u8], name: &str) -> String {
        String::from_utf8(archive_parts(bytes).unwrap()[name].clone()).unwrap()
    }

    fn header_format() -> XlsxFormat {
        XlsxFormat {
            fill: Some("FF005B8E".into()),
            bold: Some(true),
            font_color: Some("FFFFFFFF".into()),
            ..Default::default()
        }
    }

    #[test]
    fn a_plan_writes_values_formats_widths_heights_merges_and_frozen_panes() {
        let input = workbook();
        let plan = XlsxPlan {
            sheet_ops: vec![XlsxSheetOp::Add { name: "Summary".into() }],
            sheets: vec![XlsxSheetPlan {
                name: "Summary".into(),
                cells: vec![
                    XlsxPlanCell {
                        address: "A1".into(),
                        write: Some(XlsxCellEdit::SetValue(XlsxValue::String("Report".into()))),
                        format: Some(header_format()),
                        ..Default::default()
                    },
                    XlsxPlanCell {
                        address: "B1".into(),
                        write: None,
                        format: Some(header_format()),
                        ..Default::default()
                    },
                    XlsxPlanCell {
                        address: "A2".into(),
                        write: Some(XlsxCellEdit::SetValue(XlsxValue::Number(0.42))),
                        format: Some(XlsxFormat {
                            number_format: Some("0.0%".into()),
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    XlsxPlanCell {
                        address: "B2".into(),
                        write: Some(XlsxCellEdit::SetFormula("A2*2".into())),
                        format: None,
                        ..Default::default()
                    },
                ],
                row_heights: vec![(1, 30.0)],
                column_widths: vec![(1, 28.5)],
                merges: vec!["A1:B1".into()],
                freeze: Some(XlsxFreeze { rows: 1, columns: 0 }),
                ..Default::default()
            }],
            full_calc_on_load: true,
            ..Default::default()
        };
        let (output, ledger) = xlsx_apply_plan(&input, &plan).unwrap();

        let sheet = part(&output, "xl/worksheets/sheet2.xml");
        assert!(sheet.contains("<mergeCells count=\"1\"><mergeCell ref=\"A1:B1\"/></mergeCells>"));
        assert!(sheet.contains("state=\"frozen\""), "{sheet}");
        assert!(sheet.contains("ySplit=\"1\""), "{sheet}");
        assert!(sheet.contains("ht=\"30\""), "{sheet}");
        assert!(sheet.contains("width=\"28.5\""), "{sheet}");
        assert!(sheet.contains("<f>A2*2</f>"), "{sheet}");
        assert!(sheet.contains("<v>0.42</v>"), "{sheet}");

        let styles = part(&output, "xl/styles.xml");
        assert!(styles.contains("FF005B8E"), "{styles}");
        assert!(styles.contains("<b/>"), "{styles}");
        assert!(styles.contains("0.0%"), "{styles}");
        // Two cells asked for the same header format, so the workbook gains one
        // font, one fill and one cell format, not two of each.
        assert_eq!(styles.matches("FF005B8E").count(), 1, "{styles}");

        let book = part(&output, "xl/workbook.xml");
        assert!(book.contains("fullCalcOnLoad=\"1\""), "{book}");
        assert!(book.contains("name=\"Summary\""), "{book}");
        assert!(
            ledger
                .entries
                .iter()
                .any(|entry| entry.part == "xl/styles.xml" && !entry.byte_identical)
        );
        crate::formats::parse_with_source(&output, crate::Format::Excel).unwrap();
    }

    #[test]
    fn a_plan_renames_moves_and_deletes_sheets() {
        let input = workbook();
        let (added, _) = xlsx_apply_plan(
            &input,
            &XlsxPlan {
                sheet_ops: vec![
                    XlsxSheetOp::Add { name: "Second".into() },
                    XlsxSheetOp::Add { name: "Third".into() },
                ],
                ..Default::default()
            },
        )
        .unwrap();
        let (moved, _) = xlsx_apply_plan(
            &added,
            &XlsxPlan {
                sheet_ops: vec![
                    XlsxSheetOp::Rename { name: "Second".into(), new_name: "Middle".into() },
                    XlsxSheetOp::Move { name: "Third".into(), index: 0 },
                ],
                ..Default::default()
            },
        )
        .unwrap();
        let book = part(&moved, "xl/workbook.xml");
        let order: Vec<&str> = ["Third", "Data", "Middle"]
            .into_iter()
            .filter(|name| book.contains(&format!("name=\"{name}\"")))
            .collect();
        assert_eq!(order, vec!["Third", "Data", "Middle"]);
        assert!(book.find("Third").unwrap() < book.find("Data").unwrap(), "{book}");

        let (deleted, _) = xlsx_apply_plan(
            &moved,
            &XlsxPlan {
                sheet_ops: vec![XlsxSheetOp::Delete { name: "Middle".into() }],
                ..Default::default()
            },
        )
        .unwrap();
        let book = part(&deleted, "xl/workbook.xml");
        assert!(!book.contains("name=\"Middle\""), "{book}");
        assert!(!archive_parts(&deleted).unwrap().contains_key("xl/worksheets/sheet2.xml"));
        crate::formats::parse_with_source(&deleted, crate::Format::Excel).unwrap();
    }

    #[test]
    fn a_format_merges_onto_the_style_the_cell_already_has() {
        let input = workbook();
        let bold = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                cells: vec![XlsxPlanCell {
                    address: "A1".into(),
                    write: None,
                    format: Some(XlsxFormat { bold: Some(true), ..Default::default() }),
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let (once, _) = xlsx_apply_plan(&input, &bold).unwrap();
        let italic = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                cells: vec![XlsxPlanCell {
                    address: "A1".into(),
                    write: None,
                    format: Some(XlsxFormat { italic: Some(true), ..Default::default() }),
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let (twice, _) = xlsx_apply_plan(&once, &italic).unwrap();
        let styles = part(&twice, "xl/styles.xml");
        assert!(styles.contains("<b/><i/>") || styles.contains("<i/><b/>"), "{styles}");
    }

    #[test]
    fn a_plan_writes_validations_conditional_formats_and_names() {
        let input = workbook();
        let plan = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                validations: vec![XlsxValidation {
                    sqref: "A2:A20".into(),
                    kind: "list".into(),
                    formula1: "\"Won,Lost,Open\"".into(),
                    allow_blank: true,
                    in_cell_dropdown: true,
                    error_title: "Pick one".into(),
                    error: "Use Won, Lost or Open.".into(),
                    error_style: "stop".into(),
                    ..Default::default()
                }],
                conditional_formats: vec![
                    XlsxConditionalFormat {
                        sqref: "B2:B20".into(),
                        kind: "cellIs".into(),
                        operator: "greaterThan".into(),
                        formulas: vec!["100".into()],
                        format: Some(XlsxFormat {
                            fill: Some("FFFFC7CE".into()),
                            bold: Some(true),
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    XlsxConditionalFormat {
                        sqref: "C2:C20".into(),
                        kind: "colorScale".into(),
                        colors: vec!["FFF8696B".into(), "FF63BE7B".into()],
                        cfvos: vec![
                            XlsxCfvo { kind: "min".into(), value: String::new() },
                            XlsxCfvo { kind: "max".into(), value: String::new() },
                        ],
                        ..Default::default()
                    },
                    XlsxConditionalFormat {
                        sqref: "D2:D20".into(),
                        kind: "top10".into(),
                        rank: 3,
                        format: Some(XlsxFormat { bold: Some(true), ..Default::default() }),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            defined_names: vec![XlsxDefinedNameOp {
                name: "StatusColumn".into(),
                formula: Some("Data!$A$2:$A$20".into()),
                local_sheet_id: None,
                comment: String::new(),
            }],
            ..Default::default()
        };
        let (output, _) = xlsx_apply_plan(&input, &plan).unwrap();

        let sheet = part(&output, "xl/worksheets/sheet1.xml");
        assert!(sheet.contains("type=\"list\""), "{sheet}");
        assert!(sheet.contains("sqref=\"A2:A20\""), "{sheet}");
        assert!(sheet.contains("<formula1>&quot;Won,Lost,Open&quot;</formula1>"), "{sheet}");
        assert!(sheet.contains("type=\"cellIs\" dxfId=\"0\""), "{sheet}");
        assert!(sheet.contains("operator=\"greaterThan\""), "{sheet}");
        assert!(sheet.contains("<colorScale>"), "{sheet}");
        assert!(sheet.contains("type=\"top10\""), "{sheet}");
        assert!(sheet.contains("rank=\"3\""), "{sheet}");
        // Schema order: conditional formatting before validations.
        assert!(
            sheet.find("<conditionalFormatting").unwrap() < sheet.find("<dataValidations").unwrap(),
            "{sheet}"
        );

        let styles = part(&output, "xl/styles.xml");
        assert!(styles.contains("<dxfs count=\"2\">"), "{styles}");
        // A dxf states its fill as bgColor, not fgColor.
        assert!(styles.contains("<bgColor rgb=\"FFFFC7CE\"/>"), "{styles}");

        let book = part(&output, "xl/workbook.xml");
        assert!(
            book.contains("<definedName name=\"StatusColumn\">Data!$A$2:$A$20</definedName>"),
            "{book}"
        );
    }

    #[test]
    fn a_second_plan_replaces_a_validation_and_deletes_a_name() {
        let input = workbook();
        let first = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                validations: vec![XlsxValidation {
                    sqref: "A2:A20".into(),
                    kind: "list".into(),
                    formula1: "\"Won,Lost\"".into(),
                    in_cell_dropdown: true,
                    ..Default::default()
                }],
                ..Default::default()
            }],
            defined_names: vec![XlsxDefinedNameOp {
                name: "Doomed".into(),
                formula: Some("Data!$A$1".into()),
                local_sheet_id: None,
                comment: String::new(),
            }],
            ..Default::default()
        };
        let (once, _) = xlsx_apply_plan(&input, &first).unwrap();
        let second = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                validations: vec![
                    XlsxValidation {
                        sqref: "A2:A20".into(),
                        kind: "whole".into(),
                        operator: "between".into(),
                        formula1: "1".into(),
                        formula2: "9".into(),
                        ..Default::default()
                    },
                    XlsxValidation { sqref: "B2:B20".into(), ..Default::default() },
                ],
                ..Default::default()
            }],
            defined_names: vec![XlsxDefinedNameOp {
                name: "Doomed".into(),
                formula: None,
                local_sheet_id: None,
                comment: String::new(),
            }],
            ..Default::default()
        };
        let (twice, _) = xlsx_apply_plan(&once, &second).unwrap();
        let sheet = part(&twice, "xl/worksheets/sheet1.xml");
        assert_eq!(sheet.matches("<dataValidation ").count(), 1, "{sheet}");
        assert!(sheet.contains("type=\"whole\""), "{sheet}");
        assert!(!sheet.contains("type=\"list\""), "{sheet}");
        assert!(sheet.contains("<dataValidations count=\"1\">"), "{sheet}");
        let book = part(&twice, "xl/workbook.xml");
        assert!(!book.contains("Doomed"), "{book}");
    }

    #[test]
    fn a_plan_adds_edits_and_deletes_a_table() {
        let input = workbook();
        let add = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                tables: vec![XlsxTableOp::Add {
                    name: "Deals".into(),
                    reference: "A1:B2".into(),
                    has_headers: true,
                    style: "TableStyleMedium9".into(),
                    columns: vec!["Status".into(), "Owner".into()],
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let (once, _) = xlsx_apply_plan(&input, &add).unwrap();
        let table = part(&once, "xl/tables/table1.xml");
        assert!(table.contains("name=\"Deals\""), "{table}");
        assert!(table.contains("ref=\"A1:B2\""), "{table}");
        assert!(table.contains("TableStyleMedium9"), "{table}");
        assert!(table.contains("<tableColumns count=\"2\">"), "{table}");
        let sheet = part(&once, "xl/worksheets/sheet1.xml");
        assert!(sheet.contains("<tableParts count=\"1\">"), "{sheet}");
        let rels = part(&once, "xl/worksheets/_rels/sheet1.xml.rels");
        assert!(rels.contains("../tables/table1.xml"), "{rels}");
        let types = part(&once, "[Content_Types].xml");
        assert!(types.contains("/xl/tables/table1.xml"), "{types}");

        let edit = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                tables: vec![
                    XlsxTableOp::Resize { name: "Deals".into(), reference: "A1:C4".into() },
                    XlsxTableOp::AddColumn {
                        name: "Deals".into(),
                        column: "Value".into(),
                        index: None,
                    },
                    XlsxTableOp::SetProperties {
                        name: "Deals".into(),
                        new_name: Some("Pipeline".into()),
                        style: Some("TableStyleLight1".into()),
                        show_headers: None,
                        show_totals: Some(true),
                        show_banded_columns: Some(true),
                        show_filter_button: None,
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let (twice, _) = xlsx_apply_plan(&once, &edit).unwrap();
        let table = part(&twice, "xl/tables/table1.xml");
        assert!(table.contains("ref=\"A1:C4\""), "{table}");
        assert!(table.contains("name=\"Pipeline\""), "{table}");
        assert!(table.contains("displayName=\"Pipeline\""), "{table}");
        assert!(table.contains("TableStyleLight1"), "{table}");
        assert!(table.contains("totalsRowCount=\"1\""), "{table}");
        assert!(table.contains("<tableColumns count=\"3\">"), "{table}");
        assert!(table.contains("name=\"Value\""), "{table}");

        let drop = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                tables: vec![XlsxTableOp::Delete { name: "Pipeline".into() }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let (thrice, _) = xlsx_apply_plan(&twice, &drop).unwrap();
        let parts = archive_parts(&thrice).unwrap();
        assert!(!parts.contains_key("xl/tables/table1.xml"));
        let sheet = part(&thrice, "xl/worksheets/sheet1.xml");
        assert!(!sheet.contains("<tablePart"), "{sheet}");
        let types = part(&thrice, "[Content_Types].xml");
        assert!(!types.contains("/xl/tables/table1.xml"), "{types}");
    }

    /// A one-pixel PNG, so the image path has real bytes without a fixture.
    const PNG: [u8; 67] = [
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F,
        0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00,
        0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49,
        0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];

    #[test]
    fn a_plan_draws_a_picture_a_shape_a_chart_a_sparkline_a_note_and_a_theme() {
        let bytes = workbook();
        let (output, _) = xlsx_apply_plan(
            &bytes,
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    images: vec![XlsxDrawingImage {
                        name: "Logo".into(),
                        anchor: crate::spreadsheet_drawing::XlsxAnchor {
                            from_row: 0,
                            from_column: 4,
                            to_row: 4,
                            to_column: 6,
                            ..Default::default()
                        },
                        alt: "The logo".into(),
                        bytes: PNG.to_vec(),
                        extension: "png".into(),
                    }],
                    shapes: vec![XlsxDrawingShape {
                        name: "Badge".into(),
                        geometry: "ellipse".into(),
                        fill: "FF005B8E".into(),
                        text: "Draft".into(),
                        ..Default::default()
                    }],
                    charts: vec![XlsxChart {
                        name: "Deals".into(),
                        kind: "bar".into(),
                        title: "Deals".into(),
                        legend: "r".into(),
                        series: vec![crate::spreadsheet_drawing::XlsxChartSeries {
                            name: "Count".into(),
                            categories: "Data!$A$2:$A$3".into(),
                            values: "Data!$B$2:$B$3".into(),
                            ..Default::default()
                        }],
                        ..Default::default()
                    }],
                    sparkline_groups: vec![XlsxSparklineGroup {
                        kind: "column".into(),
                        color: "FF638EC6".into(),
                        sparklines: vec![("Data!B2:C2".into(), "D2".into())],
                        ..Default::default()
                    }],
                    comments: vec![
                        XlsxComment {
                            cell: "A2".into(),
                            author: "JJ".into(),
                            messages: vec!["A plain note".into()],
                            ..Default::default()
                        },
                        XlsxComment {
                            cell: "B2".into(),
                            author: "JJ".into(),
                            messages: vec!["Check this".into(), "Checked".into()],
                            threaded: true,
                            done: true,
                        },
                    ],
                    ..Default::default()
                }],
                theme: Some(crate::spreadsheet_drawing::XlsxTheme {
                    name: "Deal".into(),
                    colors: vec![("accent1".into(), "FF005B8E".into())],
                    minor_font: "Aptos".into(),
                    ..Default::default()
                }),
                ..Default::default()
            },
        )
        .expect("apply");
        let parts = archive_parts(&output).expect("parts");
        let named = |name: &str| String::from_utf8_lossy(parts.get(name).expect(name)).into_owned();

        let drawing = named("xl/drawings/drawing1.xml");
        assert!(drawing.contains("name=\"Logo\""), "{drawing}");
        assert!(drawing.contains("prst=\"ellipse\""), "{drawing}");
        assert!(drawing.contains("<xdr:graphicFrame"), "{drawing}");
        assert!(parts.contains_key("xl/media/image1.png"), "the picture bytes are missing");
        assert!(named("xl/charts/chart1.xml").contains("<c:barChart>"));

        let sheet = named("xl/worksheets/sheet1.xml");
        assert!(sheet.contains("<drawing r:id="), "{sheet}");
        assert!(sheet.contains("<legacyDrawing r:id="), "{sheet}");
        assert!(sheet.contains("x14:sparklineGroup"), "{sheet}");
        assert!(sheet.contains("<xm:sqref>D2</xm:sqref>"), "{sheet}");

        let comments = named("xl/comments1.xml");
        assert!(comments.contains("A plain note"), "{comments}");
        assert!(comments.contains("Check this\nChecked"), "{comments}");
        assert!(named("xl/threadedComments/threadedComment1.xml").contains("done=\"1\""));
        assert!(named("xl/persons/person.xml").contains("JJ"));
        assert!(named("xl/drawings/vmlDrawing1.vml").contains("ObjectType=\"Note\""));

        let theme = named("xl/theme/theme1.xml");
        assert!(theme.contains("val=\"005B8E\""), "{theme}");
        assert!(theme.contains("typeface=\"Aptos\""), "{theme}");

        // The reader gives every one of them back.
        let read = crate::to_document_with_source(&output, crate::Format::Excel).expect("reread");
        let sheet_node = read
            .source
            .nodes
            .iter()
            .find(|node| node.locator.kind == crate::model::SourceNodeKind::Sheet)
            .expect("a sheet");
        let Some(crate::model::SourceMetadata::Sheet {
            notes,
            comments: threads,
            drawings: objects,
            sparklines,
            ..
        }) = &sheet_node.metadata
        else {
            panic!("the sheet carries no metadata");
        };
        assert_eq!(notes, &vec!["A2|JJ|A plain note".to_string()]);
        assert_eq!(threads, &vec!["B2|JJ|done|Check this / Checked".to_string()]);
        assert!(objects.contains(&"image|Logo".to_string()), "{objects:?}");
        assert!(objects.contains(&"shape|Badge".to_string()), "{objects:?}");
        assert!(objects.contains(&"chart|Deals".to_string()), "{objects:?}");
        assert_eq!(sparklines, &vec!["column|Data!B2:C2|D2".to_string()]);

        let types = named("[Content_Types].xml");
        assert!(types.contains("Extension=\"png\""), "{types}");
        assert!(types.contains("Extension=\"vml\""), "{types}");
        assert!(types.contains("/xl/charts/chart1.xml"), "{types}");

        // Everything again, on the workbook that came back: names win, so the
        // sheet keeps one of each rather than gaining a second.
        let (twice, _) = xlsx_apply_plan(
            &output,
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    shapes: vec![XlsxDrawingShape {
                        name: "Badge".into(),
                        geometry: "rect".into(),
                        ..Default::default()
                    }],
                    charts: vec![XlsxChart {
                        name: "Deals".into(),
                        remove: true,
                        ..Default::default()
                    }],
                    comments: vec![XlsxComment { cell: "A2".into(), ..Default::default() }],
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .expect("apply twice");
        let parts = archive_parts(&twice).expect("parts");
        let drawing =
            String::from_utf8_lossy(parts.get("xl/drawings/drawing1.xml").expect("drawing"))
                .into_owned();
        assert_eq!(drawing.matches("name=\"Badge\"").count(), 1, "{drawing}");
        assert!(drawing.contains("prst=\"rect\""), "{drawing}");
        assert!(!drawing.contains("<xdr:graphicFrame"), "the chart should be gone: {drawing}");
        let comments =
            String::from_utf8_lossy(parts.get("xl/comments1.xml").expect("comments")).into_owned();
        assert!(!comments.contains("A plain note"), "the note should be gone: {comments}");
        assert!(comments.contains("Check this"), "the thread should stay: {comments}");
    }

    #[test]
    fn a_plan_refuses_a_sheet_the_workbook_does_not_have() {
        let error = xlsx_apply_plan(
            &workbook(),
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan { name: "Nowhere".into(), ..Default::default() }],
                ..Default::default()
            },
        )
        .unwrap_err();
        assert!(error.to_string().contains("Nowhere"), "{error}");
    }

    #[test]
    fn a_plan_writes_sparkline_marker_options_and_preserves_existing_cells() {
        let input = workbook();
        let before = crate::spreadsheet::archive_parts(&input).unwrap();
        let (output, _) = xlsx_apply_plan(
            &input,
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    sparkline_groups: vec![XlsxSparklineGroup {
                        kind: "line".into(),
                        color: "FF2563EB".into(),
                        show_markers: true,
                        marker_high: true,
                        marker_low: true,
                        show_axis: true,
                        sparklines: vec![("Data!A1:B1".into(), "C1".into())],
                        ..Default::default()
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .unwrap();
        let parts = crate::spreadsheet::archive_parts(&output).unwrap();
        let sheet = String::from_utf8_lossy(parts.get("xl/worksheets/sheet1.xml").expect("sheet"));
        assert!(sheet.contains("markers=\"1\""), "{sheet}");
        assert!(sheet.contains("high=\"1\""), "{sheet}");
        assert!(sheet.contains("displayXAxis=\"1\""), "{sheet}");
        assert!(sheet.contains("<xm:sqref>C1</xm:sqref>"), "{sheet}");
        assert_eq!(before["xl/workbook.xml"], parts["xl/workbook.xml"]);
    }

    #[test]
    fn a_plan_sets_the_active_sheet_and_clears_a_cell_format() {
        let (output, _) = xlsx_apply_plan(
            &workbook(),
            &XlsxPlan {
                sheet_ops: vec![XlsxSheetOp::Add { name: "Summary".into() }],
                active_sheet: Some("Summary".into()),
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    cells: vec![
                        XlsxPlanCell {
                            address: "A1".into(),
                            format: Some(XlsxFormat { bold: Some(true), ..Default::default() }),
                            ..Default::default()
                        },
                        XlsxPlanCell {
                            address: "A1".into(),
                            clear_format: true,
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .unwrap();
        let workbook_xml = part(&output, "xl/workbook.xml");
        assert!(workbook_xml.contains("activeTab=\"1\""), "{workbook_xml}");
        let sheet = part(&output, "xl/worksheets/sheet1.xml");
        assert!(!sheet.contains(" s=\""), "{sheet}");
    }

    #[test]
    fn a_plan_writes_a_data_table_and_table_band_and_filter_flags() {
        let add = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                tables: vec![XlsxTableOp::Add {
                    name: "Deals".into(),
                    reference: "A1:B2".into(),
                    has_headers: true,
                    style: "TableStyleMedium2".into(),
                    columns: vec!["Status".into(), "Owner".into()],
                }],
                data_tables: vec![XlsxDataTable {
                    range: "D2:E4".into(),
                    row_input: "C1".into(),
                    column_input: "B1".into(),
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let (once, _) = xlsx_apply_plan(&workbook(), &add).unwrap();
        let sheet = part(&once, "xl/worksheets/sheet1.xml");
        assert!(sheet.contains("t=\"dataTable\""), "{sheet}");
        assert!(sheet.contains("ref=\"D2:E4\""), "{sheet}");
        let (twice, _) = xlsx_apply_plan(
            &once,
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    tables: vec![XlsxTableOp::SetProperties {
                        name: "Deals".into(),
                        new_name: None,
                        style: None,
                        show_headers: None,
                        show_totals: None,
                        show_banded_columns: Some(true),
                        show_filter_button: Some(false),
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .unwrap();
        let table = part(&twice, "xl/tables/table1.xml");
        assert!(table.contains("showColumnStripes=\"1\""), "{table}");
        assert!(!table.contains("<autoFilter"), "{table}");
    }

    #[test]
    fn a_plan_renames_a_table_then_sets_banded_columns_on_the_new_name() {
        let (twice, _) = xlsx_apply_plan(
            &workbook(),
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    tables: vec![
                        XlsxTableOp::Add {
                            name: "Deals".into(),
                            reference: "A1:B2".into(),
                            has_headers: true,
                            style: "TableStyleMedium2".into(),
                            columns: vec!["Status".into(), "Owner".into()],
                        },
                        XlsxTableOp::AddColumn {
                            name: "Deals".into(),
                            column: "Reviewed".into(),
                            index: None,
                        },
                        XlsxTableOp::SetProperties {
                            name: "Deals".into(),
                            new_name: Some("DealTable".into()),
                            style: None,
                            show_headers: None,
                            show_totals: None,
                            show_banded_columns: None,
                            show_filter_button: None,
                        },
                        XlsxTableOp::SetProperties {
                            name: "DealTable".into(),
                            new_name: None,
                            style: None,
                            show_headers: None,
                            show_totals: None,
                            show_banded_columns: Some(true),
                            show_filter_button: Some(false),
                        },
                    ],
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .unwrap();
        let table = part(&twice, "xl/tables/table1.xml");
        assert!(table.contains("name=\"DealTable\""), "{table}");
        assert!(table.contains("showColumnStripes=\"1\""), "{table}");
        assert!(!table.contains("<autoFilter"), "{table}");
    }

    #[test]
    fn a_plan_writes_an_extent_anchor_and_chart_axis_styles() {
        let (output, _) = xlsx_apply_plan(
            &workbook(),
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    charts: vec![XlsxChart {
                        name: "Trend".into(),
                        kind: "line".into(),
                        title: "Trend".into(),
                        title_typeface: "Arial".into(),
                        y_axis_number_format: "0.0".into(),
                        series: vec![crate::spreadsheet_drawing::XlsxChartSeries {
                            name: "Count".into(),
                            categories: "Data!$A$2:$A$2".into(),
                            values: "Data!$B$2:$B$2".into(),
                            ..Default::default()
                        }],
                        anchor: crate::spreadsheet_drawing::XlsxAnchor {
                            from_row: 0,
                            from_column: 4,
                            one_cell: true,
                            extent_cx: 2_000_000,
                            extent_cy: 1_000_000,
                            ..Default::default()
                        },
                        ..Default::default()
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .unwrap();
        let drawing = part(&output, "xl/drawings/drawing1.xml");
        assert!(drawing.contains("<xdr:oneCellAnchor>"), "{drawing}");
        let chart = part(&output, "xl/charts/chart1.xml");
        assert!(chart.contains("typeface=\"Arial\""), "{chart}");
        assert!(chart.contains("formatCode=\"0.0\""), "{chart}");
    }

    #[test]
    fn drawing_relationship_ids_do_not_collide_with_existing_ids() {
        let input = workbook();
        let rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdGlindaDrawing1" Type="urn:existing" Target="../custom/existing.xml"/></Relationships>"#;
        let with_collision = commit_archive_raw(
            &input,
            &BTreeMap::new(),
            &[("xl/worksheets/_rels/sheet1.xml.rels", rels.as_slice())],
        )
        .unwrap();
        let (output, _) = xlsx_apply_plan(
            &with_collision,
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    shapes: vec![XlsxDrawingShape {
                        name: "Badge".into(),
                        geometry: "rect".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .unwrap();
        let rels = part(&output, "xl/worksheets/_rels/sheet1.xml.rels");
        assert_eq!(rels.matches("Id=\"rIdGlindaDrawing1\"").count(), 1, "{rels}");
        assert_eq!(rels.matches("Id=\"rIdGlindaDrawing2\"").count(), 1, "{rels}");
    }

    #[test]
    fn a_plan_replaces_sparkline_groups_and_drops_the_omitted_one() {
        let first = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                sparkline_groups: vec![
                    XlsxSparklineGroup {
                        kind: "column".into(),
                        sparklines: vec![("Data!A1:B1".into(), "C1".into())],
                        ..Default::default()
                    },
                    XlsxSparklineGroup {
                        kind: "line".into(),
                        sparklines: vec![("Data!A2:B2".into(), "C2".into())],
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let (once, _) = xlsx_apply_plan(&workbook(), &first).unwrap();
        let (twice, _) = xlsx_apply_plan(
            &once,
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    sparkline_groups: vec![XlsxSparklineGroup {
                        kind: "line".into(),
                        sparklines: vec![("Data!A2:B2".into(), "C2".into())],
                        ..Default::default()
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .unwrap();
        let sheet = part(&twice, "xl/worksheets/sheet1.xml");
        assert_eq!(sheet.matches("<x14:sparklineGroup ").count(), 1, "{sheet}");
        assert!(sheet.contains("<xm:sqref>C2</xm:sqref>"), "{sheet}");
        assert!(!sheet.contains("<xm:sqref>C1</xm:sqref>"), "{sheet}");
    }

    #[test]
    fn a_plan_rewrites_a_chart_without_the_deleted_series() {
        let add = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                charts: vec![XlsxChart {
                    name: "Deals".into(),
                    kind: "bar".into(),
                    series: vec![
                        crate::spreadsheet_drawing::XlsxChartSeries {
                            name: "Count".into(),
                            categories: "Data!$A$2:$A$3".into(),
                            values: "Data!$B$2:$B$3".into(),
                            ..Default::default()
                        },
                        crate::spreadsheet_drawing::XlsxChartSeries {
                            name: "Share".into(),
                            categories: "Data!$A$2:$A$3".into(),
                            values: "Data!$C$2:$C$3".into(),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        let (once, _) = xlsx_apply_plan(&workbook(), &add).unwrap();
        let (twice, _) = xlsx_apply_plan(
            &once,
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    charts: vec![XlsxChart {
                        name: "Deals".into(),
                        kind: "bar".into(),
                        series: vec![crate::spreadsheet_drawing::XlsxChartSeries {
                            name: "Count".into(),
                            categories: "Data!$A$2:$A$3".into(),
                            values: "Data!$B$2:$B$3".into(),
                            ..Default::default()
                        }],
                        ..Default::default()
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .unwrap();
        let chart = part(&twice, "xl/charts/chart1.xml");
        assert_eq!(chart.matches("<c:ser>").count(), 1, "{chart}");
        assert!(chart.contains("<c:v>Count</c:v>"), "{chart}");
        assert!(!chart.contains("<c:v>Share</c:v>"), "{chart}");
    }

    #[test]
    fn a_plan_copies_a_cell_format_without_touching_the_value() {
        let styled = XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                cells: vec![
                    XlsxPlanCell {
                        address: "A1".into(),
                        write: Some(XlsxCellEdit::SetValue(XlsxValue::String("Keep".into()))),
                        format: Some(XlsxFormat {
                            bold: Some(true),
                            fill: Some("FF005B8E".into()),
                            ..Default::default()
                        }),
                        ..Default::default()
                    },
                    XlsxPlanCell {
                        address: "B1".into(),
                        write: Some(XlsxCellEdit::SetValue(XlsxValue::String("Plain".into()))),
                        ..Default::default()
                    },
                ],
                ..Default::default()
            }],
            ..Default::default()
        };
        let (once, _) = xlsx_apply_plan(&workbook(), &styled).unwrap();
        let (twice, _) = xlsx_apply_plan(
            &once,
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    cells: vec![XlsxPlanCell {
                        address: "B1".into(),
                        format: Some(XlsxFormat {
                            bold: Some(true),
                            fill: Some("FF005B8E".into()),
                            ..Default::default()
                        }),
                        ..Default::default()
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .unwrap();
        let read = crate::to_document_with_source(&twice, crate::Format::Excel).unwrap();
        let cell = |address: &str| {
            read.source.nodes.iter().find_map(|node| match &node.metadata {
                Some(crate::model::SourceMetadata::Cell(cell)) if cell.address == address => {
                    Some(cell.as_ref())
                }
                _ => None,
            })
        };
        let a1 = cell("A1").expect("A1");
        let b1 = cell("B1").expect("B1");
        assert_eq!(b1.raw_value, "Plain");
        assert_eq!(a1.style.as_ref().map(|style| style.bold), Some(true));
        assert_eq!(b1.style.as_ref().map(|style| style.bold), Some(true));
    }

    #[test]
    fn a_plan_deletes_worksheet_columns_and_sets_the_auto_filter() {
        let input = xlsx_build(&XlsxBuildWorkbook {
            sheets: vec![XlsxBuildSheet {
                name: "Data".into(),
                rows: vec![
                    vec![
                        text_cell("Order"),
                        text_cell(""),
                        text_cell("Amount"),
                        text_cell("Total"),
                    ],
                    vec![
                        text_cell("A-100"),
                        text_cell("drop"),
                        crate::spreadsheet::XlsxBuildCell {
                            value: Some(XlsxValue::Number(125.0)),
                            ..Default::default()
                        },
                        crate::spreadsheet::XlsxBuildCell {
                            formula: Some("A2+C2".into()),
                            ..Default::default()
                        },
                    ],
                ],
                ..Default::default()
            }],
            styles: vec![],
        })
        .unwrap();
        let (output, ledger) = xlsx_apply_plan(
            &input,
            &XlsxPlan {
                sheets: vec![XlsxSheetPlan {
                    name: "Data".into(),
                    delete_columns: vec![2],
                    auto_filter: Some("A1:C2".into()),
                    ..Default::default()
                }],
                ..Default::default()
            },
        )
        .unwrap();
        let sheet = part(&output, "xl/worksheets/sheet1.xml");
        assert!(sheet.contains("<autoFilter ref=\"A1:C2\"/>"), "{sheet}");
        assert!(!sheet.contains("drop"), "{sheet}");
        assert!(sheet.contains("r=\"B1\""), "{sheet}");
        assert!(sheet.contains("r=\"C2\""), "{sheet}");
        assert!(sheet.contains("<f>A2+B2</f>"), "{sheet}");
        assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1);
    }
}

#[cfg(test)]
mod plan_cost_tests {
    use super::*;
    use crate::spreadsheet::{XlsxValue, archive_parts, commit_archive_raw, xlsx_compare_packages};
    use std::io::Write;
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

    /// A valid workbook with `cells` populated cells and `fillers` unrelated
    /// incompressible parts, standing in for drawings, media and macro streams.
    fn workbook(cells: u32, fillers: u32, filler_bytes: usize) -> Vec<u8> {
        let mut sheet = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#,
        );
        for row in 1..=cells {
            sheet.push_str(&format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c></row>"#));
        }
        sheet.push_str("</sheetData></worksheet>");
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default();
        {
            let mut add = |name: &str, body: &[u8]| {
                writer.start_file(name, options).unwrap();
                writer.write_all(body).unwrap();
            };
            add("[Content_Types].xml", br#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/octet-stream"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#);
            add("_rels/.rels", br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#);
            add("xl/workbook.xml", br#"<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#);
            add("xl/_rels/workbook.xml.rels", br#"<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#);
            add("xl/styles.xml", br#"<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><name val="Aptos"/><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>"#);
            add("xl/worksheets/sheet1.xml", sheet.as_bytes());
            let mut state = 0x2545_f491_4f6c_dd1du64;
            let mut body = vec![0u8; filler_bytes];
            for index in 0..fillers {
                for byte in body.iter_mut() {
                    state ^= state << 13;
                    state ^= state >> 7;
                    state ^= state << 17;
                    *byte = (state >> 24) as u8;
                }
                add(&format!("custom/blob{index}.bin"), &body);
            }
        }
        writer.finish().unwrap().into_inner()
    }

    fn plan(cells: u32) -> XlsxPlan {
        XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                cells: (1..=cells)
                    .map(|row| XlsxPlanCell {
                        address: format!("C{row}"),
                        write: Some(XlsxCellEdit::SetValue(XlsxValue::Number(row as f64))),
                        format: Some(XlsxFormat {
                            fill: Some("FF005B8E".into()),
                            bold: Some(true),
                            ..Default::default()
                        }),
                        ..Default::default()
                    })
                    .collect(),
                ..Default::default()
            }],
            ..Default::default()
        }
    }

    /// Tables, validations, conditional formats and names on the same sheet
    /// still cost one archive pass, and each rule costs a constant amount.
    fn object_plan(rules: u32) -> XlsxPlan {
        XlsxPlan {
            sheets: vec![XlsxSheetPlan {
                name: "Data".into(),
                validations: (1..=rules)
                    .map(|row| XlsxValidation {
                        sqref: format!("E{row}"),
                        kind: "list".into(),
                        formula1: "\"Won,Lost\"".into(),
                        allow_blank: true,
                        in_cell_dropdown: true,
                        ..Default::default()
                    })
                    .collect(),
                shapes: (1..=rules)
                    .map(|row| XlsxDrawingShape {
                        name: format!("Badge {row}"),
                        geometry: "rect".into(),
                        fill: "FF005B8E".into(),
                        text: format!("{row}"),
                        ..Default::default()
                    })
                    .collect(),
                comments: (1..=rules)
                    .map(|row| XlsxComment {
                        cell: format!("G{row}"),
                        author: "JJ".into(),
                        messages: vec!["Look at this".into()],
                        ..Default::default()
                    })
                    .collect(),
                conditional_formats: (1..=rules)
                    .map(|row| XlsxConditionalFormat {
                        sqref: format!("F{row}"),
                        kind: "cellIs".into(),
                        operator: "greaterThan".into(),
                        formulas: vec!["10".into()],
                        format: Some(XlsxFormat {
                            fill: Some("FFFFC7CE".into()),
                            ..Default::default()
                        }),
                        ..Default::default()
                    })
                    .collect(),
                ..Default::default()
            }],
            defined_names: (1..=rules)
                .map(|index| XlsxDefinedNameOp {
                    name: format!("Region{index}"),
                    formula: Some(format!("Data!$A${index}")),
                    local_sheet_id: None,
                    comment: String::new(),
                })
                .collect(),
            ..Default::default()
        }
    }

    /// Rules cost what the rules cost, not what the workbook holds.
    #[test]
    fn object_rules_scale_linearly_with_their_count() {
        let measure = |rules: u32, label: &'static str| {
            let bytes = workbook(200, 4, 4 * 1024);
            fastest(label, 3, move || {
                xlsx_apply_plan(&bytes, &object_plan(rules)).unwrap();
            })
        };
        let small = measure(500, "500 rules");
        let large = measure(2_000, "2000 rules");
        assert!(large < BUDGET, "2000 rules took {large:?}, budget {BUDGET:?}");
        let ratio = large.as_secs_f64() / small.as_secs_f64().max(1e-6);
        assert!(
            ratio < 8.0,
            "4x the rules cost {ratio:.1}x the time ({small:?} then {large:?}), \
             which is worse than linear in real content"
        );
    }

    /// Rules on a big package still ride one archive pass.
    #[test]
    fn object_rules_commit_the_archive_once() {
        let bytes = workbook(64, 40, 64 * 1024);
        let construction = fastest("build 200 rules", 3, move || {
            std::hint::black_box(object_plan(200));
        });
        assert!(
            construction < BUDGET,
            "building the rules took {construction:?}, budget {BUDGET:?}"
        );
        let plan = object_plan(200);
        let (expected, ledger) = xlsx_apply_plan(&bytes, &plan).unwrap();
        let mutable_parts: Vec<String> = ledger
            .entries
            .iter()
            .filter(|entry| !entry.byte_identical)
            .map(|entry| entry.part.clone())
            .collect();
        assert!(xlsx_compare_packages(&bytes, &expected, &mutable_parts).unwrap().passed);
        let original_parts = archive_parts(&bytes).unwrap();
        let expected_parts = archive_parts(&expected).unwrap();
        let replacement_bodies: BTreeMap<String, Vec<u8>> = expected_parts
            .iter()
            .filter(|(name, body)| original_parts.get(*name).is_some_and(|before| before != *body))
            .map(|(name, body)| (name.clone(), body.clone()))
            .collect();
        let addition_bodies: Vec<(String, Vec<u8>)> = expected_parts
            .iter()
            .filter(|(name, _)| !original_parts.contains_key(*name))
            .map(|(name, body)| (name.clone(), body.clone()))
            .collect();
        let fair_bytes = bytes.clone();
        let fair_baseline = fastest("one commit of the same changed bytes", 3, move || {
            let replacements: BTreeMap<&str, &[u8]> = replacement_bodies
                .iter()
                .map(|(name, body)| (name.as_str(), body.as_slice()))
                .collect();
            let additions: Vec<(&str, &[u8])> = addition_bodies
                .iter()
                .map(|(name, body)| (name.as_str(), body.as_slice()))
                .collect();
            commit_archive_raw(&fair_bytes, &replacements, &additions).unwrap();
        });
        let elapsed = fastest("apply 200 rules", 3, move || {
            xlsx_apply_plan(&bytes, &plan).unwrap();
        });
        assert!(elapsed < BUDGET, "applying rules took {elapsed:?}, budget {BUDGET:?}");
        assert!(
            elapsed < fair_baseline * 8,
            "applying rules took {elapsed:?} against a {fair_baseline:?} commit of the same changed bytes, \
             so untouched parts are being reprocessed"
        );
    }

    /// One plan is one archive pass, whatever else the package carries.
    #[test]
    fn one_plan_commits_the_archive_once() {
        let bytes = workbook(64, 40, 64 * 1024);
        assert!(bytes.len() > 2_000_000, "fixture is {} bytes", bytes.len());
        let baseline_bytes = bytes.clone();
        let baseline = fastest("raw archive pass", 3, move || {
            commit_archive_raw(&baseline_bytes, &BTreeMap::new(), &[]).unwrap();
        });
        let elapsed = fastest("apply a 64-cell plan", 3, move || {
            let (_, ledger) = xlsx_apply_plan(&bytes, &plan(64)).unwrap();
            assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 2);
        });
        assert!(elapsed < BUDGET, "applying a plan took {elapsed:?}, budget {BUDGET:?}");
        assert!(
            elapsed < baseline * 8,
            "applying a plan took {elapsed:?} against a {baseline:?} raw pass, \
             so untouched parts are being reprocessed"
        );
    }

    /// Cost grows with the cells the plan names, never with the grid or the package.
    #[test]
    fn a_plan_scales_linearly_with_the_cells_it_names() {
        let measure = |cells: u32, label: &'static str| {
            let bytes = workbook(cells, 4, 4 * 1024);
            fastest(label, 3, move || {
                xlsx_apply_plan(&bytes, &plan(cells)).unwrap();
            })
        };
        let small = measure(2_000, "2k-cell plan");
        let large = measure(8_000, "8k-cell plan");
        assert!(large < BUDGET, "an 8k-cell plan took {large:?}, budget {BUDGET:?}");
        let ratio = large.as_secs_f64() / small.as_secs_f64().max(1e-6);
        assert!(
            ratio < 8.0,
            "4x the cells cost {ratio:.1}x the time ({small:?} then {large:?}), \
             which is worse than linear in real content"
        );
    }

    /// Structural edits cost one linear worksheet pass and stay inside the
    /// same bounded worker used by the rest of the plan performance proof.
    #[test]
    fn deleting_columns_scales_linearly_with_real_cells() {
        let measure = |cells: u32, label: &'static str| {
            let bytes = workbook(cells, 4, 4 * 1024);
            fastest(label, 3, move || {
                xlsx_apply_plan(
                    &bytes,
                    &XlsxPlan {
                        sheets: vec![XlsxSheetPlan {
                            name: "Data".into(),
                            delete_columns: vec![1],
                            auto_filter: Some("A1:A1".into()),
                            ..Default::default()
                        }],
                        ..Default::default()
                    },
                )
                .unwrap();
            })
        };
        let small = measure(2_000, "delete one column from 2k cells");
        let large = measure(8_000, "delete one column from 8k cells");
        assert!(large < BUDGET, "deleting from 8k cells took {large:?}, budget {BUDGET:?}");
        let ratio = large.as_secs_f64() / small.as_secs_f64().max(1e-6);
        assert!(
            ratio < 8.0,
            "4x the real cells cost {ratio:.1}x the time ({small:?} then {large:?})"
        );
    }
}
