//! The parts of a workbook that hang off a worksheet rather than sit in it.
//!
//! Images, shapes and charts live in one DrawingML part per sheet; notes and
//! comment threads live in a comments part with a legacy VML drawing beside it;
//! sparklines live in the worksheet's own extension list; and a theme is one
//! part for the whole workbook. This module builds every one of those as text
//! and nothing else — no archive, no relationships, no content types. The plan
//! that owns the package wires them up in its single pass.
//!
//! Everything here is proportional to what the caller states. Nothing walks a
//! grid, and no builder is called twice for one object.

use crate::error::ConvertError;
use crate::spreadsheet::xml_text;
use std::collections::HashMap;
use std::fmt::Write as _;

// ============================================================================
// WHAT A CALLER STATES
// ============================================================================

/// Where a drawing sits, in cells. Rows and columns are zero-based, as
/// DrawingML counts them; the offsets are EMU inside the cell.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct XlsxAnchor {
    /// Zero-based row of the top-left corner.
    pub from_row: u32,
    /// Zero-based column of the top-left corner.
    pub from_column: u32,
    /// EMU down from that row's top edge.
    pub from_row_offset: i64,
    /// EMU right of that column's left edge.
    pub from_column_offset: i64,
    /// Zero-based row of the bottom-right corner.
    pub to_row: u32,
    /// Zero-based column of the bottom-right corner.
    pub to_column: u32,
    /// EMU down from that row's top edge.
    pub to_row_offset: i64,
    /// EMU right of that column's left edge.
    pub to_column_offset: i64,
    /// One-cell anchor sized by `extent_cx`/`extent_cy` instead of a `to` cell.
    pub one_cell: bool,
    /// Extent width in EMU when `one_cell` is set.
    pub extent_cx: i64,
    /// Extent height in EMU when `one_cell` is set.
    pub extent_cy: i64,
}

/// One picture on a sheet.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct XlsxDrawingImage {
    /// The drawing's name, unique on the sheet. It is how the plan finds it
    /// again to replace or remove it.
    pub name: String,
    /// Where it sits.
    pub anchor: XlsxAnchor,
    /// Alternative text.
    pub alt: String,
    /// PNG or JPEG bytes. Empty removes the image the name points at.
    pub bytes: Vec<u8>,
    /// `png`, `jpeg` or `jpg`.
    pub extension: String,
}

/// One drawn shape on a sheet.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct XlsxDrawingShape {
    /// The shape's name, unique on the sheet.
    pub name: String,
    /// Where it sits.
    pub anchor: XlsxAnchor,
    /// A DrawingML preset geometry, such as `rect` or `ellipse`.
    pub geometry: String,
    /// 8-digit ARGB fill, empty for none.
    pub fill: String,
    /// 8-digit ARGB outline colour, empty for none.
    pub line_color: String,
    /// Outline width in EMU. Zero takes the default.
    pub line_width: i64,
    /// The text inside the shape.
    pub text: String,
    /// An empty geometry removes the shape the name points at.
    pub remove: bool,
}

/// One series of one chart, as references into the workbook.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct XlsxChartSeries {
    /// The series name, either a literal or a `'Sheet'!$A$1` reference.
    pub name: String,
    /// Whether `name` is a reference rather than a literal.
    pub name_is_reference: bool,
    /// `'Sheet'!$A$2:$A$9` for the categories, or the x values of a scatter.
    pub categories: String,
    /// `'Sheet'!$B$2:$B$9` for the values.
    pub values: String,
    /// 8-digit ARGB series colour, empty to let the theme decide.
    pub color: String,
}

/// One chart on a sheet.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct XlsxChart {
    /// The chart's name, unique on the sheet.
    pub name: String,
    /// Where it sits.
    pub anchor: XlsxAnchor,
    /// `bar`, `line`, `pie` or `scatter`.
    pub kind: String,
    /// The chart's title. Empty writes no title.
    pub title: String,
    /// The series, in order.
    pub series: Vec<XlsxChartSeries>,
    /// `l`, `t`, `r`, `b`, `tr` or empty for no legend.
    pub legend: String,
    /// The category axis title.
    pub x_axis_title: String,
    /// The value axis title.
    pub y_axis_title: String,
    /// Show the value beside each point.
    pub data_labels: bool,
    /// Title typeface. Empty keeps the chart default.
    pub title_typeface: String,
    /// Title font size in points. Empty keeps the chart default.
    pub title_font_size: String,
    /// Category axis number format.
    pub x_axis_number_format: String,
    /// Value axis number format.
    pub y_axis_number_format: String,
    /// Category axis typeface.
    pub x_axis_typeface: String,
    /// Value axis typeface.
    pub y_axis_typeface: String,
    /// Category axis font size in points.
    pub x_axis_font_size: String,
    /// Value axis font size in points.
    pub y_axis_font_size: String,
    /// An empty kind removes the chart the name points at.
    pub remove: bool,
}

/// One group of sparklines, drawn inside cells rather than over them.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct XlsxSparklineGroup {
    /// `line`, `column` or `stacked`.
    pub kind: String,
    /// 8-digit ARGB series colour.
    pub color: String,
    /// Draw a marker at every point. Only a `line` group has them.
    pub show_markers: bool,
    /// Line weight in points. Empty keeps Excel's default.
    pub line_weight: String,
    /// Show values from hidden rows and columns.
    pub display_hidden: bool,
    /// Negative-point colour as 8-digit ARGB.
    pub negative_color: String,
    /// Axis colour as 8-digit ARGB.
    pub axis_color: String,
    /// Marker colour as 8-digit ARGB.
    pub markers_color: String,
    /// First-point marker colour.
    pub first_marker_color: String,
    /// Last-point marker colour.
    pub last_marker_color: String,
    /// High-point marker colour.
    pub high_marker_color: String,
    /// Low-point marker colour.
    pub low_marker_color: String,
    /// Marker at the high point.
    pub marker_high: bool,
    /// Marker at the low point.
    pub marker_low: bool,
    /// Marker at the first point.
    pub marker_first: bool,
    /// Marker at the last point.
    pub marker_last: bool,
    /// Marker at negative points.
    pub marker_negative: bool,
    /// Draw the sparkline axis.
    pub show_axis: bool,
    /// Draw right to left.
    pub right_to_left: bool,
    /// One `(source range, target cell)` pair per sparkline, both A1 and the
    /// source qualified with its sheet.
    pub sparklines: Vec<(String, String)>,
}

/// One note or comment thread on one cell.
///
/// A note is a thread of one message with no author identity beyond a name; a
/// comment is the same record plus the threaded-comment part Excel reads to
/// show replies and a resolved state. Both are written the same way so a
/// reader that knows only legacy comments still shows the text.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct XlsxComment {
    /// A1 address on the owning sheet.
    pub cell: String,
    /// Who wrote the first message.
    pub author: String,
    /// The messages, in order. Empty removes whatever sits on the cell.
    pub messages: Vec<String>,
    /// Whether this is a threaded comment rather than a plain note.
    pub threaded: bool,
    /// Whether the thread is resolved.
    pub done: bool,
}

/// A workbook theme's colours and fonts.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct XlsxTheme {
    /// The theme's name.
    pub name: String,
    /// Twelve colour slots, in the order `dk1`, `lt1`, `dk2`, `lt2`,
    /// `accent1` to `accent6`, `hlink`, `folHlink`, each 6-digit RGB. A slot
    /// left empty keeps the built-in colour.
    pub colors: Vec<(String, String)>,
    /// The heading font. Empty keeps the built-in one.
    pub major_font: String,
    /// The body font. Empty keeps the built-in one.
    pub minor_font: String,
}

// ============================================================================
// DRAWINGML
// ============================================================================

const DRAWING_NS: &str = concat!(
    " xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"",
    " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"",
    " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
);

/// An empty worksheet drawing part, ready for anchors.
pub fn empty_drawing() -> String {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <xdr:wsDr{DRAWING_NS}></xdr:wsDr>"
    )
}

fn from_corner(anchor: &XlsxAnchor) -> String {
    format!(
        "<xdr:from><xdr:col>{}</xdr:col><xdr:colOff>{}</xdr:colOff>\
         <xdr:row>{}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:from>",
        anchor.from_column, anchor.from_column_offset, anchor.from_row, anchor.from_row_offset,
    )
}

fn wrap_anchor(anchor: &XlsxAnchor, inner: &str) -> String {
    if anchor.one_cell {
        format!(
            "<xdr:oneCellAnchor>{from}<xdr:ext cx=\"{cx}\" cy=\"{cy}\"/>{inner}<xdr:clientData/></xdr:oneCellAnchor>",
            from = from_corner(anchor),
            cx = anchor.extent_cx.max(0),
            cy = anchor.extent_cy.max(0),
        )
    } else {
        format!(
            "<xdr:twoCellAnchor editAs=\"oneCell\">{from}\
             <xdr:to><xdr:col>{to_col}</xdr:col><xdr:colOff>{to_col_off}</xdr:colOff>\
             <xdr:row>{to_row}</xdr:row><xdr:rowOff>{to_row_off}</xdr:rowOff></xdr:to>\
             {inner}<xdr:clientData/></xdr:twoCellAnchor>",
            from = from_corner(anchor),
            to_col = anchor.to_column,
            to_col_off = anchor.to_column_offset,
            to_row = anchor.to_row,
            to_row_off = anchor.to_row_offset,
        )
    }
}

fn write_xml_text(out: &mut String, value: &str) {
    let mut rest = value;
    while let Some(index) = rest.find(['&', '<', '>', '"', '\'']) {
        out.push_str(&rest[..index]);
        let replacement = match rest.as_bytes()[index] {
            b'&' => "&amp;",
            b'<' => "&lt;",
            b'>' => "&gt;",
            b'"' => "&quot;",
            b'\'' => "&apos;",
            _ => unreachable!(),
        };
        out.push_str(replacement);
        rest = &rest[index + 1..];
    }
    out.push_str(rest);
}

fn write_anchor_start(out: &mut String, anchor: &XlsxAnchor) {
    if anchor.one_cell {
        write!(
            out,
            "<xdr:oneCellAnchor><xdr:from><xdr:col>{}</xdr:col><xdr:colOff>{}</xdr:colOff>\
             <xdr:row>{}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:from>\
             <xdr:ext cx=\"{}\" cy=\"{}\"/>",
            anchor.from_column,
            anchor.from_column_offset,
            anchor.from_row,
            anchor.from_row_offset,
            anchor.extent_cx.max(0),
            anchor.extent_cy.max(0),
        )
        .unwrap();
    } else {
        write!(
            out,
            "<xdr:twoCellAnchor editAs=\"oneCell\"><xdr:from><xdr:col>{}</xdr:col><xdr:colOff>{}</xdr:colOff>\
             <xdr:row>{}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:from>\
             <xdr:to><xdr:col>{}</xdr:col><xdr:colOff>{}</xdr:colOff>\
             <xdr:row>{}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:to>",
            anchor.from_column,
            anchor.from_column_offset,
            anchor.from_row,
            anchor.from_row_offset,
            anchor.to_column,
            anchor.to_column_offset,
            anchor.to_row,
            anchor.to_row_offset,
        )
        .unwrap();
    }
}

fn write_anchor_end(out: &mut String, anchor: &XlsxAnchor) {
    if anchor.one_cell {
        out.push_str("<xdr:clientData/></xdr:oneCellAnchor>");
    } else {
        out.push_str("<xdr:clientData/></xdr:twoCellAnchor>");
    }
}

/// The drawing anchor that puts one picture on the sheet.
pub fn image_anchor(image: &XlsxDrawingImage, id: u32, relationship_id: &str) -> String {
    wrap_anchor(
        &image.anchor,
        &format!(
            "<xdr:pic><xdr:nvPicPr>\
             <xdr:cNvPr id=\"{id}\" name=\"{name}\" descr=\"{alt}\"/>\
             <xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr>\
             <xdr:blipFill><a:blip r:embed=\"{rid}\"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>\
             <xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm>\
             <a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr>\
             </xdr:pic>",
            name = xml_text(&image.name),
            alt = xml_text(&image.alt),
            rid = xml_text(relationship_id),
        ),
    )
}

/// The `<xdr:twoCellAnchor>` that draws one shape.
pub fn shape_anchor(shape: &XlsxDrawingShape, id: u32) -> String {
    let geometry = if shape.geometry.is_empty() { "rect" } else { &shape.geometry };
    let mut out = String::with_capacity(640 + shape.name.len() + shape.text.len());
    write_anchor_start(&mut out, &shape.anchor);
    write!(out, "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{id}\" name=\"")
        .unwrap();
    write_xml_text(&mut out, &shape.name);
    out.push_str("\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm><a:prstGeom prst=\"");
    write_xml_text(&mut out, geometry);
    out.push_str("\"><a:avLst/></a:prstGeom>");
    if shape.fill.is_empty() {
        out.push_str("<a:noFill/>");
    } else {
        write!(out, "<a:solidFill><a:srgbClr val=\"{}\"/></a:solidFill>", rgb(&shape.fill))
            .unwrap();
    }
    if !shape.line_color.is_empty() {
        out.push_str("<a:ln");
        if shape.line_width > 0 {
            write!(out, " w=\"{}\"", shape.line_width).unwrap();
        }
        write!(
            out,
            "><a:solidFill><a:srgbClr val=\"{}\"/></a:solidFill></a:ln>",
            rgb(&shape.line_color)
        )
        .unwrap();
    }
    out.push_str("</xdr:spPr>");
    if shape.text.is_empty() {
        out.push_str("<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p/></xdr:txBody>");
    } else {
        out.push_str("<xdr:txBody><a:bodyPr wrap=\"square\"/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\"/><a:t>");
        write_xml_text(&mut out, &shape.text);
        out.push_str("</a:t></a:r></a:p></xdr:txBody>");
    }
    out.push_str("</xdr:sp>");
    write_anchor_end(&mut out, &shape.anchor);
    out
}

/// The `<xdr:graphicFrame>` that puts one chart on the sheet.
pub fn chart_anchor(chart: &XlsxChart, id: u32, relationship_id: &str) -> String {
    wrap_anchor(
        &chart.anchor,
        &format!(
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr>\
             <xdr:cNvPr id=\"{id}\" name=\"{name}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>\
             <xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm>\
             <a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">\
             <c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" \
             xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" \
             r:id=\"{rid}\"/></a:graphicData></a:graphic>\
             </xdr:graphicFrame>",
            name = xml_text(&chart.name),
            rid = xml_text(relationship_id),
        ),
    )
}

/// Every top-level anchor of a drawing part, as `(name, xml)`.
///
/// One pass over the text, splitting on the three anchor elements. The name is
/// the `cNvPr` name the writer gave the object, which is how a later plan finds
/// the object again.
pub fn split_anchors(xml: &str) -> Vec<(String, String)> {
    const STARTS: [&str; 3] = ["<xdr:twoCellAnchor", "<xdr:oneCellAnchor", "<xdr:absoluteAnchor"];
    let mut found = Vec::new();
    let mut at = 0usize;
    while at < xml.len() {
        let Some((start, kind)) = STARTS
            .iter()
            .filter_map(|one| xml[at..].find(one).map(|index| (at + index, *one)))
            .min_by_key(|(index, _)| *index)
        else {
            break;
        };
        let close = format!("</{}>", kind.trim_start_matches('<'));
        let Some(end) = xml[start..].find(&close) else { break };
        let end = start + end + close.len();
        let body = &xml[start..end];
        found.push((anchor_name(body), body.to_string()));
        at = end;
    }
    found
}

/// The `name` of the first `cNvPr` inside one anchor.
fn anchor_name(anchor: &str) -> String {
    let Some(at) = anchor.find("name=\"") else { return String::new() };
    let from = at + "name=\"".len();
    match anchor[from..].find('"') {
        Some(to) => anchor[from..from + to].to_string(),
        None => String::new(),
    }
}

/// The highest `cNvPr` id a drawing part already uses.
pub fn highest_drawing_id(xml: &str) -> u32 {
    let mut highest = 1u32;
    let mut at = 0usize;
    while let Some(index) = xml[at..].find("id=\"") {
        let from = at + index + "id=\"".len();
        let Some(to) = xml[from..].find('"') else { break };
        if let Ok(value) = xml[from..from + to].parse::<u32>() {
            highest = highest.max(value);
        }
        at = from + to;
    }
    highest
}

/// One drawing part, from the anchors it should end with.
pub fn drawing_part(anchors: &[String]) -> String {
    let anchor_bytes = anchors.iter().map(String::len).sum::<usize>();
    let mut out = String::with_capacity(anchor_bytes + DRAWING_NS.len() + 90);
    out.push_str("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><xdr:wsDr");
    out.push_str(DRAWING_NS);
    out.push('>');
    for anchor in anchors {
        out.push_str(anchor);
    }
    out.push_str("</xdr:wsDr>");
    out
}

// ============================================================================
// CHARTS
// ============================================================================

const CAT_AXIS: u32 = 111_111_111;
const VAL_AXIS: u32 = 222_222_222;

fn series_reference(tag: &str, reference: &str, numeric: bool) -> String {
    if reference.is_empty() {
        return String::new();
    }
    let inner = if numeric { "numRef" } else { "strRef" };
    format!("<c:{tag}><c:{inner}><c:f>{}</c:f></c:{inner}></c:{tag}>", xml_text(reference))
}

fn series_name(series: &XlsxChartSeries) -> String {
    if series.name.is_empty() {
        return String::new();
    }
    if series.name_is_reference {
        format!("<c:tx><c:strRef><c:f>{}</c:f></c:strRef></c:tx>", xml_text(&series.name))
    } else {
        format!("<c:tx><c:v>{}</c:v></c:tx>", xml_text(&series.name))
    }
}

fn series_color(series: &XlsxChartSeries) -> String {
    if series.color.is_empty() {
        return String::new();
    }
    format!(
        "<c:spPr><a:solidFill><a:srgbClr val=\"{}\"/></a:solidFill></c:spPr>",
        rgb(&series.color)
    )
}

fn data_labels(show: bool) -> &'static str {
    if show {
        "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/>\
         <c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>"
    } else {
        ""
    }
}

fn axis_title(title: &str, rotated: bool) -> String {
    if title.is_empty() {
        return String::new();
    }
    let rotation = if rotated {
        "<c:txPr><a:bodyPr rot=\"-5400000\" vert=\"horz\"/><a:lstStyle/><a:p><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>"
    } else {
        ""
    };
    format!(
        "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{}</a:t></a:r></a:p></c:rich></c:tx>\
         <c:overlay val=\"0\"/>{rotation}</c:title>",
        xml_text(title)
    )
}

fn run_properties(typeface: &str, font_size: &str) -> String {
    let mut attrs = String::from(" lang=\"en-US\"");
    if !font_size.is_empty() {
        attrs.push_str(&format!(" sz=\"{}\"", xml_text(font_size)));
    }
    let latin = if typeface.is_empty() {
        String::new()
    } else {
        format!("<a:latin typeface=\"{}\"/>", xml_text(typeface))
    };
    format!("<a:rPr{attrs}>{latin}</a:rPr>")
}

fn axis_text_style(typeface: &str, font_size: &str) -> String {
    if typeface.is_empty() && font_size.is_empty() {
        return String::new();
    }
    format!(
        "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>{}</a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>",
        run_properties(typeface, font_size)
    )
}

fn axis_number_format(code: &str) -> String {
    if code.is_empty() {
        return String::new();
    }
    format!("<c:numFmt formatCode=\"{}\" sourceLinked=\"0\"/>", xml_text(code))
}

/// One chart part, for a bar, line, pie or scatter chart.
pub fn chart_part(chart: &XlsxChart) -> Result<String, ConvertError> {
    if chart.series.is_empty() {
        return Err(ConvertError::malformed("a chart needs at least one series"));
    }
    let plot = match chart.kind.as_str() {
        "bar" | "column" => {
            let direction = if chart.kind == "bar" { "bar" } else { "col" };
            let mut body = format!(
                "<c:barChart><c:barDir val=\"{direction}\"/><c:grouping val=\"clustered\"/>\
                 <c:varyColors val=\"0\"/>"
            );
            for (index, series) in chart.series.iter().enumerate() {
                body.push_str(&format!(
                    "<c:ser><c:idx val=\"{index}\"/><c:order val=\"{index}\"/>{name}{color}{labels}{cat}{val}</c:ser>",
                    name = series_name(series),
                    color = series_color(series),
                    labels = data_labels(chart.data_labels),
                    cat = series_reference("cat", &series.categories, false),
                    val = series_reference("val", &series.values, true),
                ));
            }
            body.push_str(&format!(
                "<c:gapWidth val=\"150\"/><c:axId val=\"{CAT_AXIS}\"/><c:axId val=\"{VAL_AXIS}\"/></c:barChart>"
            ));
            body.push_str(&category_and_value_axes(chart));
            body
        }
        "line" => {
            let mut body = String::from(
                "<c:lineChart><c:grouping val=\"standard\"/><c:varyColors val=\"0\"/>",
            );
            for (index, series) in chart.series.iter().enumerate() {
                body.push_str(&format!(
                    "<c:ser><c:idx val=\"{index}\"/><c:order val=\"{index}\"/>{name}{color}\
                     <c:marker><c:symbol val=\"none\"/></c:marker>{labels}{cat}{val}<c:smooth val=\"0\"/></c:ser>",
                    name = series_name(series),
                    color = series_color(series),
                    labels = data_labels(chart.data_labels),
                    cat = series_reference("cat", &series.categories, false),
                    val = series_reference("val", &series.values, true),
                ));
            }
            body.push_str(&format!(
                "<c:marker val=\"1\"/><c:axId val=\"{CAT_AXIS}\"/><c:axId val=\"{VAL_AXIS}\"/></c:lineChart>"
            ));
            body.push_str(&category_and_value_axes(chart));
            body
        }
        "pie" | "doughnut" => {
            let mut body = String::from("<c:pieChart><c:varyColors val=\"1\"/>");
            for (index, series) in chart.series.iter().enumerate() {
                body.push_str(&format!(
                    "<c:ser><c:idx val=\"{index}\"/><c:order val=\"{index}\"/>{name}{labels}{cat}{val}</c:ser>",
                    name = series_name(series),
                    labels = data_labels(chart.data_labels),
                    cat = series_reference("cat", &series.categories, false),
                    val = series_reference("val", &series.values, true),
                ));
            }
            body.push_str("<c:firstSliceAng val=\"0\"/></c:pieChart>");
            body
        }
        "scatter" => {
            let mut body = String::from(
                "<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>",
            );
            for (index, series) in chart.series.iter().enumerate() {
                body.push_str(&format!(
                    "<c:ser><c:idx val=\"{index}\"/><c:order val=\"{index}\"/>{name}{color}\
                     <c:spPr><a:ln w=\"0\"><a:noFill/></a:ln></c:spPr>{labels}{x}{y}</c:ser>",
                    name = series_name(series),
                    color = String::new(),
                    labels = data_labels(chart.data_labels),
                    x = series_reference("xVal", &series.categories, true),
                    y = series_reference("yVal", &series.values, true),
                ));
            }
            body.push_str(&format!(
                "<c:axId val=\"{CAT_AXIS}\"/><c:axId val=\"{VAL_AXIS}\"/></c:scatterChart>"
            ));
            body.push_str(&format!(
                "<c:valAx><c:axId val=\"{CAT_AXIS}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>\
                 <c:delete val=\"0\"/><c:axPos val=\"b\"/>{}<c:crossAx val=\"{VAL_AXIS}\"/></c:valAx>",
                axis_title(&chart.x_axis_title, false)
            ));
            body.push_str(&format!(
                "<c:valAx><c:axId val=\"{VAL_AXIS}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>\
                 <c:delete val=\"0\"/><c:axPos val=\"l\"/>{}<c:crossAx val=\"{CAT_AXIS}\"/></c:valAx>",
                axis_title(&chart.y_axis_title, true)
            ));
            body
        }
        other => {
            return Err(ConvertError::Unsupported(format!(
                "the workbook writer draws bar, line, pie and scatter charts, not {other}"
            )));
        }
    };
    let title = if chart.title.is_empty() {
        "<c:autoTitleDeleted val=\"1\"/>".to_string()
    } else {
        format!(
            "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r>{props}<a:t>{}</a:t></a:r></a:p></c:rich></c:tx>\
             <c:overlay val=\"0\"/></c:title><c:autoTitleDeleted val=\"0\"/>",
            xml_text(&chart.title),
            props = run_properties(&chart.title_typeface, &chart.title_font_size),
        )
    };
    let legend = if chart.legend.is_empty() {
        String::new()
    } else {
        format!(
            "<c:legend><c:legendPos val=\"{}\"/><c:overlay val=\"0\"/></c:legend>",
            xml_text(&chart.legend)
        )
    };
    Ok(format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" \
         xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" \
         xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\
         <c:chart>{title}<c:plotArea><c:layout/>{plot}</c:plotArea>{legend}\
         <c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart></c:chartSpace>"
    ))
}

fn category_and_value_axes(chart: &XlsxChart) -> String {
    format!(
        "<c:catAx><c:axId val=\"{CAT_AXIS}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>\
         <c:delete val=\"0\"/><c:axPos val=\"b\"/>{x}{xfmt}{xtx}<c:crossAx val=\"{VAL_AXIS}\"/></c:catAx>\
         <c:valAx><c:axId val=\"{VAL_AXIS}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling>\
         <c:delete val=\"0\"/><c:axPos val=\"l\"/>{y}{yfmt}{ytx}<c:crossAx val=\"{CAT_AXIS}\"/></c:valAx>",
        x = axis_title(&chart.x_axis_title, false),
        y = axis_title(&chart.y_axis_title, true),
        xfmt = axis_number_format(&chart.x_axis_number_format),
        yfmt = axis_number_format(&chart.y_axis_number_format),
        xtx = axis_text_style(&chart.x_axis_typeface, &chart.x_axis_font_size),
        ytx = axis_text_style(&chart.y_axis_typeface, &chart.y_axis_font_size),
    )
}

// ============================================================================
// NOTES AND COMMENTS
// ============================================================================

/// The comments part, from every note and thread the sheet ends with.
pub fn comments_part(comments: &[XlsxComment]) -> String {
    let mut authors: Vec<&str> = Vec::new();
    let mut author_ids: HashMap<&str, usize> = HashMap::new();
    for comment in comments {
        if !author_ids.contains_key(comment.author.as_str()) {
            author_ids.insert(comment.author.as_str(), authors.len());
            authors.push(&comment.author);
        }
    }
    let message_bytes =
        comments.iter().flat_map(|comment| &comment.messages).map(String::len).sum::<usize>();
    let mut out = String::with_capacity(180 + comments.len() * 120 + message_bytes);
    out.push_str("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
    out.push_str(
        "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><authors>",
    );
    for author in &authors {
        out.push_str("<author>");
        write_xml_text(&mut out, author);
        out.push_str("</author>");
    }
    out.push_str("</authors><commentList>");
    for comment in comments {
        let author_id = author_ids[comment.author.as_str()];
        // Every message of a thread shows in the legacy note, so a reader that
        // knows nothing of threads still sees the whole conversation.
        out.push_str("<comment ref=\"");
        write_xml_text(&mut out, &comment.cell);
        write!(out, "\" authorId=\"{author_id}\"><text><r><t xml:space=\"preserve\">").unwrap();
        for (index, message) in comment.messages.iter().enumerate() {
            if index > 0 {
                out.push('\n');
            }
            write_xml_text(&mut out, message);
        }
        out.push_str("</t></r></text></comment>");
    }
    out.push_str("</commentList></comments>");
    out
}

/// The legacy VML drawing Excel needs before it will show a note at all.
pub fn comment_vml(comments: &[XlsxComment]) -> String {
    let mut out = String::with_capacity(500 + comments.len() * 600);
    out.push_str(
        "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" \
         xmlns:o=\"urn:schemas-microsoft-com:office:office\" \
         xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\
         <o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>\
         <v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" \
         path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/>\
         <v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>",
    );
    for (index, comment) in comments.iter().enumerate() {
        let (row, column) = a1_zero_based(&comment.cell);
        let _ = write!(
            out,
            "<v:shape id=\"_x0000_s{id}\" type=\"#_x0000_t202\" \
             style=\"position:absolute;margin-left:80pt;margin-top:2pt;width:144pt;height:72pt;\
             z-index:{z};visibility:hidden\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\">\
             <v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/>\
             <v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\">\
             <div style=\"text-align:left\"></div></v:textbox>\
             <x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/>\
             <x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{column}</x:Column>\
             </x:ClientData></v:shape>",
            id = 1025 + index,
            z = index + 1,
        );
    }
    out.push_str("</xml>");
    out
}

/// The threaded-comments part, for the threads among the sheet's comments.
pub fn threaded_comments_part(comments: &[XlsxComment], person_id: &str) -> String {
    let mut out = String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
    out.push_str(
        "<ThreadedComments xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments\" \
         xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
    );
    for (index, comment) in comments.iter().filter(|one| one.threaded).enumerate() {
        let root = format!("{{00000000-0000-0000-0000-{:012}}}", index * 100);
        for (message, text) in comment.messages.iter().enumerate() {
            let id = format!("{{00000000-0000-0000-0000-{:012}}}", index * 100 + message);
            let parent = if message == 0 { String::new() } else { format!(" parentId=\"{root}\"") };
            let done = if message == 0 && comment.done { " done=\"1\"" } else { "" };
            out.push_str(&format!(
                "<threadedComment ref=\"{cell}\" dT=\"2026-01-01T00:00:00.00\" personId=\"{person}\" \
                 id=\"{id}\"{parent}{done}><text>{text}</text></threadedComment>",
                cell = xml_text(&comment.cell),
                person = xml_text(person_id),
                text = xml_text(text),
            ));
        }
    }
    out.push_str("</ThreadedComments>");
    out
}

/// The person list a threaded comment points at.
pub fn persons_part(author: &str, person_id: &str) -> String {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <personList xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments\" \
         xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
         <person displayName=\"{}\" id=\"{}\" userId=\"{}\" providerId=\"None\"/></personList>",
        xml_text(author),
        xml_text(person_id),
        xml_text(author),
    )
}

// ============================================================================
// SPARKLINES
// ============================================================================

/// The worksheet extension that holds every sparkline group on the sheet.
pub fn sparkline_extension(groups: &[XlsxSparklineGroup]) -> String {
    if groups.is_empty() {
        return String::new();
    }
    let mut out = String::from(
        "<ext xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" \
         uri=\"{05C60535-1F16-4fd2-B633-F4F36F0B64E0}\"><x14:sparklineGroups \
         xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">",
    );
    for group in groups {
        let kind = match group.kind.as_str() {
            "column" => " type=\"column\"",
            "stacked" => " type=\"stacked\"",
            _ => "",
        };
        let mut attrs = String::from(kind);
        if group.show_markers {
            attrs.push_str(" markers=\"1\"");
        }
        if group.marker_high {
            attrs.push_str(" high=\"1\"");
        }
        if group.marker_low {
            attrs.push_str(" low=\"1\"");
        }
        if group.marker_first {
            attrs.push_str(" first=\"1\"");
        }
        if group.marker_last {
            attrs.push_str(" last=\"1\"");
        }
        if group.marker_negative {
            attrs.push_str(" negative=\"1\"");
        }
        if group.show_axis {
            attrs.push_str(" displayXAxis=\"1\"");
        }
        if group.right_to_left {
            attrs.push_str(" rightToLeft=\"1\"");
        }
        if group.display_hidden {
            attrs.push_str(" displayHidden=\"1\"");
        }
        if !group.line_weight.is_empty() {
            attrs.push_str(&format!(" lineWeight=\"{}\"", xml_text(&group.line_weight)));
        }
        out.push_str(&format!("<x14:sparklineGroup{attrs} displayEmptyCellsAs=\"gap\">"));
        let color = |tag: &str, value: &str, buf: &mut String| {
            if !value.is_empty() {
                buf.push_str(&format!("<x14:{tag} rgb=\"{}\"/>", xml_text(value)));
            }
        };
        color("colorSeries", &group.color, &mut out);
        color("colorNegative", &group.negative_color, &mut out);
        color("colorAxis", &group.axis_color, &mut out);
        color("colorMarkers", &group.markers_color, &mut out);
        color("colorFirst", &group.first_marker_color, &mut out);
        color("colorLast", &group.last_marker_color, &mut out);
        color("colorHigh", &group.high_marker_color, &mut out);
        color("colorLow", &group.low_marker_color, &mut out);
        out.push_str("<x14:sparklines>");
        for (source, target) in &group.sparklines {
            out.push_str(&format!(
                "<x14:sparkline><xm:f>{}</xm:f><xm:sqref>{}</xm:sqref></x14:sparkline>",
                xml_text(source),
                xml_text(target),
            ));
        }
        out.push_str("</x14:sparklines></x14:sparklineGroup>");
    }
    out.push_str("</x14:sparklineGroups></ext>");
    out
}

// ============================================================================
// THEME
// ============================================================================

/// The twelve theme colour slots, in the order the file states them.
pub const THEME_SLOTS: [&str; 12] = [
    "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

const THEME_DEFAULTS: [&str; 12] = [
    "000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5",
    "70AD47", "0563C1", "954F72",
];

/// A whole theme part, from the colours and fonts a caller states.
///
/// The workbook's theme is one small part and every slot has a built-in
/// default, so it is written whole rather than edited: an unstated slot keeps
/// the Office default, and there is no half-written theme to reason about.
pub fn theme_part(theme: &XlsxTheme) -> String {
    let name = if theme.name.is_empty() { "Glinda" } else { &theme.name };
    let major = if theme.major_font.is_empty() { "Calibri Light" } else { &theme.major_font };
    let minor = if theme.minor_font.is_empty() { "Calibri" } else { &theme.minor_font };
    let mut scheme = String::new();
    for (index, slot) in THEME_SLOTS.iter().enumerate() {
        let stated =
            theme.colors.iter().find(|(named, _)| named == slot).map(|(_, value)| rgb(value));
        let value = stated.unwrap_or_else(|| THEME_DEFAULTS[index].to_string());
        // `dk1` and `lt1` are system colours in the built-in themes, but a
        // literal is valid in every slot and is what a stated colour means.
        scheme.push_str(&format!("<a:{slot}><a:srgbClr val=\"{value}\"/></a:{slot}>"));
    }
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"{name}\">\
         <a:themeElements><a:clrScheme name=\"{name}\">{scheme}</a:clrScheme>\
         <a:fontScheme name=\"{name}\">\
         <a:majorFont><a:latin typeface=\"{major}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>\
         <a:minorFont><a:latin typeface=\"{minor}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont>\
         </a:fontScheme>\
         <a:fmtScheme name=\"{name}\">\
         <a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>\
         <a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>\
         <a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst>\
         <a:lnStyleLst>\
         <a:ln w=\"6350\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln>\
         <a:ln w=\"12700\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln>\
         <a:ln w=\"19050\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln>\
         </a:lnStyleLst>\
         <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>\
         <a:effectStyle><a:effectLst/></a:effectStyle>\
         <a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>\
         <a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>\
         <a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>\
         <a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst>\
         </a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>",
        name = xml_text(name),
        major = xml_text(major),
        minor = xml_text(minor),
    )
}

// ============================================================================
// SHARED
// ============================================================================

/// DrawingML wants 6 hex digits; the rest of the writer speaks 8-digit ARGB.
fn rgb(color: &str) -> String {
    let trimmed = color.trim().trim_start_matches('#');
    if trimmed.len() == 8 {
        trimmed[2..].to_ascii_uppercase()
    } else {
        trimmed.to_ascii_uppercase()
    }
}

/// `B3` as the zero-based `(row, column)` VML and DrawingML count in.
fn a1_zero_based(address: &str) -> (u32, u32) {
    let mut row = 0u32;
    let mut column = 0u32;
    for byte in address.trim().bytes().filter(|byte| *byte != b'$') {
        if byte.is_ascii_alphabetic() {
            column = column * 26 + (byte.to_ascii_uppercase() - b'A' + 1) as u32;
        } else if byte.is_ascii_digit() {
            row = row * 10 + (byte - b'0') as u32;
        }
    }
    (row.max(1) - 1, column.saturating_sub(1))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_address_becomes_the_zero_based_pair_vml_wants() {
        assert_eq!(a1_zero_based("A1"), (0, 0));
        assert_eq!(a1_zero_based("B3"), (2, 1));
        assert_eq!(a1_zero_based("$AA$10"), (9, 26));
    }

    #[test]
    fn a_colour_loses_its_alpha_for_drawingml() {
        assert_eq!(rgb("FF005B8E"), "005B8E");
        assert_eq!(rgb("#005b8e"), "005B8E");
    }

    #[test]
    fn anchors_split_back_out_by_name() {
        let one = image_anchor(
            &XlsxDrawingImage { name: "Logo".into(), ..Default::default() },
            2,
            "rId1",
        );
        let two = shape_anchor(
            &XlsxDrawingShape {
                name: "Badge".into(),
                geometry: "ellipse".into(),
                ..Default::default()
            },
            3,
        );
        let part = drawing_part(&[one, two]);
        let anchors = split_anchors(&part);
        assert_eq!(anchors.len(), 2);
        assert_eq!(anchors[0].0, "Logo");
        assert_eq!(anchors[1].0, "Badge");
        assert!(anchors[1].1.contains("prst=\"ellipse\""));
    }

    #[test]
    fn an_extent_anchor_writes_a_one_cell_drawing() {
        let xml = image_anchor(
            &XlsxDrawingImage {
                name: "Logo".into(),
                anchor: XlsxAnchor {
                    from_row: 1,
                    from_column: 2,
                    one_cell: true,
                    extent_cx: 1_524_000,
                    extent_cy: 1_143_000,
                    ..Default::default()
                },
                ..Default::default()
            },
            2,
            "rId1",
        );
        assert!(xml.contains("<xdr:oneCellAnchor>"), "{xml}");
        assert!(xml.contains("<xdr:ext cx=\"1524000\" cy=\"1143000\"/>"), "{xml}");
        assert!(!xml.contains("<xdr:to>"), "{xml}");
    }

    #[test]
    fn a_chart_writes_title_and_axis_styles() {
        let part = chart_part(&XlsxChart {
            kind: "line".into(),
            title: "Revenue".into(),
            title_typeface: "Arial".into(),
            title_font_size: "1400".into(),
            x_axis_title: "Month".into(),
            y_axis_title: "Amount".into(),
            y_axis_number_format: "$#,##0".into(),
            y_axis_typeface: "Arial".into(),
            series: vec![XlsxChartSeries {
                name: "Count".into(),
                values: "Data!$B$2:$B$4".into(),
                categories: "Data!$A$2:$A$4".into(),
                ..Default::default()
            }],
            ..Default::default()
        })
        .unwrap();
        assert!(part.contains("typeface=\"Arial\""), "{part}");
        assert!(part.contains("formatCode=\"$#,##0\""), "{part}");
        assert!(part.contains("<a:t>Revenue</a:t>"), "{part}");
    }

    #[test]
    fn every_chart_kind_the_writer_claims_produces_a_part() {
        for kind in ["bar", "line", "pie", "scatter"] {
            let chart = XlsxChart {
                name: "Deals".into(),
                kind: kind.into(),
                title: "Deals".into(),
                legend: "r".into(),
                series: vec![XlsxChartSeries {
                    name: "Count".into(),
                    categories: "'Data'!$A$2:$A$4".into(),
                    values: "'Data'!$B$2:$B$4".into(),
                    ..Default::default()
                }],
                ..Default::default()
            };
            let part = chart_part(&chart).expect(kind);
            assert!(part.contains("<c:chartSpace"), "{kind}: {part}");
            assert!(part.contains("$B$2:$B$4"), "{kind}: {part}");
        }
        assert!(
            chart_part(&XlsxChart {
                kind: "radar".into(),
                series: vec![XlsxChartSeries::default()],
                ..Default::default()
            })
            .is_err()
        );
    }

    #[test]
    fn a_thread_shows_every_message_in_the_legacy_note() {
        let comments = vec![XlsxComment {
            cell: "B2".into(),
            author: "JJ".into(),
            messages: vec!["Check this".into(), "Checked".into()],
            threaded: true,
            done: true,
        }];
        let part = comments_part(&comments);
        assert!(part.contains("Check this\nChecked"), "{part}");
        let threaded = threaded_comments_part(&comments, "{11111111-1111-1111-1111-111111111111}");
        assert!(threaded.contains("done=\"1\""), "{threaded}");
        assert_eq!(threaded.matches("<threadedComment ").count(), 2);
        assert!(comment_vml(&comments).contains("<x:Row>1</x:Row>"));
    }

    #[test]
    fn a_theme_keeps_the_slots_nobody_stated() {
        let theme = theme_part(&XlsxTheme {
            name: "Deal".into(),
            colors: vec![("accent1".into(), "FF005B8E".into())],
            major_font: "Aptos".into(),
            ..Default::default()
        });
        assert!(theme.contains("<a:accent1><a:srgbClr val=\"005B8E\"/></a:accent1>"), "{theme}");
        assert!(theme.contains("<a:accent2><a:srgbClr val=\"ED7D31\"/></a:accent2>"), "{theme}");
        assert!(theme.contains("typeface=\"Aptos\""), "{theme}");
        assert!(theme.contains("typeface=\"Calibri\""), "{theme}");
    }

    #[test]
    fn a_sparkline_group_names_its_source_and_its_cell() {
        let extension = sparkline_extension(&[XlsxSparklineGroup {
            kind: "column".into(),
            color: "FF638EC6".into(),
            sparklines: vec![("Data!B2:E2".into(), "F2".into())],
            ..Default::default()
        }]);
        assert!(extension.contains("type=\"column\""), "{extension}");
        assert!(extension.contains("<xm:f>Data!B2:E2</xm:f>"), "{extension}");
        assert!(extension.contains("<xm:sqref>F2</xm:sqref>"), "{extension}");
    }

    #[test]
    fn a_sparkline_group_writes_marker_and_axis_options() {
        let extension = sparkline_extension(&[XlsxSparklineGroup {
            kind: "line".into(),
            color: "FF2563EB".into(),
            show_markers: true,
            line_weight: "1.5".into(),
            display_hidden: true,
            negative_color: "FFDC2626".into(),
            axis_color: "FF111827".into(),
            markers_color: "FF0F766E".into(),
            first_marker_color: "FF16A34A".into(),
            last_marker_color: "FFCA8A04".into(),
            high_marker_color: "FF2563EB".into(),
            low_marker_color: "FF7C3AED".into(),
            marker_high: true,
            marker_low: true,
            marker_first: true,
            marker_last: true,
            marker_negative: true,
            show_axis: true,
            right_to_left: true,
            sparklines: vec![("A2:C2".into(), "E2".into())],
        }]);
        assert!(extension.contains("markers=\"1\""), "{extension}");
        assert!(extension.contains("high=\"1\""), "{extension}");
        assert!(extension.contains("displayXAxis=\"1\""), "{extension}");
        assert!(extension.contains("rightToLeft=\"1\""), "{extension}");
        assert!(extension.contains("lineWeight=\"1.5\""), "{extension}");
        assert!(extension.contains("<x14:colorNegative rgb=\"FFDC2626\"/>"), "{extension}");
        assert!(extension.contains("<x14:colorHigh rgb=\"FF2563EB\"/>"), "{extension}");
    }
}
