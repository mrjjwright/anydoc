//! Table rendering over the canonical grid. Covered positions render as
//! blank cells (GFM has no span syntax); the grid invariant means the
//! renderer never synthesizes or duplicates columns.

use crate::model::{Block, Cell, CellSlot, Table};
use crate::render::markdown::Ctx;
use crate::render::markdown::escape::InlineContext;
use crate::render::markdown::inline::{push_code_span, push_math_span, render_inlines};

struct RenderedCell {
    text: String,
    covered_span: bool,
}

pub(crate) fn render_table(table: &Table, rc: &Ctx) -> Option<String> {
    // Interior empty rows render as blank rows — they carry the source's
    // row coordinates; trailing blank rows are popped below.
    if table.grid.is_empty() {
        return None;
    }
    let width = table.grid.iter().map(|r| r.len()).max().unwrap_or(0);
    let mut rendered: Vec<Vec<RenderedCell>> = table
        .grid
        .iter()
        .map(|row| {
            let mut cells: Vec<RenderedCell> = row
                .iter()
                .map(|slot| match slot {
                    CellSlot::Origin(cell) => {
                        RenderedCell { text: render_cell(cell, rc), covered_span: false }
                    }
                    CellSlot::Covered { .. } => {
                        RenderedCell { text: String::new(), covered_span: true }
                    }
                })
                .collect();
            cells.resize_with(width, || RenderedCell { text: String::new(), covered_span: false });
            cells
        })
        .collect();
    while rendered.len() > 1
        && rendered.last().is_some_and(|r| r.iter().all(|c| c.text.is_empty() && !c.covered_span))
    {
        rendered.pop();
    }
    let width = rendered
        .iter()
        .map(|r| r.iter().rposition(|c| !c.text.is_empty() || c.covered_span).map_or(0, |i| i + 1))
        .max()
        .unwrap_or(0);
    if width == 0 {
        return None;
    }
    for row in &mut rendered {
        row.truncate(width);
    }

    // The exact output size is known from the cells: every position costs
    // its text plus `" |"` and a leading `"|"` per row. Reserving it once
    // keeps a wide grid from recopying tens of megabytes as the buffer grows.
    let text_bytes: usize = rendered.iter().flat_map(|r| r.iter()).map(|c| c.text.len()).sum();
    let rows = rendered.len() + 2;
    let mut out = String::with_capacity(text_bytes + rows * (width * 4 + 2) + width * 3);
    // GFM tables always carry a delimiter row, so a table with no header row
    // of its own renders an empty one above the data.
    let header: Vec<String> = if table.header_rows >= 1 && !rendered.is_empty() {
        rendered.remove(0).into_iter().map(|c| c.text).collect()
    } else {
        vec![String::new(); width]
    };
    push_row(&mut out, header.iter().map(String::as_str));
    out.push('\n');
    push_row(&mut out, std::iter::repeat_n("---", width));
    for row in &rendered {
        out.push('\n');
        push_row(&mut out, row.iter().map(|c| c.text.as_str()));
    }
    Some(out)
}

/// Append one pipe-delimited row to `out` — no per-row `String`.
fn push_row<'a>(out: &mut String, cells: impl IntoIterator<Item = &'a str>) {
    out.push('|');
    for cell in cells {
        out.push(' ');
        out.push_str(cell);
        out.push_str(" |");
    }
}

/// Flatten arbitrary block content into a single table-cell line.
pub(crate) fn render_cell(cell: &Cell, rc: &Ctx) -> String {
    // The overwhelming case — a spreadsheet or CSV cell holding one
    // paragraph — needs no `Vec`, no join and no reallocation: the rendered
    // text is the answer, trimmed in place.
    if let [Block::Paragraph(inlines)] = cell.blocks.as_slice() {
        let mut text = render_inlines(inlines, InlineContext::TableCell, rc);
        if !text.contains('\n') {
            let trimmed = text.trim();
            if trimmed.len() != text.len() {
                text = trimmed.to_string();
            }
            return text;
        }
        return flatten_lines(&text);
    }
    let mut parts: Vec<String> = Vec::new();
    for block in &cell.blocks {
        cell_block_text(block, rc, &mut parts);
    }
    // A cell's edge whitespace is padding the table's own padding would
    // swallow anyway, and spreadsheets carry it by the thousand.
    match parts.as_slice() {
        [] => String::new(),
        [one] if !one.contains('\n') => one.trim().to_string(),
        _ => flatten_lines(&parts.join("<br>")),
    }
}

/// Drop blank lines, trim the rest, and join what is left with `<br>`.
fn flatten_lines(text: &str) -> String {
    let mut out = String::new();
    for line in text.lines().map(str::trim).filter(|l| !l.is_empty()) {
        if !out.is_empty() {
            out.push_str("<br>");
        }
        out.push_str(line);
    }
    out
}

fn cell_block_text(block: &Block, rc: &Ctx, parts: &mut Vec<String>) {
    match block {
        Block::Heading { content, .. } => {
            let t = render_inlines(content, InlineContext::TableCell, rc);
            if !t.trim().is_empty() {
                parts.push(format!("**{}**", t.trim()));
            }
        }
        Block::Paragraph(inlines) => {
            // Edge whitespace is preserved here and protected in
            // `render_cell`; sources that retain cell padding (spreadsheets,
            // CSV) keep it in the final output.
            let t = render_inlines(inlines, InlineContext::TableCell, rc);
            if !t.trim().is_empty() {
                parts.push(t);
            }
        }
        Block::List(list) => {
            for (i, item) in list.items.iter().enumerate() {
                let mut inner: Vec<String> = Vec::new();
                for b in &item.blocks {
                    cell_block_text(b, rc, &mut inner);
                }
                let marker = match (&item.marker_label, list.marker) {
                    (Some(label), _) => format!(
                        "{} ",
                        crate::render::markdown::escape_marker_label(
                            label,
                            InlineContext::TableCell
                        )
                    ),
                    (None, crate::model::MarkerKind::Bullet) => "• ".to_string(),
                    (None, kind) => {
                        format!("{} ", kind.label(list.start.saturating_add(i as u64)))
                    }
                };
                if !inner.is_empty() {
                    parts.push(format!("{marker}{}", inner.join(" ")));
                }
            }
        }
        Block::Table(table) => {
            // Keep empty cells in the join so values stay in their source
            // column positions.
            for row in &table.grid {
                let cells: Vec<String> = row
                    .iter()
                    .map(|slot| match slot {
                        CellSlot::Origin(cell) => render_cell(cell, rc),
                        CellSlot::Covered { .. } => String::new(),
                    })
                    .collect();
                if cells.iter().any(|c| !c.is_empty()) {
                    parts.push(cells.join(" / "));
                }
            }
        }
        Block::BlockQuote(blocks) => {
            for b in blocks {
                cell_block_text(b, rc, parts);
            }
        }
        Block::CodeBlock { text, .. } => {
            let t = text.trim();
            if !t.is_empty() {
                let mut s = String::new();
                push_code_span(t, InlineContext::TableCell, &mut s);
                parts.push(s);
            }
        }
        Block::Math(tex) => {
            if !tex.trim().is_empty() {
                let mut s = String::new();
                push_math_span(tex, InlineContext::TableCell, &mut s);
                parts.push(s);
            }
        }
        Block::Rule => {}
    }
}
