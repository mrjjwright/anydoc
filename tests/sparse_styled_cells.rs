//! Styled-but-empty cells must cost what the values cost, not what the grid
//! costs.
//!
//! A worksheet carries a `<c>` element for every cell it has ever styled,
//! with no value at all. Such a sheet stays small on disk yet declares
//! millions of cells, and conversion must stay proportional to the cells that
//! hold something:
//!
//! * `sparse_styled_cells_cost_stays_proportional` measures three doubling
//!   steps and fails when the cost per cell keeps rising.
//! * `sparse_styled_sheet_converts_within_a_bounded_time` gives one sheet of
//!   700,000 styled empty cells a hard wall-clock budget.
//! * `real_world_sparse_workbook_converts` converts the 14.4 MB workbook that
//!   exposed this, in 5 seconds. It is `#[ignore]`d and reads its path from
//!   `ANYDOC_SPARSE_WORKBOOK`.
//!
//! Every conversion here runs in a child process, so a conversion that
//! overruns its budget is killed rather than left burning a core for the rest
//! of the run.

use anydoc::Format;
use std::io::{Cursor, Write};
use std::process::{Command, Stdio};
use std::time::{Duration, Instant};

/// Names the workbook the child process must convert.
const SPEC: &str = "ANYDOC_SPARSE_CELLS_SPEC";

/// Column letters for a 1-based column index (1 -> A, 27 -> AA).
fn column_name(mut column: usize) -> String {
    let mut name = Vec::new();
    while column > 0 {
        let rem = (column - 1) % 26;
        name.push(b'A' + rem as u8);
        column = (column - 1) / 26;
    }
    name.reverse();
    String::from_utf8(name).unwrap()
}

/// A workbook whose single sheet holds `rows * columns` styled cells and one
/// text value per row, mirroring an Excel template sheet formatted far to the
/// right of its data.
fn sparse_styled_xlsx(rows: usize, columns: usize) -> Vec<u8> {
    let mut sheet = String::with_capacity(rows * columns * 20);
    sheet.push_str(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#,
    );
    for row in 1..=rows {
        sheet.push_str(&format!("<row r=\"{row}\">"));
        sheet.push_str(&format!(
            "<c r=\"A{row}\" s=\"1\" t=\"inlineStr\"><is><t>row {row}</t></is></c>"
        ));
        for column in 2..=columns {
            sheet.push_str(&format!("<c r=\"{}{row}\" s=\"1\"/>", column_name(column)));
        }
        sheet.push_str("</row>");
    }
    sheet.push_str("</sheetData></worksheet>");

    let content_types = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let workbook = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Template" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let workbook_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;

    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    for (name, body) in [
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook),
        ("xl/_rels/workbook.xml.rels", workbook_rels),
        ("xl/worksheets/sheet1.xml", sheet.as_str()),
    ] {
        writer.start_file(name, options).unwrap();
        writer.write_all(body.as_bytes()).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// The workbook a spec names: `synthetic:<rows>:<columns>`, or `file:<path>`.
fn workbook_for(spec: &str) -> Vec<u8> {
    match spec.split(':').collect::<Vec<_>>().as_slice() {
        ["synthetic", rows, columns] => {
            sparse_styled_xlsx(rows.parse().unwrap(), columns.parse().unwrap())
        }
        _ => match spec.split_once(':') {
            Some(("file", path)) => std::fs::read(path).unwrap(),
            _ => panic!("unreadable workbook spec {spec}"),
        },
    }
}

/// Convert the workbook `spec` names in a child process and return how long
/// it took. `None` means the budget ran out, and the child was killed.
fn convert_within(spec: &str, budget: Duration) -> Option<Duration> {
    let mut child = Command::new(std::env::current_exe().unwrap())
        .args(["child_process_converts_one_workbook", "--exact", "--nocapture"])
        .env(SPEC, spec)
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .unwrap();
    let started = Instant::now();
    loop {
        match child.try_wait().unwrap() {
            Some(status) => {
                assert!(status.success(), "converting {spec} failed in the child process");
                return Some(started.elapsed());
            }
            None if started.elapsed() >= budget => {
                child.kill().unwrap();
                let _ = child.wait();
                return None;
            }
            None => std::thread::sleep(Duration::from_millis(20)),
        }
    }
}

/// The child half of [`convert_within`]: one conversion in a process the
/// parent can kill. Without the spec in its environment this is not a child,
/// and there is nothing to do.
#[test]
fn child_process_converts_one_workbook() {
    let Ok(spec) = std::env::var(SPEC) else { return };
    let bytes = workbook_for(&spec);
    anydoc::to_markdown_bytes(&bytes, Format::Excel).unwrap();
}

#[test]
fn sparse_styled_cells_cost_stays_proportional() {
    // 40 columns wide, doubling the rows: enough work per step that process
    // startup is noise, and every step is bounded.
    let steps = [1_000usize, 2_000, 4_000, 8_000];
    let mut previous: Option<(usize, Duration)> = None;
    for rows in steps {
        let cells = rows * 40;
        let elapsed = convert_within(&format!("synthetic:{rows}:40"), Duration::from_secs(20))
            .unwrap_or_else(|| panic!("{cells} styled cells did not convert within 20s"));
        println!(
            "{cells} styled cells: {:?} ({:.3} us/cell)",
            elapsed,
            elapsed.as_secs_f64() * 1e6 / cells as f64
        );
        // Proportional work keeps microseconds-per-cell flat, so doubling the
        // cell count roughly doubles the time. Allow generous slack for a
        // cold cache and a debug build: 3x per doubling still passes for
        // linear work.
        if let Some((small_cells, small)) = previous {
            let growth = elapsed.as_secs_f64() / small.as_secs_f64();
            println!("{small_cells} -> {cells} cells: {growth:.1}x time");
            assert!(
                growth < 3.0,
                "doubling the styled cell count from {small_cells} to {cells} multiplied the \
                 conversion time by {growth:.1}x ({small:?} -> {elapsed:?}); the work is \
                 super-linear in the number of declared cells"
            );
        }
        previous = Some((cells, elapsed));
    }
}

#[test]
fn sparse_styled_sheet_converts_within_a_bounded_time() {
    // 3,500 rows x 200 styled columns = 700,000 declared cells, 3,500 of
    // which hold a value.
    let budget = Duration::from_secs(20);
    let elapsed = convert_within("synthetic:3500:200", budget);
    assert!(elapsed.is_some(), "700,000 styled empty cells did not convert within {budget:?}");
    println!("700,000 styled cells: {:?}", elapsed.unwrap());
}

#[test]
#[ignore = "needs ANYDOC_SPARSE_WORKBOOK"]
fn real_world_sparse_workbook_converts() {
    let path = std::env::var("ANYDOC_SPARSE_WORKBOOK")
        .expect("set ANYDOC_SPARSE_WORKBOOK to the workbook path");
    // 14.4 MB, 5.4 million declared cells, 42,000 values. Over five seconds
    // means the work is following the grid again.
    let budget = Duration::from_secs(5);
    let elapsed = convert_within(&format!("file:{path}"), budget);
    assert!(elapsed.is_some(), "{path} did not convert within {budget:?}");
    println!("{path}: {:?}", elapsed.unwrap());
}
