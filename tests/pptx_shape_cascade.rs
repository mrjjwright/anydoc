//! Slide shapes must cost what their text costs, once.
//!
//! A slide shape carries no placeholder marker unless it is a placeholder, and
//! a `p:ph` lookup that walks the shape's whole subtree pays for every run and
//! every text node the shape holds before it can report the miss. The same is
//! true of a `lstStyle` scanned once per level, per shape and per table cell.
//! Both are per-shape constants, so a deck of text-heavy shapes multiplies
//! them:
//!
//! * `shape_text_cost_stays_proportional` doubles the runs a slide holds three
//!   times and fails when the cost per run keeps rising.
//! * `table_cell_cascade_cost_stays_proportional` doubles the table cells,
//!   each of which resolves the level styles of its own text body.
//! * `text_heavy_deck_converts_within_a_bounded_time` gives one deck of
//!   20,000 runs a hard wall-clock budget.
//! * `generic_content_types_detect_within_a_bounded_time` and
//!   `detection_reads_the_root_element_not_the_whole_main_part` bound
//!   detection over a 32 MiB main part, the path that falls back to that
//!   part's root element and used to parse all of it to read one name.
//!
//! The two bounded-time tests run their conversion in a child process, so one
//! that overruns its budget is killed rather than left burning a core for the
//! rest of the run.

use anydoc::Format;
use std::io::{Cursor, Write};
use std::process::{Command, Stdio};
use std::time::{Duration, Instant};

/// Names the deck the child process must convert.
const SPEC: &str = "ANYDOC_PPTX_SHAPE_SPEC";

const PRESENTATION_NS: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const RELS_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// One text body of `paragraphs` paragraphs, four runs each, under a
/// `lstStyle` that declares all nine levels - the shape shape that makes a
/// subtree-wide placeholder lookup expensive.
fn text_body(paragraphs: usize) -> String {
    let mut out = String::with_capacity(paragraphs * 200);
    out.push_str("<p:txBody><a:bodyPr/><a:lstStyle>");
    for level in 1..=9 {
        out.push_str(&format!("<a:lvl{level}pPr><a:defRPr b=\"0\"/></a:lvl{level}pPr>"));
    }
    out.push_str("</a:lstStyle>");
    for paragraph in 0..paragraphs {
        out.push_str("<a:p><a:pPr lvl=\"1\"><a:buNone/></a:pPr>");
        for run in 0..4 {
            out.push_str(&format!(
                "<a:r><a:rPr b=\"1\"/><a:t>paragraph {paragraph} run {run} </a:t></a:r>"
            ));
        }
        out.push_str("</a:p>");
    }
    out.push_str("</p:txBody>");
    out
}

/// A slide of `shapes` plain text boxes - no `p:ph`, so every placeholder
/// lookup is a miss - each holding `paragraphs` paragraphs.
fn text_slide(shapes: usize, paragraphs: usize) -> String {
    let mut out =
        format!("<p:sld xmlns:p=\"{PRESENTATION_NS}\" xmlns:a=\"{DRAWING_NS}\"><p:cSld><p:spTree>");
    for shape in 0..shapes {
        out.push_str(&format!(
            "<p:sp><p:nvSpPr><p:cNvPr id=\"{}\" name=\"Body {shape}\"/><p:cNvSpPr/>\
             <p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>\
             <a:ext cx=\"100\" cy=\"100\"/></a:xfrm><a:prstGeom prst=\"rect\"/>\
             <a:solidFill/></p:spPr>",
            shape + 2
        ));
        out.push_str(&text_body(paragraphs));
        out.push_str("</p:sp>");
    }
    out.push_str("</p:spTree></p:cSld></p:sld>");
    out
}

/// A slide holding one table of `rows` x 8 cells. Every cell resolves the
/// level styles of its own text body.
fn table_slide(rows: usize) -> String {
    let mut out = format!(
        "<p:sld xmlns:p=\"{PRESENTATION_NS}\" xmlns:a=\"{DRAWING_NS}\"><p:cSld><p:spTree>\
         <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"2\" name=\"Table\"/>\
         </p:nvGraphicFramePr><a:graphic><a:graphicData><a:tbl><a:tblPr firstRow=\"1\"/>"
    );
    for row in 0..rows {
        out.push_str("<a:tr>");
        for column in 0..8 {
            out.push_str("<a:tc><a:txBody><a:bodyPr/><a:lstStyle>");
            for level in 1..=9 {
                out.push_str(&format!("<a:lvl{level}pPr><a:defRPr i=\"0\"/></a:lvl{level}pPr>"));
            }
            out.push_str(&format!(
                "</a:lstStyle><a:p><a:r><a:t>r{row}c{column}</a:t></a:r></a:p></a:txBody></a:tc>"
            ));
        }
        out.push_str("</a:tr>");
    }
    out.push_str(
        "</a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>",
    );
    out
}

/// A package whose main part is a large `w:document` at a nonconventional
/// path, under a generic content type. Detection has nothing to go on but the
/// main part's root element, and the frontend opens and parses that same part
/// again straight afterwards, so reading the root must not cost a parse of it.
fn generic_typed_package(megabytes: usize) -> Vec<u8> {
    let paragraph = "<w:p><w:r><w:t>the quick brown fox jumps over the lazy dog</w:t>\
                     </w:r></w:p>";
    let target = megabytes * 1024 * 1024;
    let mut document = String::with_capacity(target + 256);
    document.push_str(
        "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">\
         <w:body>",
    );
    while document.len() < target {
        document.push_str(paragraph);
    }
    document.push_str("</w:body></w:document>");

    let root_rels = format!(
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\
         <Relationship Id=\"rId1\" Type=\"{RELS_NS}/officeDocument\" Target=\"content/main.xml\"/>\
         </Relationships>"
    );
    let content_types = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
         <Default Extension=\"xml\" ContentType=\"application/xml\"/></Types>";

    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    // Stored, not deflated: the cost under test is the XML, not the zip.
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for (name, body) in [
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels.as_str()),
        ("content/main.xml", document.as_str()),
    ] {
        writer.start_file(name, options).unwrap();
        writer.write_all(body.as_bytes()).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// Package `slides` into a .pptx.
fn pptx(slides: Vec<String>) -> Vec<u8> {
    let main_part = "ppt/presentation.xml";

    let mut slide_ids = String::new();
    let mut slide_rels = String::new();
    for index in 0..slides.len() {
        let id = index + 1;
        slide_ids.push_str(&format!("<p:sldId id=\"{}\" r:id=\"rId{id}\"/>", 255 + id));
        slide_rels.push_str(&format!(
            "<Relationship Id=\"rId{id}\" Type=\"{RELS_NS}/slide\" Target=\"slides/slide{id}.xml\"/>"
        ));
    }
    let presentation = format!(
        "<p:presentation xmlns:p=\"{PRESENTATION_NS}\" xmlns:r=\"{RELS_NS}\">\
         <p:sldIdLst>{slide_ids}</p:sldIdLst></p:presentation>"
    );
    let presentation_rels = format!(
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\
         {slide_rels}</Relationships>"
    );
    let root_rels = format!(
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\
         <Relationship Id=\"rIdMain\" Type=\"{RELS_NS}/officeDocument\" Target=\"{main_part}\"/>\
         </Relationships>"
    );
    let content_types =
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
         <Default Extension=\"xml\" ContentType=\"application/xml\"/>\
         <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\
         <Override PartName=\"/ppt/presentation.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml\"/>\
         </Types>"
            .to_string();

    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    let rels_part =
        format!("ppt/_rels/{}.rels", main_part.rsplit_once('/').map(|(_, name)| name).unwrap());
    let mut parts: Vec<(String, String)> = vec![
        ("[Content_Types].xml".to_string(), content_types),
        ("_rels/.rels".to_string(), root_rels),
        (main_part.to_string(), presentation),
        (rels_part, presentation_rels),
    ];
    for (index, slide) in slides.into_iter().enumerate() {
        parts.push((format!("ppt/slides/slide{}.xml", index + 1), slide));
    }
    // An embedded package: the part enumeration that records these must not
    // reopen the archive.
    parts.push(("ppt/embeddings/workbook.xlsx".to_string(), "PK".to_string()));
    for (name, body) in parts {
        writer.start_file(name, options).unwrap();
        writer.write_all(body.as_bytes()).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// What the child process must do: convert a deck, or detect a package.
enum Job {
    Convert(Vec<u8>),
    Detect(Vec<u8>),
}

/// The job a spec names.
fn job_for(spec: &str) -> Job {
    match spec.split(':').collect::<Vec<_>>().as_slice() {
        ["text", slides, shapes, paragraphs] => {
            let slides: usize = slides.parse().unwrap();
            let shapes: usize = shapes.parse().unwrap();
            let paragraphs: usize = paragraphs.parse().unwrap();
            Job::Convert(pptx((0..slides).map(|_| text_slide(shapes, paragraphs)).collect()))
        }
        ["table", rows] => Job::Convert(pptx(vec![table_slide(rows.parse().unwrap())])),
        ["detect", megabytes] => Job::Detect(generic_typed_package(megabytes.parse().unwrap())),
        _ => panic!("unreadable deck spec {spec}"),
    }
}

/// Run the deck `spec` names in a child process and return how long it took.
/// `None` means the budget ran out, and the child was killed.
fn run_within(spec: &str, budget: Duration) -> Option<Duration> {
    let mut child = Command::new(std::env::current_exe().unwrap())
        .args(["child_process_converts_one_deck", "--exact", "--nocapture"])
        .env(SPEC, spec)
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .unwrap();
    let started = Instant::now();
    loop {
        match child.try_wait().unwrap() {
            Some(status) => {
                assert!(status.success(), "running {spec} failed in the child process");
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

/// The child half of [`run_within`]: one run in a process the parent can kill.
/// Without the spec in its environment this is not a child, and there is
/// nothing to do.
#[test]
fn child_process_converts_one_deck() {
    let Ok(spec) = std::env::var(SPEC) else { return };
    match job_for(&spec) {
        Job::Convert(bytes) => {
            anydoc::to_markdown_bytes(&bytes, Format::Pptx).unwrap();
        }
        Job::Detect(bytes) => assert_eq!(Format::from_bytes(&bytes), Some(Format::Docx)),
    }
}

/// Assert that each doubling of the content costs at most 2.5x the step
/// before it, which proportional work satisfies with room to spare.
///
/// `decks` must be ordered small to large, each one double the last. The
/// growth for a pair is measured inside a single round, back to back, and the
/// lowest of several rounds is the one reported: a busy machine slows both
/// halves of a round together and cancels out of their ratio, where it would
/// not cancel out of two measurements taken minutes apart.
fn assert_doublings_stay_proportional(unit: &str, counts: &[usize], decks: &[Vec<u8>]) {
    let rounds = 4;
    let mut fastest = vec![Duration::MAX; decks.len()];
    let mut growth = vec![f64::MAX; decks.len()];
    for _ in 0..rounds {
        let round: Vec<Duration> = decks
            .iter()
            .map(|deck| {
                let started = Instant::now();
                anydoc::to_document(deck, Some(Format::Pptx)).unwrap();
                started.elapsed()
            })
            .collect();
        for index in 0..decks.len() {
            fastest[index] = fastest[index].min(round[index]);
            if index > 0 {
                let ratio = round[index].as_secs_f64() / round[index - 1].as_secs_f64();
                growth[index] = growth[index].min(ratio);
            }
        }
    }
    for index in 0..decks.len() {
        let (count, elapsed) = (counts[index], fastest[index]);
        println!(
            "{count} {unit}: {elapsed:?} ({:.3} us/{unit})",
            elapsed.as_secs_f64() * 1e6 / count as f64
        );
        if index == 0 {
            continue;
        }
        let small_count = counts[index - 1];
        println!("{small_count} -> {count} {unit}: {:.1}x time", growth[index]);
        assert!(
            growth[index] < 2.5,
            "doubling the {unit} from {small_count} to {count} multiplied the parse time by \
             {:.1}x, the best of {rounds} rounds; the work is not proportional to the content",
            growth[index]
        );
    }
}

#[test]
fn shape_text_cost_stays_proportional() {
    // One slide of 5 text boxes, doubling the paragraphs each one holds. Four
    // runs per paragraph, so the last step carries 20,000 runs. No shape is a
    // placeholder, so every placeholder lookup misses - the case that used to
    // pay for the shape's whole text, three times over.
    let steps = [125usize, 250, 500, 1_000];
    let decks: Vec<Vec<u8>> =
        steps.iter().map(|&paragraphs| pptx(vec![text_slide(5, paragraphs)])).collect();
    let runs: Vec<usize> = steps.iter().map(|&paragraphs| 5 * 4 * paragraphs).collect();
    assert_doublings_stay_proportional("runs", &runs, &decks);
}

#[test]
fn table_cell_cascade_cost_stays_proportional() {
    // One table, 8 columns, doubling the rows. Every cell resolves the nine
    // level styles of its own text body.
    let steps = [250usize, 500, 1_000, 2_000];
    let decks: Vec<Vec<u8>> = steps.iter().map(|&rows| pptx(vec![table_slide(rows)])).collect();
    let cells: Vec<usize> = steps.iter().map(|&rows| rows * 8).collect();
    assert_doublings_stay_proportional("cells", &cells, &decks);
}

#[test]
fn text_heavy_deck_converts_within_a_bounded_time() {
    // 2 slides x 10 shapes x 1,000 paragraphs x 4 runs = 20,000 runs, none of
    // them in a placeholder. Sized so an unoptimized build on a busy machine
    // still fits the budget; the kill is what makes an overrun a failure
    // instead of a hang.
    let budget = Duration::from_secs(20);
    let elapsed = run_within("text:2:10:1000", budget);
    assert!(elapsed.is_some(), "20,000 runs did not convert within {budget:?}");
    let elapsed = elapsed.unwrap();
    println!("20,000 runs: {elapsed:?}");
    assert!(
        elapsed < Duration::from_secs(9),
        "20,000 runs took {elapsed:?}; the budget is single-digit seconds"
    );
}

#[test]
fn generic_content_types_detect_within_a_bounded_time() {
    // Generic content types force detection onto the main part's root
    // element. A 32 MiB main part, including building it.
    let budget = Duration::from_secs(20);
    let elapsed = run_within("detect:32", budget);
    assert!(elapsed.is_some(), "detection did not finish within {budget:?}");
    let elapsed = elapsed.unwrap();
    println!("detecting a 32 MiB generic-typed main part: {elapsed:?}");
    assert!(
        elapsed < Duration::from_secs(9),
        "detection took {elapsed:?}; the budget is single-digit seconds"
    );
}

#[test]
fn detection_reads_the_root_element_not_the_whole_main_part() {
    // Timed in-process, with the package built beforehand, so only detection
    // is measured. The root element is the first tag of the part: finding it
    // must cost the first tag, not a tree over 32 MiB of paragraphs the
    // frontend is about to parse anyway.
    let bytes = generic_typed_package(32);
    let started = Instant::now();
    assert_eq!(Format::from_bytes(&bytes), Some(Format::Docx));
    let elapsed = started.elapsed();
    println!("detection over a 32 MiB main part: {elapsed:?}");
    assert!(
        elapsed < Duration::from_millis(500),
        "detection of a 32 MiB main part took {elapsed:?}; it is parsing the part, not \
         reading its root element"
    );
}
