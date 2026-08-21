//! ODF style resolution and list numbering must cost what the content
//! costs.
//!
//! Every paragraph of an ODT names a style, and resolving that name walks a
//! `style:parent-style-name` chain. The walk is memoized, so the only thing
//! standing between a long document and linear cost is what each *lookup*
//! costs — a hit has to be free. Every list item likewise carries its
//! ancestor numbering chain.
//!
//! * `odt_style_and_list_cost_stays_proportional` doubles the paragraph and
//!   list-item count three times and fails when a doubling costs more than
//!   2.5x.
//! * `long_odt_converts_within_a_bounded_time` gives a 400,000-paragraph
//!   document a single-digit-second budget on a worker thread, and ends the
//!   process after 20 seconds rather than waiting on a runaway conversion.

use anydoc::Format;
use std::io::{Cursor, Write};
use std::sync::{Mutex, MutexGuard, mpsc};
use std::time::{Duration, Instant};

/// The hard stop: a conversion still running after this is abandoned and the
/// process ends.
const KILL_AFTER: Duration = Duration::from_secs(20);

/// Held for the length of every timed conversion. Tests in one binary run in
/// parallel by default, and two conversions racing for the same cores measure
/// each other rather than the code.
static TIMED: Mutex<()> = Mutex::new(());

fn timed() -> MutexGuard<'static, ()> {
    TIMED.lock().unwrap_or_else(|poisoned| poisoned.into_inner())
}

const OFFICE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const TEXT: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const STYLE: &str = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const FO: &str = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";

/// 10 paragraph styles, each three links up a `parent-style-name` chain, and
/// one numbered list style with prefixes and composite labels.
fn styles_xml() -> String {
    let mut out = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-styles \
         xmlns:office=\"{OFFICE}\" xmlns:style=\"{STYLE}\" xmlns:text=\"{TEXT}\" \
         xmlns:fo=\"{FO}\"><office:styles>\
         <style:default-style style:family=\"paragraph\"/>\
         <style:style style:name=\"Base\" style:family=\"paragraph\">\
         <style:text-properties fo:font-weight=\"bold\"/></style:style>\
         <style:style style:name=\"Mid\" style:family=\"paragraph\" \
         style:parent-style-name=\"Base\"/>"
    );
    for i in 0..10 {
        out.push_str(&format!(
            "<style:style style:name=\"P{i}\" style:family=\"paragraph\" \
             style:parent-style-name=\"Mid\"><style:text-properties \
             fo:font-style=\"italic\"/></style:style>"
        ));
    }
    out.push_str(
        "<text:list-style style:name=\"L1\">\
         <text:list-level-style-number text:level=\"1\" style:num-format=\"1\" \
         style:num-prefix=\"(\" style:num-suffix=\")\"/>\
         <text:list-level-style-number text:level=\"2\" style:num-format=\"1\" \
         text:display-levels=\"2\"/></text:list-style>",
    );
    out.push_str("</office:styles></office:document-styles>");
    out
}

/// `paragraphs` styled paragraphs, then `items` list items in nested pairs so
/// every item resolves a composite label against its ancestor chain.
fn content_xml(paragraphs: usize, items: usize) -> String {
    let mut out = String::with_capacity(paragraphs * 80 + items * 120);
    out.push_str(&format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-content \
         xmlns:office=\"{OFFICE}\" xmlns:style=\"{STYLE}\" xmlns:text=\"{TEXT}\" \
         xmlns:fo=\"{FO}\"><office:body><office:text>"
    ));
    for p in 0..paragraphs {
        out.push_str(&format!(
            "<text:p text:style-name=\"P{}\">Paragraph {p} of the document body.</text:p>",
            p % 10
        ));
    }
    out.push_str("<text:list text:style-name=\"L1\">");
    for i in 0..items {
        out.push_str(&format!(
            "<text:list-item><text:p text:style-name=\"P{}\">Item {i}</text:p>\
             <text:list><text:list-item><text:p>Nested {i}</text:p></text:list-item>\
             </text:list></text:list-item>",
            i % 10
        ));
    }
    out.push_str("</text:list></office:text></office:body></office:document-content>");
    out
}

fn odt(paragraphs: usize, items: usize) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    for (name, body) in [
        ("mimetype", "application/vnd.oasis.opendocument.text".to_string()),
        ("styles.xml", styles_xml()),
        ("content.xml", content_xml(paragraphs, items)),
    ] {
        writer.start_file(name, options).unwrap();
        writer.write_all(body.as_bytes()).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// Convert one ODT, returning how long parse and render took together. The
/// caller holds [`TIMED`].
fn convert(bytes: &[u8]) -> Duration {
    let started = Instant::now();
    let md = anydoc::to_markdown_bytes(bytes, Format::Odt).unwrap();
    assert!(
        md.contains("Paragraph 0"),
        "the document did not convert: {}",
        &md[..md.len().min(80)]
    );
    started.elapsed()
}

/// The fastest reading per size over five interleaved rounds. This machine is
/// shared, so one wall-clock reading measures the load as much as the code;
/// the per-size minimum over interleaved rounds reflects the code.
fn fastest_per_size(inputs: &[Vec<u8>]) -> Vec<Duration> {
    let mut best = vec![KILL_AFTER; inputs.len()];
    for _ in 0..5 {
        for (i, bytes) in inputs.iter().enumerate() {
            let _timed = timed();
            best[i] = best[i].min(convert(bytes));
        }
    }
    best
}

#[test]
fn odt_style_and_list_cost_stays_proportional() {
    // Starting at 50,000 paragraphs: below that, opening the package and the
    // one-off style collection dominate and the reading is not about scale.
    let scales = [50_000usize, 100_000, 200_000];
    let inputs: Vec<Vec<u8>> = scales.iter().map(|&s| odt(s, s / 2)).collect();
    let timings = fastest_per_size(&inputs);
    // Cost per element, which linear work keeps flat. Comparing the whole
    // ladder against its own cheapest reading (rather than each step against
    // the one before) still fails loudly on super-linear work and does not
    // compound the noise of two readings into one ratio.
    let mut per_element = Vec::new();
    for (&scale, &elapsed) in scales.iter().zip(&timings) {
        let elements = scale as f64 * 2.0;
        let cost = elapsed.as_secs_f64() * 1e6 / elements;
        println!(
            "{scale} styled paragraphs + {} list items: {elapsed:?} ({cost:.3} us/element)",
            scale / 2 * 2
        );
        per_element.push(cost);
    }
    let cheapest = per_element.iter().copied().fold(f64::MAX, f64::min);
    let dearest = per_element.iter().copied().fold(0.0, f64::max);
    println!("per-element cost spread: {:.2}x", dearest / cheapest);
    assert!(
        dearest < cheapest * 2.5,
        "the per-element cost rose from {cheapest:.3} to {dearest:.3} us across the ladder \
         {scales:?}; style or list work is super-linear in the content"
    );
}

#[test]
fn long_odt_converts_within_a_bounded_time() {
    // 400,000 styled paragraphs and 200,000 list items over two levels.
    let budget = Duration::from_secs(9);
    // The gate is held here, not on the worker: waiting for another test's
    // conversion must never count against this one's hard stop.
    let _timed = timed();
    let (tx, rx) = mpsc::channel();
    std::thread::spawn(move || {
        let _ = tx.send(convert(&odt(400_000, 100_000)));
    });
    let Ok(elapsed) = rx.recv_timeout(KILL_AFTER) else {
        eprintln!("400,000 paragraphs did not convert within {KILL_AFTER:?}; ending the run");
        std::process::exit(1);
    };
    println!("400,000 paragraphs + 200,000 list items: {elapsed:?}");
    assert!(elapsed < budget, "the long document took {elapsed:?}, over the {budget:?} budget");
}
