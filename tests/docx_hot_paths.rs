//! DOCX reading cost must follow the content, not the square of it.
//!
//! Three hot paths in the Word frontend used to grow faster than the
//! document did:
//!
//! * an unrecognised body-level element took its ordinal by rescanning every
//!   source node recorded so far, so unknown blocks cost O(n^2);
//! * the paragraph, run, table and image counters were keyed by freshly
//!   allocated part-path `String`s, one per item;
//! * every paragraph and every run re-walked its style's `basedOn` chain,
//!   allocating a set per walk and a lowercase name per style visited.
//!
//! A fourth path, `docx_create_positioned_dump`, lowercased the font name up
//! to three times per span and reformatted every attribute into a temporary
//! `String`.
//!
//! `docx_reading_cost_stays_proportional` measures three doubling steps and
//! fails when the cost per paragraph keeps rising.
//! `large_docx_reads_within_a_bounded_time`,
//! `docx_inspect_package_reads_within_a_bounded_time` and
//! `positioned_dump_creation_stays_within_a_bounded_time` give one large
//! input a hard wall-clock budget.
//!
//! Every measured run happens in a child worker process, so a run that
//! overruns its budget is killed rather than left burning a core for the rest
//! of the run. Building the input is outside the measurement; only the
//! library call is timed.

use std::io::{Cursor, Write};
use std::process::{Command, Stdio};
use std::time::{Duration, Instant};

/// Names the work the child process must do.
const SPEC: &str = "ANYDOC_DOCX_HOT_PATH_SPEC";

/// How deep the `basedOn` chain under every paragraph's style is. Word's own
/// chains are shallow; a chain this deep makes an unmemoized walk visible.
const CHAIN: usize = 24;

/// How many times each measurement runs. Parallel work on the machine can
/// only slow a run down, so the fastest attempt is the one to judge.
const ATTEMPTS: u32 = 3;

/// A styles part whose last style inherits through `CHAIN` ancestors, each
/// carrying a name and toggle properties the resolver has to look at.
fn styles_xml() -> String {
    let mut xml = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults>"#,
    );
    for level in 0..CHAIN {
        xml.push_str(&format!(r#"<w:style w:type="paragraph" w:styleId="S{level}">"#));
        xml.push_str(&format!(r#"<w:name w:val="Body Level {level}"/>"#));
        if level > 0 {
            xml.push_str(&format!(r#"<w:basedOn w:val="S{}"/>"#, level - 1));
        }
        xml.push_str(r#"<w:pPr><w:outlineLvl w:val="9"/></w:pPr>"#);
        xml.push_str(r#"<w:rPr><w:b w:val="0"/><w:i w:val="0"/></w:rPr>"#);
        xml.push_str("</w:style>");
    }
    // One character style so every run resolves a chain of its own too.
    xml.push_str(
        r#"<w:style w:type="character" w:styleId="C0"><w:name w:val="Emphasis"/><w:rPr><w:i/></w:rPr></w:style>"#,
    );
    xml.push_str("</w:styles>");
    xml
}

/// A document body of `paragraphs` styled paragraphs, three runs each, with
/// one unrecognised body-level element every fifth paragraph.
fn document_xml(paragraphs: usize) -> String {
    let mut xml = String::with_capacity(paragraphs * 400);
    xml.push_str(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#,
    );
    for index in 0..paragraphs {
        xml.push_str(&format!(r#"<w:p><w:pPr><w:pStyle w:val="S{}"/></w:pPr>"#, CHAIN - 1));
        xml.push_str(&format!(
            r#"<w:r><w:rPr><w:rStyle w:val="C0"/></w:rPr><w:t xml:space="preserve">para {index} </w:t></w:r>"#
        ));
        xml.push_str(r#"<w:r><w:t xml:space="preserve">middle </w:t></w:r>"#);
        xml.push_str(&format!(r#"<w:r><w:t>tail {index}</w:t></w:r>"#));
        xml.push_str("</w:p>");
        if index % 5 == 0 {
            // Not a block this frontend understands: recorded as unknown
            // source evidence with a per-part ordinal.
            xml.push_str(&format!(r#"<w:permStart w:id="{index}" w:edGrp="everyone"/>"#));
        }
    }
    xml.push_str(r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#);
    xml
}

/// A DOCX whose body holds `paragraphs` styled paragraphs.
fn synthetic_docx(paragraphs: usize) -> Vec<u8> {
    let content_types = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#;
    let doc_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;

    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    for (name, body) in [
        ("[Content_Types].xml", content_types.to_string()),
        ("_rels/.rels", root_rels.to_string()),
        ("word/_rels/document.xml.rels", doc_rels.to_string()),
        ("word/styles.xml", styles_xml()),
        ("word/document.xml", document_xml(paragraphs)),
    ] {
        writer.start_file(name, options).unwrap();
        writer.write_all(body.as_bytes()).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

/// A positioned PDF text dump of `lines` lines, four spans each, reusing a
/// small set of font names the way a real dump does.
fn positioned_dump(lines: usize) -> String {
    const FONTS: [&str; 4] = ["Helvetica", "Helvetica-Bold", "Times-Italic", "Arial-BoldOblique"];
    let mut dump = String::from("=== PAGE 1 === 612x792\n--- BLOCKS ---\n");
    for line in 0..lines {
        let y = 20 + (line % 700);
        dump.push_str(&format!("[LINE] rect=[40,{y},560,{}]\n", y + 12));
        for (span, font) in FONTS.iter().enumerate() {
            dump.push_str(&format!(
                "[{span}] [{},{y},{},{}] size=11.0 color=#101010 font='{font}' flags=0 | 'cell {line}.{span} <ok> & more'\n",
                40 + span * 130,
                40 + span * 130 + 120,
                y + 12,
            ));
        }
    }
    dump
}

/// How large the reference document is. Every child reads it first, so a
/// measurement can be expressed as a multiple of a fixed, known-small piece
/// of the same work: whatever else this machine is doing slows both.
const REFERENCE: usize = 500;

/// One measured run: what the job took, and what the reference document took
/// in the same process.
#[derive(Clone, Copy)]
struct Measurement {
    elapsed: Duration,
    reference: Duration,
}

impl Measurement {
    /// The job's cost as a multiple of the reference document's cost.
    fn relative(self) -> f64 {
        self.elapsed.as_secs_f64() / self.reference.as_secs_f64()
    }
}

/// Run the work `spec` names in a child process and return how long the
/// measured section took. `None` means the budget ran out, and the child was
/// killed. Building the input is deliberately outside the measurement: only
/// the library call is being judged.
fn measure(spec: &str, budget: Duration) -> Option<Measurement> {
    let mut child = Command::new(std::env::current_exe().unwrap())
        .args(["child_process_runs_one_docx_job", "--exact", "--nocapture"])
        .env(SPEC, spec)
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .unwrap();
    let started = Instant::now();
    loop {
        match child.try_wait().unwrap() {
            Some(status) => {
                assert!(status.success(), "{spec} failed in the child process");
                let mut reported = String::new();
                std::io::Read::read_to_string(child.stdout.as_mut().unwrap(), &mut reported)
                    .unwrap();
                let nanos = |key: &str| -> Duration {
                    let value = reported
                        .lines()
                        .find_map(|line| line.strip_prefix(key))
                        .unwrap_or_else(|| panic!("{spec} reported no {key}:\n{reported}"));
                    Duration::from_nanos(value.trim().parse().unwrap())
                };
                return Some(Measurement {
                    elapsed: nanos("elapsed_ns="),
                    reference: nanos("reference_ns="),
                });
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

/// The child half of [`run_within`]: one job in a process the parent can
/// kill. Without the spec in its environment this is not a child, and there
/// is nothing to do.
#[test]
fn child_process_runs_one_docx_job() {
    let Ok(spec) = std::env::var(SPEC) else { return };
    let (job, size) = spec.split_once(':').expect("spec is <job>:<size>");
    let size: usize = size.parse().unwrap();
    let reference_bytes = synthetic_docx(REFERENCE);
    let reference_started = Instant::now();
    anydoc::to_document_with_source(&reference_bytes, anydoc::Format::Docx).unwrap();
    println!("reference_ns={}", reference_started.elapsed().as_nanos());
    let elapsed = match job {
        "read" => {
            let bytes = synthetic_docx(size);
            let started = Instant::now();
            let parsed = anydoc::to_document_with_source(&bytes, anydoc::Format::Docx).unwrap();
            let elapsed = started.elapsed();
            assert_eq!(parsed.document.blocks.len(), size);
            elapsed
        }
        "inspect" => {
            let bytes = synthetic_docx(size);
            let started = Instant::now();
            let facts = anydoc::office_read::docx_inspect_package(&bytes).unwrap();
            let elapsed = started.elapsed();
            assert_eq!(facts.paragraphs, size as u32);
            elapsed
        }
        "dump" => {
            let dump = positioned_dump(size);
            let started = Instant::now();
            anydoc::office_create::docx_create_positioned_dump(&dump).unwrap();
            started.elapsed()
        }
        other => panic!("unknown job {other}"),
    };
    println!("elapsed_ns={}", elapsed.as_nanos());
}

/// The fastest of `attempts` runs. Other work on the machine can only make a
/// run slower, so the minimum is the honest cost.
fn fastest_of(spec: &str, budget: Duration, attempts: u32) -> Duration {
    (0..attempts)
        .filter_map(|_| measure(spec, budget).map(|m| m.elapsed))
        .min()
        .unwrap_or_else(|| panic!("no attempt at {spec} finished within {budget:?}"))
}

#[test]
fn docx_reading_cost_stays_proportional() {
    // Doubling the paragraph count: three runs and a fifth of an unknown
    // block each, every one resolving a 24-deep style chain. The sizes are
    // measured in interleaved rounds, so other work on this machine slows a
    // round rather than one size, and the fastest round is the honest cost.
    let steps = [2_000usize, 4_000, 8_000, 16_000];
    let budget = Duration::from_secs(20);
    // Every size is measured against the reference document read in the same
    // process, and the rounds are interleaved: whatever else this machine is
    // doing slows both halves of a ratio, so the ratio survives it. The
    // smallest ratio each round produced is the one to judge, because load
    // inflates a ratio and never deflates one.
    let mut best = [f64::INFINITY; 4];
    for round in 0..ATTEMPTS {
        for (slot, paragraphs) in steps.into_iter().enumerate() {
            let Some(measurement) = measure(&format!("read:{paragraphs}"), budget) else {
                continue;
            };
            let cost = measurement.relative();
            println!(
                "round {round}, {paragraphs} paragraphs: {:?} = {cost:.1} reference reads \
                 ({:.5} reads/paragraph)",
                measurement.elapsed,
                cost / paragraphs as f64
            );
            best[slot] = best[slot].min(cost);
        }
    }
    for slot in 1..steps.len() {
        let (small_count, paragraphs) = (steps[slot - 1], steps[slot]);
        assert!(best[slot].is_finite(), "no attempt at {paragraphs} paragraphs finished in 20s");
        let growth = best[slot] / best[slot - 1];
        println!("{small_count} -> {paragraphs} paragraphs: {growth:.1}x cost");
        assert!(
            growth < 2.6,
            "doubling the paragraph count from {small_count} to {paragraphs} multiplied the \
             reading cost by {growth:.1}x ({:.1} -> {:.1} reference reads); the work is \
             super-linear in the number of paragraphs, runs or unknown blocks",
            best[slot - 1],
            best[slot]
        );
    }
}

#[test]
fn large_docx_reads_within_a_bounded_time() {
    // 16,000 paragraphs, 48,000 runs, 3,200 unknown blocks.
    let budget = Duration::from_secs(20);
    let elapsed = fastest_of("read:16000", budget, ATTEMPTS);
    println!("16,000 paragraphs: {elapsed:?}");
    assert!(elapsed < Duration::from_secs(9), "16,000 paragraphs took {elapsed:?}");
}

#[test]
fn docx_inspect_package_reads_within_a_bounded_time() {
    // The same document inspected: one archive open, one parse of each part,
    // one walk for every markup counter.
    let budget = Duration::from_secs(20);
    let elapsed = fastest_of("inspect:16000", budget, ATTEMPTS);
    println!("inspect 16,000 paragraphs: {elapsed:?}");
    assert!(elapsed < Duration::from_secs(9), "inspecting 16,000 paragraphs took {elapsed:?}");
}

#[test]
fn positioned_dump_creation_stays_within_a_bounded_time() {
    // 4,000 lines x 4 spans = 16,000 spans over four distinct font names.
    let budget = Duration::from_secs(20);
    let elapsed = fastest_of("dump:4000", budget, ATTEMPTS);
    println!("16,000 positioned spans: {elapsed:?}");
    assert!(elapsed < Duration::from_secs(9), "16,000 spans took {elapsed:?}");
}
