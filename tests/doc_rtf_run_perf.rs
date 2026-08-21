//! The legacy `.doc` and RTF frontends must cost what their formatting runs
//! cost, not what their characters cost.
//!
//! Both frontends walk a document one character at a time:
//!
//! * `.doc` resolved the character style per character - two run binary
//!   searches, a stylesheet lookup and a re-application of the same CHPX
//!   sprms - although the style only changes at a run boundary.
//! * RTF allocated a `String` per character, cleaned it in a second
//!   allocation, and gave every character its own `Inline::Text` node. That is
//!   what `\uNNNN`-escaped text - any non-Latin document - is made of.
//!
//! The tests here:
//!
//! * `doc_character_walk_cost_stays_proportional` and
//!   `rtf_escaped_character_cost_stays_proportional` double the character
//!   count three times and fail when a doubling costs more than 2.5x.
//! * `doc_long_document_converts_within_a_bounded_time` and
//!   `rtf_large_escaped_document_converts_within_a_bounded_time` give 400,000
//!   characters a 5 second budget.
//! * `rtf_escaped_text_yields_one_node_per_styled_run` is the shape proof
//!   behind the RTF speed: the node count follows the runs, not the
//!   characters.
//!
//! Every conversion runs on a worker thread the harness abandons after 20
//! seconds, taking the process with it so nothing is left burning a core.

use anydoc::Format;
use anydoc::model::{Block, Inline};
use std::fmt::Write as _;
use std::sync::mpsc;
use std::time::{Duration, Instant};

// ---------------------------------------------------------------------------
// Timing harness

/// The wall the harness enforces. A conversion that overruns it fails the run.
const KILL_AFTER: Duration = Duration::from_secs(20);

/// Held for the length of every timed conversion. Tests in one binary run in
/// parallel by default, and two conversions racing for the same core measure
/// each other rather than the code.
static TIMED: std::sync::Mutex<()> = std::sync::Mutex::new(());

/// Convert on a worker thread, abandoning it after [`KILL_AFTER`]. An overrun
/// exits the process, so a runaway conversion stops burning a core instead of
/// outliving the test that started it.
fn convert_or_die(bytes: Vec<u8>, format: Format, what: &str) -> Duration {
    let _timed = TIMED.lock().unwrap_or_else(|poisoned| poisoned.into_inner());
    let (tx, rx) = mpsc::channel();
    std::thread::spawn(move || {
        let started = Instant::now();
        let doc = anydoc::to_document(&bytes, format).unwrap();
        assert!(!doc.blocks.is_empty());
        let _ = tx.send(started.elapsed());
    });
    match rx.recv_timeout(KILL_AFTER) {
        Ok(elapsed) => elapsed,
        Err(_) => {
            eprintln!("{what} did not convert within {KILL_AFTER:?}");
            std::process::exit(1);
        }
    }
}

/// The fastest conversion of each size over seven interleaved rounds. Build
/// machines are shared, so a single wall-clock reading measures the load as
/// much as the code; the per-size minimum over interleaved rounds is the
/// reading that reflects the code.
fn fastest_per_size(
    sizes: &[usize],
    format: Format,
    make: impl Fn(usize) -> Vec<u8>,
) -> Vec<Duration> {
    let inputs: Vec<Vec<u8>> = sizes.iter().map(|&n| make(n)).collect();
    let mut best: Vec<Duration> = vec![KILL_AFTER; sizes.len()];
    for _ in 0..7 {
        for (i, bytes) in inputs.iter().enumerate() {
            let what = format!("{} characters", sizes[i]);
            best[i] = best[i].min(convert_or_die(bytes.clone(), format, &what));
        }
    }
    best
}

/// Report a doubling ladder and fail on the first doubling that costs more
/// than 2.5x, the point at which the per-character work is no longer flat.
fn assert_doubling_stays_linear(sizes: &[usize], timings: &[Duration], what: &str, cause: &str) {
    let mut previous: Option<(usize, Duration)> = None;
    for (&chars, &elapsed) in sizes.iter().zip(timings) {
        println!(
            "{chars} {what}: {elapsed:?} ({:.3} us/char)",
            elapsed.as_secs_f64() * 1e6 / chars as f64
        );
        if let Some((small_chars, small)) = previous {
            let growth = elapsed.as_secs_f64() / small.as_secs_f64();
            println!("{small_chars} -> {chars}: {growth:.1}x time");
            assert!(
                growth < 2.5,
                "doubling from {small_chars} to {chars} {what} multiplied the conversion time by \
                 {growth:.1}x ({small:?} -> {elapsed:?}); {cause}"
            );
        }
        previous = Some((chars, elapsed));
    }
}

// ---------------------------------------------------------------------------
// Synthetic RTF

/// An RTF document of `chars` `\uNNNN`-escaped characters, in paragraphs of
/// 40 and with the bold toggle flipped every 20 characters: the shape of a
/// Word-exported Cyrillic or CJK document.
fn escaped_rtf(chars: usize) -> Vec<u8> {
    let mut out = String::with_capacity(chars * 8 + 32);
    out.push_str(r"{\rtf1\ansi\ansicpg1252 ");
    for i in 0..chars {
        if i % 20 == 0 {
            out.push_str(if (i / 20) % 2 == 0 { r"\b " } else { r"\b0 " });
        }
        // U+0430..U+044F: Cyrillic, the range Word escapes.
        let code = 0x0430 + (i % 32);
        write!(out, "\\u{code}?").unwrap();
        if (i + 1) % 40 == 0 {
            out.push_str(r"\par ");
        }
    }
    out.push('}');
    out.into_bytes()
}

// ---------------------------------------------------------------------------
// Synthetic legacy .doc

/// Characters per CHPX formatting run.
const RUN_CHARS: usize = 20;
/// Characters per paragraph, the last of which is the paragraph mark.
const PARA_CHARS: usize = 40;
/// Formatting runs described by one 512-byte FKP page.
const RUNS_PER_PAGE: usize = 20;
/// Where the text stream starts in `WordDocument`, past the FIB.
const TEXT_FC: usize = 0x400;

/// One 512-byte CHPX FKP page over the runs bounded by `fcs` (`count + 1`
/// entries). Every run carries a real sprm, so resolving per character would
/// re-apply it per character.
fn chpx_page(fcs: &[u32]) -> [u8; 512] {
    let count = fcs.len() - 1;
    let mut page = [0u8; 512];
    for (k, fc) in fcs.iter().enumerate() {
        page[k * 4..k * 4 + 4].copy_from_slice(&fc.to_le_bytes());
    }
    for k in 0..count {
        // grpprls live in the page's tail; the stored offset is in words.
        let off = 256 + k * 4;
        page[(count + 1) * 4 + k] = (off / 2) as u8;
        // sprmCFBold / sprmCFItalic, one-byte operand: a toggle to apply.
        let sprm: [u8; 3] = if k % 2 == 0 { [0x35, 0x08, 0x01] } else { [0x36, 0x08, 0x01] };
        page[off] = sprm.len() as u8;
        page[off + 1..off + 1 + sprm.len()].copy_from_slice(&sprm);
    }
    page[511] = count as u8;
    page
}

/// One 512-byte PAPX FKP page over the paragraphs bounded by `fcs`, each on
/// istd 0 with no sprms of its own.
fn papx_page(fcs: &[u32]) -> [u8; 512] {
    let count = fcs.len() - 1;
    let mut page = [0u8; 512];
    for (k, fc) in fcs.iter().enumerate() {
        page[k * 4..k * 4 + 4].copy_from_slice(&fc.to_le_bytes());
    }
    for k in 0..count {
        // A PAPX entry is a 13-byte BX: the grpprl offset plus its PHE.
        let off = 352 + k * 4;
        page[(count + 1) * 4 + k * 13] = (off / 2) as u8;
        // cb in words: a 3-byte grpprl holding istd 0 and no sprms.
        page[off] = 2;
    }
    page[511] = count as u8;
    page
}

/// A PLCF over FKP pages: one more fc bound than pages, then a page number
/// each.
fn plcf(bounds: &[u32], page_numbers: &[usize]) -> Vec<u8> {
    let mut out = Vec::with_capacity(bounds.len() * 4 + page_numbers.len() * 4);
    for fc in bounds {
        out.extend_from_slice(&fc.to_le_bytes());
    }
    for pn in page_numbers {
        out.extend_from_slice(&(*pn as u32).to_le_bytes());
    }
    out
}

/// Absolute fc bounds every `step` characters, plus the end of the text.
fn boundaries(chars: usize, step: usize) -> Vec<u32> {
    let mut fcs: Vec<u32> =
        (0..chars.div_ceil(step)).map(|r| (TEXT_FC + r * step) as u32).collect();
    fcs.push((TEXT_FC + chars) as u32);
    fcs
}

/// A legacy single-piece `.doc` of `chars` compressed characters in
/// paragraphs of [`PARA_CHARS`] with CHPX runs of [`RUN_CHARS`].
fn synthetic_doc(chars: usize) -> Vec<u8> {
    let mut text = Vec::with_capacity(chars);
    for i in 0..chars {
        text.push(if (i + 1) % PARA_CHARS == 0 { b'\r' } else { b'a' + (i % 26) as u8 });
    }

    let mut word_doc = vec![0u8; TEXT_FC];
    word_doc.extend_from_slice(&text);
    // FKP pages are addressed by 512-byte page number.
    word_doc.resize(word_doc.len().next_multiple_of(512), 0);

    // Each PLCF is built as its pages are appended, so a page's number is
    // known exactly once.
    let mut build = |fcs: &[u32], chpx: bool| -> Vec<u8> {
        let runs = fcs.len() - 1;
        let mut bounds = Vec::new();
        let mut page_numbers = Vec::new();
        let mut start = 0;
        while start < runs {
            let end = (start + RUNS_PER_PAGE).min(runs);
            let page_fcs = &fcs[start..=end];
            bounds.push(page_fcs[0]);
            page_numbers.push(word_doc.len() / 512);
            let page = if chpx { chpx_page(page_fcs) } else { papx_page(page_fcs) };
            word_doc.extend_from_slice(&page);
            start = end;
        }
        bounds.push(*fcs.last().unwrap());
        plcf(&bounds, &page_numbers)
    };
    let chpx_plcf = build(&boundaries(chars, RUN_CHARS), true);
    let papx_plcf = build(&boundaries(chars, PARA_CHARS), false);

    let mut table = Vec::with_capacity(chpx_plcf.len() + papx_plcf.len());
    table.extend_from_slice(&chpx_plcf);
    table.extend_from_slice(&papx_plcf);

    // FIB base: magic, Word 97, English, one compressed piece, and the two
    // formatting PLCFs.
    let put32 = |buf: &mut [u8], off: usize, v: u32| {
        buf[off..off + 4].copy_from_slice(&v.to_le_bytes());
    };
    let put16 = |buf: &mut [u8], off: usize, v: u16| {
        buf[off..off + 2].copy_from_slice(&v.to_le_bytes());
    };
    put16(&mut word_doc, 0x00, 0xA5EC);
    put16(&mut word_doc, 0x02, 0x00C1);
    put16(&mut word_doc, 0x06, 0x0409);
    put32(&mut word_doc, 0x18, TEXT_FC as u32);
    put32(&mut word_doc, 0x1C, (TEXT_FC + chars) as u32);
    put32(&mut word_doc, 0x4C, chars as u32);
    put32(&mut word_doc, 0xFA, 0);
    put32(&mut word_doc, 0xFE, chpx_plcf.len() as u32);
    put32(&mut word_doc, 0x102, chpx_plcf.len() as u32);
    put32(&mut word_doc, 0x106, papx_plcf.len() as u32);

    // Stream order is CFB name order: shorter names first.
    write_cfb(&[("0Table", &table), ("WordDocument", &word_doc)])
}

// ---------------------------------------------------------------------------
// Minimal CFB v3 writer, the Rust twin of `write_cfb` in `gen_fixtures.py`

const SECT: usize = 512;
const ENDOFCHAIN: u32 = 0xFFFF_FFFE;
const FATSECT: u32 = 0xFFFF_FFFD;
const FREESECT: u32 = 0xFFFF_FFFF;
const NOSTREAM: u32 = 0xFFFF_FFFF;

/// One 128-byte directory entry.
fn dir_entry(name: &str, kind: u8, right: u32, child: u32, start: u32, size: u64) -> Vec<u8> {
    let mut raw: Vec<u8> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
    raw.extend_from_slice(&[0, 0]);
    let name_len = raw.len() as u16;
    let mut out = raw;
    out.resize(64, 0);
    out.extend_from_slice(&name_len.to_le_bytes());
    out.push(kind);
    out.push(1); // black
    out.extend_from_slice(&NOSTREAM.to_le_bytes()); // left sibling
    out.extend_from_slice(&right.to_le_bytes());
    out.extend_from_slice(&child.to_le_bytes());
    out.extend_from_slice(&[0u8; 16]); // clsid
    out.extend_from_slice(&[0u8; 4]); // state bits
    out.extend_from_slice(&[0u8; 16]); // ctime / mtime
    out.extend_from_slice(&start.to_le_bytes());
    out.extend_from_slice(&size.to_le_bytes());
    out
}

/// A CFB v3 file of the given streams, every stream padded past the 4096-byte
/// mini-stream cutoff so no mini-FAT is needed.
fn write_cfb(streams: &[(&str, &[u8])]) -> Vec<u8> {
    let mut fat: Vec<u32> = Vec::new();
    let mut sectors: Vec<u8> = Vec::new();

    let mut add_chain = |data: &[u8], fat: &mut Vec<u32>| -> u32 {
        if data.is_empty() {
            return ENDOFCHAIN;
        }
        let first = (sectors.len() / SECT) as u32;
        let count = data.len().div_ceil(SECT);
        sectors.extend_from_slice(data);
        sectors.resize(sectors.len().next_multiple_of(SECT), 0);
        for i in 0..count {
            fat.push(if i + 1 < count { first + i as u32 + 1 } else { ENDOFCHAIN });
        }
        first
    };

    let mut entries = vec![Vec::new()]; // the root entry, filled in below
    let placed: Vec<(u32, u64)> = streams
        .iter()
        .map(|(_, data)| {
            let mut padded = data.to_vec();
            if !padded.is_empty() && padded.len() < 4096 {
                padded.resize(4096, 0);
            }
            let size = padded.len() as u64;
            (add_chain(&padded, &mut fat), size)
        })
        .collect();
    for (i, (name, _)) in streams.iter().enumerate() {
        let sid = i as u32 + 1;
        let right = if (sid as usize) < streams.len() { sid + 1 } else { NOSTREAM };
        let (start, size) = placed[i];
        entries.push(dir_entry(name, 2, right, NOSTREAM, start, size));
    }
    let child = if streams.is_empty() { NOSTREAM } else { 1 };
    entries[0] = dir_entry("Root Entry", 5, NOSTREAM, child, ENDOFCHAIN, 0);

    let mut dir_data: Vec<u8> = entries.concat();
    dir_data.resize(dir_data.len().next_multiple_of(SECT), 0);
    let dir_start = add_chain(&dir_data, &mut fat);

    // FAT sectors hold 128 entries each and are marked FATSECT in the FAT.
    let mut fat_count = 1;
    while (fat.len() + fat_count).div_ceil(128) > fat_count {
        fat_count += 1;
    }
    let fat_start = (sectors.len() / SECT) as u32;
    let mut full_fat = fat;
    full_fat.extend(std::iter::repeat_n(FATSECT, fat_count));
    full_fat.resize(fat_count * 128, FREESECT);
    for entry in &full_fat {
        sectors.extend_from_slice(&entry.to_le_bytes());
    }

    let mut header: Vec<u8> = Vec::with_capacity(SECT);
    header.extend_from_slice(&[0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    header.extend_from_slice(&[0u8; 16]); // clsid
    for v in [0x003Eu16, 0x0003, 0xFFFE, 9, 6, 0] {
        header.extend_from_slice(&v.to_le_bytes());
    }
    for v in [
        0u32,             // reserved
        0,                // reserved
        fat_count as u32, // FAT sector count
        dir_start,        // first directory sector
        0,                // transaction signature
        4096,             // mini-stream cutoff
        ENDOFCHAIN,       // first mini-FAT sector
        0,                // mini-FAT sector count
        ENDOFCHAIN,       // first DIFAT sector
        0,                // DIFAT sector count
    ] {
        header.extend_from_slice(&v.to_le_bytes());
    }
    for i in 0..109u32 {
        let entry = if (i as usize) < fat_count { fat_start + i } else { FREESECT };
        header.extend_from_slice(&entry.to_le_bytes());
    }
    assert_eq!(header.len(), SECT);

    header.extend_from_slice(&sectors);
    header
}

// ---------------------------------------------------------------------------
// Tests

#[test]
fn doc_character_walk_cost_stays_proportional() {
    let sizes = [12_500usize, 25_000, 50_000, 100_000];
    let timings = fastest_per_size(&sizes, Format::Doc, synthetic_doc);
    assert_doubling_stays_linear(
        &sizes,
        &timings,
        "characters",
        "character style resolution is costing more than one resolution per formatting run",
    );
}

#[test]
fn doc_long_document_converts_within_a_bounded_time() {
    // 400,000 characters, 20,000 CHPX runs, 10,000 paragraphs.
    let budget = Duration::from_secs(5);
    let elapsed = convert_or_die(synthetic_doc(400_000), Format::Doc, "400,000 characters");
    println!("400,000 characters: {elapsed:?}");
    assert!(elapsed < budget, "400,000 characters took {elapsed:?}, over the {budget:?} budget");
}

#[test]
fn rtf_escaped_character_cost_stays_proportional() {
    let sizes = [12_500usize, 25_000, 50_000, 100_000];
    let timings = fastest_per_size(&sizes, Format::Rtf, escaped_rtf);
    assert_doubling_stays_linear(
        &sizes,
        &timings,
        "escaped characters",
        "escaped text is costing more than one buffered push per character",
    );
}

#[test]
fn rtf_large_escaped_document_converts_within_a_bounded_time() {
    let budget = Duration::from_secs(5);
    let elapsed = convert_or_die(escaped_rtf(400_000), Format::Rtf, "400,000 escaped characters");
    println!("400,000 escaped characters: {elapsed:?}");
    assert!(
        elapsed < budget,
        "400,000 escaped characters took {elapsed:?}, over the {budget:?} budget"
    );
}

#[test]
fn rtf_escaped_text_yields_one_node_per_styled_run() {
    // 40 escaped characters in one paragraph with the bold toggle flipped
    // every 20: two runs, so two text nodes - not forty.
    let doc = anydoc::to_document(&escaped_rtf(40), Format::Rtf).unwrap();
    let Block::Paragraph(inlines) = &doc.blocks[0] else { panic!("{:?}", doc.blocks) };
    let texts: Vec<&String> = inlines
        .iter()
        .map(|i| match i {
            Inline::Text { text, .. } => text,
            other => panic!("{other:?}"),
        })
        .collect();
    assert_eq!(texts.len(), 2, "{texts:?}");
    assert_eq!(texts[0].chars().count(), 20);
    assert_eq!(texts[1].chars().count(), 20);
}

#[test]
fn doc_paragraphs_and_styles_survive_the_synthetic_builder() {
    // The scaling tests only mean something if the synthetic document really
    // exercises the walk: paragraphs, text, and alternating run styles.
    let doc = anydoc::to_document(&synthetic_doc(120), Format::Doc).unwrap();
    let paragraphs = doc.blocks.len();
    assert_eq!(paragraphs, 3, "{:?}", doc.blocks);
    let Block::Paragraph(inlines) = &doc.blocks[0] else { panic!("{:?}", doc.blocks) };
    // 40 characters, styled in two 20-character runs (bold, then italic).
    let styles: Vec<(bool, bool)> = inlines
        .iter()
        .map(|i| match i {
            Inline::Text { style, .. } => (style.bold, style.italic),
            other => panic!("{other:?}"),
        })
        .collect();
    assert_eq!(styles, vec![(true, false), (false, true)], "{inlines:?}");
}
