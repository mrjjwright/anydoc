//! PowerPoint edits must cost what the edit costs, not what the deck weighs.
//!
//! Every native PPTX edit rewrites one package. The only unavoidable cost is
//! copying the untouched zip entries once, so these tests measure each
//! operation against a raw copy of the same package and against the number of
//! items the operation really touches:
//!
//! * `one_shape_edit_stays_within_a_raw_copy_of_the_deck` proves a single
//!   shape edit on a media-heavy deck stays near one raw zip copy instead of
//!   inflating and re-deflating the whole package several times.
//! * `slide_import_scales_with_imported_media_not_target_media` proves media
//!   de-duplication scales with the images being imported, not with the images
//!   already in the target deck.
//! * `free_relationship_id_does_not_rescan_the_relationship_part` and
//!   `revision_tracking_strip_batches_content_type_removals` give two former
//!   quadratic loops a hard budget.
//! * `production_metrics_parse_each_slide_once` keeps deck inspection within a
//!   small multiple of one full parse of the same deck.
//!
//! Every measured run happens on a worker thread with a 20 second hard limit.
//! A run that overruns it kills the test binary rather than burning a core for
//! the rest of the suite.

use anydoc::model::{SourceLocator, SourceNodeKind};
use anydoc::presentation::{
    pptx_duplicate_slide, pptx_import_slide, pptx_replace_text, pptx_strip_revision_tracking,
};
use anydoc::presentation_analysis::pptx_production_metrics;
use anydoc::{Format, to_document_with_source};
use std::io::{Cursor, Write};
use std::time::{Duration, Instant};

const HARD_LIMIT: Duration = Duration::from_secs(20);

/// Every imported image is this long, and a few target media share the length,
/// so de-duplication really has to compare bytes. Kept small so that copying
/// the imported images cannot hide a rescan of the target deck.
const IMPORT_IMAGE_LENGTH: usize = 4_096;

/// Run `work` on a worker thread. Fails when it overruns `budget` and kills the
/// binary when it overruns the hard limit.
fn bounded<T: Send + 'static>(
    label: &'static str,
    budget: Duration,
    work: impl FnOnce() -> T + Send + 'static,
) -> (T, Duration) {
    let (sender, receiver) = std::sync::mpsc::channel();
    std::thread::spawn(move || {
        let start = Instant::now();
        let value = work();
        let _ = sender.send((value, start.elapsed()));
    });
    match receiver.recv_timeout(HARD_LIMIT) {
        Ok((value, elapsed)) => {
            println!("{label}: {elapsed:?}");
            assert!(elapsed <= budget, "{label} took {elapsed:?}, over its {budget:?} budget");
            (value, elapsed)
        }
        Err(_) => {
            eprintln!("{label} did not finish within {HARD_LIMIT:?}; killing the run");
            std::process::exit(1);
        }
    }
}

/// Time one raw copy of every zip entry: the floor cost of rewriting a package.
fn raw_copy(bytes: &[u8]) -> Duration {
    let start = Instant::now();
    let mut input = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..input.len() {
        let file = input.by_index_raw(index).unwrap();
        output.raw_copy_file(file).unwrap();
    }
    let copied = output.finish().unwrap().into_inner();
    std::hint::black_box(copied.len());
    start.elapsed()
}

/// Median of 3 raw copies, so one scheduling hiccup cannot set the floor.
fn raw_copy_floor(bytes: &[u8]) -> Duration {
    let mut runs = [raw_copy(bytes), raw_copy(bytes), raw_copy(bytes)];
    runs.sort();
    runs[1]
}

/// Incompressible image bytes of an exact length, distinct per `seed`, so
/// inflating and re-deflating them costs what real media costs.
fn image_bytes(seed: usize, length: usize) -> Vec<u8> {
    let mut state = 0x2545F4914F6CDD1Du64 ^ (seed as u64 + 1).wrapping_mul(0x9E3779B97F4A7C15);
    (0..length)
        .map(|_| {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            (state >> 24) as u8
        })
        .collect()
}

struct Deck {
    slides: usize,
    media: Vec<Vec<u8>>,
    external_rels: usize,
    revision_parts: usize,
    paragraphs: usize,
}

impl Deck {
    fn new(slides: usize) -> Self {
        Deck { slides, media: Vec::new(), external_rels: 0, revision_parts: 0, paragraphs: 1 }
    }

    /// `count` media parts of varying length, as a real deck holds. Every
    /// hundredth part is exactly as long as an imported image, so an import has
    /// real de-duplication candidates to compare against.
    fn with_media(mut self, count: usize, base_length: usize) -> Self {
        self.media = (0..count)
            .map(|i| {
                let length = if i % 100 == 0 { IMPORT_IMAGE_LENGTH } else { base_length + i * 17 };
                image_bytes(i, length)
            })
            .collect();
        self
    }

    /// `count` paragraphs per slide, so a slide part costs what a real one does.
    fn with_paragraphs(mut self, count: usize) -> Self {
        self.paragraphs = count;
        self
    }

    fn with_external_rels(mut self, count: usize) -> Self {
        self.external_rels = count;
        self
    }

    fn with_revision_parts(mut self, count: usize) -> Self {
        self.revision_parts = count;
        self
    }

    fn build(&self) -> Vec<u8> {
        let mut types = String::from(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>"#,
        );
        let mut slide_ids = String::new();
        let mut rels = String::from(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        );
        let mut next_rid = 1usize;
        for slide in 1..=self.slides {
            types.push_str(&format!(
                r#"<Override PartName="/ppt/slides/slide{slide}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>"#
            ));
            slide_ids.push_str(&format!(r#"<p:sldId id="{}" r:id="rId{next_rid}"/>"#, 255 + slide));
            rels.push_str(&format!(
                r#"<Relationship Id="rId{next_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{slide}.xml"/>"#
            ));
            next_rid += 1;
        }
        for index in 0..self.external_rels {
            rels.push_str(&format!(
                r#"<Relationship Id="rId{next_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/{index}" TargetMode="External"/>"#
            ));
            next_rid += 1;
        }
        for index in 1..=self.revision_parts {
            types.push_str(&format!(
                r#"<Override PartName="/ppt/revisionInfo/revisionInfo{index}.xml" ContentType="application/xml"/>"#
            ));
            rels.push_str(&format!(
                r#"<Relationship Id="rId{next_rid}" Type="http://schemas.microsoft.com/office/2018/10/relationships/revisionInfo" Target="revisionInfo/revisionInfo{index}.xml"/>"#
            ));
            next_rid += 1;
        }
        types.push_str("</Types>");
        rels.push_str("</Relationships>");
        let presentation = format!(
            r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldSz cx="12192000" cy="6858000"/><p:sldIdLst>{slide_ids}</p:sldIdLst></p:presentation>"#
        );

        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let mut write = |name: &str, bytes: &[u8]| {
            writer.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
            writer.write_all(bytes).unwrap();
        };
        write("[Content_Types].xml", types.as_bytes());
        write("ppt/presentation.xml", presentation.as_bytes());
        write("ppt/_rels/presentation.xml.rels", rels.as_bytes());
        for slide in 1..=self.slides {
            let picture = if self.media.is_empty() {
                String::new()
            } else {
                r#"<p:pic><p:nvPicPr><p:cNvPr id="13" name="Picture"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/></p:blipFill></p:pic>"#.into()
            };
            let paragraphs: String = (0..self.paragraphs)
                .map(|index| {
                    format!(
                        r#"<a:p><a:r><a:rPr sz="1800"><a:latin typeface="Aptos"/></a:rPr><a:t>slide {slide} line {index} body text</a:t></a:r></a:p>"#
                    )
                })
                .collect();
            write(
                &format!("ppt/slides/slide{slide}.xml"),
                format!(
                    r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="12" name="Body"/></p:nvSpPr><p:txBody><a:bodyPr/>{paragraphs}</p:txBody></p:sp>{picture}</p:spTree></p:cSld></p:sld>"#
                )
                .as_bytes(),
            );
            let image = if self.media.is_empty() {
                String::new()
            } else {
                format!(
                    r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image{}.png"/>"#,
                    (slide - 1) % self.media.len() + 1
                )
            };
            write(
                &format!("ppt/slides/_rels/slide{slide}.xml.rels"),
                format!(
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{image}</Relationships>"#
                )
                .as_bytes(),
            );
        }
        for (index, bytes) in self.media.iter().enumerate() {
            write(&format!("ppt/media/image{}.png", index + 1), bytes);
        }
        for index in 1..=self.revision_parts {
            write(
                &format!("ppt/revisionInfo/revisionInfo{index}.xml"),
                b"<revision><entry/></revision>",
            );
        }
        writer.finish().unwrap().into_inner()
    }
}

/// A one-slide deck whose slide relates to `images` embedded images that no
/// target deck holds, so importing it must copy every one of them.
fn import_source(images: usize) -> Vec<u8> {
    let mut rels = String::from(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    for index in 1..=images {
        rels.push_str(&format!(
            r#"<Relationship Id="rId{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/import{index}.png"/>"#,
            index + 1
        ));
    }
    rels.push_str("</Relationships>");
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut write = |name: &str, bytes: &[u8]| {
        writer.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
        writer.write_all(bytes).unwrap();
    };
    write("[Content_Types].xml", br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>"#);
    write("ppt/presentation.xml", br#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldSz cx="12192000" cy="6858000"/><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>"#);
    write("ppt/_rels/presentation.xml.rels", br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>"#);
    write("ppt/slides/slide1.xml", br#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="12" name="Body"/></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>imported slide</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#);
    write("ppt/slides/_rels/slide1.xml.rels", rels.as_bytes());
    for index in 1..=images {
        // Lengths no target medium shares, and contents no target medium holds.
        write(
            &format!("ppt/media/import{index}.png",),
            &image_bytes(900_000 + index, IMPORT_IMAGE_LENGTH),
        );
    }
    writer.finish().unwrap().into_inner()
}

/// One part's text, inflated from a written package.
fn part_text(bytes: &[u8], part: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut file = archive.by_name(part).unwrap();
    let mut buffer = Vec::new();
    std::io::Read::read_to_end(&mut file, &mut buffer).unwrap();
    String::from_utf8(buffer).unwrap()
}

fn first_locator(bytes: &[u8], kind: SourceNodeKind) -> SourceLocator {
    to_document_with_source(bytes, Format::Pptx)
        .unwrap()
        .source
        .nodes
        .into_iter()
        .find(|node| node.locator.kind == kind)
        .unwrap()
        .locator
}

#[test]
fn one_shape_edit_stays_within_a_raw_copy_of_the_deck() {
    // 12 slides and 240 media parts: about 10 MB of package the edit must not touch.
    let bytes = Deck::new(12).with_media(240, 40_960).build();
    let body = first_locator(&bytes, SourceNodeKind::TextBody);
    let floor = raw_copy_floor(&bytes);
    println!("raw copy floor: {floor:?} for {} bytes", bytes.len());

    let edited = bytes.clone();
    let (output, elapsed) = bounded("one shape edit", Duration::from_secs(5), move || {
        pptx_replace_text(&edited, &body, &["edited body text".into()]).unwrap()
    });
    let (output, ledger) = output;
    assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1);
    assert!(output.len() > bytes.len() / 2);

    let budget = floor * 6 + Duration::from_millis(50);
    assert!(
        elapsed <= budget,
        "one shape edit took {elapsed:?}; a raw copy of the same deck takes {floor:?}, so the \
         edit must stay under {budget:?}"
    );
}

#[test]
fn slide_import_scales_with_imported_media_not_target_media() {
    // One target deck, two imports: 1 new image and 20 new images.
    let target = Deck::new(8).with_media(240, 40_960).build();
    let one = import_source(1);
    let many = import_source(20);
    let one_locator = first_locator(&one, SourceNodeKind::Slide);
    let many_locator = first_locator(&many, SourceNodeKind::Slide);

    let (single, single_time) = {
        let target = target.clone();
        bounded("import 1 image", Duration::from_secs(5), move || {
            pptx_import_slide(&target, &one, &one_locator).unwrap()
        })
    };
    let (bulk, bulk_time) = {
        let target = target.clone();
        bounded("import 20 images", Duration::from_secs(5), move || {
            pptx_import_slide(&target, &many, &many_locator).unwrap()
        })
    };
    assert!(single.0.len() > target.len());
    assert!(
        bulk.0.len() >= single.0.len() + 19 * IMPORT_IMAGE_LENGTH,
        "20 imported images must all be copied"
    );

    let floor = raw_copy_floor(&target);
    println!("raw copy floor: {floor:?} for {} bytes", target.len());
    let copy_budget = floor * 6 + Duration::from_millis(50);
    assert!(
        single_time <= copy_budget,
        "importing 1 image took {single_time:?}; a raw copy of the target takes {floor:?}, so \
         the import must stay under {copy_budget:?}"
    );
    let budget = single_time * 3 + Duration::from_millis(20);
    assert!(
        bulk_time <= budget,
        "importing 20 images took {bulk_time:?} against {single_time:?} for 1 image; \
         de-duplication must not rescan the target deck per image (budget {budget:?})"
    );
}

#[test]
fn free_relationship_id_does_not_rescan_the_relationship_part() {
    // 4 slide relationships and 20,000 more, so the first free id is rId20005.
    let bytes = Deck::new(4).with_external_rels(20_000).build();
    let slide = first_locator(&bytes, SourceNodeKind::Slide);
    let (output, _) =
        bounded("duplicate slide with 20004 rels", Duration::from_secs(2), move || {
            pptx_duplicate_slide(&bytes, &slide, "9001", 99).unwrap()
        });
    let rels = part_text(&output.0, "ppt/_rels/presentation.xml.rels");
    assert!(
        rels.contains("Id=\"rId20005\""),
        "the duplicate must take the first free relationship id"
    );
}

#[test]
fn revision_tracking_strip_batches_content_type_removals() {
    // 1,500 declared revision parts, each with its own content-type override.
    let bytes = Deck::new(4).with_revision_parts(1_500).build();
    let (output, _) = bounded("strip 1500 revision parts", Duration::from_millis(500), move || {
        pptx_strip_revision_tracking(&bytes).unwrap()
    });
    let (output, ledger) = output;
    let types = part_text(&output, "[Content_Types].xml");
    assert!(!types.contains("revisionInfo"));
    assert_eq!(ledger.entries.iter().filter(|entry| !entry.byte_identical).count(), 1_502);
}

/// Median of 3 full reads of a deck, after a warm-up, so first-touch page
/// faults do not set the reference.
fn one_parse(bytes: &[u8]) -> Duration {
    to_document_with_source(bytes, Format::Pptx).unwrap();
    let mut parses = [Duration::ZERO; 3];
    for slot in parses.iter_mut() {
        let start = Instant::now();
        to_document_with_source(bytes, Format::Pptx).unwrap();
        *slot = start.elapsed();
    }
    parses.sort();
    parses[1]
}

#[test]
fn production_metrics_parse_each_slide_once() {
    // Slides of 40 paragraphs each, and the same 20 media parts in both decks,
    // so 4 times the slides is 4 times the real content.
    let small = Deck::new(150).with_paragraphs(40).with_media(20, 65_536).build();
    let large = Deck::new(600).with_paragraphs(40).with_media(20, 65_536).build();
    let reference = one_parse(&large);

    let measured = small.clone();
    let (small_metrics, small_time) =
        bounded("metrics for 150 slides", Duration::from_secs(5), move || {
            pptx_production_metrics(&measured, "deck.pptx").unwrap()
        });
    let measured = large.clone();
    let (large_metrics, large_time) =
        bounded("metrics for 600 slides", Duration::from_secs(5), move || {
            pptx_production_metrics(&measured, "deck.pptx").unwrap()
        });
    assert_eq!(small_metrics.total_slides, 150);
    assert_eq!(large_metrics.total_slides, 600);
    assert_eq!(large_metrics.unique_fonts, vec!["Aptos".to_string()]);

    println!("one full read of the 600 slide deck: {reference:?}");
    let scaling_budget = small_time * 5;
    assert!(
        large_time <= scaling_budget,
        "metrics took {small_time:?} for 150 slides and {large_time:?} for 600; the cost must \
         stay linear in slides (budget {scaling_budget:?})"
    );
    let budget = reference * 3;
    assert!(
        large_time <= budget,
        "metrics took {large_time:?}; one full read of the same deck takes {reference:?}, so \
         metrics must stay under {budget:?}"
    );
}
