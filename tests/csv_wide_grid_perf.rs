//! A wide CSV must cost what its cells cost, and no more.
//!
//! CSV is the one format where the whole input is cells: a 200-column export
//! with tens of thousands of rows is millions of fields, and an allocation
//! per field is paid millions of times. These tests hold the per-cell cost
//! flat:
//!
//! * `csv_cost_stays_proportional` doubles the row count three times and
//!   fails when a doubling costs more than 2.5x.
//! * `csv_evidence_cost_stays_proportional` holds the same line for the
//!   source-evidence path, which keeps one node per cell by contract.
//! * `wide_csv_converts_within_a_bounded_time` gives a 10-million-cell CSV a
//!   single-digit-second budget on a worker thread, and ends the process
//!   after 20 seconds rather than leaving a runaway conversion burning a
//!   core.

use anydoc::Format;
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

/// `rows` records of `columns` short fields, the shape of a spreadsheet
/// export: a header row of names, then values.
fn wide_csv(rows: usize, columns: usize) -> Vec<u8> {
    let mut out = String::with_capacity(rows * columns * 7);
    for column in 0..columns {
        if column > 0 {
            out.push(',');
        }
        out.push_str("col");
        out.push_str(&column.to_string());
    }
    out.push('\n');
    for row in 0..rows {
        for column in 0..columns {
            if column > 0 {
                out.push(',');
            }
            // Short, varied values; every one is a real field to clean.
            out.push_str(if (row + column) % 3 == 0 { "v" } else { "value" });
            out.push_str(&(row % 97).to_string());
        }
        out.push('\n');
    }
    out.into_bytes()
}

/// Parse and render one CSV, returning how long the pair took. The caller
/// holds [`TIMED`].
fn convert(bytes: &[u8]) -> Duration {
    let started = Instant::now();
    let md = anydoc::to_markdown_bytes(bytes, Format::Csv).unwrap();
    let elapsed = started.elapsed();
    assert!(!md.is_empty());
    elapsed
}

/// Parse one CSV and keep its source evidence, returning how long that took.
/// The caller holds [`TIMED`].
fn convert_with_evidence(bytes: &[u8], columns: usize) -> Duration {
    let started = Instant::now();
    let parsed = anydoc::to_document_with_source(bytes, Format::Csv).unwrap();
    let elapsed = started.elapsed();
    // One workbook node, then one node per field of every record.
    assert_eq!(parsed.source.nodes.len() % columns, 1);
    elapsed
}

/// The fastest reading per size over five interleaved rounds. This machine is
/// shared, so one wall-clock reading measures the load as much as the code;
/// the per-size minimum over interleaved rounds reflects the code.
fn fastest_per_size(inputs: &[Vec<u8>], run: impl Fn(&[u8]) -> Duration) -> Vec<Duration> {
    let mut best = vec![KILL_AFTER; inputs.len()];
    for _ in 0..5 {
        for (i, bytes) in inputs.iter().enumerate() {
            let _timed = timed();
            best[i] = best[i].min(run(bytes));
        }
    }
    best
}

/// Report a doubling ladder and fail on the first doubling that costs more
/// than 2.5x, the point at which the per-cell work is no longer flat.
fn assert_doubling_stays_linear(sizes: &[usize], timings: &[Duration], what: &str) {
    let mut previous: Option<(usize, Duration)> = None;
    for (&cells, &elapsed) in sizes.iter().zip(timings) {
        println!(
            "{cells} csv cells{what}: {elapsed:?} ({:.3} us/cell)",
            elapsed.as_secs_f64() * 1e6 / cells as f64
        );
        if let Some((small_cells, small)) = previous {
            let growth = elapsed.as_secs_f64() / small.as_secs_f64();
            println!("{small_cells} -> {cells} cells{what}: {growth:.2}x time");
            assert!(
                growth < 2.5,
                "doubling the cell count from {small_cells} to {cells} multiplied the time by \
                 {growth:.2}x ({small:?} -> {elapsed:?}); the per-cell cost is rising"
            );
        }
        previous = Some((cells, elapsed));
    }
}

#[test]
fn csv_cost_stays_proportional() {
    // 200 columns, doubling the rows: 500,000 cells up to 4,000,000.
    let rows = [2_500usize, 5_000, 10_000, 20_000];
    let inputs: Vec<Vec<u8>> = rows.iter().map(|&r| wide_csv(r, 200)).collect();
    let cells: Vec<usize> = rows.iter().map(|&r| r * 200).collect();
    let timings = fastest_per_size(&inputs, convert);
    assert_doubling_stays_linear(&cells, &timings, "");
}

#[test]
fn csv_evidence_cost_stays_proportional() {
    // The evidence path keeps one source node per cell, so it costs more per
    // cell than a plain conversion; it must still be flat per cell.
    let rows = [2_500usize, 5_000, 10_000];
    let inputs: Vec<Vec<u8>> = rows.iter().map(|&r| wide_csv(r, 200)).collect();
    let cells: Vec<usize> = rows.iter().map(|&r| r * 200).collect();
    let timings = fastest_per_size(&inputs, |bytes| convert_with_evidence(bytes, 200));
    assert_doubling_stays_linear(&cells, &timings, " with evidence");
}

#[test]
fn wide_csv_converts_within_a_bounded_time() {
    // 50,000 rows x 200 columns = 10,000,000 cells.
    let budget = Duration::from_secs(9);
    // The gate is held here, not on the worker: waiting for another test's
    // conversion must never count against this one's hard stop.
    let _timed = timed();
    let (tx, rx) = mpsc::channel();
    std::thread::spawn(move || {
        let _ = tx.send(convert(&wide_csv(50_000, 200)));
    });
    let Ok(elapsed) = rx.recv_timeout(KILL_AFTER) else {
        eprintln!("10,000,000 csv cells did not convert within {KILL_AFTER:?}; ending the run");
        std::process::exit(1);
    };
    println!("10,000,000 csv cells: {elapsed:?}");
    assert!(elapsed < budget, "10,000,000 csv cells took {elapsed:?}, over the {budget:?} budget");
}
