//! Temporary: native cost of the same allocation pattern.
fn main() {
    let count: usize = std::env::args().nth(1).unwrap().parse().unwrap();
    let started = std::time::Instant::now();
    let mut held: Vec<String> = Vec::with_capacity(count);
    for index in 0..count {
        held.push(format!("row {index} column 7 value"));
    }
    let bytes: usize = held.iter().map(|one| one.len()).sum();
    println!("native {count} strings: {:?} ({bytes} bytes)", started.elapsed());
}
