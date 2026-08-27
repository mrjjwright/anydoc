//! The allocator this module runs on, and why it is not the default one.
//!
//! Rust's default allocator for wasm32 asks the engine for exactly the memory
//! each allocation needs. A parse that allocates millions of small strings
//! therefore calls `memory.grow` thousands of times, and in V8 a grow copies
//! the whole linear memory. The copying is quadratic in the final heap size,
//! so the identical Rust that runs in 2.6 seconds natively took 45 seconds
//! here — and the gap widened with every doubling of the input.
//!
//! Measured, growing to 483 MiB while allocating 8,000,000 strings:
//!
//! | run                          | time    |
//! |------------------------------|---------|
//! | native                       |  432 ms |
//! | wasm, memory growing         | 4071 ms |
//! | wasm, memory already grown   |  489 ms |
//!
//! The work is the same in all three. Only the growing differs, and on an
//! already-grown heap wasm is within 1.2x of native. So the fix is not a
//! faster allocator: it is asking for memory a few times instead of thousands
//! of times.
//!
//! [`GeometricGrowth`] grows by at least half of what is already mapped. The
//! number of grows becomes logarithmic in the final size, which makes the
//! total bytes copied linear, and the cost per allocation stops depending on
//! how big the heap has become.
//!
//! Growing in large steps does not waste memory: the heap talc hands back is
//! reused for later allocations, and the module's high-water mark is set by
//! the largest document it parses either way.

use core::alloc::Layout;
use core::ptr::NonNull;

use talc::base::binning::Binning;
use talc::base::{CHUNK_UNIT, Talc};
use talc::cell::TalcSyncCell;
use talc::source::Source;
use talc::wasm::WasmBinning;

/// WebAssembly page size.
const PAGE_SIZE: usize = 64 * 1024;

/// The smallest growth request. Below this the call overhead dominates.
const MIN_GROWTH_PAGES: usize = 16;

/// The largest growth request: 64 MiB.
///
/// Growing by half the heap every time keeps the number of grows small, but on
/// a 1.5 GiB heap it also asks for 750 MiB that may never be touched, and
/// wasm32 only has 4 GiB of address space to spend. Capping the step bounds
/// what a growth can waste to 64 MiB while still reaching that 1.5 GiB in
/// about two dozen calls rather than twenty thousand.
const MAX_GROWTH_PAGES: usize = 1024;

/// Pages that certainly fit `layout`, over-estimating on purpose.
///
/// Talc loops until the memory limit if a growth is too small to fit the
/// allocation that asked for it, so this counts the chunk header, the claim
/// overhead and the alignment padding generously rather than exactly.
fn pages_for(layout: Layout) -> usize {
    let required = layout.size() + layout.align().max(CHUNK_UNIT) + 4 * CHUNK_UNIT;
    required.div_ceil(PAGE_SIZE) + 1
}

/// Grows the WebAssembly memory geometrically and extends the heap into it.
///
/// Extending rather than claiming a fresh heap keeps the arena contiguous, so
/// a large allocation can still be served by memory an earlier growth left
/// spare.
#[derive(Debug, Default)]
pub struct GeometricGrowth {
    end: Option<NonNull<u8>>,
}

impl GeometricGrowth {
    pub const fn new() -> Self {
        Self { end: None }
    }
}

// SAFETY: neither `acquire` nor anything it calls allocates through the Rust
// allocator, which is this type. It only asks the engine for pages and hands
// them to talc.
unsafe impl Source for GeometricGrowth {
    fn acquire<B: Binning>(talc: &mut Talc<Self, B>, layout: Layout) -> Result<(), ()> {
        let needed = pages_for(layout);
        let mapped = memory_size();
        // Half of what is mapped, so early growth is geometric, capped so a
        // large heap cannot reserve a large multiple of what was asked for.
        let step = (mapped / 2).clamp(MIN_GROWTH_PAGES, MAX_GROWTH_PAGES);
        let wanted = needed.max(step);

        // Near the 4 GiB ceiling the geometric request is what fails, not the
        // allocation. Asking for exactly what is needed is the difference
        // between a document that parses and one that does not.
        let (delta, previous) = match memory_grow(wanted) {
            usize::MAX => (needed, memory_grow(needed)),
            previous => (wanted, previous),
        };
        if previous == usize::MAX {
            return Err(());
        }

        let base = (previous * PAGE_SIZE) as *mut u8;
        let size = delta * PAGE_SIZE;
        let end = base.wrapping_add(size);

        if let Some(old_end) = talc.source.end.take()
            && old_end.as_ptr() == base
        {
            // SAFETY: the pages from `old_end` to `end` were just mapped by
            // this call and are owned by the allocator.
            talc.source.end = Some(unsafe { talc.extend(old_end, end) });
            return Ok(());
        }

        // SAFETY: the pages were just mapped by this call and nothing else
        // refers to them.
        talc.source.end = unsafe { talc.claim(base, size) };
        Ok(())
    }
}

#[cfg(target_arch = "wasm32")]
fn memory_size() -> usize {
    core::arch::wasm32::memory_size(0)
}

#[cfg(target_arch = "wasm32")]
fn memory_grow(pages: usize) -> usize {
    core::arch::wasm32::memory_grow(0, pages)
}

#[cfg(not(target_arch = "wasm32"))]
fn memory_size() -> usize {
    unreachable!("the geometric growth source is only built for wasm32")
}

#[cfg(not(target_arch = "wasm32"))]
fn memory_grow(_pages: usize) -> usize {
    unreachable!("the geometric growth source is only built for wasm32")
}

/// The global allocator: talc, over [`GeometricGrowth`].
pub type Allocator = TalcSyncCell<GeometricGrowth, WasmBinning>;

/// Build the global allocator.
pub const fn allocator() -> Allocator {
    TalcSyncCell::new_wasm(GeometricGrowth::new())
}

/// Bytes of linear memory this instance currently has mapped.
pub fn linear_memory_bytes() -> f64 {
    (memory_size() as f64) * (PAGE_SIZE as f64)
}
