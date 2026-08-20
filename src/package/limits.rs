//! Fixed safety limits, applied identically to every conversion.
//!
//! These are hard caps against attack/abuse input shapes (decompression
//! bombs, pathological nesting, runaway expansion) - crossing one returns
//! [`ConvertError::ResourceLimit`](crate::ConvertError::ResourceLimit),
//! always. They are deliberately not configurable: real-world documents sit
//! orders of magnitude below every value here.

/// Maximum decompressed size of a single archive entry: 256 MiB.
///
/// A compressed Office workbook of up to 100 MiB can contain a worksheet XML
/// part substantially larger than the source file. Keep that expansion
/// bounded while allowing those workbooks to be read.
pub const MAX_ENTRY_BYTES: u64 = 256 * 1024 * 1024;

/// Maximum total decompressed bytes read from one archive: 512 MiB.
pub const MAX_TOTAL_BYTES: u64 = 512 * 1024 * 1024;

/// Maximum number of entries in one archive.
pub const MAX_ENTRY_COUNT: usize = 100_000;

/// Maximum XML element nesting depth.
pub const MAX_XML_DEPTH: usize = 256;

/// Maximum number of XML nodes (elements + text runs) in one part.
/// Large worksheets can contain several compact XML elements per cell, so
/// this remains a separate, explicit bound from the byte limits.
pub const MAX_XML_NODES: usize = 16_000_000;

/// Maximum content-bearing cells a repeat expansion may produce per table.
pub const MAX_EXPANSION: u64 = 4_000_000;

/// Maximum total text bytes *duplicated* by repeat expansion per document:
/// 64 MiB. The slot budget above bounds positions; this bounds the memory a
/// small document can amplify by repeating content-bearing cells.
pub const MAX_EXPANSION_TEXT_BYTES: u64 = 64 * 1024 * 1024;

/// Maximum total bytes of embedded assets retained in a `Document`: 128 MiB.
pub const MAX_ASSET_TOTAL_BYTES: usize = 128 * 1024 * 1024;

/// Maximum nesting depth of binary record containers (legacy PPT stream).
pub const MAX_RECORD_DEPTH: usize = 64;

/// Maximum total binary records visited in one legacy record stream.
pub const MAX_RECORDS: u64 = 16_000_000;

#[cfg(test)]
mod tests {
    use super::{MAX_ENTRY_BYTES, MAX_XML_NODES};

    #[test]
    fn large_office_parts_remain_explicitly_bounded() {
        assert_eq!(MAX_ENTRY_BYTES, 256 * 1024 * 1024);
        assert_eq!(MAX_XML_NODES, 16_000_000);
    }
}
