//! Fixed safety limits, applied identically to every conversion.
//!
//! These are hard caps against attack/abuse input shapes (decompression
//! bombs, pathological nesting, runaway expansion) - crossing one returns
//! [`ConvertError::ResourceLimit`](crate::ConvertError::ResourceLimit),
//! always. They are deliberately not configurable: real-world documents sit
//! orders of magnitude below every value here.

/// Maximum decompressed size of a single archive entry: 128 MiB.
pub const MAX_ENTRY_BYTES: u64 = 128 * 1024 * 1024;

/// Maximum total decompressed bytes read from one archive: 512 MiB.
pub const MAX_TOTAL_BYTES: u64 = 512 * 1024 * 1024;

/// Maximum number of entries in one archive.
pub const MAX_ENTRY_COUNT: usize = 100_000;

/// Maximum XML element nesting depth.
pub const MAX_XML_DEPTH: usize = 256;

/// Maximum number of XML nodes (elements + text runs) in one part.
///
/// Above upstream's 2,000,000, and here is exactly why. Upstream sized that
/// value from the tree parser's memory cost (~400 bytes per node), because
/// every part was read into a DOM. Worksheets are now streamed by
/// [`for_each_element`](super::xml::for_each_element), where a node costs no
/// retained memory - but the stream counts its nodes against this same cap.
/// A real 14.4 MB workbook's largest sheet part holds 5,521,015 nodes
/// (5,479,075 elements, one per styled cell, plus 41,940 text runs), so any
/// cap below that rejects an ordinary spreadsheet. 6,000,000 is the smallest
/// round value that reads it.
///
/// To bring this back to 2,000,000, the streaming path in
/// [`super::xml`] needs its own larger cap, leaving this one to
/// [`parse_xml`](super::xml::parse_xml) - the only path where a node costs
/// memory. Until then one cap serves both and the streamed worksheet sets it.
pub const MAX_XML_NODES: usize = 6_000_000;

/// Maximum grid positions one spreadsheet table may materialize: 4 million.
pub const MAX_GRID_SLOTS: u64 = 4_000_000;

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
    use super::MAX_XML_NODES;
    use crate::ConvertError;
    use crate::package::xml::for_each_element;

    /// One root element plus `empties` empty elements: `nodes` counted nodes.
    fn part_with_nodes(nodes: usize) -> Vec<u8> {
        let empties = nodes - 1;
        let mut xml = String::with_capacity(empties * 4 + 16);
        xml.push_str("<r>");
        for _ in 0..empties {
            xml.push_str("<c/>");
        }
        xml.push_str("</r>");
        xml.into_bytes()
    }

    fn stream(bytes: &[u8]) -> Result<usize, ConvertError> {
        let mut seen = 0usize;
        for_each_element(bytes, |_| {
            seen += 1;
            Ok(())
        })?;
        Ok(seen)
    }

    /// The node cap is the bound the streamed worksheet path actually hits, so
    /// prove it binds there: at the cap the part reads, one node past it the
    /// read stops with `ResourceLimit`.
    ///
    /// The tree parser shares this counter (`bump_nodes`), but an over-cap DOM
    /// test would have to retain ~6 million nodes (~2.4 GB) before the cap
    /// fires, so the tree path is covered by its own depth and shape tests.
    #[test]
    fn a_part_at_the_node_cap_reads_and_one_node_past_it_does_not() {
        let at_cap = part_with_nodes(MAX_XML_NODES);
        assert_eq!(stream(&at_cap).unwrap(), MAX_XML_NODES);

        let over_cap = part_with_nodes(MAX_XML_NODES + 1);
        match stream(&over_cap) {
            Err(ConvertError::ResourceLimit { limit, .. }) => assert_eq!(limit, "max_xml_nodes"),
            other => panic!("expected a max_xml_nodes ResourceLimit, got {other:?}"),
        }
    }
}
