# AnyDoc performance contract

AnyDoc is a fork of Firecrawl's anydoc. Upstream is a performance-positioned
library: median conversion time under 5ms per document. Keep it that way.

## The rule

Use the efficient structures and primitives this library already provides.
Never deviate from them. Keep the roots of the library as fast as they were
upstream, and add our own features at that same standard.

Concretely:

- One archive open per operation. `Package` caches parts as `Rc<[u8]>`;
  never call `Package::open`, `archive_parts` or a rewrite helper twice for
  the same bytes in one operation.
- Copy untouched zip entries raw. Use `raw_copy_file` /
  `replace_archive_parts_raw` (see `src/spreadsheet.rs`). Never inflate and
  re-deflate parts you did not change.
- Batch edits: accumulate changes and commit the archive once (see
  `expand_image_caption_pairs` in `src/formats/docx/edit.rs`). Never
  re-round-trip the package once per item.
- Key hot maps numerically — `(row, col)` tuples or part indexes — never by
  freshly allocated `String`s. No per-item `String`, `format!`, `clone` or
  `to_ascii_lowercase` inside a loop over cells, runs, characters or spans.
- Never rescan an accumulated collection inside the loop that grows it
  (`iter().any()`, `find`, `contains` over `Vec`). Use a `HashSet`/`HashMap`
  built once.
- Memoize resolution chains (styles, ids) the way `src/formats/odf/styles.rs`
  and `src/formats/doc/stsh.rs` already do.
- Work must scale with real content (cells with values, runs, shapes), never
  with grid positions or package size.
- Never raise a limit in `src/package/limits.rs` to make an input pass.
  Hitting a limit means the cost model is wrong; fix the cost.

## Proof

Every feature and every fix carries a unit test that proves its speed:

- a scaling test showing cost grows linearly with real content
- a bounded-time test on a worker thread that kills the run and fails after
  at most 20 seconds; the pass budget is single-digit seconds
- correctness kept byte-identical on the existing small fixtures

A change without a performance test on its hot path is not done.
