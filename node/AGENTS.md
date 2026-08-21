# AnyDoc node binding performance contract

Read /Users/jjwright/src/anydoc/AGENTS.md first. The same rule applies here:
use the efficient structures the library already provides and never deviate
from them. Keep the binding as fast as the upstream core.

Binding-specific rules:

- Never loop whole-bytes-in/whole-bytes-out operations per edit. A batch of
  edits crosses the archive once — use or extend the batch primitives (see
  `xlsx_batch_edit`) instead of rebinding `current = op(&current, ...)` per
  item, as `apply_edits` in `src/backing.rs` must not do.
- No per-item allocation at the projection boundary: `match` to
  `&'static str` instead of `format!("{:?}", ...).to_ascii_lowercase()`;
  avoid cloning locator fields per node.
- Every hot path added here carries a unit test proving its speed: linear
  scaling with real content, and a bounded-time test that kills and fails
  after at most 20 seconds with a single-digit-second pass budget.
