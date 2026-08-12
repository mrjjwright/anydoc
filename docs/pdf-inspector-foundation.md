# PDF Inspector foundation audit

## Verdict

Keep PDF Inspector as the Rust PDF reader. It already fits the proposed content engine better than its upstream Markdown-first description suggests.

The maintained fork has a separate structured evidence API. It preserves positioned source items before Markdown, page geometry, vector geometry, tagged roles, tables, colours, fonts, invisible OCR text and placed image object numbers. Glinda consumes that API through a read-only backing.

It is not yet lossless at the PDF operator level. Text identity is currently `page + extracted item index + extractor version`. That is deterministic for fixed bytes and code, but it is not native PDF identity. Exact native text provenance requires retaining the page or Form XObject content stream, text-show operation and operand span before extraction merges or splits items.

PDF is a finished page description, so the first unified engine can remain honestly read-only. Do not block the shared content reader on a general PDF writer.

## Repositories and boundary

- maintained fork: `/Users/jjwright/src/pdf-inspector`
- upstream: `https://github.com/firecrawl/pdf-inspector.git`
- upstream base: `436af97`
- maintained commits reviewed: `0124a55` and `d2e55cf`
- Glinda boundary: `src/pdf_backing_tasks.ts`
- native boundary: `extract_structured_pages_mem` in Rust and `extractStructuredPages` in N-API
- current Glinda model version: `pdf.model.v2.pdf-inspector-0124a55...`
- edit state: deliberately read-only with no apply task

Glinda must continue to import only the backing API. It must not depend on PDF Inspector internals or Markdown parsing.

## What the maintained fork added

Commit `0124a55` added the structured page contract:

- page box, rotation and OCR findings
- positioned text items before Markdown conversion
- rectangles and line segments
- marked-content IDs and resolved tagged-PDF roles
- detected table grids with links to source item indices
- N-API exposure and integration coverage

Commit `d2e55cf` expanded the evidence:

- resolved PostScript font names while retaining the local font resource name
- painted text colour and path fill and stroke colours
- geometrically detected underline and strikeout
- recovery of invisible OCR text layers
- image placements with Image XObject object number, geometry, pixel size and stored length
- images nested inside Form XObjects

The current branch has about 530 Rust test functions, including about 158 integration tests. The exact count is an observation from the current source, not a promised public metric.

## Fit against the unified lossless contract

| Required evidence | Current state | Decision |
|---|---|---|
| format and source bytes | caller owns bytes | content engine owns artifact identity and byte hash |
| native page identity | added in this work as `page_xref` | use page ordinal for display and object number for native identity |
| native text identity | missing | add content-stream provenance before using PDF text as lossless native evidence |
| semantic text | strong | keep positioned item text and page Markdown as separate projections |
| geometry | strong | retain PDF points and page box; engine converts display coordinates |
| style | useful, not lossless | retain resolved values and add raw graphics-state evidence only when a consumer needs it |
| structure | partial | MCID and roles are present; retain structure element object identity and parent path |
| tables | derived with source item links | mark as derived evidence, never native PDF objects unless backed by tagged structure |
| images | strong for indirect Image XObjects | add resource path, generation and inline-image identity |
| annotations and links | links become items; other annotations absent | add annotation object evidence separately |
| forms | values become items | add field and widget object identities, names, values and rectangles |
| attachments and embedded files | absent | add file-spec and embedded-stream evidence |
| outlines, metadata and page labels | absent from structured contract | add document-level native evidence |
| writing | absent by design | keep read-only until explicit mutation contracts exist |

## Change made in this audit

`StructuredPage` now exposes `page_xref` and `page_xref_generation`, the complete object ID of the native PDF page dictionary. The Rust API, N-API binding and tests carry it without changing the existing page ordinal.

This is deliberately small. A page object number is genuine PDF identity. Adding an invented text locator based only on the final item index would merely rename the current extractor-relative address.

The follow-on implementation now adds `PdfSourceLocator` to every native text item. It retains the page object, `/Contents` stream object, operation index, `TJ` text operand index and the complete nested Form XObject path. Text merging, subscript merging and table-only derived splitting retain all contributing locators. Rust and N-API expose the new fields additively; PDF remains read-only.

The complete read-only contract now also exposes raw text operand bytes, decoded operand text, text and current transformation matrices, font state, spacing, rise, render mode and colours. Native evidence covers annotations and links, AcroForm fields, structure element objects and parent paths, image generations and resource paths, inline-image paint locations, metadata, outlines, page labels and attachments. The result declares its schema and capabilities and includes explicit native-to-interpreted-to-derived links.

The existing untracked `napi/pnpm-lock.yaml` was present before this work and was not changed.

## Exact Rust changes still required

### 1. Add a native locator type — complete

Add an additive locator carried by every source item:

```rust
pub struct PdfSourceLocator {
    pub page_object: ObjectId,
    pub container_object: ObjectId,
    pub content_stream_object: Option<ObjectId>,
    pub operation_index: u32,
    pub operand_index: Option<u32>,
    pub byte_start: Option<u64>,
    pub byte_end: Option<u64>,
    pub mcid: Option<i64>,
}
```

`container_object` is the page or nested Form XObject whose resources and transform govern the item. `content_stream_object` is optional because a page can contain direct streams and `lopdf::get_page_content` currently concatenates streams.

Do not use geometry, decoded text or extracted item order as native identity.

### 2. Stop concatenating away stream identity — complete for indirect `/Contents`

The page parser currently calls `get_page_content`, decodes one combined operation list, then walks it. Replace that path for structured extraction with a walker that records:

- the page dictionary object ID
- each `/Contents` stream object ID and generation
- operation index within that stream
- operand index within `TJ` arrays
- nesting through Form XObject `Do` operations
- the complete transform chain

The Markdown and compatibility APIs may continue to use the combined path. The structured path must not.

### 3. Preserve provenance through normalisation — complete for current item transforms

Several stages merge, split, filter and clone `TextItem` values. Change provenance from one locator to a non-empty ordered list of source spans.

- merged letter-spaced items union their ordered source spans
- `TJ` column-gap splits retain the same operation with distinct operand ranges
- ligature expansion retains the raw code span and decoded text separately
- `ActualText` records both the marked-content replacement and suppressed glyph sources
- invisible OCR recovery records render mode 3 rather than making it indistinguishable from visible text
- token sub-items used for tables remain derived views over source spans

### 4. Retain raw text evidence

For each text-show source, retain:

- original operand bytes or a byte range into retained stream bytes
- decoded text before ligature and Unicode normalisation
- displayed text after normalisation
- font object ID, font resource path and resolved font name
- text and graphics matrices
- text render mode, character spacing, word spacing, rise and horizontal scaling
- fill and stroke colour with original colour-space operands when resolvable

This evidence makes extraction explainable and permits future narrowly scoped mutation without reparsing an inferred location.

### 5. Expand non-text native evidence

Add separate structured types with object identities for:

- annotations, links and destinations
- AcroForm fields and widgets
- structure elements, parents and attributes
- outlines, page labels, metadata and document information
- embedded files and attachments
- shadings, patterns and vector paths when a layout consumer requests them
- inline images, which have no xref and therefore need stream-operation identity

Add the Image XObject generation number and resource path. The existing image xref is useful but insufficient where the same resource name is scoped differently.

### 6. Separate native and derived evidence

Keep these as explicit projections:

- native: page objects, content operations, resources, annotations and structure objects
- interpreted: positioned text, resolved styles, OCR assessment and reading order
- derived: Markdown, detected tables, headings and semantic blocks

Every interpreted or derived node must link to native source spans. A detected table index is not a native identity.

### 7. Add schema and capability metadata

Return a structured schema version and capabilities from Rust rather than pinning a historical commit in Glinda. At minimum declare:

- `native_page_identity`
- `native_text_provenance`
- `tagged_structure`
- `image_xobject_identity`
- `annotations`
- `forms`
- `read_only`

The wrapper can then refuse a contract it does not understand.

## Required Rust tests

### Native identity

- page ordinal and page object number are both retained
- non-zero object generations round-trip through locators
- 2 `/Contents` streams on one page produce distinct stream identities
- direct and indirect content streams remain distinguishable
- repeated extraction of identical bytes returns identical locators
- page insertion changes display ordinals but not unaffected native object IDs

### Text operations

- `Tj`, quote and double-quote operations retain their operation identity
- each text-bearing element in `TJ` retains its operand index
- one operation split into 2 positioned items keeps 2 source spans under the same operation
- merged letter-spaced items retain every contributing span in order
- ligatures retain raw bytes, decoded text and displayed text
- `ActualText` retains replacement and glyph provenance
- invisible OCR text reports render mode 3 and remains addressable
- text in nested Form XObjects records every container in the resource path

### Fonts and graphics state

- font object ID, local resource name and resolved BaseFont remain distinct
- inherited resources resolve without losing the resource path
- fill, stroke and render mode retain their native operands
- transformed and rotated text retains matrices and final page geometry

### Structure and objects

- MCID links to a structure element object and parent path
- a link annotation retains annotation object, destination and covered text sources
- a form value retains field and widget object identities
- an indirect image retains object ID, generation and resource path
- an inline image receives stream-operation identity
- an attachment retains file-spec and embedded-stream identities

### Projection integrity

- every positioned item has at least one native source span
- every Markdown block links to its contributing positioned items
- every detected table cell links through items to native spans
- filtering headers, footers or off-page material never rewrites surviving locators
- page selection returns the same locators as full-document extraction
- unsupported objects remain present in native evidence

### Compatibility and safety

- the existing Rust, Python, WASM and N-API outputs remain additive and compatible
- encrypted documents expose no source bytes before successful decryption
- malformed and deeply nested streams keep current resource limits
- provenance capture has explicit limits for operations, nesting and retained raw bytes

## Integration rule for AnyDoc

AnyDoc should not absorb PDF Inspector's extractor code. Add a PDF adapter that converts the structured contract into the shared content document:

- `SourceMap.format = pdf`
- a page node points to `page_xref`
- positioned items point to one or more `PdfSourceLocator` values
- semantic blocks and tables point to positioned items
- assets point to XObject or inline-image locators
- PDF-specific evidence remains available beside the common model
- mutation capability remains false

The adapter must receive a structured schema version and reject missing required capabilities. It must not reconstruct provenance from Markdown or array positions.

## Readiness

PDF Inspector is ready to back the common read and evidence model now, with the same honest limit Glinda already declares: read-only PDF evidence.

It now has the complete native evidence required for the common read-only content backing. The adapter must verify `pdf-inspector.structured.v3` and the required capability names before accepting a result.

It deliberately does not provide PDF mutation. Exact byte offsets are also absent because decoded and repaired streams do not always map safely back to original byte positions; object, stream, operation and operand identity are the stable address contract.
