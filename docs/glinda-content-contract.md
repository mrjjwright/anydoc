# Glinda content backing contract

## Purpose

This is the replacement contract for AnyDoc and PDF Inspector. A Rust backing is ready for Glinda only when it satisfies this contract in its own test suite. Passing extraction tests alone is not enough.

Glinda's content model is a durable, format-neutral index over one exact native file state. The backing owns the file bytes, native identities, parsing, mutation, preservation and re-read. The common model owns durable node keys, parentage, order, paths, text, geometry, capabilities, links, properties and an honest unsupported list.

The source contract is `Content_Model`, `Content_Model_Node`, `Content_Model_Unsupported` and `Content_Model_Edit` in `/Users/jjwright/src/glinda/src/content_model.d.ts`. Model and node keys are derived from the backing identity, state, schema and native identity in `content_model_key_util` and `content_model_nodeKey_util` in `/Users/jjwright/src/glinda/src/content_model_utils.ts`.

## Rules every backing must satisfy

1. **Keep native identity.** Each editable or inspectable object returns the strongest identity the format carries. Position is a fallback, never a claimed stable identity.
2. **Separate lineage from state.** `backingIdentityKey` identifies the content lineage. `backingStateKey` identifies exact bytes. Editing creates a new state in the same lineage.
3. **Return semantic and native evidence together.** Clean text and structure may be normalised, but every returned object must retain enough provenance to resolve the native object again.
4. **Use one reader for extraction and write-back.** Translation must extract node keys through the same reader that resolves those keys during mutation. Glinda enforces this for DOCX and PPTX in `trans_extractSegmentsFromFiles_workflow` (`src/trans_workflows.ts`) and `trans_reassembleDocx_task` / `trans_reassemblePptx_task` (`src/trans_reassemble_tasks.ts`).
5. **Preserve run boundaries.** Multiple native runs become canonical `[gN]...[/gN]` markers. The backing retains each run's complete native properties and reconstructs runs from the markers. Unbalanced, crossed, invented, missing or unowned text must be refused. The current contract is `content_model_readInline_util`, `content_model_judgeInline_util` and `content_model_writeInline_util` in `src/content_model_inline_utils.ts`.

### Current canonical run writer rule

Glinda's current inline writer defines the compatibility rule precisely:

- only direct `w:r` children of the addressed paragraph participate
- each run's text is the concatenation of its direct `w:t` children
- one run is plain text without markers
- 2 or more runs become one paired `[gN]...[/gN]` marker per source run
- markers may move, carrying their source run's cloned `w:rPr`
- missing, invented, duplicated, crossed or unbalanced markers are refused
- non-whitespace text outside every marker is refused for a marked paragraph
- writing removes every direct source run and rebuilds non-empty runs
- consecutive restored pieces using the same source run properties merge
- rebuilt runs contain cloned `w:rPr` and one new `w:t`
- `xml:space="preserve"` is added for leading, trailing or repeated spaces
- direct paragraph children other than `w:r` remain in place
- special children inside a replaced run, including tabs, breaks, fields and drawings, do not participate in the canonical text and are removed with that run

AnyDoc must match this behaviour for compatibility. It must report the last case as addressed-content loss before applying the edit. It must not claim that canonical paragraph replacement preserves special children inside replaced runs.
6. **Preserve everything not edited.** Unsupported content must remain in the output. The read reports it with subject, location and reason. It must never silently disappear.
7. **Advertise only implemented edits.** Capabilities are attached to the model and target node. An edit that lacks either capability is refused before bytes change.
8. **Apply by native identity.** The backing must not find an edit target by matching visible text. Text is not identity.
9. **Re-read every output.** After mutation, parse the resulting bytes with the same backing. Return the new nodes, capabilities and unsupported list only after that read succeeds. Current examples are `content_document_applyOoxml_task`, `content_presentation_applyOoxml_task` and `content_spreadsheet_applyModel_task`.
10. **Keep deterministic order.** Sibling ordinals reflect document order, not ZIP entry order or discovery timing. Rewriting a package must not make unchanged structures look changed.
11. **Record honest states.** Return `ready`, `partiallySupported`, `unsupported` or `invalid` as defined in `src/content_model.d.ts`. The presence of preserved but unaddressable material requires `partiallySupported`.
12. **Do not put format details in the common kernel.** OOXML parts, XML nodes, PDF objects and binary offsets stay behind the Rust backing boundary. The common node carries only opaque native identity and useful format facts.

## Required native evidence

Every native locator must include:

- format and format version or profile when known
- package part or binary container identity
- object kind
- stable native ID when one exists
- structural ancestry needed to disambiguate the object
- deterministic positional fallback when no stable ID exists
- relationship IDs needed to reach media or related parts
- enough original native properties to rebuild an edited object without borrowing a neighbour's appearance
- a clear stability class: native stable ID, structural fallback or state-local position

The locator must be serialisable, deterministic and independent of a live parser object. Rust may keep a richer in-memory handle during one operation, but durable evidence cannot depend on that handle.

## DOC and DOCX

### Current Glinda behaviour

- `file_readDoc_task` in `src/file_tasks.ts` uses `word-extractor` for legacy DOC. It returns body, headers, footers, footnotes, endnotes, annotations and text boxes as plain text. It has no addressable editing model.
- `file_readDocx_task` in `src/file_tasks.ts` uses Mammoth raw-text extraction. It is a convenience reader, not the authoring or translation backing.
- `content_document_readOoxml_task` in `src/content_document_ooxmlBacking_tasks.ts` is the addressable DOCX backing. It reads the body, sorted headers and footers, paragraph styles, numbering, theme, paragraphs, headings, lists, images, tables, cells and section properties.
- A paragraph uses `{part, paraId}` when `w14:paraId` exists, otherwise `{part, index}`. See `paragraphIdentity_util` in `src/content_document_ooxmlBacking_tasks.ts`.
- Headers and footers are addressable. Footnotes, endnotes and comments are preserved and listed as unsupported. Unknown body blocks and section properties are preserved.
- Comments and tracked changes are not editable today. Comments are explicitly listed. Tracked-change wrappers are not a first-class current node type and must be included in the future lossless inventory.
- Translation extracts paragraphs, headings, lists and table cells from the addressable backing. Reassembly targets the same node keys. See the DOCX branches in `trans_extractSegmentsFromFiles_workflow` and `trans_reassembleDocx_task`.

### AnyDoc DOCX contract

AnyDoc must return:

- package, main document, header, footer, styles, numbering, theme, settings, relationships and content-type evidence
- paragraph nodes with part plus `w14:paraId`, or an explicitly weaker part-local index fallback
- run nodes or equivalent native run provenance with complete `w:rPr`, text-node order and special child kinds
- paragraph style, based-on link, numbering ID and level
- tables, rows and cells with part, table identity, row and column identity
- drawings and images with paragraph ancestry, relationship ID, media part, description and dimensions
- section properties in flow order
- bookmarks, hyperlinks, fields, content controls, comments, footnotes, endnotes and tracked changes as first-class preserved structures, even before they become editable
- unknown XML children as preserved native evidence rather than discarded parse noise

AnyDoc must support the current DOCX edit set before replacement:

- replace paragraph, heading, list and table-cell text
- preserve or reposition inline formatting through canonical markers
- replace an image by relationship target
- insert a paragraph after an addressed paragraph with a supplied deterministic `paraId`
- delete a paragraph
- change list level
- expand a consecutive paragraph group
- expand a table-row group
- fill cells in a table row
- delete a heading section
- delete content between addressed boundaries
- expand image-caption pairs

For every operation that clones native content, the Rust boundary requires a flat source-order list of fresh caller-supplied `paraId` values covering every descendant paragraph in each clone. Rust validates their format and uniqueness before changing bytes. This deliberately improves on current Glinda behaviour, which may copy descendant `paraId` values unchanged when cloning table rows or image-caption structures. Glinda remains responsible for deciding durable IDs; Rust remains responsible for applying them to native content without collisions.

The current capability list is `DOCUMENT_CAPABILITIES` and the apply implementation is `content_document_applyOoxml_task` in `src/content_document_ooxmlBacking_tasks.ts`.

### DOCX proof cases

- the same unedited file read twice returns identical native locators and node identities
- changing text in one `paraId` paragraph leaves every other paragraph identity unchanged
- a paragraph without `paraId` is labelled as a positional fallback and resolves within its exact parent state
- body, every header and every footer are read in deterministic part order
- paragraph style and based-on links survive read, edit, write and re-read
- numbering ID and level survive text replacement; changing level changes only level
- 1, 2 and 3-run paragraphs round-trip with complete run properties
- bold, italic, font, size, colour, language, character spacing, hyperlinks and whitespace survive run reconstruction
- missing, duplicated, crossed, unbalanced and loose inline markers are refused
- bookmarks and field structures around edited text survive
- tables with merged cells, nested tables and multiple paragraphs per cell remain intact
- image relationships and media bytes survive unrelated edits; addressed image replacement changes only the target
- comments, tracked changes, content controls, footnotes and endnotes survive unrelated edits byte-equivalently or canonical-XML-equivalently
- unknown body blocks and unknown inline children survive unrelated edits
- insertion assigns the requested unused `paraId` and re-read returns it
- deletion and group expansion do not retarget surviving native IDs
- output reopens through AnyDoc and yields the expected new state
- legacy DOC extraction covers body, headers, footers, footnotes, endnotes, annotations and text boxes, or remains an explicitly separate read-only adapter

## PPT and PPTX

### Current Glinda behaviour

`file_readPptx_task` in `src/file_tasks.ts` is a simple regular-expression convenience reader. It is not the authoring or translation backing.

`content_presentation_readOoxml_task` in `src/content_presentation_ooxmlBacking_tasks.ts` is the current addressable backing. It records:

- presentation-order slides by persistent presentation slide ID, not part number
- masters, layouts and themes as preserved nodes
- layout-to-master and master-to-theme links
- layout and master placeholders by role and index
- slide shapes by slide ID and shape ID
- paragraph nodes inside text shapes, table cells and speaker notes
- images with relationship IDs and alt text
- tables and cells
- groups and their descendants
- charts and other embedded objects as preserved unsupported nodes
- speaker notes
- animation as preserved unsupported content

Paragraph identity is currently container identity plus paragraph index. Container identity uses slide ID plus shape, frame, group or notes identity. This is state-stable while paragraph order inside that container does not change, but it is not a native paragraph ID.

Translation reads paragraph and table-cell nodes through this backing and writes through the same backing. See the PPTX branch of `trans_extractSegmentsFromFiles_workflow` and `trans_reassemblePptx_task`.

### AnyDoc PPTX contract

AnyDoc must return:

- presentation order with `p:sldId/@id`, relationship ID and resolved slide part
- slide, layout, master, theme and notes relationships
- shape-tree ancestry, including nested groups
- `p:cNvPr/@id` and name for shapes, pictures and graphic frames
- placeholder role and index, with an explicit link to the defining layout placeholder
- geometry in EMUs, transforms, rotation, flips and group coordinate spaces
- text bodies, paragraphs, bullet level and complete run/end-paragraph properties
- tables, rows, cells, merges and cell text bodies
- pictures with relationship IDs, media parts, crops and alt text
- charts, embedded workbooks, SmartArt, equations, audio, video, OLE and unknown graphic data as preserved structures
- notes slides and their text bodies
- transitions, timing and animation trees as preserved structures

AnyDoc must support the current presentation edit set before replacement:

- replace a whole text object's text
- replace one paragraph's text with run formatting preserved
- set paragraph level
- replace an image
- set speaker notes
- duplicate a slide with relationships copied and IDs reminted safely
- hide or unhide a slide
- hide or unhide a shape
- set fonts in text and table cells
- set text auto-fit
- expand text-shape geometry
- clear character spacing

The current list is `PRESENTATION_CAPABILITIES` and the apply implementation is `content_presentation_applyOoxml_task` in `src/content_presentation_ooxmlBacking_tasks.ts`.

AnyDoc now exposes this edit set in `src/presentation.rs`. Every call accepts a reader-produced locator, reopens the result through AnyDoc and returns a per-part preservation ledger. Image replacement follows the recorded relationship and changes only the media part. Slide duplication copies the slide and its relationships, removes the notes relationship, and adds fresh package, presentation and slide-list entries. PPT remains read-only.

The writer still refuses operations without the required native locator, missing relationship, missing text body or transform, linked image, invalid canonical markers, non-positive geometry change, empty font request, and occupied duplicate-slide part. These refusals are part of the public contract; callers must not fall back to regular-expression writes.

### PPTX proof cases

- slide node identity survives reorder and slide-part renaming because it uses slide ID
- shape identity survives unrelated edits because it uses slide ID plus shape ID
- nested group ancestry and geometry round-trip
- slide-layout-master-theme links resolve after write and re-read
- placeholder role and index resolve to the correct layout placeholder
- title, body, subtitle and object placeholders remain distinct
- 1, 2 and 3-run paragraphs round-trip with complete `a:rPr` and `a:endParaRPr`
- inline marker failure cases are refused as for DOCX
- changing one paragraph does not rebuild or restyle its siblings
- table-cell text and run formatting round-trip, including multiple paragraphs
- notes text and notes paragraph identities survive
- picture relationship, crop, alt text and geometry survive replacement
- duplicate-slide copies every required relationship, remints IDs and leaves the source unchanged
- hidden slide and shape states round-trip
- font, auto-fit, geometry and character-spacing edits change only their addressed properties
- charts, embedded workbooks, SmartArt, media, OLE, timing and unknown objects survive unrelated edits
- output passes package relationship validation and reopens through AnyDoc
- legacy PPT stays read-only unless AnyDoc supplies an explicit lossless binary writer

## XLS, XLSX, ODS and CSV

### Current Glinda behaviour

`content_spreadsheet_readModel_task` in `src/content_spreadsheet_model.ts` uses `xlsx-js-style`. It addresses workbook, sheet and populated cell nodes. Cell identity is `{sheet, address}`. It reads formatted text, formula and cell type. It can set a value, set a formula or clear a cell. It reports charts, macros and drawings as preserved but unaddressable.

Translation has a separate column-configured extraction path in `trans_extractSegmentsFromFiles_workflow`. XLSX requires sheet and column configuration; bilingual extraction may read source and target columns directly.

### AnyDoc spreadsheet contract

AnyDoc must return:

- workbook and ordered sheet identities, including hidden state
- cell identity by sheet native identity or name plus A1 address
- raw value, displayed value, type, formula and cached result
- style index and resolved number, font, fill, border, alignment and protection facts
- row and column dimensions, hidden state and outline levels
- merged ranges, tables, named ranges, data validation and hyperlinks
- shared strings, dates and locale-sensitive number formats without type loss
- drawings, images, charts, comments, notes, pivot structures, external links and macros as preserved structures
- formulas with references retained exactly unless the addressed edit changes them

Before replacement it must support `cell.setValue`, `cell.setFormula` and `cell.clear`, then write and re-read the workbook without losing unsupported parts.

### Spreadsheet proof cases

- sheet order, name and hidden state round-trip
- populated and styled blank cells retain address and style
- strings, booleans, errors, dates, rich text and numbers retain type
- formula and cached value are distinguishable
- setting a value clears only the target formula and retains target style
- setting a formula retains target style and exact formula text
- clearing a cell follows a stated rule for style preservation and used range
- merged cells, tables, names, validation, hyperlinks and frozen panes survive unrelated edits
- charts, drawings, comments, pivot tables, external links and VBA survive unrelated edits
- XLS and ODS capabilities are reported separately; no format may inherit XLSX write claims automatically
- CSV returns row and field locations but makes no preservation claims about formatting it cannot contain

## PDF

### Current Glinda behaviour

PDF Inspector is Glinda's default PDF engine. `content_pdf_inspector_inspect_task`, `content_pdf_inspector_dump_task` and `content_pdf_inspector_readPages_task` in `src/content_pdf_inspector_engine_tasks.ts` provide page count, Markdown or text, structured items, page boxes, render assets and OCR signals.

The addressable PDF backing in `src/pdf_backing_tasks.ts` records:

- pages by page number with page box, rotation, OCR need, Markdown and extractor version
- text items by page and item index with bounds, font, size, style, item type, marked-content ID, tagged role and link URL
- detected tables linked to their source text items
- images and rectangles from structured pages

PDF nodes are preserved and read-only. The backing explicitly tells the caller to edit the source document instead. Page and item indexes are state-local addresses, not stable editable object IDs.

### PDF Inspector contract

PDF Inspector must keep:

- exact page object reference where available, page-tree position and media/crop/bleed/trim/art boxes
- text item provenance to content stream, text-showing operator range and graphics state where feasible
- glyph order, Unicode mapping, font resource, text matrix, bounds and marked-content ID
- tagged-PDF structure-tree links and roles
- links, annotations, form fields, images, vector paths and clipping information
- detected semantic blocks and tables linked back to source primitives
- OCR results as a separate evidence layer linked to page coordinates, never substituted silently for native text
- extraction version or commit in every result

PDF remains read-only for Glinda's common content model until explicit mutation contracts exist. Its immediate parity requirement is richer lossless inspection and stable state-local provenance, not pretending PDF text items are authoring objects.

### PDF proof cases

- repeated extraction of the same bytes returns identical page and primitive locators
- page rotation and every page box are correct
- text order, glyph mapping, bounds, font facts and styles match fixtures
- multi-column pages, ligatures, RTL text and vertical text retain reading and geometric evidence separately
- tagged roles and marked-content IDs link correctly
- links, annotations, form fields, images and vector paths are present
- tables link to the exact source primitives used to infer them
- OCR-needed pages state why; OCR overlay retains confidence and coordinates
- extraction identifies its exact PDF Inspector version
- encrypted, malformed and unsupported PDFs fail with an honest state and no partial result presented as complete

## Other AnyDoc formats

AnyDoc may expose RTF, EPUB, OpenDocument and legacy Office formats through the same semantic API. They do not inherit DOCX or PPTX editing claims.

For each format, AnyDoc must declare:

- whether parsing is native, converted through another format or delegated to an external program
- which identities are native, structural or state-local
- which structures are addressable
- which structures are only preserved
- whether original bytes can be written losslessly
- which edits are implemented and re-read

Read-only support is valuable and may replace Glinda's convenience readers. It cannot replace a backing that currently writes until its format-specific parity suite passes.

## File-task compatibility

AnyDoc wrappers must preserve these current user-visible contracts:

- DOC convenience read includes body, headers, footers, footnotes, endnotes, annotations and text boxes
- DOCX convenience read returns bounded plain text without requiring authoring setup
- PPTX convenience read returns paragraphs labelled by slide
- PDF convenience read returns page-labelled text or Markdown and can render a requested page
- file-size limits and invalid-file errors remain explicit

These wrappers may use AnyDoc internally. They must remain small projections over the shared backing rather than independent parsers.

## Acceptance suite structure in AnyDoc

Every format suite must contain 5 layers:

1. **Parse fixtures:** native structures become the expected semantic objects and locators.
2. **Identity fixtures:** repeated reads and unrelated edits keep valid native identities stable.
3. **Preservation fixtures:** unsupported and unknown structures survive a no-op and unrelated edits.
4. **Mutation fixtures:** each advertised action changes only its target and refuses invalid targets.
5. **Crossing fixtures:** extraction keys, inline markers, translation replacements, writing and re-reading close through one backing.

Each fixture should store:

- source bytes or a deterministic fixture builder
- expected semantic nodes
- expected native locators and their stability class
- expected unsupported inventory
- requested edit when applicable
- expected changed native structures
- expected unchanged structures
- re-read expectations

Do not use snapshots alone for native proof. Assert the exact identities, relationships and properties that downstream Glinda code relies on.

## Replacement gate

A format is ready to wrap as a Glinda backing only when:

- its current format contract above is implemented
- all current Glinda capabilities for that format have AnyDoc tests
- all current translation crossing cases have AnyDoc tests
- unsupported structures are inventoried and preservation-tested
- every mutation is followed by a successful AnyDoc re-read
- native locators are deterministic and serialisable
- convenience readers can be projections over AnyDoc
- the format reports honest limits without fallbacks

DOCX should clear this gate first. PPTX follows after DOCX establishes the shared run, locator and preservation primitives. Spreadsheet support follows with cell-level parity. PDF Inspector evolves alongside them as the read-only spatial backing.
