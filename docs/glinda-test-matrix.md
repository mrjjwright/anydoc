# Glinda native evidence test matrix

## Purpose

AnyDoc must produce 2 results from one read:

1. a useful normalized document
2. enough native evidence to locate, judge and safely change the source

No format can replace a Glinda backing until its applicable gates pass. Existing Markdown snapshots prove readable output. They do not prove native identity, mapping or preservation.

## Current baseline

| Area | Existing evidence | Main gap |
|---|---|---|
| normalized rendering | snapshot fixtures for CSV, DOC, DOCX, EPUB, ODF, PDF, PPT, PPTX, RTF and spreadsheets | no native identity assertions |
| malformed input | corrupt, truncated, encrypted, huge and repaired fixtures | recovery is logged, not returned as structured loss evidence |
| DOCX semantics | unit coverage for numbering, styles, whitespace, fields, drawings and tables | no source-to-normalized mapping or write-back |
| PPTX semantics | fixtures for inheritance, links, order and strict OOXML | no slide, shape, paragraph or run identities |
| legacy Office | DOC and PPT encoding, style and recovery fixtures | no source stream or record locators |
| package preservation | archive and relationship unit tests | no no-op or targeted-edit package comparison |

## Common gates

| Gate | Fixture cases | Required assertion |
|---|---|---|
| deterministic identity | parse identical bytes twice | every source locator is identical |
| native identity | native IDs present, missing and duplicated | native ID is retained; fallback path is deterministic and collision-free |
| part identity | body, notes, headers, footers, embedded and alternate parts | every source node names its package part or binary stream |
| normalized mapping | split, merged, hidden, synthetic and reordered text | every normalized character names its source nodes, or is marked synthetic |
| native text | whitespace, tabs, breaks, fields, Unicode and bidirectional text | pre-normalization text is retained exactly |
| loss evidence | unsupported, repaired and skipped constructs | each loss is structured and points to its source locator |
| no-op round trip | macros, unknown parts, relationships, comments, revisions, themes and media | untouched parts remain byte-identical, except listed package normalization |
| targeted edit | replace one text range, style, image or structure | only the intended native nodes and required package metadata change |
| reopen | open produced bytes with AnyDoc and an independent parser | intended edit survives and the package remains valid |
| resource limits | deep XML, huge repeats, image and ZIP bombs | result is the expected bounded error with no partial mutation |
| binding parity | Rust, Node, Python and WASM | identities and mapping use the same schema and values |
| schema stability | recorded parser and evidence schema versions | incompatible evidence cannot be reused silently |

## DOCX gates

| Area | Required fixtures | Required assertion |
|---|---|---|
| paragraphs | `w14:paraId`, `w14:textId`, missing IDs, duplicate IDs, insertion before a paragraph | part plus native ID is preferred; fallback ordinal is explicit |
| runs | mixed `rPr`, adjacent equal styles, empty runs, tabs, breaks and preserved whitespace | every native run remains distinct even when normalized spans merge |
| placeholders and fields | simple and complex fields, SDTs, bookmarks, hyperlink runs and translation markers | instruction, result, wrapper and relationship identities remain separate |
| revisions | insert, delete, move, property change and nested revision wrappers | visible projection and revision evidence are both retained |
| comments | comment ranges, replies, resolved state and authors | anchors and comment bodies are independently addressable |
| styles | defaults, `basedOn`, linked styles, direct properties and theme values | source rule and resolved value are both available |
| lists | `numId`, `abstractNumId`, level, restart and composite labels | synthetic labels are marked and native paragraph identity survives list grouping |
| tables | merged, nested and ragged tables; repeated headers | table, row, cell, paragraph and run identities survive grid normalization |
| sections | multiple sections, page setup and header/footer links | section properties and linked parts are retained |
| notes | footnotes and endnotes with tables, links and drawings | locators use the note part and cannot collide with body locators |
| drawings | images, text boxes, charts, diagrams and OLE previews | object and relationship identities survive text projection |
| round trip | unknown XML, comments, revisions, macros and custom parts | no-op preserves all unrelated parts; edits preserve unrelated XML |

DOCX promotion order:

1. paragraph and run evidence
2. normalized-to-native text spans
3. complete run and paragraph properties
4. structured loss ledger
5. no-op package writer
6. text replacement using reader-produced locators
7. existing Glinda insert, delete, table and image operations

## PPTX gates

| Area | Required fixtures | Required assertion |
|---|---|---|
| deck and slides | slide IDs, relationships, hidden slides, reorder and duplicate | stable slide identity is independent of display order |
| shapes | shape IDs, groups, graphic frames, pictures and placeholders | each visible or editable object has a native locator |
| text | paragraphs, runs, fields, breaks, bullets and language | native run boundaries map to normalized spans |
| placeholders | title, body, date, footer, slide number and inherited placeholders | source shape and inheritance source are both named |
| inheritance | theme, master, layout, slide and direct overrides | every resolved value cites the winning native rule |
| geometry | transforms, rotation, crop and nested groups | source coordinates and resolved slide coordinates are both testable |
| tables | spans, borders, fills, widths and nested text | cell and contained paragraph identities survive grid projection |
| charts and diagrams | series, categories, labels and SmartArt text | textual projection does not discard native data identity |
| notes | sparse notes, placeholders and note masters | notes remain separate from slide text |
| animation and transitions | timed shapes, transitions and media | unsupported editing is explicit; no-op preserves all data |
| round trip | themes, media, charts, comments and custom XML | targeted text or geometry edits do not damage unrelated parts |

## Spreadsheet gates

Apply to XLSX, XLSM, XLSB, XLS, ODS and CSV where the format supports the feature.

| Area | Required fixtures | Required assertion |
|---|---|---|
| workbook | sheet ID, name, order, visibility and relationships | stable sheet identity does not depend on order or display name |
| cells | blank, string, number, date, boolean, error and rich text | sheet plus coordinate identifies every cell |
| formulas | cached values, shared, array and cross-sheet formulas | formula and displayed value remain separate evidence |
| styles | number formats, fonts, fills, borders and alignment | source style ID and resolved display properties are retained |
| structures | tables, names, validations, comments, hyperlinks and merged cells | each structure is typed or listed as preserved but unsupported |
| charts and pivots | source ranges, caches and relationships | readable projection does not replace native structures |
| CSV identity | encoding, delimiter, row and column | normalization never hides dialect or source coordinates |
| round trip | formulas, macros, external links and unknown records | targeted cell updates preserve unrelated workbook data |

## ODF gates

Apply to ODT, ODS and ODP.

| Area | Required fixtures | Required assertion |
|---|---|---|
| element identity | `xml:id`, package part and fallback path | every content element has a deterministic locator |
| style provenance | automatic, named, default and parent styles | resolved values cite source style elements |
| repeated content | repeated rows, columns and cells | expansion is bounded and every normalized item maps to its source repetition |
| document features | notes, annotations, tracked changes, frames and embedded objects | content is typed or appears in the loss ledger |
| round trip | manifest, signatures, metadata and unknown XML | read-only introduction proves no-op preservation before mutation |

## Legacy DOC and PPT gates

| Area | Required fixtures | Required assertion |
|---|---|---|
| binary locator | stream, record or character range | native evidence can locate text without searching by value |
| code pages | Western, Cyrillic, Shift-JIS and mixed Unicode | decoded text retains its byte-range evidence |
| edit history | fast-save and persist-directory variants | active content and superseded content are distinguished |
| objects | pictures, OLE, notes, masters and text boxes | object identities are retained where the binary format provides them |
| output policy | original-format write or OOXML conversion | the result states which format and evidence contract it guarantees |

## RTF gates

| Area | Required fixtures | Required assertion |
|---|---|---|
| source locator | group and control-word byte ranges | normalized text maps back to source bytes |
| destinations | fields, comments, notes, pictures and skipped destinations | ignored content is structured loss evidence |
| text | Unicode fallback, code pages, tabs, breaks and binary payloads | source text and normalized text are both reproducible |
| tables | nested and merged rows and cells | source group identity survives normalized tables |

## EPUB gates

| Area | Required fixtures | Required assertion |
|---|---|---|
| publication identity | spine order, manifest item and resource path | chapter identity is independent of rendered heading text |
| content identity | XHTML element ID and fallback DOM path | normalized blocks and inlines map to source elements |
| styling | linked and embedded CSS cascade | resolved style cites the winning stylesheet rule |
| assets and links | fragments, external links, images and fonts | relationship and resource identities remain explicit |

## PDF gates

PDF remains delegated to the maintained PDF Inspector fork.

| Area | Required fixtures | Required assertion |
|---|---|---|
| page evidence | page, object and bounding box | every normalized item can navigate to its rendered page region |
| reading order | columns, tables, headers and rotated text | normalized order retains source geometry |
| loss evidence | scans, missing fonts and unsupported objects | OCR need and extraction loss are structured states |
| integration | AnyDoc and direct PDF Inspector calls | AnyDoc does not flatten PDF Inspector evidence |

## Fixture rules

- keep hand-authored minimal fixtures for each rule
- keep representative Office-produced fixtures for interoperability
- compare source evidence separately from Markdown snapshots
- store expected identities and mappings in explicit data, not prose snapshots
- reopen every written fixture
- render DOCX, PPTX, spreadsheets and PDF when visual fidelity is part of the rule
- never approve a format from aggregate text equality alone

## Implemented slices

The first slice records DOCX paragraph and run locators.

The second slice maps directly emitted normalized text back to those run locators. It records list labels and heading numbers as synthetic text in separate, explicit ranges. The contract also supports composite text from several native sources.

Fields and attachments advance the normalized text stream without receiving guessed native mappings. Complete field, attachment and revision projections remain later gates.

The third slice retains complete native DOCX paragraph and run property trees. It records comments, revision wrappers, fields, content controls and unknown wrappers in a structured loss ledger.

The fourth slice provides a byte-identical validated no-op and locator-driven replacement for simple single-text-node runs. Mixed-content runs are refused. Targeted edits preserve every unrelated package part and retain the target run's properties.

The fifth slice matches Glinda's canonical inline writer. Marked paragraph replacement rebuilds direct runs in marker order, clones the owned `w:rPr`, adds `xml:space="preserve"` when required, preserves other direct paragraph children and reopens the package. Invalid markers are refused before output. Special children inside addressed runs are removed and reported by the reader's loss ledger, matching current Glinda behaviour.

The sixth slice adds paragraph insertion, deletion and list-level changes using reader locators. Insertion clones the addressed paragraph, assigns a requested unused `paraId`, clears `textId` and follows Glinda's first-text-node rule. Deletion preserves surviving native IDs. Level changes require an existing `w:ilvl`.

The seventh evidence slice adds deterministic DOCX image, table, row and table-cell locators. Images retain their relationship ID and resolved media part. Image replacement follows that relationship and changes only the target media bytes.
