# Glinda PDF and Office-adjacent coverage

## Decision

Glinda's content APIs must own every operation whose input or output is a document. The
underlying Rust engines may remain separate: AnyDoc owns Office structure and mutation,
PDF Inspector owns PDF structure, and renderers turn document pages into pixels.

An exception means the operation is not document structure. It does not mean production
code may call a document library around the content API.

## Exact exception rules

### Rendering is an exception

Rendering converts a document page or slide into pixels. A renderer may use PDFium,
LibreOffice, Word, PowerPoint or another native renderer. The content API still owns the
request, input artifact, output artifact and evidence.

Current callers:

- `glinda/src/content_pdf_utils.ts:45` renders PDF pages with PDFium
- `glinda/src/content_presentation_ooxmlBacking_tasks.ts:1569` renders PPTX through
  LibreOffice
- `glinda/src/content_model_montage_tasks.ts:22` converts content artifacts through
  LibreOffice for montage output

Reading structure, extracting text or images, changing a document, and creating a PDF
are not rendering exceptions.

### Native-application validation is an exception

Validation means asking Word, PowerPoint, Excel or LibreOffice to open or render the
finished file, then recording whether the application accepted it. It does not mean using
the application as a second parser or writer.

The audited production code has no separate Word, PowerPoint or Excel validation path.
LibreOffice is currently used for rendering. Any future native validation must be called
by the content API and must record the application and version.

### General ZIP is an exception

ZIP code may remain outside AnyDoc only when the ZIP is the user's actual archive or a
Glinda diagnostic, release or transfer package. Examples include
`glinda/src/glinda_diagnostics_util.ts:1`, `glinda/src/glinda_sync_tasks.ts:3`, and
`glinda/src/com_transperfect/umt/download_workflows.ts:19`.

Opening DOCX, PPTX or XLSX as a ZIP is never this exception. That belongs in AnyDoc.

### Non-document XML is an exception

General XML parsers may remain for formats whose XML is the delivered business format,
including TMX, XLIFF, TXLF, service messages and configuration. For example,
`glinda/src/trans_ter_core.ts:6` parses translation XML.

Parsing XML inside DOCX, PPTX or XLSX is never this exception. That belongs in AnyDoc.

### Genuine HTML is an exception

HTML parsing and writing may remain outside AnyDoc when HTML is the source or delivered
format. Generating an HTML comparison report is also an output-format concern, not a
PowerPoint parser. HTML must not be used as an intermediate replacement for native Office
evidence.

## PDF operations

| Production operation | Exact caller | Owner | Existing proof | Result |
|---|---|---|---|---|
| structured PDF read | `glinda/src/pdf_backing_tasks.ts:133` | PDF Inspector behind `content_model` | `pdf-inspector/tests/integration_tests.rs:136` retains page object identity | covered |
| page Markdown extraction | `glinda/src/pdf_backing_tasks.ts:135` and `glinda/src/content_pdf_worker_cpu.mjs:34` | PDF Inspector behind `content_pdf` | `pdf-inspector/tests/integration_tests.rs:2104` compares region and normal extraction | covered |
| positioned text and nested forms | `glinda/src/content_pdf_worker_cpu.mjs:40` | PDF Inspector | `pdf-inspector/tests/integration_tests.rs:247` retains nested Form XObject paths | covered |
| annotations and links | content-model consumers of structured pages | PDF Inspector | `pdf-inspector/tests/integration_tests.rs:280` retains annotation identity | covered |
| outlines and attachments | content-model consumers of structured pages | PDF Inspector | `pdf-inspector/tests/integration_tests.rs:305` retains document evidence | covered |
| image occurrences | content-model consumers of structured pages | PDF Inspector | `pdf-inspector/tests/integration_tests.rs:354` covers XObject placements and `:390` covers inline images | covered |
| tagged structure | content-model consumers of structured pages | PDF Inspector | `pdf-inspector/tests/integration_tests.rs:1764` covers the structure tree | covered |
| page rendering | `glinda/src/content_pdf_tasks.ts:53` | content API plus PDFium renderer | Glinda renderer tests, not PDF Inspector | valid rendering exception |
| assemble images into PDF | `glinda/src/content_pdf_tasks.ts:78` | content API plus `pdf-lib` writer | current Glinda task | already behind content API; PDF Inspector remains read-only |

PDF Inspector already has representative native-evidence coverage. No duplicate PDF
fixture was added in AnyDoc.

## Office-adjacent operations

| Production operation | Exact caller | Required AnyDoc support | Proof now | Remaining gap |
|---|---|---|---|---|
| extract embedded PPTX images | `glinda/src/content_presentation_workflows.ts:143` | image occurrence locator, relationship, media part, MIME type and bytes | Rust coverage proves occurrence identity and its resolved media part; the Node test proves `metadata.mediaPart` joins to the exact exposed asset payload | covered |
| inspect PPTX production metrics | `glinda/src/pptProduction_tasks.ts:141` | slides, words, notes, objects, charts, tables, media, fonts, links, animation and interactivity | `presentation_analysis::pptx_production_metrics` returns the typed caller shape; Rust and Node tests cover the fields and native locators Glinda consumes | covered for the current caller |
| compare 2 PPTX files | `glinda/src/content_presentation_diff_tasks.ts:67` | deterministic slide matching and typed added, removed and changed evidence with native locators | `presentation_analysis::pptx_compare` and the typed `pptxCompare` Node binding return slide evidence; tests cover unchanged, text change and image-content change | covered for the current caller |
| edit embedded PPTX image | presentation content backing | addressed replacement that preserves placement and unrelated parts | `anydoc/src/presentation.rs:1358` | covered |
| inspect and edit PPTX tables | presentation content backing | stable table-cell text bodies and addressed edits | `anydoc/src/presentation.rs:1301` | covered for current text edits |
| preserve translation runs | translation content backing | canonical markers, native run properties and safe reconstruction | `anydoc/src/presentation.rs:1161` and DOCX writer tests | covered |
| render PPTX | `glinda/src/content_presentation_ooxmlBacking_tasks.ts:1634` | content API invokes renderer and records output | existing Glinda task | valid rendering exception; not an AnyDoc parser feature |

## Readiness judgment

The PDF side is ready for content-API migration at the structural evidence level.

The Office-adjacent paths now have balanced representative coverage in
`tests/glinda_office_adjacent.rs`. It proves linked image evidence, retained payload bytes,
stable locators, the production metrics Glinda consumes, and typed deck comparison without
building a large fixture library.

These AnyDoc APIs and their typed Node bindings are ready for Glinda to wrap. Glinda has
not switched callers.

## Rule revealed

An operation is outside the content engine only when it does not interpret or change
document structure. The content API still owns its call and evidence.
