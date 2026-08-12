# Glinda Word and PowerPoint usage coverage

## Decision

AnyDoc is ready to replace Glinda's current addressable DOCX and PPTX backing operations. It is not ready to replace every Word and PowerPoint operation in Glinda.

The remaining gaps are mostly document creation, deck structure changes, chart editing, comparison and production inspection. Glinda must not migrate those callers until the matching AnyDoc capability and proof below exist.

This audit covers production TypeScript under `/Users/jjwright/src/glinda/src`. Test-only callers are excluded as migration targets. Existing test files and samples remain useful evidence.

## Placeholder handling

Glinda does not have duplicated canonical formatting-placeholder handling.

The contract lives in `content_model_inline_utils.ts`. The translation-specific code in `trans_utils.ts:300-531` maps TXLF inline content to that contract. It is not a second generic placeholder engine.

AnyDoc mirrors the contract at its native write boundary because Rust must refuse a malformed edit before changing bytes. The compatibility tests are:

- `src/formats/docx/edit.rs`: `canonical_markers_allow_run_reordering_and_empty_text`, `invalid_canonical_markers_are_refused`, `marked_paragraph_reorders_runs_and_preserves_paragraph_children`
- `src/presentation.rs`: `canonical_paragraph_edit_preserves_run_properties_and_unrelated_parts`, `invalid_markers_are_refused_without_output`
- `tests/glinda_word_ppt_usage.rs`: representative public-boundary DOCX and PPTX translation cases

That is contract enforcement at both sides of one API, not 2 competing implementations.

## DOC and DOCX

| Glinda operation and caller | Required fixture | Existing AnyDoc proof | Missing proof or capability | Ready |
|---|---|---|---|---|
| legacy DOC plain-text read, including body, headers, footers, notes, annotations and text boxes — `file_tasks.ts:1171-1208` | binary DOC containing stored secondary stories | FIB story ranges are parsed; `text.doc` snapshot and `legacy_doc_reads_text_outside_the_main_story` prove text-box text outside the main story | the corpus directly proves text boxes; the same bounded reader handles stored header, footer and annotation ranges | yes |
| DOCX plain-text convenience read — `file_tasks.ts:1215-1238`; consumers include `glp_intake_tasks.ts:238-243` | rich DOCX with body, table, links, header and footer | DOCX corpus and `docx_convenience_read_has_semantic_text_and_native_addresses` | wrapper projection to Glinda's expected plain text | yes at Rust boundary |
| addressable DOCX read — `content_document_ooxmlBacking_tasks.ts:158-568` | body, headers, footers, styles, lists, tables, nested tables, images and unsupported parts | `glinda-docx-gap-audit.md`, DOCX source tests and 50-plus focused writer tests | none at Rust boundary | yes |
| canonical run translation and write-back — `trans_workflows.ts:415-446`, `trans_reassemble_tasks.ts:64-365`, `trans_utils.ts:300-531` | 1, 2 and 3 runs; moved, empty, crossed, missing and foreign markers; tabs, breaks, fields and drawings | DOCX marker unit tests and public usage test | wrapper must pass the complete opaque locator unchanged | yes |
| list Heading1 sections — `content_document_tasks.ts:21-50` | repeated Heading1 sections with tables and nested headings | `office_read::docx_sections` and focused test | none at Rust boundary | yes |
| extract first table — `trans_tricolumnSplit_workflows.ts:180-223` | 3-column reviewed table with formatted and merged cells | table, row and cell source evidence; table edit tests | focused projection matching the current row matrix | no |
| extract all tables for OST/VO — `content_ostVo_tasks.ts:237-316` | multiple tables, Source and Target headers, merged and blank cells | `office_read::docx_tables` and focused matrix test | caller-specific header selection remains in Glinda | yes |
| parse visible DOCX hyperlinks and relationship targets — `com_transperfect/lifeSciences/clarioVirgil_utils.ts:74-159` | hyperlink text split across runs, external target and non-link text | semantic DOCX link parsing | native hyperlink node and focused relationship-target test | no |
| create a DOCX from headings and paragraphs — `content_document_tasks.ts:59-127` | title, headings, paragraphs and metadata | `office_create::docx_create` reopens headings, paragraphs and tables | richer core metadata is not used by this caller | yes |
| create the Clario reference DOCX — `com_transperfect/lifeSciences/clarioVirgil_workflows.ts:199-232` | ordered target paragraphs | `office_create::docx_create` paragraph case | none | yes |
| create bilingual export DOCX table — `trans_utils.ts:608-705`, called by `trans_tasks.ts:185` | styled header row and arbitrary bilingual rows | `DocxCreateBlock::StyledTable` supports exact widths and header shading | none at Rust boundary | yes |
| current document edits — `content_document_ooxmlBacking_tasks.ts:573-1086` | each operation plus unrelated comments, revisions, fields, images and nested tables | complete edit suite in `src/formats/docx/edit.rs` | none at Rust boundary | yes |
| image-caption expansion — `content_documentImage_utils.ts:155-260` | several PNGs, captions, template cleanup and fresh paragraph IDs | 3 focused Rust tests | none at Rust boundary | yes |

## PPT and PPTX

| Glinda operation and caller | Required fixture | Existing AnyDoc proof | Missing proof or capability | Ready |
|---|---|---|---|---|
| PPTX plain-text convenience read — `file_tasks.ts:1330-1387` | presentation order differs from part order; multiple runs and escaped text | corpus snapshots and `pptx_read_uses_presentation_order_and_retains_slide_shape_run_and_asset_evidence` | wrapper projection with Glinda's slide labels | yes at Rust boundary |
| addressable PPTX read — `content_presentation_ooxmlBacking_tasks.ts:299-892` | slides, layouts, masters, placeholders, groups, tables, notes, images and unsupported parts | PPTX source and writer suites | source projections were missing; this audit added direct run-to-normalized-text projections | yes for current backing |
| canonical run translation and write-back — `trans_workflows.ts:447-475`, `trans_reassemble_tasks.ts:386-607` | 1, 2 and 3 runs; marker failures; table cells and notes | presentation marker tests and public usage test | wrapper must pass the complete opaque locator unchanged | yes |
| replace text, paragraph level, image, notes, visibility, fonts, auto-fit, expansion and spacing — `content_presentation_ooxmlBacking_tasks.ts:897-1538` | one fixture per operation with unrelated parts | `src/presentation.rs` writer suite | none at Rust boundary | yes |
| backup, copy and open in native app — `content_presentation_tasks.ts:112-159`, `1163-1268` | ordinary file | not a parser concern | keep behind the content API as file lifecycle operations | content API, not AnyDoc |
| design intelligence — `file_tasks.ts:1390-1651`, used by `content_presentation_tasks.ts:204-236` | theme fonts and colours, size, backgrounds, titles, shape kinds and layout classifications | typed shape kind, preset geometry, direct fill, native transform and nested-group resolved transform evidence | theme resolution and layout classification stay in the content service over this evidence | yes at backing boundary |
| remove and move slides — `content_presentation_tasks.ts:424-544`, `758-851` | slide relationships and presentation order | `pptx_remove_slide` and `pptx_reorder_slide` package tests | custom-show and section references remain preserved, not rewritten | yes for current callers |
| create a blank deck — `content_presentation_tasks.ts:1294-1482` | valid empty presentation | `office_create::pptx_create_blank` package test | Node wrapper | Rust ready |
| list and read shapes — `content_presentation_tasks.ts:1485-1696` | grouped shapes, tables, pictures and text boxes | native shape evidence now includes typed shape kind, geometry, fill and resolved grouped coordinates | Node projection of the typed fields follows the general content-model wrapper | yes at Rust boundary |
| delete a shape — `content_presentation_tasks.ts:1937-2125` | grouped shape plus relationships | `pptx_delete_shape` Rust and Node tests | deliberately preserves possibly shared relationships | yes |
| extract and write chart text — `content_presentation_tasks.ts:2128-2346`, `4563-4694` | chart title, series, categories, caches and embedded workbook | `pptx_chart_text`, `pptx_replace_chart_text` and embedded-workbook cell editing cover rich text, string caches and source data with stable locators | none for the current caller | yes |
| hide objects selected by position, fill or text — `content_presentation_tasks.ts:2461-2910` | off-slide objects, theme and direct fills, grouped objects | hide-by-locator exists | typed geometry and resolved fill evidence so Glinda can select locators without raw XML | no |
| exact shape resize — `content_presentation_tasks.ts:4411-4560` | grouped and ungrouped transforms | `pptx_set_shape_geometry` Rust and Node tests | resolved group-coordinate editing remains separate | yes for current direct transform caller |
| import a slide from another deck — `content_presentation_tasks.ts:3259-4019`; used by `crystal_pptx_build_workflow.ts:620` | shared-template layouts and masters, media and notes | `pptx_import_slide` copies notes, remints IDs and deduplicates media | intentionally matches the current caller's same-template contract; arbitrary master, layout, chart and embedded-object graph cloning remains unsupported | yes for current caller |
| dump a slide and list images — `content_presentation_tasks.ts:4022-4290` | slide with embedded and linked images | image source evidence and embedded assets | typed slide export and complete image placement projection | partial |
| compare decks — `content_presentation_diff_tasks.ts:16-80`; production entry in `pptProduction_job_workflows.ts:935` | reorder, add, remove, text, style, image and notes changes | none | semantic comparison API over stable identities | no |
| production metrics and image extraction — `pptProduction_tasks.ts:105-168`, `com_transperfect/ibPreflight_tools_tasks.ts:95`; image paths in `content_ooxml_engine_utils.ts` | charts, tables, fonts, hyperlinks, animation, media and dead images | source model retains several underlying objects | typed metrics, unsupported inventory and image placement tests | no |
| strip revision tracking and compact slide part names — `content_presentation_tasks.ts:897-1160` | revision info and sparse slide and notes part numbering | `pptx_strip_revision_tracking` and `pptx_compact_slide_part_names` package tests | none at Rust boundary | yes |
| build image-only PPTX exports — `slide_exportPpt_tasks.ts:145-744` | several PNG slides in input order | `pptx_create_image_deck` Rust and Node tests reopen 2 full-slide images in order | document metadata can be added when a caller requires it | yes for current rendered-slide output |
| render Office files to PDF — `content_presentation_ooxmlBacking_tasks.ts:1624` | visual corpus | outside AnyDoc | remain a renderer called through the content API | exception |

## What this audit added

- 5 public-boundary usage tests in `tests/glinda_word_ppt_usage.rs`
- PPTX direct run-to-normalized-text projections, which were absent despite native run locators being present
- proof that DOCX and PPTX convenience reads return semantic content with native evidence
- proof that translation writes reopen and malformed markers are refused
- proof that PPTX slide order follows `p:sldIdLst`, not ZIP part order
- proof that embedded PowerPoint assets remain available

## Migration gate

Do not start the wholesale caller migration yet.

The existing addressable content backing can move first after the Node wrapper is connected. Every row marked `no` must gain a public AnyDoc capability and focused proof before its Glinda caller moves. File lifecycle and rendering still go through the content API, but they do not belong inside the parser.
