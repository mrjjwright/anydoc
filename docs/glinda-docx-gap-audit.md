# Glinda DOCX parity audit

This audit compares Glinda's current DOCX backing and document tasks with AnyDoc's Rust API and unit tests. It does not treat cleaner Markdown as editing parity.

## Current content backing

| Glinda behaviour | Glinda evidence | AnyDoc evidence | Result |
|---|---|---|---|
| stable body paragraph address | `content_document_ooxmlBacking_tasks.ts`: `paragraphIdentity_util` | `formats/docx/content.rs`: `DocxSource::paragraph`; `native_evidence_retains_docx_paragraph_and_run_identity` | covered |
| stable header and footer paragraph address | `documentParts_util` | `formats/docx/mod.rs`: header/footer source walk; `header_and_footer_content_is_native_evidence_not_reading_flow` | covered in this audit |
| run-preserving translation markers | `content_model_inline_utils.ts` | `docx_parse_canonical_runs`, `docx_replace_paragraph_marked`; canonical marker and marked replacement tests | covered |
| paragraph and run properties | `content_model_readInline_util` | `SourceMetadata::DocxParagraph`, `SourceMetadata::DocxRun`; `complete_native_properties_and_loss_ledger_are_retained` | covered |
| styles and inheritance as addressable nodes | style-node loop in `content_document_readOoxml_task` | complete style elements retain IDs and `basedOn` trees | covered |
| theme and numbering parts as preserved nodes | inherited-part loop in `content_document_readOoxml_task` | complete package-part trees are source nodes | covered |
| top-level and nested table addresses remain valid | table read and edit branches in `content_document_ooxmlBacking_tasks.ts` | preorder table locators and range-based edit; `table_locator_still_targets_after_a_nested_table` | covered in this audit |
| section properties recorded as preserved blocks | `w:sectPr` read branch | complete section-property trees are source nodes | covered |
| comments, footnotes and endnotes reported honestly | unsupported-part loop; notes preserved | notes have native evidence; comments are retained as a package node and explicit skipped loss | covered for current Glinda behaviour |
| unsupported body blocks are named and located | unknown-block branch | unknown native trees and loss records retain the part and source order | covered |

## Current edit capabilities

| Glinda capability | AnyDoc API and test | Result |
|---|---|---|
| `replaceText` on paragraphs, headings and lists | `docx_replace_paragraph_marked`; marked replacement tests | covered |
| `replaceText` on one table cell | `docx_fill_table_row_cells`; `table_cell_replacement_adapter_changes_only_the_addressed_column` | covered |
| `replaceImage` | `docx_replace_image`; relationship and placement test | covered |
| `insertParagraphAfter` | `docx_insert_paragraph_after`; identity and style test | covered |
| `deleteParagraph` | `docx_delete_paragraph`; sibling identity test | covered |
| `setParagraphLevel` | `docx_set_paragraph_level`; numbered and refusal test | covered |
| `expandParagraphGroup` | `docx_expand_paragraph_group`; fresh identity and style test | covered |
| `expandTableRowGroup` | `docx_expand_table_row_group`; fresh descendant identity, nested table and refusal tests | covered |
| `fillTableRowCells` | `docx_fill_table_row_cells`; null preservation test | covered |
| `deleteSection` | `docx_delete_section`; boundary test | covered |
| `deleteBetween` | `docx_delete_between`; normalized boundary and nested refusal tests | covered |
| `expandImageCaptionPairs` | `docx_expand_image_caption_pairs` | covered: PNG sizing, drawing names and alt text, fresh identities, relationship and template-media cleanup |

## Document and file tasks

| Glinda task | AnyDoc result |
|---|---|
| read a stored or named DOCX into the content model | Rust source API exists; Node, Python and WASM bindings do not expose `DocumentWithSource`, locators or DOCX edits |
| write and reopen an edited DOCX | every Rust edit reopens through AnyDoc; binding and wrapper remain missing |
| list Heading1 sections | normalized headings and paragraph properties contain the evidence; no direct Rust section-list API or parity test exists |
| build a new DOCX from ordered blocks | missing; AnyDoc edits existing packages only |
| render DOCX to PDF | outside AnyDoc; Glinda currently uses its OOXML renderer |

## Required before wrapping

1. expose source evidence and DOCX edit operations through the Node binding Glinda will call
2. decide whether new-document creation remains Glinda-owned or moves into Rust, then test that boundary

## Verification from this audit

`cargo test --lib formats::docx` passed 47 DOCX tests, including both new regressions.
