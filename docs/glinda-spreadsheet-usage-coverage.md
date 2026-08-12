# Glinda spreadsheet usage coverage

## Decision

AnyDoc is not ready to replace every Glinda spreadsheet caller.

It is ready to read workbook structure, sheets, values, formulas, merged cells, resolved cell
styles, row and column properties, defined names, tables and unsupported OOXML parts. It can
replace, clear or set the value or formula of an existing XLSX cell while preserving unrelated
package parts.

The migration must wait for the required creation and editing cases below. These are API gaps,
not reasons to retain a second spreadsheet engine permanently.

## Rule

Every Office spreadsheet operation must enter through Glinda's content API. A direct use of
`xlsx`, `xlsx-js-style` or the .NET OOXML engine is a caller to migrate. A caller is ready only
when an AnyDoc test proves the exact operation and preservation rule it relies on.

## Current AnyDoc contract

| Operation | Coverage | Evidence |
|---|---|---|
| list sheets and retain order and visibility | ready | `formats::sheet::tests::workbook_sheet_and_cell_provenance_is_native_and_typed` |
| read values and value types | ready | the provenance test and XLSX snapshots |
| read formulas and cached values | ready | the provenance test |
| read merged regions | ready | `merge_inside_the_used_range_covers_cells` and `merge_outside_the_used_columns_is_ignored` |
| read resolved cell styles | ready | `spreadsheet::tests::resolved_xlsx_style_is_retained_for_addressed_cell` |
| read row heights, column widths, hidden state and outline level | ready | the provenance test |
| read defined names and table definitions | ready | the provenance test |
| report charts, comments, pivots, external links and macros without losing them | ready for preservation only | the provenance and writer-preservation tests |
| edit an existing string, number, Boolean, formula or styled blank cell | ready | `spreadsheet::tests::edits_preserve_style_structures_and_every_unrelated_part` and `styled_blank_is_addressable_and_non_xlsx_locators_are_refused` |
| preserve leading and trailing spaces | ready | `string_edges_keep_excel_whitespace_semantics_and_style_is_reader_evidence` |
| byte-identical no-op | ready | `noop_is_exact_and_capabilities_are_xlsx_only` |
| preserve unrelated OOXML parts during a cell edit | ready | `edits_preserve_style_structures_and_every_unrelated_part` |
| Node access to typed evidence and cell edits | ready | `node/test.mjs` backing and XLSX edit tests |
| create a workbook and ordered sheets | ready for report callers | `spreadsheet::tests::report_builder_creates_styled_filtered_protected_multisheet_workbook` and Node builder test |
| add or rename a sheet in an existing workbook | ready | `existing_workbook_adds_an_addressable_sheet_and_preserves_existing_parts` and `existing_sheet_rename_changes_only_workbook_identity` |
| delete a sheet | not a current caller | no production Glinda spreadsheet caller deletes a sheet |
| add a cell that is absent from worksheet XML | ready | `sheet_addressed_write_creates_cells_and_rows_in_native_order` and Node absent-cell test |
| append a row through a new addressed cell | ready | `sheet_addressed_write_creates_cells_and_rows_in_native_order` |
| grow table rows from a template row | ready | `table_growth_clones_template_styles_formulas_and_keeps_validation` |
| insert rows or columns between unrelated existing content | not a current caller | no production caller performs this operation |
| resize an existing Excel table | ready | `table_resize_changes_only_the_table_part_and_reopens` |
| write report styles and apply fill or wrapping to existing cells | ready | report builder and `existing_cell_style_write_retains_value_and_adds_fill_and_wrap` |
| write widths, heights, filters, protection or visibility in new reports | ready | report builder test |
| freeze report header rows | ready | report builder emits the frozen pane used by `dior_exportExcel_workflow.ts:100` |
| set existing workbook column widths | ready | `xlsx_set_column_width` uses a reader-produced sheet locator |
| add, edit or delete comments | not a current caller | Glinda reads comment-named data columns but no production spreadsheet writer creates Excel comments |
| add worksheet images, charts or drawings | not a current caller | Glinda preserves these and edits chart data through embedded workbooks; no production spreadsheet writer creates them |
| edit an XLSX workbook embedded in PPTX | ready for addressed cell edits | `nested_pptx_workbook_edit_changes_only_the_embedding` |
| calculate formulas | intentionally outside the writer | Excel or LibreOffice remains the calculation authority; AnyDoc writes formulas and removes stale caches |

## Production caller groups

The references below name representative production callers. Repeated report builders use the
same operation and therefore share one readiness case.

### Read tabular workbook data

These callers list sheets, select a sheet, read a rectangular matrix, find headers and inspect
values:

- `src/trans_utils.ts:1775` and `src/trans_tasks.ts:2698`
- `src/job_folder_utils.ts:673`
- `src/crawl_edit_tasks.ts:131`
- `src/com_transperfect/gle/mtVendors_tasks.ts:368`
- `src/com_transperfect/tmgr/workflows.ts:47`
- `src/com_transperfect/dior_glossary_tasks.ts:86`
- `src/com_transperfect/dior_aiExtraction_tasks.ts:98`
- `src/com_transperfect/dior_glossaryFromWorkbook_adapter.ts:85`
- `src/com_transperfect/tmAssessment_analysis_tasks.ts:156`
- `src/com_transperfect/samsung_survey_utils.ts:1231`
- `src/com_transperfect/samsung_survey_modelMapping_tasks.ts:77`
- `src/com_transperfect/glweb/alignSpider/utils.ts:1084`
- `src/com_transperfect/tmOptimizer_workflows.ts:240`
- `src/com_transperfect/globalIp/recordals_quote_examples_utils.ts:192`
- `src/trans_mqmEval_workflows.ts:448` and `src/trans_mqmEval_utils.ts:514`

Status: the underlying AnyDoc read model covers these operations. The content API adapter still
needs a dense row projection with explicit blank-cell behaviour matching `defval`.

Representative fixture: a multi-sheet workbook with blank cells, mixed types, formulas, Unicode,
hidden sheets, a non-A1 used range and merged cells. The existing `provenance_xlsx` and generated
merge fixtures cover the native model; the migration adapter must pin the dense projection.

### Package-preserving template reads and writes

These callers copy an existing workbook, read sheet names or cells, then write addressed values:

- `src/com_transperfect/umt/workflows.ts:57`, `:390`, `:412`, `:1604` and `:1609`
- `src/com_transperfect/samsung_survey_workflows.ts:518` and `:1011`
- `src/com_transperfect/samsung_survey_tasks.ts:278` and `:286`
- `src/job_folder_samsungSurvey_tasks.ts:275`
- `src/com_transperfect/globalIp/recordals_workflows.ts:660`
- `src/com_transperfect/mediaHarmonization_workflows.ts:126`, `:209` and `:502`
- `src/com_transperfect/adobeFanout/adobeFanout_tasks.ts:81`

Status: ready for existing and absent addressed cells. The sheet locator comes from the reader and
the explicit A1 address names the new cell.

Representative fixture: a macro-enabled or feature-rich template containing formulas, comments,
tables, drawings, protection and hidden sheets. Tests must edit existing and absent cells, reopen
the result, and prove every unaddressed part is unchanged.

### Translation columns and table growth

These callers populate columns and grow structured table rows:

- `src/trans_tasks.ts:277` and `:387` populate an Excel column
- `src/trans_tasks.ts:557` ensures an Excel table has enough rows

Status: ready. AnyDoc creates absent cells and rows, clones the template row's complete cell
shape, styles and formulas, preserves validation, and resizes the table and its auto-filter.

Representative fixture: a table with a totals row, formulas, styles, comments and data validation.
Tests must grow it by 0, 1 and several rows, fill the target column, preserve formulas and resize
the table exactly once.

### Existing workbook annotation

This caller adds result columns and updates cells while retaining the source workbook:

- `src/com_transperfect/dior_copyHelper_annotateCopydeck_workflow.ts:54` to `:209`

Status: not ready. It needs absent-cell creation, column width updates, styled cell creation and
range expansion.

Representative fixture: a copydeck whose verdict columns do not yet exist, with formulas, hidden
rows and existing styles. The output must retain all original cells and add only the requested
columns.

### Formula inspection and report formulas

These callers inspect or create formulas and number formats:

- `src/com_transperfect/globalIp/recordals_quote_examples_utils.ts:72` and `:775`
- `src/trans_pedCalc_tasks.ts:838` to `:889`
- `src/com_transperfect/umt/basicSavings_utils.ts:794` to `:967`

Status: formula reading and replacing an existing formula are ready. Workbook creation, new
formula cells and number-format writing are not ready.

Representative fixture: mixed formulas with cached values, formula errors, percentage formats,
dates and strings beginning with `=`. Tests must distinguish formulas from literal strings and
remove stale caches after formula edits.

### Report and export workbook creation

These callers create workbooks, append sheets, populate rows and style reports:

- `src/pptProduction_report_workflows.ts:179` to `:251`
- `src/glinda_usage_report_job.ts:67` to `:73`
- `src/finalEye_review_report_workflows.ts:303` to `:380`
- `src/finalEye_pdf_compileResults_workflows.ts:64` to `:130`
- `src/content_presentation_diff_utils.ts:293` to `:391`
- `src/pptProduction_utils.ts:191` to `:335` and `:459` to `:461`
- `src/trans_pedCalc_tasks.ts:838` to `:902`
- `src/com_transperfect/tmgr/workflows.ts:315` to `:320`
- `src/com_transperfect/adobeFanout/adobeFanout_tasks.ts:897` to `:993` and `:1377` to `:1434`
- `src/com_transperfect/fuzzyUplift_workflow.ts:812` to `:884`
- `src/com_transperfect/dior_exportExcel_workflow.ts:49` to `:502`
- `src/com_transperfect/globalIp/recordals_workflows.ts:712` to `:743`
- `src/com_transperfect/tmOptimizer_workflows.ts:909` to `:1070`
- `src/com_transperfect/mediaHarmonization_utils.ts:4732` to `:4754`

Status: ready for the listed report builders through a typed workbook builder. It creates ordered
sheets, scalar and formula cells, styles, widths, heights, filters, visibility and protection, then
reopens through AnyDoc. Callers needing comments, images or charts remain separate gaps.

The shared builder must cover:

- ordered sheets and safe sheet names
- rows from arrays and records with a specified header order
- string, number, Boolean, blank and formula cells
- column widths and row heights
- number formats
- fonts, fills, borders, alignment and wrapping
- auto-filters
- hidden and very-hidden sheets
- worksheet protection
- valid OOXML output which AnyDoc can reopen

Representative fixtures should be generated from builder inputs, not checked-in opaque workbooks.
Golden assertions should inspect the resulting package and read it back through AnyDoc.

### Presentation-embedded workbook editing

- `src/content_presentation_tasks.ts:2262` to `:2285` opens an embedded XLSX, edits it and writes it
  back into a PPTX package.

Status: ready for addressed cell edits. AnyDoc exposes the embedded package as native evidence,
opens it as XLSX, applies the cell edit and replaces only that PPTX package part.

Representative fixture: a PPTX chart with an embedded workbook containing formulas and styles.
The test must prove both the workbook edit and preservation of every unrelated PPTX part.

### Workbook comments, images and tables

The audit found readers and preservers of these structures, but no broad direct `xlsx-js-style`
writer for worksheet images or comments. Tables are actively resized by the OOXML engine.

Status: comments and images still need write APIs because the target content contract promises all
Office operations through one engine. Table resize is required before replacing translation table
growth.

## Balanced AnyDoc test set

The suite should use these cases. Each case exists because a production caller needs it.

1. Read a multi-sheet matrix with blanks, Unicode, mixed types, formulas and hidden sheets.
2. Read a used range which starts away from A1 and contains merged cells.
3. Edit existing string, number, Boolean, formula and styled blank cells.
4. Add a missing cell to an existing row and to a new row.
5. Apply several cell edits in one ordered operation and reject stale or wrong-workbook locators.
6. Grow a structured table while copying the template row's styles, formulas and validations.
7. Add report sheets, rows, filters, widths, formats and styles to a new workbook.
8. Preserve comments, drawings, charts, pivots, external links, macros and unknown parts during edits.
9. Edit a workbook nested inside a PPTX without changing unrelated presentation parts.
10. Reopen every output through AnyDoc and validate its OOXML package.

All 10 cases required by current production callers are covered. Excel comment, worksheet image
and chart creation are not current Glinda operations; they remain explicit future capabilities,
not blockers disguised as migration work.

## Readiness gate

Spreadsheet migration is ready when:

- the 10 cases above pass in Rust and through the Node binding
- every production caller maps to at least one passing case
- AnyDoc declares unsupported operations honestly until their tests pass
- the old and new readers produce the same dense rows for representative source workbooks
- the old and new writers produce structurally equivalent workbooks for report builders
- package-preserving edits change only the addressed worksheet or nested workbook parts

Until then, read-only callers can be adapted first, but removing the old spreadsheet libraries as
a whole would be premature.
