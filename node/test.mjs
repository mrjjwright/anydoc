// Smoke test: the bindings load and every entry point round-trips a fixture.
import assert from 'node:assert/strict'
import { execFile } from 'node:child_process'
import { readFileSync } from 'node:fs'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { test } from 'node:test'
import { promisify } from 'node:util'
import * as binding from './index.js'

import {
  applyEdits,
  docxCreate,
  docxCreatePositionedDump,
  docxNoop,
  formatFromBytes,
  formatFromExtension,
  formatFromPath,
  toDocument,
  toDocumentWithSource,
  toMarkdown,
  toMarkdownBytes,
  pptxNoop,
  pptxCompare,
  pptxProductionMetrics,
  pptxReplaceText,
  pptxDeleteShape,
  pptxSetShapeGeometry,
  xlsxClear,
  xlsxBuild,
  xlsxNoop,
  xlsxSetBoolean,
  xlsxSetFormula,
  xlsxSetNumber,
  xlsxSetRichText,
  xlsxSetString,
  xlsxSetStringAt,
  xlsxAddSheet,
  xlsxRenameSheet,
  xlsxSetSheetVisibility,
  xlsxSetColumnWidth,
  xlsxStyleCellAt,
  xlsxSetSheetImages,
  xlsxPackageEvidence,
  xlsxComparePackages,
  xlsxInspectWorkbookConstraints,
} from './index.js'

test('DOCX creation exposes paragraphs, headings, and styled tables', () => {
  const bytes = docxCreate([
    { kind: 'heading', level: 1, text: 'Title' },
    { kind: 'paragraph', text: 'Body' },
    { kind: 'styledTable', rows: [['Source', 'Target'], ['Hello', 'Bonjour']], widths: [2400, 2400], headerFill: 'D9EAF7' },
  ])
  const parsed = toDocumentWithSource(bytes, 'docx')
  assert.equal(parsed.document.blocks.length, 3)
})

test('positioned DOCX creation retains the dump page and text contract', () => {
  const bytes = docxCreatePositionedDump("=== PAGE 1 === 612x792\n--- BLOCKS ---\n[BLOCK] rect=[10,20,200,50]\n[LINE] rect=[10,20,200,40]\n[TEXT] [10,20,80,40] size=12 color=#C00000 font='Arial Bold' flags=16 | 'Hello & world'")
  const parsed = toDocumentWithSource(bytes, 'docx')
  assert.equal(parsed.document.blocks.length, 1)
  assert.equal(parsed.nodes.some((node) => node.text === 'Hello & world'), true)
})

test('DOCX report layout features cross the Node boundary', () => {
  const bytes = docxCreate([{ kind: 'paragraph', text: 'No images' }])
  const header = binding.docxNormalizeFragmentedHeader(bytes)
  assert.equal(header.changed, false)
  assert.equal(header.imageCount, 0)
  const pages = binding.docxSplitImagesIntoPages(header.bytes)
  assert.equal(pages.changed, false)
  assert.equal(pages.imageCount, 0)
  const fitted = binding.docxFitImages(pages.bytes, 3_291_840)
  assert.equal(fitted.fitted, 0)
  assert.equal(toDocumentWithSource(fitted.bytes, 'docx').document.blocks.length, 1)
  for (const call of [
    () => binding.docxNormalizeFragmentedHeader(Buffer.from('bad')),
    () => binding.docxSplitImagesIntoPages(Buffer.from('bad')),
    () => binding.docxFitImages(Buffer.from('bad'), 3_291_840),
  ]) assert.throws(call)
})

test('worksheet images and exact package evidence are exposed through Node', () => {
  const input = xlsxBuild({ sheets: [{ name: 'Glossary', rows: [] }] })
  const parsed = toDocumentWithSource(input, 'xlsx')
  const sheet = parsed.nodes.find((node) => node.locator.kind === 'sheet')
  const written = xlsxSetSheetImages(input, sheet.locator, [{
    rowIndex: 0,
    columnIndex: 2,
    bytes: Buffer.from('png-payload'),
    extension: 'png',
  }])
  const evidence = xlsxPackageEvidence(written.bytes)
  assert.deepEqual(evidence.drawings, ['xl/drawings/drawing1.xml'])
  assert.ok(evidence.parts.includes('xl/media/image1.png'))
  const comparison = xlsxComparePackages(input, written.bytes, [
    'xl/worksheets/',
    'xl/drawings/',
    'xl/media/',
    '[Content_Types].xml',
  ])
  assert.equal(comparison.passed, true)
  assert.ok(comparison.comparedPartCount > 0)
})

test('xlsx inspect reports sheetName, protection, validations and hiddenState', () => {
  const bytes = xlsxBuild({
    sheets: [{
      name: 'Locked',
      protected: true,
      visibility: 'veryHidden',
      rows: [],
      validations: [{ sqref: 'A1', formula: '"Yes,No"' }],
    }],
  })
  const constraints = xlsxInspectWorkbookConstraints(bytes)
  assert.equal(constraints.sheets[0].sheetName, 'Locked')
  assert.equal(constraints.sheets[0].protected, true)
  assert.ok(constraints.sheets[0].dataValidationCount >= 1)
  assert.equal(constraints.sheets[0].hiddenState, 'veryHidden')
})

const fixture = (name) => fileURLToPath(new URL(`../tests/fixtures/${name}`, import.meta.url))

const storedZip = (entries) => {
  const crc = (bytes) => {
    let value = 0xffffffff
    for (const byte of bytes) {
      value ^= byte
      for (let bit = 0; bit < 8; bit++) value = (value >>> 1) ^ (0xedb88320 & -(value & 1))
    }
    return (value ^ 0xffffffff) >>> 0
  }
  const files = []
  const central = []
  let offset = 0
  for (const [name, value] of entries) {
    const nameBytes = Buffer.from(name)
    const bytes = Buffer.from(value)
    const checksum = crc(bytes)
    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt16LE(20, 4)
    local.writeUInt32LE(checksum, 14); local.writeUInt32LE(bytes.length, 18); local.writeUInt32LE(bytes.length, 22)
    local.writeUInt16LE(nameBytes.length, 26)
    files.push(local, nameBytes, bytes)
    const record = Buffer.alloc(46)
    record.writeUInt32LE(0x02014b50, 0); record.writeUInt16LE(20, 4); record.writeUInt16LE(20, 6)
    record.writeUInt32LE(checksum, 16); record.writeUInt32LE(bytes.length, 20); record.writeUInt32LE(bytes.length, 24)
    record.writeUInt16LE(nameBytes.length, 28); record.writeUInt32LE(offset, 42)
    central.push(record, nameBytes)
    offset += local.length + nameBytes.length + bytes.length
  }
  const directory = Buffer.concat(central)
  const end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(entries.length, 8); end.writeUInt16LE(entries.length, 10)
  end.writeUInt32LE(directory.length, 12); end.writeUInt32LE(offset, 16)
  return Buffer.concat([...files, directory, end])
}

const pptxWithImage = () => storedZip([
  ['ppt/presentation.xml', '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="407" r:id="rId1"/></p:sldIdLst></p:presentation>'],
  ['ppt/_rels/presentation.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>'],
  ['ppt/slides/slide1.xml', '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id="13" name="Image"/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/></p:blipFill></p:pic></p:spTree></p:cSld></p:sld>'],
  ['ppt/slides/_rels/slide1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>'],
  ['ppt/media/image1.png', Buffer.from('image-payload')],
])

const OUTLINE = fixture('docx/handmade-outline.docx')
const RICH = fixture('docx/handmade-rich.docx')
const CSV = fixture('csv/sheet.csv')
const ENCRYPTED = fixture('malformed/encrypted--errors.odt')
const PPTX = fixture('pptx/handmade-order.pptx')
const PPTX_GEOMETRY = fixture('pptx/pres.pptx')
const XLSX = fixture('xlsx/sheet.xlsx')

test('toMarkdown detects the format from the file content', async () => {
  const markdown = await toMarkdown(OUTLINE)
  assert.match(markdown, /^# /m)
})

test('toMarkdownBytes converts in memory', async () => {
  const markdown = await toMarkdownBytes(await readFile(RICH), 'docx')
  assert.match(markdown, /\| Quarter \| Widgets \|/)
})

test('toMarkdownBytes detects the format when none is named', async () => {
  const markdown = await toMarkdownBytes(await readFile(RICH))
  assert.match(markdown, /\| Quarter \| Widgets \|/)
  // CSV carries no signature, so it has to be named.
  await assert.rejects(toMarkdownBytes(await readFile(CSV)), /unrecognized file content/)
  assert.match(await toMarkdownBytes(await readFile(CSV), 'csv'), /\| --- \|/)
})

test('toDocument exposes the document model', async () => {
  const document = await toDocument(await readFile(OUTLINE), 'docx')
  const heading = document.blocks.find((block) => block.kind === 'heading')
  assert.ok(heading.level >= 1 && heading.level <= 6)
  assert.equal(typeof heading.content[0].text, 'string')
  assert.equal(heading.content[0].kind, 'text')
  assert.equal(typeof heading.content[0].style.bold, 'boolean')
})

test('toDocument carries embedded assets as buffers', async () => {
  const document = await toDocument(await readFile(RICH), 'docx')
  const image = document.assets.find((asset) => asset.mediaType === 'image/png')
  assert.ok(Buffer.isBuffer(image.data))
  assert.ok(image.data.length > 0)
  assert.equal(image.id, document.assets.indexOf(image))
})

test('typed PowerPoint metrics and comparison expose Glinda evidence', () => {
  const bytes = readFileSync('../tests/fixtures/pptx/pres.pptx')
  const metrics = pptxProductionMetrics(bytes, 'pres.pptx')
  assert.equal(metrics.fileName, 'pres.pptx')
  assert.ok(metrics.totalSlides > 0)
  assert.equal(metrics.slides.length, metrics.totalSlides)
  assert.equal(typeof metrics.slides[0].locator.opaque, 'string')

  const same = pptxCompare(bytes, bytes, 'a.pptx', 'a.pptx')
  assert.equal(same.changedSlides, 0)
  assert.equal(same.changeCount, 0)

  const source = toDocumentWithSource(bytes, 'pptx')
  const body = source.nodes.find((node) => node.locator.kind === 'textBody')
  assert.ok(body)
  const revised = pptxReplaceText(bytes, body.locator, ['Glinda comparison change']).bytes
  const changed = pptxCompare(bytes, revised, 'a.pptx', 'b.pptx')
  assert.ok(changed.changedSlides > 0)
  assert.ok(changed.slides.some((slide) => slide.changes.some((change) => change.kind === 'text')))
  assert.equal(typeof changed.slides[0].original.locator.opaque, 'string')
})

test('PowerPoint image occurrence links to the exact exposed asset', async () => {
  const bytes = pptxWithImage()
  const sourced = toDocumentWithSource(bytes, 'pptx')
  const image = sourced.nodes.find((node) => node.locator.kind === 'image')
  assert.equal(image.metadata.mediaPart, 'ppt/media/image1.png')
  const asset = (await toDocument(bytes, 'pptx')).assets.find(
    (value) => value.originPart === image.metadata.mediaPart
  )
  assert.ok(asset)
  assert.equal(Buffer.from(asset.data).toString(), 'image-payload')
})

test('native backing exposes locators, loss ledgers, and exact no-op writers', async () => {
  const docx = await readFile(RICH)
  const sourced = toDocumentWithSource(docx, 'docx')
  const paragraph = sourced.nodes.find((node) => node.locator.kind === 'paragraph')
  assert.equal(paragraph.locator.format, 'docx')
  assert.equal(typeof paragraph.locator.part, 'string')
  assert.equal(typeof paragraph.locator.opaque, 'string')
  assert.ok(paragraph.locator.opaque.length > 20)
  const metadata = sourced.nodes.find((node) => node.metadata)?.metadata
  assert.equal(metadata.schemaVersion, 1)
  assert.equal(typeof metadata.kind, 'string')
  assert.equal(typeof metadata, 'object')
  assert.ok(Array.isArray(sourced.losses))
  assert.deepEqual(Buffer.from(docxNoop(docx)), docx)

  const pptx = await readFile(PPTX)
  const noOp = pptxNoop(pptx)
  assert.deepEqual(Buffer.from(noOp.bytes), pptx)
  assert.ok(noOp.preservation.every((entry) => entry.byteIdentical))

  const sourcedPptx = toDocumentWithSource(pptx, 'pptx')
  const pptxMetadata = sourcedPptx.nodes.find((node) => node.metadata)?.metadata
  assert.equal(pptxMetadata.schemaVersion, 1)
  assert.ok(sourcedPptx.projections.length > 0)
  assert.ok(sourcedPptx.projections.every((projection) => projection.paragraph.opaque.length > 20))
  assert.ok(sourcedPptx.projections.every((projection) => ['direct', 'synthetic', 'composite'].includes(projection.origin.kind)))
  assert.ok(sourcedPptx.projections.some((projection) => projection.origin.source?.opaque))
  const shapeEvidence = sourcedPptx.nodes.find((node) => node.metadata?.kind === 'pptxShape')
  assert.ok(shapeEvidence)
  assert.equal(typeof shapeEvidence.metadata.shapeKind, 'string')
  const xlsxMetadata = toDocumentWithSource(await readFile(XLSX), 'xlsx').nodes.find(
    (node) => node.metadata?.kind === 'cell'
  )?.metadata
  assert.equal(xlsxMetadata.schemaVersion, 1)
  assert.equal(typeof xlsxMetadata.address, 'string')
})

test('opaque locators round-trip and batch edits reject stale structural addresses', async () => {
  const docx = await readFile(RICH)
  const sourced = toDocumentWithSource(docx, 'docx')
  const run = sourced.nodes.find((node) => node.locator.kind === 'run' && node.text)
  const paragraph = sourced.nodes.find((node) => node.locator.kind === 'paragraph')

  // Display fields are diagnostic only. Mutation resolves the complete opaque token.
  const alteredDisplay = { ...run.locator, part: 'not/the/source.xml', path: [999] }
  const edited = applyEdits(docx, [
    { operation: 'docxReplaceRunText', locator: alteredDisplay, text: run.text },
  ])
  assert.ok(edited.bytes.length > 0)

  assert.throws(
    () => applyEdits(docx, [
      { operation: 'docxDeleteParagraph', locator: paragraph.locator },
      { operation: 'docxReplaceRunText', locator: run.locator, text: run.text },
    ]),
    /stale locator risk: structural edit docxDeleteParagraph at index 0 must be final/
  )
})

test('PowerPoint exact geometry and shape deletion use opaque locators', async () => {
  const pptx = await readFile(PPTX_GEOMETRY)
  const sourced = toDocumentWithSource(pptx, 'pptx')
  const body = sourced.nodes.find((node) => node.locator.kind === 'textBody')
  assert.ok(body)
  const resized = pptxSetShapeGeometry(pptx, body.locator, 10, 20, 300, 400)
  assert.ok(resized.bytes.length > 0)
  const deleted = pptxDeleteShape(resized.bytes, body.locator)
  assert.ok(deleted.bytes.length > 0)
})

test('spreadsheet backing preserves native addresses and applies every supported cell edit', async () => {
  const input = await readFile(XLSX)
  const sourced = toDocumentWithSource(input, 'xlsx')
  const cell = (address) => sourced.nodes.find(
    (node) => node.locator.kind === 'cell' && node.locator.nativeId === address
  )
  const a1 = cell('A1')
  const b2 = cell('B2')
  const b3 = cell('B3')
  const b4 = cell('B4')
  assert.ok(a1 && b2 && b3 && b4)
  assert.equal(a1.locator.part, 'xl/worksheets/sheet1.xml')
  assert.equal(typeof a1.locator.opaque, 'string')

  assert.deepEqual(Buffer.from(xlsxNoop(input).bytes), input)

  const stringWrite = xlsxSetString(input, a1.locator, '  Glinda 世界  ')
  const stringCell = toDocumentWithSource(stringWrite.bytes, 'xlsx').nodes.find(
    (node) => node.locator.kind === 'cell' && node.locator.nativeId === 'A1'
  )
  assert.equal(stringCell.metadata.rawValue, '  Glinda 世界  ')
  assert.equal(stringCell.metadata.styleIndex, a1.metadata.styleIndex)
  assert.ok(stringWrite.preservation.some((entry) => !entry.byteIdentical))
  assert.ok(stringWrite.preservation.filter((entry) => !entry.byteIdentical).every(
    (entry) => entry.part === 'xl/worksheets/sheet1.xml'
  ))

  const numberWrite = xlsxSetNumber(input, b2.locator, 12.5)
  const numberCell = toDocumentWithSource(numberWrite.bytes, 'xlsx').nodes.find(
    (node) => node.locator.kind === 'cell' && node.locator.nativeId === 'B2'
  )
  assert.equal(numberCell.metadata.rawValue, '12.5')
  assert.equal(numberCell.metadata.styleIndex, b2.metadata.styleIndex)

  const booleanWrite = xlsxSetBoolean(input, b3.locator, true)
  const booleanCell = toDocumentWithSource(booleanWrite.bytes, 'xlsx').nodes.find(
    (node) => node.locator.kind === 'cell' && node.locator.nativeId === 'B3'
  )
  assert.equal(booleanCell.metadata.valueType, 'boolean')
  assert.equal(booleanCell.metadata.rawValue, 'true')

  const richTextWrite = xlsxSetRichText(input, a1.locator, [
    { text: '[g1]', fontColor: 'FFFF0000' },
    { text: 'King’s Sarcoidosis Questionnaire' },
    { text: '[/g1]', fontColor: 'FFFF0000' },
  ])
  const richTextCell = toDocumentWithSource(richTextWrite.bytes, 'xlsx').nodes.find(
    (node) => node.locator.kind === 'cell' && node.locator.nativeId === 'A1'
  )
  assert.equal(richTextCell.metadata.rawValue, '[g1]King’s Sarcoidosis Questionnaire[/g1]')

  const formulaWrite = xlsxSetFormula(input, b4.locator, 'SUM(B2:B3)')
  const formulaCell = toDocumentWithSource(formulaWrite.bytes, 'xlsx').nodes.find(
    (node) => node.locator.kind === 'cell' && node.locator.nativeId === 'B4'
  )
  assert.equal(formulaCell.metadata.formula, 'SUM(B2:B3)')
  assert.equal(formulaCell.metadata.cachedValue, undefined)

  const cleared = xlsxClear(input, b2.locator)
  const clearedCell = toDocumentWithSource(cleared.bytes, 'xlsx').nodes.find(
    (node) => node.locator.kind === 'cell' && node.locator.nativeId === 'B2'
  )
  assert.equal(clearedCell.metadata.styleIndex, b2.metadata.styleIndex)
})

test('spreadsheet batch edits apply in order through opaque locators', async () => {
  const input = await readFile(XLSX)
  const sourced = toDocumentWithSource(input, 'xlsx')
  const cells = new Map(
    sourced.nodes
      .filter((node) => node.locator.kind === 'cell' && node.locator.part === 'xl/worksheets/sheet1.xml')
      .map((node) => [node.locator.nativeId, node])
  )
  const output = applyEdits(input, [
    { operation: 'xlsxSetString', locator: cells.get('A1').locator, text: 'Kind updated' },
    { operation: 'xlsxSetNumber', locator: cells.get('B2').locator, number: 0.25 },
    { operation: 'xlsxSetBoolean', locator: cells.get('B3').locator, boolean: false },
    { operation: 'xlsxSetFormula', locator: cells.get('B4').locator, text: 'B2*100' },
  ])
  const reopened = toDocumentWithSource(output.bytes, 'xlsx')
  const metadata = (address) => reopened.nodes.find(
    (node) => node.locator.kind === 'cell'
      && node.locator.part === 'xl/worksheets/sheet1.xml'
      && node.locator.nativeId === address
  ).metadata
  assert.equal(metadata('A1').rawValue, 'Kind updated')
  assert.equal(metadata('B2').rawValue, '0.25')
  assert.equal(metadata('B3').rawValue, 'false')
  assert.equal(metadata('B4').formula, 'B2*100')
})

test('spreadsheet backing creates an absent cell through its sheet locator', async () => {
  const input = await readFile(XLSX)
  const sourced = toDocumentWithSource(input, 'xlsx')
  const sheet = sourced.nodes.find(
    (node) => node.locator.kind === 'sheet' && node.locator.part === 'xl/worksheets/sheet1.xml'
  )
  assert.ok(sheet)
  const output = xlsxSetStringAt(input, sheet.locator, 'Z40', 'created')
  const reopened = toDocumentWithSource(output.bytes, 'xlsx')
  const created = reopened.nodes.find(
    (node) => node.locator.kind === 'cell'
      && node.locator.part === 'xl/worksheets/sheet1.xml'
      && node.locator.nativeId === 'Z40'
  )
  assert.equal(created.metadata.rawValue, 'created')
  assert.ok(output.preservation.filter((entry) => !entry.byteIdentical).every(
    (entry) => entry.part === 'xl/worksheets/sheet1.xml'
  ))
})

test('spreadsheet report builder creates styled sheets through the Node contract', () => {
  const output = xlsxBuild({
    styles: [{ bold: true, fontColor: 'FFFFFFFF', fillColor: 'FF23346E', wrapText: true }],
    sheets: [
      {
        name: 'Report',
        rows: [
          { cells: [{ text: 'Name', styleIndex: 0 }, { text: 'Value', styleIndex: 0 }] },
          { cells: [{ text: 'Glinda 世界' }, { formula: 'SUM(1,2)' }] },
        ],
        columnWidths: [28, 14],
        autoFilter: 'A1:B2',
        protected: true,
        frozenRows: 1,
        validations: [{ sqref: 'B2', formula: '"yes,no"' }],
      },
      {
        name: 'Evidence',
        visibility: 'veryHidden',
        rows: [{ cells: [{ boolean: true }] }],
      },
    ],
  })
  const reopened = toDocumentWithSource(output, 'xlsx')
  const report = reopened.nodes.find(
    (node) => node.metadata?.kind === 'sheet' && node.metadata.name === 'Report'
  )
  assert.equal(report.metadata.protected, true)
  assert.equal(report.metadata.dataValidationCount, 1)
  assert.ok(reopened.nodes.some(
    (node) => node.metadata?.kind === 'sheet'
      && node.metadata.name === 'Evidence'
      && node.metadata.visibility === 'veryHidden'
  ))
  assert.ok(reopened.nodes.some(
    (node) => node.metadata?.kind === 'cell'
      && node.metadata.address === 'A2'
      && node.metadata.rawValue === 'Glinda 世界'
  ))
  assert.ok(reopened.nodes.some(
    (node) => node.metadata?.kind === 'cell'
      && node.metadata.address === 'B2'
      && node.metadata.formula === 'SUM(1,2)'
  ))
})

test('spreadsheet sheet visibility hides and very-hides a named sheet', () => {
  const bytes = xlsxBuild({
    sheets: [
      { name: 'Visible', rows: [{ cells: [{ text: 'keep' }] }] },
      { name: 'Other', rows: [] },
    ],
  })
  const parsed = toDocumentWithSource(bytes, 'xlsx')
  const sheet = parsed.nodes.find(
    (node) => node.metadata?.kind === 'sheet' && node.metadata.name === 'Visible'
  )
  const hidden = xlsxSetSheetVisibility(bytes, sheet.locator, 'hidden')
  const hiddenDoc = toDocumentWithSource(hidden.bytes, 'xlsx')
  assert.ok(hiddenDoc.nodes.some(
    (node) => node.metadata?.kind === 'sheet'
      && node.metadata.name === 'Visible'
      && node.metadata.visibility === 'hidden'
  ))
  const veryHidden = xlsxSetSheetVisibility(hidden.bytes, sheet.locator, 'veryHidden')
  const veryHiddenDoc = toDocumentWithSource(veryHidden.bytes, 'xlsx')
  assert.ok(veryHiddenDoc.nodes.some(
    (node) => node.metadata?.kind === 'sheet'
      && node.metadata.name === 'Visible'
      && node.metadata.visibility === 'veryHidden'
  ))
  assert.equal(
    hidden.preservation.filter((entry) => !entry.byteIdentical).map((entry) => entry.part).join(),
    'xl/workbook.xml'
  )
})

test('spreadsheet existing-workbook layout operations use reader locators', async () => {
  const input = await readFile(XLSX)
  let sourced = toDocumentWithSource(input, 'xlsx')
  const workbook = sourced.nodes.find((node) => node.locator.kind === 'workbook')
  const added = xlsxAddSheet(input, workbook.locator, 'Added Results')
  sourced = toDocumentWithSource(added.bytes, 'xlsx')
  const addedSheet = sourced.nodes.find(
    (node) => node.metadata?.kind === 'sheet' && node.metadata.name === 'Added Results'
  )
  const renamed = xlsxRenameSheet(added.bytes, addedSheet.locator, 'Renamed Results')
  sourced = toDocumentWithSource(renamed.bytes, 'xlsx')
  const firstSheet = sourced.nodes.find(
    (node) => node.locator.kind === 'sheet' && node.locator.part === 'xl/worksheets/sheet1.xml'
  )
  const styled = xlsxStyleCellAt(renamed.bytes, firstSheet.locator, 'A1', 'FFFFCC00', true)
  const widened = xlsxSetColumnWidth(styled.bytes, firstSheet.locator, 1, 42)
  const reopened = toDocumentWithSource(widened.bytes, 'xlsx')
  assert.ok(reopened.nodes.some(
    (node) => node.metadata?.kind === 'sheet' && node.metadata.name === 'Renamed Results'
  ))
  const a1 = reopened.nodes.find(
    (node) => node.locator.kind === 'cell'
      && node.locator.part === 'xl/worksheets/sheet1.xml'
      && node.locator.nativeId === 'A1'
  )
  assert.equal(a1.metadata.rawValue, 'Kind')
  assert.match(a1.metadata.style.fill, /FFFFCC00/)
  assert.equal(a1.metadata.style.wrapText, true)
})

test('blank PowerPoint creation returns a package', () => {
  const bytes = binding.pptxCreateBlank()
  assert.ok(bytes.length > 100)
})

test('remaining Glinda callers: tables, hide, compare, extract, unicode write', () => {
  const tables = toDocumentWithSource(readFileSync(new URL('../tests/fixtures/docx/handmade-tables.docx', import.meta.url)), 'docx')
  assert.ok(tables.document.blocks.some((block) => block.kind === 'table'))
  const pptx = readFileSync(new URL('../tests/fixtures/pptx/pres.pptx', import.meta.url))
  const same = pptxCompare(pptx, pptx, 'a.pptx', 'a.pptx')
  assert.equal(same.changedSlides, 0)
  const metrics = pptxProductionMetrics(pptx, 'pres.pptx')
  assert.ok(metrics.totalSlides > 0)
  const parsed = toDocumentWithSource(pptx, 'pptx')
  const shape = parsed.nodes.find((node) => node.locator.kind === 'shape')
  const hidden = applyEdits(pptx, [{ operation: 'pptxSetShapeHidden', locator: shape.locator, hidden: true }])
  assert.ok(hidden.bytes.length > 0)
  const built = xlsxBuild({ sheets: [{ name: 'Data', rows: [{ cells: [{ text: 'A' }] }] }] })
  const sheet = toDocumentWithSource(built, 'xlsx').nodes.find((node) => node.locator.kind === 'sheet')
  const written = xlsxSetStringAt(built, sheet.locator, 'A2', '글린다')
  const reopened = toDocumentWithSource(written.bytes, 'xlsx')
  assert.ok(reopened.nodes.some((node) => String(node.metadata?.displayedValue ?? '').includes('글린다')))
})

test('format detection reads content, extension, and path', async () => {
  assert.equal(formatFromBytes(await readFile(RICH)), 'docx')
  // CSV carries no signature: only the extension names it.
  assert.equal(formatFromBytes(await readFile(CSV)), null)
  assert.equal(formatFromExtension('.pptm'), 'pptx')
  assert.equal(formatFromExtension('xls'), 'xlsx')
  assert.equal(formatFromPath('/tmp/report.odt'), 'odt')
  assert.equal(formatFromPath('/tmp/report.unknown'), null)
})

test('image-only deck creation exposes ordered full-slide images', () => {
  const deck = binding.pptxCreateImageDeck(
    [Buffer.from([137, 80, 78, 71, 1]), Buffer.from([137, 80, 78, 71, 2])],
    12192000,
    6858000,
  )
  const reopened = toDocumentWithSource(deck, 'pptx')
  assert.equal(reopened.document.blocks.length, 2)
  assert.equal(reopened.document.assets.length, 2)
})

// `code` is what callers branch on, so every kind of failure is pinned here.
test('conversion errors reject with a coded Error', async () => {
  const rejects = (promise, code, message) =>
    assert.rejects(promise, (error) => {
      assert.equal(error.code, code)
      assert.match(error.message, message)
      return true
    })

  await rejects(toMarkdownBytes(Buffer.from('not a document'), 'docx'), 'malformed', /malformed/)
  await rejects(toMarkdownBytes(await readFile(CSV)), 'unsupported', /unrecognized file content/)
  await rejects(toMarkdownBytes(await readFile(ENCRYPTED), 'odt'), 'encrypted', /encrypted/)
  await rejects(toDocument(await readFile(ENCRYPTED), 'odt'), 'encrypted', /encrypted/)
  await rejects(toMarkdown(fixture('docx/no-such-file.docx')), 'io', /io error/)
})

const CLI = fileURLToPath(new URL('./cli.js', import.meta.url))

// execFile rejects on a non-zero exit; the error carries code/stdout/stderr.
const runCli = (args, options) =>
  promisify(execFile)(process.execPath, [CLI, ...args], options).catch((error) => error)

test('cli converts a file to stdout', async () => {
  const { code, stdout, stderr } = await runCli([OUTLINE])
  assert.equal(code, undefined)
  assert.match(stdout, /^# /m)
  assert.equal(stderr, '')
})

test('cli writes to --output instead of stdout', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'anydoc-cli-'))
  try {
    const out = join(dir, 'outline.md')
    const { code, stdout } = await runCli([OUTLINE, '-o', out])
    assert.equal(code, undefined)
    assert.equal(stdout, '')
    assert.match(await readFile(out, 'utf8'), /^# /m)
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('cli reads stdin with an explicit format', async () => {
  const child = promisify(execFile)(process.execPath, [CLI, '-', '--format', 'csv'])
  child.child.stdin.end(await readFile(CSV))
  const { stdout } = await child
  assert.match(stdout, /\| --- \|/)
})

test('cli exits 1 when the document cannot be converted', async () => {
  const { code, stderr } = await runCli(['no-such-file.docx'])
  assert.equal(code, 1)
  assert.match(stderr, /^anydoc: /)
})

test('cli exits 2 on usage errors', async () => {
  for (const args of [[], ['--frmat', 'csv', CSV], ['--format', 'nope', CSV], [OUTLINE, RICH]]) {
    const { code, stderr } = await runCli(args)
    assert.equal(code, 2)
    assert.match(stderr, /^anydoc: /)
  }
})

test('cli help and version go to stdout and exit 0', async () => {
  const help = await runCli(['--help'])
  assert.equal(help.code, undefined)
  assert.match(help.stdout, /Exit codes:/)
  const version = await runCli(['--version'])
  assert.match(version.stdout.trim(), /^\d+\.\d+\.\d+/)
})
