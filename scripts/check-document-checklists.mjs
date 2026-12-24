/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { isDeepStrictEqual } from 'node:util';
import { basename, join, resolve } from 'node:path';
import { after, test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';
const { RunningTree } = await installed('tree/dist/startup.js');
const { createDocxDocumentSession } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readUnicodeMath } = await installed('growth.document.docx/dist/engine/docxRuntime/wordUnicodeMath.js');
const { createXlsxDocumentSession } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { inspectXlsxFormula, serializeXlsxFormula } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaLanguage.js');
const { parseXlsxNumberFormat, serializeXlsxNumberFormat } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/numberFormat.js');
const { cycleXlsxFormulaReference, xlsxFormulaPointSpan } = await installed('xlsx-shared/dist/formula-entry.js');
const { sheetAxes, sheetColumnPixels, sheetSplitPanes } = await installed('document/dist/sheet-layout.js');
const { sheetTextFont, sheetTextLayout } = await installed('xlsx-shared/dist/text-layout.js');
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { createPptxDocumentSession } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { createPdf2DocumentSession } = await installed('growth.document.pdf/dist/engine/pdfRuntime/editing/pdfDocumentSession.js');
const { extractPdfDocumentStructure } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentStructure.js');
const { readPdfDocumentContentStreamAst } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentAst.js');
const { parsePdfXfdfFields } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfXfdf.js');
const { parsePdfXfdfAnnotations } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfXfdfAnnotations.js');
const { createPdfPreviewDocumentSourceFromModel } = await installed('growth.document.pdf/dist/engine/pdfRuntime/pdfEngine.js');
const { parsePdfTrueTypeFont } = await installed('growth.document.pdf/dist/engine/pdfRuntime/font/pdfTruetype.js');
const { pdfFontResourceId } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfResourceIds.js');
const { comparePdfText, tokenizePdfComparison } = await installed('growth.document.pdf/dist/compare.js');
const { extractPdfPagePresentation } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfPresentationStructure.js');
const { collectPdfAttachmentContexts } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfAttachmentStructure.js');
const { createPdfIncrementalUpdate } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfDocumentModel.js');
const { inspectPdfSignatures } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfSignatureInspection.js');
const { pdfSignatureScheme } = await installed('growth.document.pdf/dist/engine/pdfRuntime/document/pdfSignatureCms.js');
const { maxPdfObjectNumber, pdfDict, pdfName, pdfRef, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { resolvePdfArray } = await installed('growth.document.pdf/dist/engine/pdfRuntime/editing/pdfSessionMutationValues.js');
import { buildXlsxStandardExampleWorkbook, standardFormulaRows, xlsxCoordinateExamples } from './xlsx-standard-example-workbook.mjs';
import { engineeringRows, xlsxEngineeringSheets } from './xlsx-engineering-cases.mjs';
import { probabilityRows, xlsxProbabilitySheets } from './xlsx-probability-cases.mjs';
import { financeRows, xlsxFinanceSheets } from './xlsx-finance-cases.mjs';
import { securityRows, xlsxSecuritiesSheets } from './xlsx-securities-cases.mjs';
import { databaseRows, xlsxDatabaseSheets } from './xlsx-database-cases.mjs';
import { lookupRows, xlsxLookupSheets } from './xlsx-lookup-cases.mjs';

const source = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
if (output) mkdirSync(output, { recursive: true });
const area = mkdtempSync(join(tmpdir(), 'mokrew-checklist-'));
const work = join(area, 'copies');
mkdirSync(work);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'default');
const runtime = new RunningTree(join(area, 'state'));
const workspace = await runtime.dispatch('workspace.add', { path: work });
after(async () => {
  await runtime.close();
  rmSync(area, { force: true, recursive: true });
});
const engine = {
  docx: createDocxDocumentSession, xlsx: createXlsxDocumentSession, pptx: createPptxDocumentSession, pdf: createPdf2DocumentSession,
};
function fixture(format, index) {
  const folder = join(source, '__echoink_document_fixtures__', format);
  const prefix = format + '-' + String(index).padStart(2, '0') + '-';
  const name = readdirSync(folder).find(name => name.startsWith(prefix) && name.endsWith('.' + format));
  assert.ok(name, 'Missing sample ' + prefix);
  return join(folder, name);
}
function open(format, sample) {
  const path = typeof sample === 'number' ? fixture(format, sample) : join(source, sample);
  return engine[format](basename(path), readFileSync(path));
}
const readers = new Map();
async function reader(format, index, edit = false, contents) {
  const path = fixture(format, index);
  if (!readers.has(path)) {
    const copy = join(work, basename(path));
    writeFileSync(copy, contents ?? readFileSync(path));
    readers.set(path, (await runtime.dispatch('document.open', { workspace: workspace.id, path: copy })).id);
  }
  const id = readers.get(path);
  if (edit) await runtime.dispatch('document.mode', { id, edit: true });
  return async (args = {}) => (await runtime.dispatch('document.preview', { id, ...args })).content;
}
const word = sample => open('docx', sample).preview({ resourceUrlBuilder: String }).word;
const slides = sample => open('pptx', sample).ast().presentation;
const sheet = (sample, index = 0) => open('xlsx', sample).ast().preview.workbook.sheets[index];
const firstSheetModel = sample => [...open('xlsx', sample).ast().worksheets.values()][0];
const cell = (sheet, address) => sheet.rows.flatMap(row => row.cells).find(cell => cell.ref === address);
const pdf = sample => open('pdf', sample).ast().model;
const pdfStructure = session => extractPdfDocumentStructure(session.ast().model);
const distantCell = 'SPARSE END / XFD1048576';
const specialWord = file => '__echoink_docx_e2e__/' + file;

function packagePart(bytes, part) {
  const data = unzipSync(bytes)[part];
  assert.ok(data, 'Missing package part ' + part);
  return Buffer.from(data).toString();
}
function writeResult(name, bytes) {
  if (output) writeFileSync(join(output, name), bytes);
}
function nativeChange(format, sample, command, verify, prepare) {
  const path = typeof sample === 'number' ? fixture(format, sample) : join(source, sample);
  const input = readFileSync(path);
  let base = input;
  if (prepare) {
    const copy = engine[format](basename(path),input);
    try {
      prepare(copy);
      base = copy.serialize();
    } finally { copy.close(); }
  }
  const session = engine[format](basename(path), base);
  let bytes, cold;
  try {
    const getCommand = typeof command === 'function' ? command(session) : command;
    const before = session.ast(), start = session.state();
    const result = session.apply(getCommand);
    assert.notStrictEqual(session.ast(), before, 'An edit must publish a changed AST');
    const edited = session.state();
    assert.ok(edited.revision > start.revision && edited.dirty && edited.canUndo);
    assert.ok(result.changedNodeIds?.length || result.changeSet?.changedNodeIds?.length || session.ast().meta?.dirtyState === 'dirty');
    verify(session, base, false);
    assert.ok(session.undo());
    assert.equal(session.state().dirty, false);
    assert.equal(session.state().canUndo, start.canUndo);
    assert.ok(session.state().canRedo);
    assert.ok(session.redo());
    assert.equal(session.state().canRedo, edited.canRedo);
    assert.ok(session.state().dirty);
    bytes = session.serialize();
    cold = engine[format](basename(path), bytes);
    verify(cold, bytes, true);
  } finally {
    cold?.close();
    session.close();
  }
  assert.deepEqual(readFileSync(path), input, 'Fixture originals must be preserved');
  return bytes;
}

function pdfDrawingStream(session, source) {
  const ref = typeof source === 'string' ? {
    kind: 'ref', objectNumber: Number(source.split(':')[0]), generationNumber: Number(source.split(':')[1]),
  } : source;
  const model = session.ast().model;
  return readPdfDocumentContentStreamAst(model, model.resolve(ref), { ref });
}

test('DOCX-P084 body blocks preserve interleaving of intro, table, and closing text', () => {
  const blocks = word(3).blocks;
  assert.deepEqual(blocks.map(block => block.type), ['paragraph', 'paragraph', 'table', 'paragraph']);
  assert.equal(blocks[0].text, '跨页巡检记录');
});
test('DOCX-P142 reads all four native grid columns in points', () => {
  assert.deepEqual(word(3).blocks.find(block => block.type === 'table').columnWidths, [122.4, 122.4, 122.4, 122.4]);
});
test('DOCX-P144 reads the explicit gridSpan for the horizontal merge', () => {
  const table = word(3).blocks.find(block => block.type === 'table');
  assert.deepEqual(table.rows.flatMap(row => row.cells.filter(cell => cell.colSpan > 1).map(cell => cell.colSpan)), [2]);
});
test('DOCX-P145 reads a vertical merge start and its continuation', () => {
  const table = word(3).blocks.find(block => block.type === 'table');
  assert.deepEqual(table.rows.slice(2, 4).map(row => row.cells[1].verticalMerge), ['restart', 'continue']);
});
test('DOCX-V518 toggles and recompiles native repeating row properties while preserving the 119 logical rows', () => {
  const firstTable = session => session.ast().word.blocks.find(block => block.type === 'table');
  const command = (session, repeatHeader) => {
    const table = firstTable(session);
    return { kind: 'word.setTableRowProperties', tableId: table.id, rowId: table.rows[0].id, properties: { repeatHeader } };
  };
  const within = (session, repeatHeader) => {
    const table = firstTable(session);
    assert.equal(table.rows.length, 119);
    assert.equal(table.rows[0].repeatHeader, repeatHeader);
    assert.equal(table.rows[2].cells[1].verticalMerge, 'restart');
    assert.equal(table.rows[3].cells[1].verticalMerge, 'continue');
    assert.deepEqual(table.columnWidths, [122.4, 122.4, 122.4, 122.4]);
  };
  const off = nativeChange('docx', 3, session => command(session, false), session => within(session, false));
  const session = engine.docx(basename(fixture('docx', 3)), off);
  assert.equal(session.apply(command(session, true)).changed, true);
  const on = session.save();
  assert.match(packagePart(on, 'word/document.xml'), /<w:tblHeader(?:\s[^>]*)?\/>/u);
  within(engine.docx(basename(fixture('docx', 3)), on), true);
  writeResult('docx-03-native-headers-off.docx', off);
  writeResult('docx-03-native-headers-on.docx', on);
});
test('DOCX-P155 retains next-page and odd-page section boundaries', () => {
  const { sections, blocks } = word(2);
  assert.deepEqual(sections.map(section => section.pageLayout.sectionStart), ['nextPage', 'nextPage', 'oddPage']);
  assert.equal(sections[2].endBlockIndex, blocks.length);
  assert.equal(sections[1].startBlockIndex, sections[0].endBlockIndex);
  assert.equal(sections[2].startBlockIndex, sections[1].endBlockIndex);
});
test('DOCX-P156 DOCX-P157 DOCX-P158 parses paper size, orientation and each native margin', () => {
  const data = word(9).sections.map(({ pageLayout: layout }) => [layout.width, layout.height, layout.orientation, layout.margins]);
  assert.deepEqual(data, [
    [612, 792, 'portrait', { top: 54, right: 72, bottom: 62, left: 47 }],
    [792, 612, 'landscape', { top: 40, right: 46, bottom: 52, left: 58 }],
    [612, 792, 'portrait', { top: 36, right: 44, bottom: 52, left: 60 }],
  ]);
});
test('DOCX-P159 retains binding widths, reflected sides, and the document-wide top gutter setting', () => {
  const wordData = word(9);
  assert.equal(wordData.settings.flags.mirrorMargins, true);
  assert.deepEqual(wordData.sections.map(({ pageLayout: layout }) => [layout.gutter, layout.rightToLeftGutter]),
    [[18, undefined], [24, true], [12, undefined]]);
  const parts = unzipSync(readFileSync(fixture('docx', 9)));
  const settings = 'word/settings.xml';
  parts[settings] = Buffer.from(Buffer.from(parts[settings]).toString().replace('<w:mirrorMargins/>', '<w:gutterAtTop/>'));
  const top = engine.docx('top-gutter.docx', zipSync(parts)).preview({ resourceUrlBuilder: String }).word;
  assert.equal(top.settings.flags.gutterAtTop, true);
  assert.equal(top.sections[0].pageLayout.gutter, 18);
});
test('DOCX-P160 resolves individually authored column widths and intercolumn spacing', () => {
  const { sections } = word(9);
  assert.deepEqual(sections[1].pageLayout.columns, {
    count: 2, spacing: 32, separator: true, equalWidth: false, items: [{ width: 238, spacing: 28 }, { width: 398 }],
  });
  assert.deepEqual(sections[0].pageLayout.columns, { count: 1, spacing: 24, separator: false });
});
test('DOCX-P161 DOCX-P163 DOCX-P164 parses section vertical alignment, a character/line grid and line numbering restart', () => {
  const layout = word(9).sections[1].pageLayout;
  assert.equal(layout.verticalAlignment, 'center');
  assert.deepEqual(layout.grid, { type: 'linesAndChars', linePitch: 21, characterSpace: 1340 });
  assert.deepEqual(layout.lineNumbering, { countBy: 5, start: 3, distance: 12, restart: 'newSection' });
});
test('DOCX-E127 changes only the binding gutter of the specified section', () => {
  const bytes = nativeChange('docx', 9, { kind: 'word.setSectionLayout', sectionId: 'word:section:1', gutter: 32.5 }, session => {
    const { sections, settings } = session.preview({ resourceUrlBuilder: String }).word;
    assert.deepEqual(sections.map(section => section.pageLayout.gutter), [18, 32.5, 12]);
    assert.equal(sections[1].pageLayout.rightToLeftGutter, true);
    assert.equal(sections[1].pageLayout.columns.equalWidth, false);
    assert.equal(settings.flags.mirrorMargins, true);
  });
  assert.match(packagePart(bytes, 'word/document.xml'), /w:gutter="650"/u);
  writeResult('word-section-gutter.docx', bytes);
});
test('DOCX-E128 DOCX-E129 writes the effective per-column gaps and changes column count without touching adjacent sections', () => {
  const bytes = nativeChange('docx', 10, { kind: 'word.setSectionLayout', sectionId: 'word:section:1', columns: {
    count: 2, spacing: 50, separator: true, items: [{ width: 183.25, spacing: 50 }, { width: 250.75 }],
  } }, session => {
    const sections = session.ast().word.sections;
    assert.deepEqual(sections[1].pageLayout.columns.items, [{ width: 183.25, spacing: 50 }, { width: 250.75 }]);
    assert.equal(sections[0].pageLayout.columns.count, 1);
    assert.equal(sections[2].pageLayout.columns.count, 1);
  });
  const doc = engine.docx('columns.docx', bytes);
  doc.apply({ kind: 'word.setSectionLayout', sectionId: 'word:section:1', columns: { count: 3, spacing: 26, separator: true } });
  const saved = doc.serialize();
  assert.match(packagePart(saved, 'word/document.xml'), /<w:cols\b(?=[^>]*w:num="3")(?=[^>]*w:space="520")(?=[^>]*w:sep="1")[^>]*\/>/u);
  const result = engine.docx('reopened.docx', saved).ast().word.sections;
  assert.deepEqual(result[1].pageLayout.columns, { count: 3, spacing: 26, separator: true });
  assert.equal(result[1].pageLayout.sectionStart, 'continuous');
  writeResult('word-section-columns.docx', saved);
});

for (const [check, kind] of [['E116','page'], ['E117','blank'], ['E118','column']]) {
  test('DOCX-' + check + ' writes the native break at the selected text offset', () => {
    const originalText = 'Column A · calibration checks';
    const paragraph = word(10).blocks.find(block => block.text === originalText);
    const breaks = kind === 'blank' ? 2 : 1;
    const type = kind === 'column' ? 'column' : 'page';
    const offset = 8;
    const result = nativeChange('docx', 10, { kind: 'word.insertHardBreak', paragraphId: paragraph.id, offset, breakType: kind }, session => {
      const saved = session.ast().word.blocks.find(block => block.id === paragraph.id);
      assert.equal(saved.text, originalText.slice(0, offset) + '\n'.repeat(breaks) + originalText.slice(offset));
      assert.deepEqual(saved.runs.filter(run => run.break).map(run => run.break.kind), Array(breaks).fill(type));
    });
    const raw = packagePart(result, 'word/document.xml');
    assert.match(raw, new RegExp('Column A</w:t></w:r>(<w:r><w:br w:type="' + type + '"\\s*/></w:r>){' + breaks + '}', 'u'));
    writeResult('word-hard-break-' + kind + '.docx', result);
  });
}

for (const [check, kind] of [['E119','continuous'], ['E120','nextPage'], ['E121','oddPage'], ['E122','evenPage']]) {
  test('DOCX-' + check + ' inserts a native break between consecutive section ranges', () => {
    const original = word(10);
    const paragraph = original.blocks.find(block => block.text === 'Section boundary anchor');
    const index = original.blocks.indexOf(paragraph);
    const result = nativeChange('docx', 10, { kind: 'word.insertSectionBreak', afterParagraphId: paragraph.id, sectionStart: kind }, session => {
      const { sections, blocks } = session.ast().word;
      assert.equal(sections.length, 6);
      assert.deepEqual([sections[0].endBlockIndex, sections[1].startBlockIndex], [index + 1, index + 1]);
      assert.equal(sections[1].pageLayout.sectionStart, kind);
      assert.equal(sections[2].pageLayout.columns.count, 2);
      assert.deepEqual(blocks.map(block => block.text), original.blocks.map(block => block.text));
    });
    assert.match(packagePart(result, 'word/document.xml'), new RegExp('<w:type w:val="' + kind + '"\\s*/>', 'u'));
    if (kind === 'continuous') writeResult('word-continuous-section.docx', result);
  });
}

test('DOCX-E123 the merged section keeps the following layout and its effective header and footer references', () => {
  const original = word(10);
  const result = nativeChange('docx', 10, { kind: 'word.deleteSectionBreak', sectionId: 'word:section:0' }, session => {
    const { sections, blocks } = session.ast().word;
    assert.equal(sections.length, 4);
    assert.equal(sections[0].startBlockIndex, 0);
    assert.equal(sections[0].endBlockIndex, original.sections[1].endBlockIndex);
    assert.equal(sections[0].pageLayout.sectionStart, 'nextPage');
    assert.deepEqual(sections[0].pageLayout.columns, original.sections[1].pageLayout.columns);
    for (const field of ['headers', 'footers']) {
      assert.deepEqual(sections[0][field].map(story => story.partPath), original.sections[1][field].map(story => story.partPath));
      assert.ok(sections[0][field].every(story => !story.inherited));
    }
    assert.deepEqual(blocks.map(block => block.text), original.blocks.map(block => block.text));
  });
  writeResult('word-section-merged.docx', result);
});

test('Word splits a formatted paragraph at its caret with the bookmark, hyperlink, and typed text intact', () => {
  const original = word(11);
  const paragraph = original.blocks.find(block => block.text.startsWith('Start check.'));
  const index = original.blocks.indexOf(paragraph);
  const offset = paragraph.text.indexOf('gate');
  const bytes = nativeChange('docx', 11, { kind: 'word.insertSectionBreak', paragraphId: paragraph.id, offset, sectionStart: 'continuous' }, session => {
    const { blocks, sections, bookmarks } = session.ast().word;
    const [before, after] = blocks.slice(index, index + 2);
    assert.equal(before.id, paragraph.id);
    assert.notEqual(before.id, after.id);
    assert.deepEqual([before.text, after.text], ['Start check. Crossing ', 'gate crew logged evidence. Handoff checklist']);
    assert.equal(before.runs.find(run => run.text === 'Crossing ').bold, true);
    assert.equal(after.runs[0].bold, true);
    assert.equal(after.runs[1].italic, true);
    assert.equal(after.runs.at(-1).href, 'https://example.org/handoff');
    const gate = bookmarks.find(mark => mark.name === 'HandoffGate');
    assert.deepEqual([gate.startParagraphId, gate.startOffset, gate.endParagraphId, gate.endOffset], [before.id, 13, after.id, 26]);
    assert.deepEqual(sections.map(item => item.pageLayout.sectionStart), ['nextPage', 'continuous', 'nextPage']);
    assert.deepEqual([sections[0].endBlockIndex, sections[1].startBlockIndex], [index + 1, index + 1]);
  });
  assert.match(packagePart(bytes, 'word/document.xml'), /<w:t xml:space="preserve">Crossing <\/w:t>/u);
  assert.equal(packagePart(bytes, 'word/_rels/document.xml.rels'), packagePart(readFileSync(fixture('docx', 11)), 'word/_rels/document.xml.rels'));
  writeResult('word-split-at-caret.docx', bytes);
});

test('Word handles the beginning, the end, and the paragraph that already carries a section boundary', () => {
  const data = word(11);
  const first = data.blocks[0];
  nativeChange('docx', 11, { kind: 'word.insertSectionBreak', paragraphId: first.id, offset: 0, sectionStart: 'nextPage' }, session => {
    assert.equal(session.ast().word.blocks[0].text, '');
    assert.equal(session.ast().word.blocks[1].id, first.id);
  });
  const last = data.blocks.at(-1);
  nativeChange('docx', 11, { kind: 'word.insertSectionBreak', paragraphId: last.id, offset: last.text.length, sectionStart: 'nextPage' }, session => {
    const { blocks, sections } = session.ast().word;
    assert.equal(blocks.at(-2).id, last.id);
    assert.equal(blocks.at(-1).text, '');
    assert.equal(sections.at(-1).startBlockIndex, blocks.length - 1);
  });
  const boundary = data.blocks.find(block => block.text.startsWith('Existing boundary'));
  const offset = boundary.text.indexOf('text prefix');
  nativeChange('docx', 11, { kind: 'word.insertSectionBreak', paragraphId: boundary.id, offset, sectionStart: 'oddPage' }, session => {
    const { blocks, sections } = session.ast().word;
    assert.deepEqual(sections.map(item => item.pageLayout.sectionStart), ['nextPage', 'oddPage', 'nextPage']);
    const paragraphs = blocks.slice(blocks.findIndex(block => block.id === boundary.id), sections[1].endBlockIndex);
    assert.deepEqual(paragraphs.map(block => block.text), [boundary.text.slice(0, offset), boundary.text.slice(offset)]);
  });
});
test('DOCX-E200 saves a collapsed caret at its exact visible text offset and preserves existing bookmarks', () => {
  const id = 'word:para:E0000000';
  const input = { kind: 'word.insertBookmark', startParagraphId: id, endParagraphId: id, startOffset: 3, endOffset: 3, name: 'EICaret' };
  const bytes = nativeChange('docx', 7, input, session => {
    const word = session.preview({ resourceUrlBuilder: String }).word;
    const caret = word.bookmarks.find(bookmark => bookmark.name === 'EICaret');
    assert.deepEqual([caret.startParagraphId, caret.startOffset, caret.endParagraphId, caret.endOffset], [id, 3, id, 3]);
    assert.ok(word.bookmarks.some(bookmark => bookmark.name === 'QAChart'));
    assert.equal(word.blocks[0].text, '字段与原生对象');
  });
  assert.match(packagePart(bytes, 'word/document.xml'),
    /字段与<\/w:t><\/w:r><w:bookmarkStart w:id="(\d+)" w:name="EICaret"\s*\/><w:bookmarkEnd w:id="\1"\s*\/><w:r><w:t>原生对象/u);
  const session = engine.docx('bookmark.docx', bytes);
  session.apply({ ...input, startParagraphId: 'word:para:E0000001', startOffset: 2, endOffset: 1, name: 'AcrossParagraphs' });
  const range = session.preview({ resourceUrlBuilder: String }).word.bookmarks.find(bookmark => bookmark.name === 'AcrossParagraphs');
  assert.deepEqual([range.startParagraphId, range.startOffset, range.endParagraphId, range.endOffset], [id, 1, 'word:para:E0000001', 2]);
  session.apply({ kind: 'word.deleteBookmark', bookmarkId: range.id });
  assert.deepEqual(engine.docx('deleted.docx', session.serialize()).preview({ resourceUrlBuilder: String }).word.bookmarks.map(bookmark => bookmark.name),
    ['EICaret', 'QAChart']);
  writeResult('bookmarked-at-caret.docx', bytes);
});
test('DOCX-P165 parses an explicitly restarted page number and preserves other sections', () => {
  const authored = open('docx', 30).ast().word.sections.map(({ pageLayout }) => [
    pageLayout.pageNumberStart, pageLayout.pageNumberFormat,
  ]);
  assert.deepEqual(authored, [[3, 'lowerRoman'], [21, 'decimal'], [105, 'decimal']]);
  const entries = unzipSync(readFileSync(fixture('docx', 2)));
  const part = 'word/document.xml';
  const xml = Buffer.from(entries[part]).toString();
  let sections = 0;
  entries[part] = Buffer.from(xml.replace(/<\/w:sectPr>/gu, end => ++sections === 2 ? '<w:pgNumType w:start="0" w:fmt="decimalZero"/>' + end : end));
  assert.equal(sections, 3);
  const session = createDocxDocumentSession('numbering.docx', zipSync(entries));
  const read = () => session.preview({ resourceUrlBuilder: String }).word.sections.map(section => section.pageLayout);
  assert.deepEqual(read().map(layout => layout.pageNumberStart), [undefined, 0, undefined]);
  assert.equal(read()[1].pageNumberFormat, 'decimalZero');
  session.apply({ kind: 'word.setSectionLayout', sectionId: 'word:section:1', pageNumberStart: null });
  const result = packagePart(session.serialize(), part);
  assert.match(result, /<w:pgNumType w:fmt="decimalZero"\s*\/>/u);
});
test('DOCX-P167 parses the first, default and even footer stories separately', () => {
  const sections = word(specialWord('sample1-sections-header-footer-e2e.docx')).sections;
  const footers = new Map(sections[1].footers.map(footer => [footer.type, [footer.partPath, footer.blocks[0].text]]));
  assert.deepEqual(footers.get('first'), ['word/footer1.xml', 'Page 1 / 1']);
  assert.deepEqual(footers.get('default'), ['word/footer2.xml', 'Page 1 / 1']);
  assert.deepEqual(footers.get('even'), ['word/footer3.xml', 'Even · Page 1 / 1']);
});
test('DOCX-P168 inherits the first header and footer from the preceding section', () => {
  const [first, second] = word(specialWord('sample1-sections-header-footer-e2e.docx')).sections;
  for (const story of ['headers', 'footers']) {
    assert.equal(second[story].find(item => item.type === 'first').partPath, first[story][0].partPath);
    assert.equal(second[story].find(item => item.type === 'first').blocks[0].text, first[story][0].blocks[0].text);
  }
});
test('DOCX-P173 reads the source evenAndOddHeaders switch', () => {
  assert.equal(word(specialWord('sample1-sections-header-footer-e2e.docx')).evenAndOddHeaders, true);
  assert.equal(word(2).evenAndOddHeaders, false);
});
function wordWithParts(sample, changes) {
  const entries = unzipSync(readFileSync(fixture('docx', sample)));
  for (const [path, change] of Object.entries(changes)) {
    const xml = Buffer.from(entries[path]).toString();
    const replacement = change(xml);
    assert.notEqual(replacement, xml, path);
    entries[path] = Buffer.from(replacement);
  }
  return engine.docx('derived.docx', zipSync(entries)).preview({ resourceUrlBuilder: String }).word;
}
test('DOCX-R005 DOCX-R007 keeps all authored physical paper sizes and section label formats in the AST', () => {
  const parsed = word(13);
  assert.deepEqual(parsed.sections.map(section => [section.pageLayout.width, section.pageLayout.height,
    section.pageLayout.orientation]), [[468, 684, 'portrait'], [734.4, 489.6, 'landscape'], [518.4, 720, 'portrait']]);
  assert.deepEqual(parsed.sections.slice(1).map(section => [section.pageLayout.pageNumberStart, section.pageLayout.pageNumberFormat]),
    [[19, 'lowerRoman'], [31, 'upperRoman']]);
  assert.ok(parsed.blocks.some(block => block.text.includes('FINAL-PAPER-END.')));
});
for (const [id, property] of [['P120', 'widowControl'], ['P121', 'keepWithNext'], ['P122', 'keepLines']]) {
  test(`DOCX-${id} resolves inherited ${property} and preserves an explicit false override`, () => {
    const chain = word(14).blocks.filter(block => block.text?.startsWith('HANDOFF CHAIN'));
    assert.deepEqual(chain.map(block => block.paragraphFormat[property]), [true, true, false]);
    assert.deepEqual(chain.map(block => block.directParagraphFormat[property]), [undefined, undefined, false]);
  });
}
test('DOCX-P138 resolves all four embedded font relationships to package parts', () => {
  const item = word(14).fonts.find(font => font.name === 'Echo Ink Fixture Metric');
  assert.deepEqual(item.embeddings.map(font => [font.style, font.partPath, font.subsetted]),
    ['regular', 'bold', 'italic', 'boldItalic'].map((style, index) => [style, `word/fonts/gauge-${index + 1}.odttf`, false]));
});
test('DOCX-P139 decodes each font against an independently hashed OpenType original and leaves archive bytes intact', () => {
  const session = open('docx', 14);
  const font = session.preview().word.fonts.find(font => font.name === 'Echo Ink Fixture Metric');
  const hashes = ['f144137f557805c7327fc4b14d1d730f6e1822e0124170251ff1bcd723a693f1',
    'a937c8118b2271d090765fdb3575f659020cab8b2f40ffe630c49574d2733f44',
    '8529f2df1c810b80905a64ad3a1b6e48068bbd302a323a826e8fa65bb6743289',
    'b19216946d18da2fd6c432708571633b99a76641fcfcd6357c29691108828f81'];
  for (const [index, { partPath }] of font.embeddings.entries()) {
    const raw = session.readPart(partPath);
    const rendered = session.readPreviewResource(partPath);
    assert.equal(rendered.mimeType, 'font/ttf');
    assert.notDeepEqual(raw.subarray(0, 32), rendered.bytes.subarray(0, 32));
    assert.equal(createHash('sha256').update(rendered.bytes).digest('hex'), hashes[index]);
    assert.deepEqual(session.readPart(partPath), raw);
  }
});
const mixedWordLine = 'START  alpha gauge omega  END';
const mixedWordParagraph = session => session.preview().word.blocks.find(block => block.text === mixedWordLine);
for (const [id, format, expected, xml] of [
  ['E067', { fontFamily: 'Georgia' }, { fontFamily: 'Georgia' }, /<w:rFonts[^>]+w:ascii="Georgia"/u],
  ['E068', { fontSize: 24 }, { fontSize: 24 }, /<w:sz\b[^>]+w:val="48"/u],
  ['E069', { bold: true }, { bold: true }, /<w:bCs\b/u],
  ['E070', { italic: true }, { italic: true }, /<w:iCs\b/u],
  ['E071', { underlineStyle: 'double' }, { underlineStyle: 'double' }, /<w:u\b[^>]+w:val="double"/u],
  ['E072', { strike: true }, { strike: true }, /<w:strike\b/u],
  ['E073', { verticalAlign: 'superscript' }, { verticalAlign: 'superscript' }, /<w:vertAlign\b[^>]+w:val="superscript"/u],
  ['E074', { verticalAlign: 'subscript' }, { verticalAlign: 'subscript' }, /<w:vertAlign\b[^>]+w:val="subscript"/u],
  ['E075', { characterSpacing: -1.25 }, { characterSpacing: -1.25 }, /<w:spacing\b[^>]+w:val="-25"/u],
  ['E076', { color: '#136BA3' }, { color: '#136BA3' }, /<w:color\b[^>]+w:val="136BA3"/u],
  ['E077', { highlightName: 'yellow' }, { highlight: '#FFFF00', highlightName: 'yellow' }, /<w:highlight\b[^>]+w:val="yellow"/u],
  ['E078', { glyphFill: '#7246BA' }, { glyphFill: '#7246BA' }, /<w14:textFill><w14:solidFill><w14:srgbClr w14:val="7246BA"/u],
  ['E079', { glyphOutline: { color: '#172351', width: .75 } }, { glyphOutline: { color: '#172351', width: .75 } },
    /<w14:textOutline w14:w="9525"><w14:solidFill><w14:srgbClr w14:val="172351"/u],
]) {
  test(`DOCX-${id} saves only the selected characters across mixed native Word runs`, () => {
    const original = open('docx', 16);
    const old = mixedWordParagraph(original);
    let verified;
    const bytes = nativeChange('docx', 16, { kind: 'word.setRunFormat', paragraphId: old.id,
      startOffset: 7, endOffset: 24, format }, session => {
      const paragraph = mixedWordParagraph(session);
      const runs = paragraph.runs;
      const selected = runs.slice(1, 4);
      assert.deepEqual(runs.map(run => run.text), ['START  ', 'alpha', ' gauge ', 'omega', '  END']);
      for (const run of selected) for (const [property, value] of Object.entries(expected)) assert.deepEqual(run[property], value);
      assert.deepEqual(runs[0].directFormat, old.runs[0].directFormat);
      assert.deepEqual(runs.at(-1).directFormat, old.runs.at(-1).directFormat);
      assert.equal(selected[0].kerning, 13);
      assert.equal(selected[1].language, 'en-GB');
      assert.equal(selected[1].href, '#CalibrationProcedure');
      assert.equal(selected[1].capitalization, 'small-caps');
      const bookmarks = session.preview().word.bookmarks;
      assert.deepEqual(bookmarks.find(bookmark => bookmark.name === 'GaugeToken'), original.preview().word.bookmarks.find(bookmark => bookmark.name === 'GaugeToken'));
      const current = session.readPart('word/document.xml').toString();
      assert.equal([...current.matchAll(/<w:bdr\b[^>]*w:color="175781"/gu)].length, 2, 'authored border survives on both halves of the split run');
      assert.match(current, xml);
      verified = current;
    });
    assert.equal(packagePart(bytes, 'word/document.xml'), verified);
    assert.equal(packagePart(bytes, 'word/footer1.xml'), original.readPart('word/footer1.xml').toString());
    if (id === 'E079') writeResult('character-outline.docx', bytes);
  });
}
for (const [id, format, xml] of [
  ['E080', { alignment: 'center' }, /<w:jc\b[^>]+w:val="center"/u],
  ['E081', { firstLineIndent: 19.5 }, /<w:ind\b[^>]+w:firstLine="390"/u],
  ['E082', { hangingIndent: 22 }, /<w:ind\b[^>]+w:hanging="440"/u],
  ['E083', { leftIndent: 30 }, /<w:ind\b[^>]+w:left="600"/u],
  ['E084', { rightIndent: 15 }, /<w:ind\b[^>]+w:right="300"/u],
]) {
  test(`DOCX-${id} saves the paragraph property without rewriting its native runs`, () => {
    const original = mixedWordParagraph(open('docx', 16));
    nativeChange('docx', 16, { kind: 'word.setParagraphFormat', paragraphId: original.id, paragraphFormat: format }, session => {
      const paragraph = mixedWordParagraph(session);
      for (const [property, value] of Object.entries(format)) assert.deepEqual(paragraph.paragraphFormat[property], value);
      assert.deepEqual(paragraph.runs, original.runs);
      const source = session.readPart('word/document.xml').toString();
      assert.match(source, xml);
      assert.match(source, /w:hyperlink w:anchor="CalibrationProcedure"/u);
      assert.match(source, /<w:bdr\b[^>]*w:color="175781"/u);
      if (id === 'E082') assert.equal(paragraph.paragraphFormat.firstLineIndent, undefined);
    });
  });
}

const pressureLog = session => session.preview().word;
const pressureText = (session, prefix) => pressureLog(session).blocks.find(block => block.text?.startsWith(prefix));
const pressureStyle = (session, id) => pressureLog(session).styleSheet.styles.find(style => style.id === id);
const pressureFixture = 18;

test('DOCX-P127 applies document defaults, named paragraph and character styles, and local overrides in order', () => {
  const session = open('docx', pressureFixture);
  const unstyled = pressureText(session, 'Unstyled dispatch');
  const named = pressureText(session, 'Transfer entry');
  const [first, emphasis] = named.runs;
  assert.equal(unstyled.paragraphFormat.spaceAfter, 9);
  assert.equal(unstyled.runs[0].fontSize, 11);
  assert.equal(named.paragraphFormat.leftIndent, 8);
  assert.equal(named.paragraphFormat.spaceAfter, 5);
  assert.equal(first.fontSize, 14);
  assert.equal(first.color, '#234E6E');
  assert.equal(first.bold, false);
  assert.equal(named.outlineLevel, 2);
  assert.equal(emphasis.styleId, 'ReadingEmphasis');
  assert.equal(emphasis.italic, true);
  assert.equal(emphasis.fontSize, 21);
  assert.equal(emphasis.color, '#AD3131');
  assert.equal(emphasis.bold, true);
});
test('DOCX-P128 reads declared paragraph, character, table and numbering styles independently', () => {
  const session = open('docx', pressureFixture);
  const expected = { TransferNote: 'paragraph', ReadingEmphasis: 'character', StationTable: 'table', StationSequence: 'numbering' };
  for (const [style, type] of Object.entries(expected)) {
    assert.equal(pressureStyle(session, style).type, type);
    assert.equal(pressureLog(session).styles.find(item => item.id === style).type, type);
  }
  assert.equal(pressureLog(session).blocks.find(block => block.type === 'table')?.styleId, 'StationTable');
});
test('DOCX-P129 distinguishes the style that supplies fallback, the following style, and the linked partner', () => {
  const session = open('docx', pressureFixture);
  const style = pressureStyle(session, 'TransferNote');
  assert.deepEqual([style.basedOn, style.next, style.nextStyle, style.link], ['MeasurementBase', 'Normal', 'Normal', 'ReadingEmphasis']);
  assert.deepEqual(style.linkedStyle, { id: 'ReadingEmphasis', name: 'ReadingEmphasis', type: 'character' });
  assert.equal(pressureStyle(session, 'ReadingEmphasis').linkedStyle.id, 'TransferNote');
  assert.equal(pressureStyle(session, 'MeasurementBase').nextStyle, 'MeasurementBase');
  assert.equal(pressureStyle(session, 'ReadingEmphasis').nextStyle, undefined);
  assert.equal(pressureText(session, 'Sibling transfer entry').runs[0].fontSize, 14);
  assert.equal(style.runFormat.italic, undefined);
});
test('DOCX-P130 reports imported cyclic styles deterministically and rejects new cyclic relationships', () => {
  const session = open('docx', pressureFixture);
  assert.deepEqual(pressureLog(session).styleSheet.inheritanceCycles, [['FaultLoopA', 'FaultLoopB']]);
  for (const [id, size] of [['FaultLoopA', 18], ['FaultLoopB', 52]]) {
    const style = pressureStyle(session, id);
    assert.equal(style.inheritanceCycle, true);
    assert.equal(style.computed.run.children.find(child => child.name === 'sz').attributes[0].value, String(size));
  }
  assert.throws(() => session.apply({ kind: 'word.updateStyle', styleId: 'MeasurementBase', basedOn: 'TransferNote' }), /inheritance cycle/u);
  assert.equal(session.state().dirty, false);
});
test('DOCX-P131 retains explicit off states and distinguishes them from absent style switches', () => {
  nativeChange('docx', pressureFixture, { kind: 'word.updateStyle', styleId: 'TransferNote', hidden: false, semiHidden: true,
    paragraphFormat: { spaceBefore: 6 } }, session => {
    const style = pressureStyle(session, 'TransferNote');
    assert.equal(style.quickFormat, false);
    assert.equal(style.hidden, false);
    assert.equal(style.semiHidden, true);
    assert.equal(style.locked, undefined);
    assert.equal(style.runFormat.bold, false);
    assert.equal(style.direct.run.children.find(child => child.name === 'b').attributes[0].value, '0');
    assert.match(session.readPart('word/styles.xml').toString(), /<w:qFormat w:val="0"/u);
  });
});
test('DOCX-E100 clears only direct formatting on a partial selection and keeps the character style and language', () => {
  const original = pressureText(open('docx', pressureFixture), 'Transfer entry');
  const startOffset = original.text.indexOf('reference');
  nativeChange('docx', pressureFixture, { kind: 'word.setRunFormat', paragraphId: original.id, startOffset, endOffset: startOffset + 9,
    format: { clear: true } }, session => {
    const actual = pressureText(session, 'Transfer entry');
    const [prefix, selected, suffix, tail] = actual.runs;
    assert.deepEqual(actual.runs.map(r => r.text), ['Transfer entry ', 'reference', ' reading', ' remains on hold.']);
    assert.deepEqual([selected.styleId, selected.language, selected.fontSize, selected.color, selected.italic, selected.bold, selected.highlight],
      ['ReadingEmphasis', 'en-GB', 14, '#633C96', true, false, undefined]);
    assert.deepEqual(selected.directFormat, { language: 'en-GB' });
    assert.deepEqual(prefix, original.runs[0]);
    assert.deepEqual(suffix.directFormat, original.runs[1].directFormat);
    assert.deepEqual(tail, original.runs[2]);
  });
});
test('DOCX-E101 applies an existing paragraph style immediately and preserves the paragraph direct formatting', () => {
  const raw = open('docx', pressureFixture);
  const original = pressureText(raw, 'Unstyled dispatch');
  const bytes = nativeChange('docx', pressureFixture, { kind: 'word.setParagraphFormat', paragraphId: original.id,
    paragraphFormat: { styleId: 'TransferNote' } }, session => {
    const actual = pressureText(session, 'Unstyled dispatch');
    assert.equal(actual.styleId, 'TransferNote');
    assert.equal(actual.paragraphFormat.leftIndent, 8);
    assert.equal(actual.paragraphFormat.rightIndent, 35);
    assert.equal(actual.runs[0].fontSize, 14);
    assert.match(session.readPart('word/document.xml').toString(), /w:pStyle w:val="TransferNote"/u);
  });
  assert.equal(packagePart(bytes, 'word/styles.xml'), raw.readPart('word/styles.xml').toString());
});
test('DOCX-E102 creates a named paragraph style in both native style parts and can apply it', () => {
  const newStyle = { kind: 'word.createStyle', name: 'New Service Style', styleType: 'paragraph', basedOn: 'Normal', quickFormat: true,
    runFormat: { fontFamily: 'Georgia', fontSize: 18, color: '#1F5D88', italic: true } };
  const bytes = nativeChange('docx', pressureFixture, newStyle, session => {
    const style = pressureStyle(session, 'NewServiceStyle');
    assert.deepEqual([style.name, style.type, style.basedOn, style.quickFormat], ['New Service Style', 'paragraph', 'Normal', true]);
    assert.equal(style.runFormat.fontSize, 18);
    for (const part of ['word/styles.xml', 'word/stylesWithEffects.xml']) {
      assert.match(session.readPart(part).toString(), /w:styleId="NewServiceStyle"[\s\S]*?<w:name w:val="New Service Style"/u);
    }
  });
  const resumed = engine.docx('named-style.docx', bytes);
  resumed.apply({ kind: 'word.setParagraphFormat', paragraphId: pressureText(resumed, 'Unstyled dispatch').id,
    paragraphFormat: { styleId: 'NewServiceStyle' } });
  assert.equal(pressureText(resumed, 'Unstyled dispatch').runs[0].color, '#1F5D88');
});
test('DOCX-E103 changes a native parent style and preserves its alias, linked and next style metadata', () => {
  const bytes = nativeChange('docx', pressureFixture, { kind: 'word.updateStyle', styleId: 'TransferNote', basedOn: 'ReleaseBase' }, session => {
    const child = pressureStyle(session, 'TransferNote');
    assert.deepEqual([child.basedOn, child.nextStyle, child.linkedStyle.id], ['ReleaseBase', 'Normal', 'ReadingEmphasis']);
    const paragraph = pressureText(session, 'Transfer entry');
    assert.deepEqual([paragraph.paragraphFormat.leftIndent, paragraph.paragraphFormat.rightIndent, paragraph.paragraphFormat.spaceAfter, paragraph.outlineLevel],
      [28, 14, 5, 3]);
    assert.deepEqual([paragraph.runs[0].fontFamily, paragraph.runs[0].fontSize, paragraph.runs[0].italic, paragraph.runs[0].bold], ['Georgia', 17, true, false]);
    assert.match(session.readPart('word/styles.xml').toString(), /<w:aliases w:val="ShiftTransfer"\s*\/>\s*<w:basedOn w:val="ReleaseBase"/u);
    assert.match(session.readPart('word/stylesWithEffects.xml').toString(), /<w:aliases w:val="EffectsAlias"\s*\/>\s*<w:basedOn w:val="ReleaseBase"/u);
  });
  writeResult('style-parent-saved.docx', bytes);
});
test('DOCX-E104 modifies style properties and repaints descendants without rewriting document content or direct formatting', () => {
  const source = open('docx', pressureFixture);
  const bytes = nativeChange('docx', pressureFixture, { kind: 'word.updateStyle', styleId: 'MeasurementBase',
    runFormat: { fontSize: 20, color: '#0088C1' }, paragraphFormat: { spaceAfter: 24 } }, session => {
    const first = pressureText(session, 'Transfer entry');
    const sibling = pressureText(session, 'Sibling transfer entry');
    assert.equal(first.paragraphFormat.spaceAfter, 5);
    assert.equal(sibling.paragraphFormat.spaceAfter, 24);
    assert.equal(first.runs[0].fontSize, 20);
    assert.equal(sibling.runs[0].color, '#0088C1');
    assert.deepEqual(first.runs[1].directFormat, pressureText(source, 'Transfer entry').runs[1].directFormat);
    assert.equal(first.runs[1].fontSize, 21);
    assert.equal(session.readPart('word/document.xml').toString(), source.readPart('word/document.xml').toString());
  });
  writeResult('style-format-saved.docx', bytes);
});
test('DOCX-E105 deletes an unused style after rejecting styles referenced by descendants, end matter and document defaults', () => {
  const checked = open('docx', pressureFixture);
  for (const id of ['Normal', 'FooterGuard', 'MeasurementBase', 'ReadingEmphasis']) {
    assert.throws(() => checked.apply({ kind: 'word.deleteStyle', styleId: id }), /in use/u);
    assert.equal(checked.state().dirty, false);
  }
  nativeChange('docx', pressureFixture, { kind: 'word.deleteStyle', styleId: 'SpareJacket' }, session => {
    assert.equal(pressureStyle(session, 'SpareJacket'), undefined);
    for (const part of ['word/styles.xml', 'word/stylesWithEffects.xml']) {
      assert.doesNotMatch(session.readPart(part).toString(), /w:styleId="SpareJacket"/u);
    }
    assert.deepEqual(pressureLog(session).blocks, pressureLog(checked).blocks);
  });
});

const valvePictureFixture = 23;
const wordPictures = session => session.preview().word.blocks.filter(block => block.type === 'image');
const pictureParagraph = (session, prefix) => session.preview().word.blocks.find(block => block.type === 'paragraph' && block.text.startsWith(prefix));
const originalPicture = session => wordPictures(session).find(picture => picture.alt === 'North inlet color reference');
const anchoredPicture = session => wordPictures(session).find(picture => picture.alt === 'South bypass anchored reference');
const samplePicture = extension => ({
  fileName: 'monalisa-500x500.' + extension,
  mimeType: 'image/' + (extension === 'jpg' ? 'jpeg' : extension),
  base64: readFileSync(join(source, 'files', 'monalisa-500x500.' + extension)).toString('base64'),
});
const wordPictureCommand = (kind, picture, values) => ({ kind: 'word.' + kind, drawingId: picture.drawingId, ...values });
const pictureXml = (bytes, kind) => packagePart(bytes, 'word/document.xml').match(new RegExp('<wp:' + kind + '\\b[^>]*>[\\s\\S]*?</wp:' + kind + '>', 'u'))?.[0];
const stableAnchor = xml => xml.replace(/<a:blip\b[^>]*>/u, '<a:blip>').replace(/\s+\/>/gu, '/>');

test('DOCX-P242/P250/P251 and R056 project an interleaved native picture with authored extent, raised baseline, crop and alternative text', () => {
  const native = open('docx', valvePictureFixture);
  const picture = originalPicture(native);
  const line = pictureParagraph(native, 'Check the reference');
  assert.deepEqual(line.runs.map(run => run.image?.drawingId ?? run.text), ['Check the reference ', picture.drawingId, ' before closing the access panel.']);
  assert.equal(picture.placement, 'inline');
  assert.equal(picture.baseline, 5);
  assert.ok(Math.abs(picture.width - 169.92) < .01 && Math.abs(picture.height - 106.2) < .02);
  assert.deepEqual(picture.crop, { left: 25, top: 5, right: 12.5, bottom: 10 });
  assert.equal(anchoredPicture(native).resourceId, picture.resourceId);
  assert.equal(anchoredPicture(native).placement, 'floating');
  const older = open('docx', 'files/sample2.docx');
  assert.equal(wordPictures(older)[0].alt, 'sample1.jpg');
  assert.deepEqual(wordPictures(older)[0].crop, { left: 0, top: 0, right: 0, bottom: 0 });
});

test('DOCX-E169 inserts a raster drawing between mixed runs at the UTF-16 caret, keeping the same native paragraph', () => {
  const count = open('docx', valvePictureFixture).preview().word.blocks.filter(block => block.type === 'paragraph').length;
  const result = nativeChange('docx', valvePictureFixture, session => ({
    kind: 'word.insertImage', paragraphId: pictureParagraph(session, 'Gate mark:').id, offset: 'Gate mark: north '.length,
    width: 52, height: 52, ...samplePicture('png'),
  }), session => {
    const paragraph = pictureParagraph(session, 'Gate mark:');
    assert.equal(paragraph.text, 'Gate mark: north inlet approved');
    assert.deepEqual(paragraph.runs.map(run => [run.text, run.image?.alt, run.bold, run.italic]), [
      ['Gate mark: ', undefined, true, undefined], ['north ', undefined, undefined, true],
      ['', 'monalisa-500x500.png', undefined, undefined], ['inlet approved', undefined, undefined, true],
    ]);
    assert.equal(session.preview().word.blocks.filter(block => block.type === 'paragraph').length, count);
    assert.equal(paragraph.runs[2].image.width, 52);
    assert.equal(paragraph.runs[2].image.height, 52);
  });
  writeResult('docx-23-inline-insertion.docx', result);
});

test('DOCX-E170 replaces an anchored picture through its own relationship and preserves a shared original', () => {
  const input = readFileSync(fixture('docx', valvePictureFixture));
  const before = open('docx', valvePictureFixture);
  const original = anchoredPicture(before);
  const result = nativeChange('docx', valvePictureFixture,
    wordPictureCommand('replaceImage', original, samplePicture('jpg')), session => {
      const replaced = anchoredPicture(session);
      assert.equal(replaced.drawingId, original.drawingId);
      assert.equal(replaced.placement, 'floating');
      assert.equal(replaced.horizontalOffset, original.horizontalOffset);
      assert.equal(replaced.verticalOffset, original.verticalOffset);
      assert.equal(replaced.wrap, original.wrap);
      assert.deepEqual(replaced.crop, original.crop);
      assert.notEqual(replaced.resourceId, original.resourceId);
      assert.equal(originalPicture(session).resourceId, original.resourceId);
    });
  assert.equal(stableAnchor(pictureXml(result, 'anchor')), stableAnchor(pictureXml(input, 'anchor')));
  assert.deepEqual(unzipSync(result)['word/media/image1.png'], unzipSync(input)['word/media/image1.png']);
  assert.deepEqual(Buffer.from(unzipSync(result)['word/media/monalisa-500x500.jpg']), readFileSync(join(source, 'files', 'monalisa-500x500.jpg')));
  writeResult('docx-23-anchor-replacement.docx', result);
  const compatibility = open('docx', '__echoink_docx_e2e__/sample2-picture-e2e.docx');
  const legacy = wordPictures(compatibility)[0];
  assert.equal(legacy.placement, 'floating');
  compatibility.apply(wordPictureCommand('replaceImage', legacy, samplePicture('jpg')));
  assert.equal(wordPictures(compatibility)[0].horizontalOffset, legacy.horizontalOffset);
});

test('DOCX-E171 resizes the drawing viewport and picture transform together', () => {
  const result = nativeChange('docx', valvePictureFixture, session => wordPictureCommand('setImageProperties', originalPicture(session),
    { width: 208, height: 130 }), session => {
      const picture = originalPicture(session);
      assert.deepEqual([picture.width, picture.height, picture.baseline], [208, 130, 5]);
      assert.deepEqual(picture.crop, { left: 25, top: 5, right: 12.5, bottom: 10 });
    });
  const inline = pictureXml(result, 'inline');
  assert.match(inline, /<wp:extent cx="2641600" cy="1651000"/u);
  assert.match(inline, /<a:ext cx="2641600" cy="1651000"/u);
});

test('DOCX-E172 keeps a native source rectangle with asymmetric signed offsets and rejects an empty crop', () => {
  const crop = { left: 50, top: 11.25, right: -4.4, bottom: 18 };
  const result = nativeChange('docx', valvePictureFixture, session => wordPictureCommand('setImageProperties', originalPicture(session), { crop }),
    session => assert.deepEqual(originalPicture(session).crop, crop));
  assert.match(pictureXml(result, 'inline'), /<a:srcRect l="50000" t="11250" r="-4400" b="18000"/u);
  const invalid = open('docx', valvePictureFixture);
  assert.throws(() => invalid.apply(wordPictureCommand('setImageProperties', originalPicture(invalid),
    { crop: { ...crop, right: 50 } })), /must leave a visible area/u);
  assert.equal(invalid.state().dirty, false);
  writeResult('docx-23-source-crop.docx', result);
});

test('DOCX-E173 rotates the selected native photo while preserving the anchoring declarations', () => {
  const input = readFileSync(fixture('docx', valvePictureFixture));
  const result = nativeChange('docx', valvePictureFixture, session => wordPictureCommand('setImageProperties', anchoredPicture(session),
    { rotation: 12.5 }), session => assert.equal(anchoredPicture(session).rotation, 12.5));
  const before = stableAnchor(pictureXml(input, 'anchor'));
  const after = stableAnchor(pictureXml(result, 'anchor'));
  assert.match(after, /<a:xfrm rot="750000">/u);
  assert.equal(after.replace(/ rot="750000"/u, ''), before);
});

test('DOCX-E177 updates both native descriptions without changing visible text, image extent or crop', () => {
  const alt = 'North inlet green & amber reference';
  const result = nativeChange('docx', valvePictureFixture, session => wordPictureCommand('setImageProperties', originalPicture(session), { alt }),
    session => {
      const picture = wordPictures(session).find(item => item.alt === alt);
      assert.ok(picture.width > 160);
      assert.deepEqual(picture.crop, { left: 25, top: 5, right: 12.5, bottom: 10 });
      assert.equal(pictureParagraph(session, 'Check the reference').text, 'Check the reference  before closing the access panel.');
    });
  assert.equal(pictureXml(result, 'inline').match(/descr="North inlet green &amp; amber reference"/gu)?.length, 2);
});

const gantryFixture = 24;
const gantryPicture = (session, alt) => wordPictures(session).find(picture => picture.alt === alt);
const gantryOutline = session => gantryPicture(session, 'Gantry clearance outline');
const gantryMarker = (session, name) => gantryPicture(session, name + ' survey marker');
const gantryParagraph = session => pictureParagraph(session, 'Transfer the survey marker');
const gantryBlue = session => gantryMarker(session, 'Blue');

test('DOCX-P243 parses native margin, page, column and paragraph coordinate references with alignments and signed offsets', () => {
  const candidate = gantryOutline(open('docx', gantryFixture)).anchor;
  assert.deepEqual(candidate.horizontal, { relativeFrom: 'margin', align: 'center' });
  assert.deepEqual(candidate.vertical, { relativeFrom: 'paragraph', offset: 0 });
  const old = wordPictures(open('docx', 'files/sample1.docx'));
  assert.deepEqual(old.find(picture => picture.drawingId === '2').anchor.horizontal, { relativeFrom: 'margin', align: 'left' });
  assert.deepEqual(old.find(picture => picture.drawingId === '5').anchor.horizontal, { relativeFrom: 'page', align: 'center' });
  const signed = wordPictures(open('docx', 'files/sample3.docx'));
  assert.deepEqual(signed.find(picture => picture.drawingId === '3').anchor.horizontal, { relativeFrom: 'column', offset: -4.2 });
  assert.deepEqual(signed.find(picture => picture.drawingId === '4').anchor.vertical, { relativeFrom: 'paragraph', offset: -15.4 });
});

test('DOCX-P244 parses authored concave wrap points, side and distances from a real DrawingML picture', () => {
  const { anchor } = gantryOutline(open('docx', gantryFixture));
  assert.deepEqual(anchor.distances, { left: 4, top: 2, right: 4, bottom: 2 });
  assert.equal(anchor.wrap, 'tight');
  assert.equal(anchor.side, 'bothSides');
  assert.equal(anchor.polygon.edited, true);
  assert.deepEqual(anchor.polygon.points.map(({ x, y }) => [x, y]), [
    [0, 0], [6300, 0], [6300, 15390], [15300, 15390], [15300, 0],
    [21600, 0], [21600, 21600], [0, 21600], [0, 0],
  ]);
  const old = wordPictures(open('docx', '__echoink_docx_e2e__/sample1-notes-wrap-e2e.docx'));
  assert.ok(old.find(picture => picture.anchor?.wrap === 'tight' && picture.anchor.polygon?.points.length === 5));
});

test('DOCX-P245 reads foreground layers independently of an authored behind-text picture', () => {
  const session = open('docx', gantryFixture);
  assert.deepEqual(['Blue', 'Red', 'Green'].map(name => {
    const anchor = gantryMarker(session, name).anchor;
    return [anchor.relativeHeight, anchor.behindText];
  }), [[100, false], [200, false], [300, false]]);
  const background = gantryPicture(session, 'Grey background reference').anchor;
  assert.equal(background.behindText, true);
  assert.equal(background.relativeHeight, 999);
});

test('DOCX-E174 preserves positioning, stacking and the authored polygon when changing tight wrap to through', () => {
  const original = open('docx', gantryFixture);
  const before = gantryOutline(original);
  const through = nativeChange('docx', gantryFixture, wordPictureCommand('setImageProperties', before, { wrap: 'through' }),
    session => {
      const after = gantryOutline(session);
      assert.deepEqual(after.anchor, { ...before.anchor, wrap: 'through' });
      assert.equal(after.resourceId, before.resourceId);
    });
  const input = readFileSync(fixture('docx', gantryFixture));
  assert.equal(pictureXml(through, 'anchor').replaceAll('wrapThrough', 'wrapTight').replace(/\s+\/>/gu, '/>'),
    pictureXml(input, 'anchor').replace(/\s+\/>/gu, '/>'));
  writeResult('docx-24-through-wrap.docx', through);
  const session = open('docx', gantryFixture);
  for (const [command, placement, wrap, behind] of [
    [{ wrap: 'square' }, 'floating', 'square', false],
    [{ wrap: 'top-bottom' }, 'floating', 'top-bottom', false],
    [{ wrap: 'none', behindText: true }, 'floating', 'none', true],
    [{ wrap: 'none', behindText: false }, 'floating', 'none', false],
    [{ placement: 'inline' }, 'inline', undefined, undefined],
  ]) {
    const current = gantryOutline(session);
    session.apply(wordPictureCommand('setImageProperties', current, command));
    const picture = gantryOutline(session);
    assert.deepEqual([picture.placement, picture.anchor?.wrap, picture.anchor?.behindText], [placement, wrap, behind]);
    assert.equal(picture.resourceId, before.resourceId);
  }
});

test('DOCX-E175 DOCX-E521 move the original drawing run to another paragraph with both native placement axes and surrounding text intact', () => {
  const source = open('docx', gantryFixture);
  const blue = gantryBlue(source);
  const originalParagraph = pictureParagraph(source, 'Original overlay anchor');
  const bytes = nativeChange('docx', gantryFixture, wordPictureCommand('moveImageAnchor', blue, { paragraphId: gantryParagraph(source).id }),
    session => {
      const target = gantryParagraph(session);
      assert.equal(target.runs[0].image?.drawingId, blue.drawingId);
      assert.equal(pictureParagraph(session, originalParagraph.text).runs.some(run => run.image?.drawingId === blue.drawingId), false);
      assert.equal(target.text, gantryParagraph(source).text);
      assert.deepEqual(gantryBlue(session), blue);
    });
  assert.deepEqual(unzipSync(bytes)['word/_rels/document.xml.rels'], unzipSync(readFileSync(fixture('docx', gantryFixture)))['word/_rels/document.xml.rels']);
  writeResult('docx-24-moved-anchor.docx', bytes);
});

test('DOCX-E176 swaps only neighboring layers on the same plane and retains all picture geometry', () => {
  const before = open('docx', gantryFixture);
  const blue = gantryBlue(before);
  const red = gantryMarker(before, 'Red');
  const green = gantryMarker(before, 'Green');
  const bytes = nativeChange('docx', gantryFixture, wordPictureCommand('shiftImageLayer', blue,
    { direction: 'forward', peerIds: [blue.drawingId, red.drawingId, green.drawingId] }), session => {
      assert.deepEqual(gantryBlue(session), { ...blue, anchor: { ...blue.anchor, relativeHeight: 200 } });
      assert.deepEqual(gantryMarker(session, 'Red'), { ...red, anchor: { ...red.anchor, relativeHeight: 100 } });
      assert.deepEqual(gantryMarker(session, 'Green'), green);
      assert.deepEqual(gantryPicture(session, 'Grey background reference'), gantryPicture(before, 'Grey background reference'));
    });
  writeResult('docx-24-adjacent-layer.docx', bytes);
});

const reviewFixture = 25;
const valveReviewParagraphs = state => state.blocks.filter(block => block.type === 'paragraph');
const valveReviewRows = state => state.blocks.find(block => block.type === 'table').rows
  .map(row => row.cells[0].blocks[0].text);
const valveReviewState = (session, reviewMode) => session.preview({ reviewMode }).word;
const valveFormat = state => valveReviewParagraphs(state).find(p => p.text === 'Panel status convention').paragraphFormat.alignment;
const valveBold = state => valveReviewParagraphs(state).find(p => p.text.includes('retained verification marker'))
  .runs.find(run => run.text === 'signal plate').bold === true;

test('DOCX-R061 accepts review marks only in a scratch projection and restores final paragraph and row structure', async () => {
  const session = open('docx', reviewFixture);
  const source = readFileSync(fixture('docx', reviewFixture));
  const project = await reader('docx', reviewFixture);
  const final = (await project({ reviewMode: 'final' })).word;
  const paragraphs = valveReviewParagraphs(final);
  assert.equal(paragraphs.find(p => p.text.startsWith('The transfer opens')).text,
    'The transfer opens at Midday window 11:45 after the upstream gauge settles.');
  assert.ok(paragraphs.some(p => p.text === 'Joined instruction begins and ends at the isolation seal.'));
  assert.ok(paragraphs.some(p => p.text === 'Route instruction begins '));
  assert.ok(paragraphs.some(p => p.text === 'and ends beside the status lamp.'));
  assert.deepEqual(valveReviewRows(final), ['Verification point', 'Inlet pressure', 'Added downstream inspection', 'Seal record']);
  assert.equal(valveFormat(final), 'right');
  assert.equal(valveBold(final), true);
  assert.equal(paragraphs.find(p => p.text === 'Release Check Register').paragraphFormat.pageBreakBefore, true);
  assert.equal(final.comments[0].text, 'Keep the signed card with the inspection photographs.');
  assert.deepEqual(final.revisions.map(item => item.id).sort(), ['410', '411', '412', '413', '414', '415', '416', '417']);
  assert.deepEqual(valveReviewState(session, 'final').blocks, final.blocks);
  assert.equal(session.state().revision, 0);
  assert.equal(Buffer.from(session.readPart('word/document.xml')).toString(), packagePart(source, 'word/document.xml'));
  assert.equal(Buffer.from(session.readPart('word/comments.xml')).toString(), packagePart(source, 'word/comments.xml'));
});

test('DOCX-R062 rejects review marks only in a scratch projection and restores original block and formatting semantics', async () => {
  const project = await reader('docx', reviewFixture);
  const original = (await project({ reviewMode: 'original' })).word;
  const paragraphs = valveReviewParagraphs(original);
  assert.equal(paragraphs.find(p => p.text.startsWith('The transfer opens')).text,
    'The transfer opens at Dawn window 06:10 after the upstream gauge settles.');
  assert.ok(paragraphs.some(p => p.text === 'Joined instruction begins '));
  assert.ok(paragraphs.some(p => p.text === 'and ends at the isolation seal.'));
  assert.ok(paragraphs.some(p => p.text === 'Route instruction begins and ends beside the status lamp.'));
  assert.deepEqual(valveReviewRows(original), ['Verification point', 'Inlet pressure', 'Retired bypass entry', 'Seal record']);
  assert.equal(valveFormat(original), 'left');
  assert.equal(valveBold(original), false);
  assert.equal(original.revisions.length, 8);
  const loaded = open('docx', 5);
  assert.equal(valveReviewState(loaded, 'markup').revisions.length, 2);
  const before = valveReviewParagraphs(valveReviewState(loaded, 'original')).map(p => p.text);
  const after = valveReviewParagraphs(valveReviewState(loaded, 'final')).map(p => p.text);
  assert.notDeepEqual(before, after);
  assert.equal(loaded.state().revision, 0);
});

test('DOCX-R063 projects exact author marks on inline text, paragraph boundaries, formatting and structural table locations', () => {
  const state = valveReviewState(open('docx', reviewFixture), 'markup');
  const paragraphs = valveReviewParagraphs(state);
  const transfer = paragraphs.find(p => p.text.startsWith('The transfer opens'));
  assert.deepEqual(transfer.runs.filter(run => run.revision).map(({ text, revision }) => [text, revision.id, revision.author, revision.type]), [
    ['Dawn window 06:10', '410', 'Marta Chen', 'delete'],
    ['Midday window 11:45', '411', 'Luis Reed', 'insert'],
  ]);
  assert.deepEqual(paragraphs.find(p => p.text === 'Joined instruction begins ').reviewMarkers, [
    { id: '412', type: 'paragraph-delete', author: 'Marta Chen', date: '2026-05-18T13:30:00Z' }]);
  assert.deepEqual(paragraphs.find(p => p.text === 'Route instruction begins ').reviewMarkers, [
    { id: '416', type: 'paragraph-insert', author: 'Luis Reed', date: '2026-05-18T13:30:00Z' }]);
  assert.deepEqual(paragraphs.find(p => p.text === 'Panel status convention').reviewMarkers, [
    { id: '415', type: 'paragraph-format', author: 'Luis Reed', date: '2026-05-18T13:30:00Z' }]);
  assert.deepEqual(paragraphs.find(p => p.text.includes('retained verification marker')).runs.find(run => run.text === 'signal plate').reviewMarkers, [
    { id: '417', type: 'run-format', author: 'Marta Chen', date: '2026-05-18T13:30:00Z' }]);
  const rows = state.blocks.find(block => block.type === 'table').rows;
  assert.deepEqual(rows.slice(2, 4).map(row => row.reviewMarkers[0].type), ['row-insert', 'row-delete']);
});

const batchReviewFixture = 26;
const pendingWordRevisions = session => session.preview().word.revisions.map(item => item.id);
const batchWordReview = (scope, resolution) => ({ kind: 'word.resolveRevisions', scope, resolution });
const resolveWordReview = (revisionId, resolution) => ({ kind: 'word.resolveRevision', revisionId, resolution });
const revisionSelection = () => ({
  start: { paragraphId: 'word:para:00000130', offset: 77 },
  end: { paragraphId: 'word:para:00000131', offset: 35 },
});
function assertWordBatchPreserved(session) {
  const input = readFileSync(fixture('docx', batchReviewFixture));
  for (const part of ['word/comments.xml', 'word/_rels/document.xml.rels']) {
    assert.equal(Buffer.from(session.readPart(part)).toString(), packagePart(input, part));
  }
  const state = session.preview().word;
  assert.equal(state.comments.length, 1);
  assert.equal(state.bookmarks.filter(mark => mark.name === 'SignedCardReference').length, 1);
  assert.deepEqual(state.blocks.find(block => block.type === 'table').rows.map(row => row.cells[0].blocks[0].text),
    open('docx', batchReviewFixture).preview().word.blocks.find(block => block.type === 'table').rows.map(row => row.cells[0].blocks[0].text));
}

test('DOCX-E255 accepts an exact author in a single native edit and handles the author’s paired move once', () => {
  const output = nativeChange('docx', batchReviewFixture, batchWordReview({ author: 'Marta Chen' }, 'accept'), (session, source, reopened) => {
    assert.deepEqual(pendingWordRevisions(session).sort(), ['611', '613', '614', '632', '637']);
    assert.ok(session.preview().word.revisions.some(item => item.author === 'marta chen'));
    if (!reopened) assert.equal(session.state().revision, 1);
    assertWordBatchPreserved(session);
    const xml = Buffer.from(session.readPart('word/document.xml')).toString();
    assert.equal((xml.match(/the counterweight transfer/giu) ?? []).length, 1);
    assert.doesNotMatch(xml, /RelocatedCounterweightNote/gu);
  });
  writeResult('docx-26-author-batch.docx', output);
});

test('DOCX-E256 rejects only intersecting revisions across paragraphs and resolves a partial hit as a whole change', () => {
  const scope = { range: revisionSelection() };
  const output = nativeChange('docx', batchReviewFixture, batchWordReview(scope, 'reject'), session => {
    assert.deepEqual(pendingWordRevisions(session).sort(), ['610', '614', '621', '623', '632', '637']);
    assertWordBatchPreserved(session);
    const xml = Buffer.from(session.readPart('word/document.xml')).toString();
    assert.match(xml, /<w:t[^>]*>Use the west access door\. <\/w:t>/u);
    assert.doesNotMatch(xml, /w:id="61[123]"/u);
  });
  const reversed = open('docx', batchReviewFixture);
  reversed.apply(batchWordReview({ range: { start: scope.range.end, end: scope.range.start } }, 'reject'));
  assert.deepEqual(reversed.readPart('word/document.xml'),
    createDocxDocumentSession('reversed.docx', output).readPart('word/document.xml'));
  const collapsed = open('docx', batchReviewFixture);
  assert.equal(collapsed.apply(batchWordReview({ range: { start: scope.range.start, end: scope.range.start } }, 'reject')).changed, false);
  const boundary = open('docx', batchReviewFixture);
  const sourceParagraph = boundary.preview().word.blocks.find(item => item.id === scope.range.start.paragraphId);
  const beforeFirst = sourceParagraph.runs.findIndex(run => run.revision?.id === '610');
  assert.ok(beforeFirst > 0);
  const stop = sourceParagraph.runs.slice(0, beforeFirst).reduce((length, run) => length + run.text.length, 0);
  const edge = { paragraphId: sourceParagraph.id, offset: stop };
  assert.equal(boundary.apply(batchWordReview({ range: { start: { ...edge, offset: stop - 2 }, end: edge } }, 'reject')).changed, false);
  assert.throws(() => collapsed.apply(batchWordReview({ range: { start: { ...edge, offset: 9000 }, end: scope.range.end } }, 'reject')),
    /source paragraph position/u);
  assert.equal(collapsed.state().revision, 0);
  writeResult('docx-26-selection-batch.docx', output);
});

test('DOCX-E256 DOCX-E257 a range intersecting only the nonrepresentative destination member rejects the whole move', () => {
  const output = nativeChange('docx', batchReviewFixture, session => {
    const block = session.preview().word.blocks.find(item =>
      item.type === 'paragraph' && item.runs.some(run => run.revision?.id === '639'));
    assert.ok(block);
    const range = { start: { paragraphId: block.id, offset: 0 }, end: { paragraphId: block.id, offset: 5 } };
    return batchWordReview({ range }, 'reject');
  }, session => {
    assert.deepEqual(pendingWordRevisions(session).sort(), ['610', '611', '612', '613', '614', '621', '623']);
    assertWordBatchPreserved(session);
    assert.equal(session.preview().word.blocks.filter(item => item.type === 'paragraph'
      && item.text === 'Inspect the downstream hinge for movement.').length, 1);
  });
  writeResult('docx-26-destination-member-selection.docx', output);
});

test('DOCX-E257 either move side and a nonrepresentative run drive the same native paragraph and inline results', () => {
  const batch = (first, second) => ({ kind: 'document.batch', commands: [
    resolveWordReview(first, 'accept'), resolveWordReview(second, 'reject'),
  ] });
  const output = nativeChange('docx', batchReviewFixture, batch('621', '637'), session => {
    assert.deepEqual(pendingWordRevisions(session).sort(), ['610', '611', '612', '613', '614']);
    assertWordBatchPreserved(session);
    const xml = Buffer.from(session.readPart('word/document.xml')).toString();
    assert.doesNotMatch(xml, /<w:move(?:From|To)/u);
    assert.match(xml, /Destination Positions[\s\S]*the counterweight transfer/u);
    assert.match(xml, /Inspect the downstream hinge[\s\S]*Destination Positions/u);
  });
  const equivalent = open('docx', batchReviewFixture);
  equivalent.apply(batch('623', '634'));
  assert.deepEqual(equivalent.readPart('word/document.xml'), createDocxDocumentSession('same.docx', output).readPart('word/document.xml'));
  writeResult('docx-26-paired-moves.docx', output);
});

test('DOCX-E257 native resolution handles endpoints in different paragraphs and restores deleted run text', () => {
  const input = readFileSync(fixture('docx', batchReviewFixture));
  const entries = unzipSync(input);
  const xml = Buffer.from(entries['word/document.xml']).toString();
  const end = /<w:moveFromRangeEnd\b[^>]*w:id="630"[^>]*\/>/u;
  const member = /(<w:moveFrom\b[^>]*w:id="634"[^>]*>)([\s\S]*?)(<\/w:moveFrom>)/u;
  const endMarker = xml.match(end)?.[0];
  assert.ok(endMarker && member.test(xml));
  const changed = xml.replace(end, '').replace(member, (_, start, contents, stop) =>
    start + contents.replace(/<(\/?)w:t(?=[\s>])/gu, '<$1w:delText') + stop + endMarker);
  entries['word/document.xml'] = Buffer.from(changed);
  const session = createDocxDocumentSession('cross-paragraph.docx', zipSync(entries));
  assert.equal(session.preview().word.revisions.find(item => item.id === '632').pairedRevisionId, '637');
  session.apply(resolveWordReview('634', 'reject'));
  const output = Buffer.from(session.readPart('word/document.xml')).toString();
  assert.doesNotMatch(output, /RelocatedInspectionSteps|w:id="63[0-9]"/u);
  assert.match(output, /<w:t[^>]*>Photograph the handwheel before leaving the platform\.<\/w:t>/u);
  assert.ok(session.preview().word.revisions.some(item => item.id === '621'));
  assertWordBatchPreserved(session);
  assert.ok(session.undo());
  assert.equal(session.preview().word.revisions.find(item => item.id === '637').pairedRevisionId, '632');
});

test('DOCX-E257 a missing move destination endpoint leaves the source package and undo stack unchanged', () => {
  const entries = unzipSync(readFileSync(fixture('docx', batchReviewFixture)));
  const xml = Buffer.from(entries['word/document.xml']).toString();
  entries['word/document.xml'] = Buffer.from(xml.replace(/<w:moveToRangeEnd\b[^>]*w:id="622"[^>]*\/>/u, ''));
  const opened = createDocxDocumentSession('incomplete.docx', zipSync(entries));
  const body = opened.readPart('word/document.xml');
  assert.equal(opened.preview().word.revisions.find(item => item.id === '621').pairedRevisionId, undefined);
  assert.throws(() => opened.apply(resolveWordReview('621', 'accept')), /no conforming source\/destination pair/u);
  assert.equal(opened.state().revision, 0);
  assert.deepEqual(opened.readPart('word/document.xml'), body);
});

const wordCommentFixture = 27;
const wordComment = (session, id) => session.preview().word.comments.find(comment => comment.id === id);
const wordCommentAnchor = comment => [comment.startParagraphId, comment.startOffset, comment.endParagraphId, comment.endOffset];
const wordCommentParagraph = suffix => 'word:para:270001' + suffix;
const wordCommentDate = '2026-08-28T19:00:00Z';
const wordCommentSelection = { kind: 'word.addComment', startParagraphId: wordCommentParagraph('05'), startOffset: 30,
  endParagraphId: wordCommentParagraph('05'), endOffset: 65, author: 'Nora Lew', date: wordCommentDate,
  text: 'Check the spoken relay and waybill wording.' };
const wordCommentReply = { kind: 'word.replyComment', commentId: '42', author: 'Nora Lew', date: wordCommentDate,
  text: 'I checked the release sheet identifier against the register.' };
function nativeWordCommentChange(session, command) {
  const before = session.state().revision;
  const result = session.apply(command);
  assert.equal(result.revision, before + 1);
  assert.ok(result.changedNodeIds.length);
  return result;
}

test('DOCX-R064 projects the imported anchor endpoints and reference-only points from document source', () => {
  const opened = open('docx', wordCommentFixture);
  const p1 = wordCommentParagraph('05');
  assert.deepEqual(wordCommentAnchor(wordComment(opened, '42')), [p1, 25, p1, 73]);
  assert.deepEqual(wordCommentAnchor(wordComment(opened, '14')), [p1, 55, p1, 93]);
  assert.deepEqual(wordCommentAnchor(wordComment(opened, '7')), [wordCommentParagraph('0D'), 20, wordCommentParagraph('0E'), 21]);
  assert.equal(wordComment(opened, '7').resolved, true);
  assert.equal(wordComment(opened, '14').resolved, true);
  assert.equal(wordComment(opened, '43').replyToCommentId, '42');
  const parts = unzipSync(readFileSync(fixture('docx', wordCommentFixture)));
  const body = 'word/document.xml';
  parts[body] = Buffer.from(Buffer.from(parts[body]).toString().replace(/<w:commentRange(?:Start|End)\b[^>]*w:id="90"[^>]*\/\s*>/gu, ''));
  const referenceOnly = createDocxDocumentSession('reference-only.docx', zipSync(parts));
  const point = wordComment(referenceOnly, '90');
  assert.deepEqual(wordCommentAnchor(point), [wordCommentParagraph('0B'), 32, wordCommentParagraph('0B'), 32]);
  assert.equal(point.referenceOffset, 32);
  nativeWordCommentChange(referenceOnly, { ...wordCommentReply, commentId: '90' });
  const pointReply = wordComment(referenceOnly, '91');
  assert.equal(pointReply.replyToCommentId, '90');
  assert.deepEqual(wordCommentAnchor(pointReply), wordCommentAnchor(point));
});

test('DOCX-E244 splits the exact selected Word runs with their formatting, across overlapping imported anchors', () => {
  const session = open('docx', wordCommentFixture);
  const source = () => session.preview().word.blocks.find(block => block.id === wordCommentSelection.startParagraphId);
  const before = source().text;
  nativeWordCommentChange(session, wordCommentSelection);
  const note = wordComment(session, '91');
  assert.deepEqual(wordCommentAnchor(note), [source().id, 30, source().id, 65]);
  assert.equal(before.slice(note.startOffset, note.endOffset), 'relay card and read back the signed');
  assert.equal(source().text, before);
  const styles = source().runs.filter(run => run.text).map(run => [run.text, Boolean(run.bold), Boolean(run.italic)]);
  assert.ok(styles.some(([text, bold]) => text === 'relay card' && bold), JSON.stringify(styles));
  assert.ok(styles.some(([text, , italic]) => text === 'the signed' && italic), JSON.stringify(styles));
  assert.ok(session.undo());
  assert.equal(wordComment(session, '91'), undefined);
  assert.ok(session.redo());
  const output = session.save();
  const fresh = createDocxDocumentSession('comment-reopened.docx', output);
  assert.deepEqual(wordCommentAnchor(wordComment(fresh, '91')), wordCommentAnchor(note));
  assert.deepEqual(wordCommentAnchor(wordComment(fresh, '42')), [source().id, 25, source().id, 73]);
  assert.deepEqual(wordCommentAnchor(wordComment(fresh, '14')), [source().id, 55, source().id, 93]);
  writeResult('docx-27-exact-comment.docx', output);
});

test('DOCX-E244 keeps both source positions of a reversed selection across two paragraphs', () => {
  const session = open('docx', wordCommentFixture);
  nativeWordCommentChange(session, { ...wordCommentSelection, startParagraphId: wordCommentParagraph('0E'),
    startOffset: 19, endParagraphId: wordCommentParagraph('0D'), endOffset: 27 });
  const fresh = createDocxDocumentSession('span-saved.docx', session.save());
  assert.deepEqual(wordCommentAnchor(wordComment(fresh, '91')), [wordCommentParagraph('0D'), 27, wordCommentParagraph('0E'), 19]);
  assert.deepEqual(wordCommentAnchor(wordComment(fresh, '7')), [wordCommentParagraph('0D'), 20, wordCommentParagraph('0E'), 21]);
});

test('DOCX-E244 DOCX-E245 retains server-stamped comment dates in document edit history', async () => {
  const copy = join(work, 'word-comment-timestamps.docx');
  copyFileSync(fixture('docx', wordCommentFixture), copy);
  const { id } = await runtime.dispatch('document.open', { workspace: workspace.id, path: copy });
  await runtime.dispatch('document.mode', { id, edit: true });
  const { date: _rootDate, ...selection } = wordCommentSelection;
  const { date: _replyDate, ...reply } = wordCommentReply;
  await runtime.dispatch('document.command', { id, command: selection });
  await runtime.dispatch('document.command', { id, command: reply });
  const stamps = runtime.store.read().documents.find(document => document.id === id).history.map(operation => operation.date);
  assert.equal(stamps.length, 2);
  assert.ok(stamps.every(date => typeof date === 'string' && !Number.isNaN(Date.parse(date))));
  await runtime.dispatch('document.command', { id, direction: 'undo' });
  await runtime.dispatch('document.command', { id, direction: 'redo' });
  const saved = (await runtime.dispatch('document.preview', { id })).content.word.comments;
  assert.deepEqual(saved.filter(comment => ['91', '92'].includes(comment.id)).map(comment => comment.date), stamps);
});

test('DOCX-E245 DOCX-E246 DOCX-E247 DOCX-E248 preserves native reply aliases and resolves, reopens and deletes one thread', () => {
  const session = open('docx', wordCommentFixture);
  const independent = wordComment(session, '90');
  const { resolved: _, ...crossing } = wordComment(session, '14');
  const crossingReply = wordComment(session, '18');
  const independentPart = session.readPart('word/styles.xml');
  nativeWordCommentChange(session, wordCommentSelection);
  nativeWordCommentChange(session, wordCommentReply);
  const alias = wordComment(session, '92');
  assert.equal(alias.replyToCommentId, '42');
  assert.equal(alias.text, wordCommentReply.text);
  assert.ok(alias.durableId);
  assert.deepEqual(wordCommentAnchor(alias), wordCommentAnchor(wordComment(session, '42')));
  const xml = (part = 'document') => Buffer.from(session.readPart(`word/${part}.xml`)).toString();
  assert.match(xml(), /<w:commentRangeStart\b[^>]*w:id="92"/u);
  assert.match(xml(), /<w:commentRangeEnd\b[^>]*w:id="92"/u);
  assert.match(xml(), /<w:commentReference\b[^>]*w:id="92"/u);
  assert.match(xml('commentsExtended'), /w15:paraIdParent="2700B2A1"/u);
  const body = session.readPart('word/document.xml');
  const resolve = (commentId, resolved) => ({ kind: 'word.setCommentResolved', commentId, resolved });
  assert.deepEqual(nativeWordCommentChange(session, resolve('42', true)).changedParts, ['word/commentsExtended.xml']);
  assert.equal(wordComment(session, '42').resolved, true);
  assert.equal(session.apply(resolve('42', true)).changed, false);
  assert.throws(() => session.apply(wordCommentReply), /Reopen the DOCX comment/u);
  assert.deepEqual(nativeWordCommentChange(session, resolve('14', false)).changedParts, ['word/commentsExtended.xml']);
  assert.equal(Boolean(wordComment(session, '14').resolved), false);
  assert.deepEqual(session.readPart('word/document.xml'), body);
  const stateBytes = session.serialize();
  const reloaded = createDocxDocumentSession('thread-status.docx', stateBytes);
  assert.equal(wordComment(reloaded, '42').resolved, true);
  assert.equal(Boolean(wordComment(reloaded, '14').resolved), false);
  assert.equal(wordComment(reloaded, '92').replyToCommentId, '42');
  writeResult('docx-27-comment-states.docx', stateBytes);

  nativeWordCommentChange(session, { kind: 'word.deleteComment', commentId: '43' });
  assert.equal(wordComment(session, '43'), undefined);
  assert.equal(wordComment(session, '44').replyToCommentId, '42');
  assert.equal(wordComment(session, '92').replyToCommentId, '42');
  assert.deepEqual(wordCommentAnchor(wordComment(session, '42')), wordCommentAnchor(alias));
  assert.ok(session.undo());
  assert.equal(wordComment(session, '43').replyToCommentId, '42');

  nativeWordCommentChange(session, { kind: 'word.deleteComment', commentId: '42' });
  for (const id of ['42', '43', '44', '92']) assert.equal(wordComment(session, id), undefined);
  assert.doesNotMatch(xml(), /<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*w:id="(?:42|43|44|92)"/u);
  assert.deepEqual(wordComment(session, '90'), independent);
  assert.deepEqual(wordComment(session, '14'), crossing);
  assert.deepEqual(wordComment(session, '18'), crossingReply);
  assert.deepEqual(session.readPart('word/styles.xml'), independentPart);
  assert.ok(session.undo());
  assert.equal(wordComment(session, '42').resolved, true);
  assert.equal(wordComment(session, '92').replyToCommentId, '42');
  assert.ok(session.redo());
  const output = session.save();
  const fresh = createDocxDocumentSession('thread-deleted.docx', output);
  assert.deepEqual(fresh.preview().word.comments.map(comment => comment.id), ['90', '14', '18', '7', '91']);
  writeResult('docx-27-one-thread-deleted.docx', output);
});

test('DOCX-R065 reads authored table semantics and follows native footnote IDs through body and table order', () => {
  const fixtures = [
    ['docx-29-gate-signal-handoff-accessible-order.docx', ['7', '18', '41']],
    ['docx-29-independent-id-order-variant.docx', ['41', '7', '18']],
  ];
  for (const [name, noteIds] of fixtures) {
    const model = open('docx', '__echoink_document_fixtures__/docx/' + name).preview().word;
    const table = model.blocks.find(block => block.type === 'table');
    assert.equal(table.caption, 'Signal verification register');
    assert.match(table.description, /two readout checks/u);
    assert.deepEqual(table.rows.map(row => row.repeatHeader === true), [true, true, ...Array(25).fill(false)]);
    const text = cell => cell.blocks.map(block => block.text).join('');
    assert.deepEqual(table.rows[0].cells.map(cell => [text(cell), cell.colSpan ?? 1, cell.verticalMerge ?? null]), [
      ['Handoff field', 1, 'restart'], ['Readout evidence', 2, null], ['Release state', 1, 'restart'],
    ]);
    assert.deepEqual(table.rows[1].cells.filter(cell => cell.verticalMerge !== 'continue').map(text), ['Shift log', 'Door indicator']);
    assert.deepEqual(model.outline.map(item => item.text), ['1. Verification sequence', '2. Final handoff']);
    const flatten = blocks => blocks.flatMap(block => block.type === 'paragraph' ? [block]
      : block.type === 'table' ? block.rows.flatMap(row => row.cells.flatMap(cell => flatten(cell.blocks))) : []);
    const references = flatten(model.blocks).flatMap(paragraph => paragraph.runs.flatMap(run => run.noteReference
      ? [{ paragraphId: paragraph.id, noteId: run.noteReference.noteId }] : []));
    assert.deepEqual(references.map(item => item.paragraphId), ['word:para:29A00003', 'word:para:29A000BA', 'word:para:29A00008']);
    assert.deepEqual(references.map(item => item.noteId), noteIds);
    const inOrder = noteIds.map(id => model.footnotes.find(note => note.id === id));
    assert.deepEqual(inOrder.map(note => note.blocks.length), [2, 1, 1]);
    assert.deepEqual(inOrder.map(note => note.text.trim().split(' ').slice(0, 4).join(' ')),
      ['Verify the flag from', 'A cleared indicator is', 'Retain the original paper']);
  }
});

const compareWordPaths = ['original', 'revised'].map(role => join(source, '__echoink_document_fixtures__', 'docx',
  'docx-28-auxiliary-relay-' + role + '.docx'));

async function wordComparisonPair(tag, tracking = false) {
  const copies = compareWordPaths.map((path, index) => {
    const copy = join(work, tag + '-' + index + '.docx');
    copyFileSync(path, copy);
    return copy;
  });
  const [original, revised] = await Promise.all(copies.map(path => runtime.dispatch('document.open', { workspace: workspace.id, path })));
  if (tracking) {
    await runtime.dispatch('document.mode', { id: original.id, edit: true });
    await runtime.dispatch('document.command', { id: original.id, command: { kind: 'word.setTrackChanges', enabled: true } });
  }
  const compare = (granularity = 'word') => runtime.dispatch('document.preview', {
    id: original.id, view: 'compare-docx', referenceId: revised.id, granularity,
  });
  const merge = (plan, changes) => runtime.dispatch('document.command', { id: original.id, revision: plan.document.revision,
    command: { kind: 'word.mergeComparison', referenceId: revised.id, originalRevision: plan.document.revision,
      referenceRevision: plan.reference.revision, ids: changes.map(change => change.id), granularity: 'word' } });
  return { original, revised, copies, compare, merge };
}

test('DOCX-E258 compares separate source packages, preserving independent native spans and both source documents', async () => {
  const pair = await wordComparisonPair('word-comparison-read');
  const before = pair.copies.map(path => readFileSync(path));
  const plan = await pair.compare();
  const { rows, changes } = plan.content;
  assert.deepEqual(changes.map(({ kind }) => kind), ['text', 'text', 'insert-paragraph', 'delete-paragraph', 'run-format', 'paragraph-format', 'text']);
  assert.equal(changes.every(change => change.mergeable), true);
  assert.deepEqual(changes.slice(0, 2).map(({ before, after, left, right }) => [before, after, left.start, left.end, right.end]),
    [['07:30', '08:15', 31, 36, 36], ['blue', 'green', 52, 56, 57]]);
  const schedule = rows[changes[0].row];
  assert.equal(schedule.left.id, 'word:para:28A00005');
  assert.equal(schedule.right.id, 'word:para:28B00005');
  assert.equal(changes[6].before, 'SR-18');
  assert.equal(changes[6].after, 'SR-27');
  assert.ok((await pair.compare('character')).content.changes.length > changes.length);
  await assert.rejects(runtime.dispatch('document.preview', { id: pair.original.id, view: 'compare-docx', referenceId: pair.original.id }), /另一份 DOCX/u);
  assert.equal((await runtime.dispatch('document.status', { id: pair.original.id })).revision, plan.document.revision);
  assert.equal((await runtime.dispatch('document.status', { id: pair.revised.id })).revision, plan.reference.revision);
  for (const [index, path] of pair.copies.entries()) assert.deepEqual(readFileSync(path), before[index]);
});

test('DOCX-E259 applies only chosen DOCX changes, preserves local revisions and writes an undoable native package', async () => {
  for (const tracking of [false, true]) {
    const pair = await wordComparisonPair('word-comparison-' + tracking, tracking);
    if (!tracking) await runtime.dispatch('document.mode', { id: pair.original.id, edit: true });
    const plan = await pair.compare();
    const chosen = plan.content.changes.filter(item => item.before === '07:30' || item.kind === 'run-format');
    assert.equal(chosen.length, 2);
    const source = readFileSync(pair.copies[0]);
    const reference = readFileSync(pair.copies[1]);
    await pair.merge(plan, chosen);
    const status = await runtime.dispatch('document.status', { id: pair.original.id });
    assert.equal(status.revision, plan.document.revision + 1);
    assert.deepEqual(readFileSync(pair.copies[0]), source);
    assert.deepEqual(readFileSync(pair.copies[1]), reference);
    const word = async mode => (await runtime.dispatch('document.preview', { id: pair.original.id, reviewMode: mode })).content.word;
    const final = await word('final');
    const schedule = final.blocks.find(block => block.id === 'word:para:28A00005');
    assert.match(schedule.text, /08:15, then file the blue witness sheet/u);
    assert.ok(schedule.runs.find(run => run.text === '08:15').bold);
    assert.equal(final.blocks.some(block => block.text?.startsWith('Record the seal number')), false);
    assert.equal(final.blocks.some(block => block.text?.startsWith('Temporary desk note')), true);
    const signature = final.blocks.find(block => block.id === 'word:para:28A0000C').runs.find(run => run.text === 'Incoming operator initials');
    assert.equal(signature.bold, true);
    assert.equal(signature.italic, true);
    assert.equal(final.blocks.find(block => block.type === 'table').rows[1].cells[1].blocks[0].text, 'SR-18');
    const raw = await word();
    assert.ok(raw.revisions.find(revision => revision.id === '278' && revision.author === 'Dara Voss'));
    assert.deepEqual(raw.revisions.filter(revision => revision.id !== '278').map(revision => revision.type), tracking ? ['delete', 'insert', 'run-format'] : []);
    await runtime.dispatch('document.command', { id: pair.original.id, direction: 'undo' });
    assert.match((await word('final')).blocks.find(block => block.id === schedule.id).text, /07:30/u);
    await runtime.dispatch('document.command', { id: pair.original.id, direction: 'redo' });
    await runtime.dispatch('document.save', { id: pair.original.id });
    const output = readFileSync(pair.copies[0]);
    const reopened = createDocxDocumentSession('comparison-saved.docx', output);
    assert.ok(reopened.preview().word.revisions.some(revision => revision.id === '278'));
    assert.match(reopened.preview({ reviewMode: 'final' }).word.blocks.find(block => block.id === schedule.id).text, /08:15, then file the blue/u);
    assert.deepEqual(readFileSync(pair.copies[1]), reference);
    for (const part of ['word/header1.xml', 'word/footer1.xml', 'word/styles.xml', 'word/media/image1.png']) {
      assert.deepEqual(unzipSync(output)[part], unzipSync(source)[part], part);
    }
    writeResult(tracking ? 'docx-28-tracked-merge.docx' : 'docx-28-selected-merge.docx', output);
  }
});

test('DOCX-E259 rejects stale comparison actions and writes distant or structural changes through one native AST transaction', async () => {
  const pair = await wordComparisonPair('word-comparison-all', true);
  const plan = await pair.compare();
  await runtime.dispatch('document.mode', { id: pair.revised.id, edit: true });
  await assert.rejects(pair.merge(plan, plan.content.changes), /请重新比对/u);
  assert.equal((await runtime.dispatch('document.status', { id: pair.original.id })).revision, plan.document.revision);
  const fresh = await pair.compare();
  await pair.merge(fresh, fresh.content.changes);
  const store = runtime.store.read().documents.find(document => document.id === pair.original.id);
  const last = store.history.at(-1);
  assert.equal(last.kind, 'word.applyComparisonEdits');
  assert.equal(last.edits.length, 7);
  const session = createDocxDocumentSession('full-comparison.docx', readFileSync(compareWordPaths[0]));
  session.apply({ kind: 'word.setTrackChanges', enabled: true });
  const result = session.apply(last);
  assert.equal(result.revision, 2);
  const word = session.preview().word;
  const changes = word.revisions.filter(revision => revision.paragraphId === 'word:para:28A00005').map(revision => revision.text);
  assert.deepEqual(changes, ['07:30', '08:15', 'blue', 'green']);
  const final = session.preview({ reviewMode: 'final' }).word;
  assert.ok(final.blocks.some(block => block.text?.startsWith('Record the seal number')));
  assert.ok(!final.blocks.some(block => block.text?.startsWith('Temporary desk note')));
  assert.equal(final.blocks.find(block => block.id === 'word:para:28A0000D').paragraphFormat.alignment, 'center');
  assert.equal(final.blocks.find(block => block.type === 'table').rows[1].cells[1].blocks[0].text, 'SR-27');
  assert.equal(session.undo(), true);
  assert.deepEqual(session.preview().word.revisions.map(revision => revision.id), ['278']);
  assert.equal(session.redo(), true);
  writeResult('docx-28-full-merge.docx', session.save());
});

test('DOCX-E252 writes subsequent text edits to revision nodes after the native tracking setting and reopens pending text', () => {
  const source = open('docx', reviewFixture);
  const paragraph = valveReviewParagraphs(valveReviewState(source, 'markup')).find(p => p.text === 'Log each verified reading.');
  const bytes = nativeChange('docx', reviewFixture, { kind: 'document.batch', commands: [
    { kind: 'word.setTrackChanges', enabled: true },
    { kind: 'word.setParagraph', paragraphId: paragraph.id, runs: [{ text: 'Log each verified reading daily.' }],
      revisionAuthor: 'Dot Shaw', revisionDate: '2026-06-10T18:15:00Z' },
  ] }, session => {
    const state = valveReviewState(session, 'markup');
    assert.equal(state.trackChanges, true);
    const marks = state.revisions.filter(revision => revision.author === 'Dot Shaw');
    assert.deepEqual(marks.map(revision => [revision.type, revision.text]), [['insert', ' daily']]);
    assert.equal(marks[0].paragraphId, paragraph.id);
    assert.ok(valveReviewParagraphs(valveReviewState(session, 'final')).some(p => p.text === 'Log each verified reading daily.'));
    assert.ok(valveReviewParagraphs(valveReviewState(session, 'original')).some(p => p.text === 'Log each verified reading.'));
  });
  assert.match(packagePart(bytes, 'word/settings.xml'), /<w:trackRevisions\s*\/>/u);
  assert.match(packagePart(bytes, 'word/document.xml'), /<w:ins\b[^>]*w:author="Dot Shaw"[^>]*>[\s\S]*?<w:t\b[^>]*> daily<\/w:t>/u);
  writeResult('docx-25-native-track.docx', bytes);
});

test('DOCX-E252 stamps a runtime tracked edit once and preserves its original date when reopening history', async () => {
  const storage = join(area, 'word-review-history');
  const path = join(work, 'review-runtime-history.docx');
  copyFileSync(fixture('docx', reviewFixture), path);
  let engine = new RunningTree(storage);
  try {
    const local = await engine.dispatch('workspace.add', { path: work });
    const { id } = await engine.dispatch('document.open', { workspace: local.id, path });
    const state = async () => (await engine.dispatch('document.preview', { id })).content.word;
    const paragraph = valveReviewParagraphs(await state()).find(item => item.text === 'Log each verified reading.');
    await engine.dispatch('document.mode', { id, edit: true });
    await engine.dispatch('document.command', { id, command: { kind: 'document.batch', commands: [
      { kind: 'word.setTrackChanges', enabled: true },
      { kind: 'word.setParagraph', paragraphId: paragraph.id, runs: [{ text: 'Log each verified reading daily.' }] },
    ] } });
    const mark = (await state()).revisions.find(item => item.author === 'mokrew');
    assert.equal(mark?.text, ' daily');
    assert.equal(new Date(mark.date).toISOString(), mark.date);
    await engine.close();
    engine = new RunningTree(storage);
    const restored = (await state()).revisions.find(item => item.author === 'mokrew');
    assert.deepEqual(restored, mark);
  } finally { await engine.close() }
});

for (const [id, resolution, revisionId, remainingId, text] of [
  ['E253', 'accept', '411', '410', 'Midday window 11:45'],
  ['E254', 'reject', '410', '411', 'Dawn window 06:10'],
]) {
  test('DOCX-' + id + ' ' + resolution + ' one inline revision through native commands and preserve its neighboring revision', () => {
    const bytes = nativeChange('docx', reviewFixture, { kind: 'word.resolveRevision', revisionId, resolution }, session => {
      const markup = valveReviewState(session, 'markup');
      assert.equal(markup.revisions.some(revision => revision.id === revisionId), false);
      assert.equal(markup.revisions.some(revision => revision.id === remainingId), true);
      const paragraph = valveReviewParagraphs(markup).find(p => p.text.startsWith('The transfer opens'));
      assert.equal(paragraph.runs.find(run => run.text === text)?.revision, undefined);
      assert.equal(paragraph.runs.find(run => run.revision?.id === remainingId)?.revision?.id, remainingId);
    });
    const xml = packagePart(bytes, 'word/document.xml');
    assert.ok(!xml.includes('w:id="' + revisionId + '"'));
    assert.ok(xml.includes('w:id="' + remainingId + '"'));
    assert.equal(packagePart(bytes, 'word/comments.xml'), packagePart(readFileSync(fixture('docx', reviewFixture)), 'word/comments.xml'));
    writeResult('docx-25-' + resolution + '.docx', bytes);
  });
}

const relayStoryFixture = 22;
const relayStory = (session, section, story, type = 'default') =>
  session.preview().word.sections[section][story === 'header' ? 'headers' : 'footers'].find(item => item.type === type);
const relayCommand = (action, more = {}) => ({
  kind: 'word.editPageStory', sectionId: 'word:section:1', story: 'footer', type: 'default', action, ...more,
});
const readRelay = (session, part) => Buffer.from(session.readPart(part)).toString();

test('DOCX-E135/E136 edit the selected header or footer part without replacing its ordinary formatting or fields', () => {
  nativeChange('docx', relayStoryFixture, relayCommand('setText', { story: 'header', paragraph: 0, slot: 1, text: 'field verification' }),
    (session, source, saved) => {
      assert.deepEqual(relayStory(session, 1, 'header').textParagraphs, [['Cabinet inspection · ', 'field verification']]);
      assert.match(readRelay(session, 'word/header2.xml'), /<w:b\s*\/>[\s\S]+Cabinet inspection/u);
      if (!saved) assert.equal(readRelay(session, 'word/footer1.xml'), packagePart(source, 'word/footer1.xml'));
    });
  nativeChange('docx', relayStoryFixture, relayCommand('setText', { paragraph: 0, slot: 1, text: ' · Inspection sheets ' }),
    (session, source, saved) => {
      const original = relayStory(session, 0, 'footer');
      const changed = relayStory(session, 1, 'footer');
      assert.notEqual(changed.partPath, original.partPath);
      assert.equal(changed.inherited, false);
      assert.deepEqual(changed.textParagraphs, [['Service records · ', ' · Inspection sheets ']]);
      const xml = readRelay(session, changed.partPath);
      assert.match(xml, /<w:hyperlink r:id="rId1">/u);
      assert.match(xml, /<w:instrText xml:space="preserve"> NUMPAGES <\/w:instrText>/u);
      assert.match(xml, /<w:fldChar w:fldCharType="end"\s*\/>/u);
      if (!saved) assert.equal(readRelay(session, original.partPath), packagePart(source, original.partPath));
    });
});

test('DOCX-E137 links an independently authored header to the previous section by removing only the local reference', () => {
  nativeChange('docx', relayStoryFixture, relayCommand('link', { story: 'header' }), (session, source, saved) => {
    const previous = relayStory(session, 0, 'header');
    const linked = relayStory(session, 1, 'header');
    assert.equal(linked.inherited, true);
    assert.equal(linked.partPath, previous.partPath);
    assert.deepEqual(linked.textParagraphs, [['Relay inspection · ', 'maintenance engineering']]);
    const sections = readRelay(session, 'word/document.xml').match(/<w:sectPr(?: [^>]*)?>[\s\S]*?<\/w:sectPr>/gu);
    assert.equal(sections.length, 2);
    assert.match(sections[0], /w:headerReference/u);
    assert.doesNotMatch(sections[1], /w:headerReference/u);
    for (const part of ['word/header1.xml', 'word/header2.xml']) if (!saved) {
      assert.equal(readRelay(session, part), packagePart(source, part));
    }
  });
});

test('DOCX-E138 makes an inherited footer independent with byte-exact content and its own internal OPC relationships', () => {
  nativeChange('docx', relayStoryFixture, relayCommand('independent'), (session, source, saved) => {
    const previous = relayStory(session, 0, 'footer');
    const independent = relayStory(session, 1, 'footer');
    assert.equal(independent.inherited, false);
    assert.notEqual(independent.partPath, previous.partPath);
    assert.equal(readRelay(session, independent.partPath), readRelay(session, previous.partPath));
    const rel = part => 'word/_rels/' + basename(part) + '.rels';
    assert.equal(readRelay(session, rel(independent.partPath)), readRelay(session, rel(previous.partPath)));
    assert.match(readRelay(session, rel(independent.partPath)), /TargetMode="External"/u);
    if (!saved) assert.equal(readRelay(session, previous.partPath), packagePart(source, previous.partPath));
  });
});

test('DOCX-E139/E140/E141 persist first and odd/even page options, unique story parts and a separate PAGE field', () => {
  const start = open('docx', relayStoryFixture);
  const underlying = readRelay(start, 'word/footer1.xml');
  const before = start.preview().word;
  assert.equal(before.sections[1].differentFirstPage, false);
  assert.equal(before.evenAndOddHeaders, false);
  for (const command of [
    relayCommand('link', { story: 'header' }),
    relayCommand('independent'),
    relayCommand('setText', { paragraph: 0, slot: 0, text: 'Section checks · ' }),
    relayCommand('firstPage', { enabled: true }),
    relayCommand('setText', { story: 'header', type: 'first', paragraph: 0, slot: 0, text: 'Inspection handover' }),
    relayCommand('oddEven', { enabled: true }),
    relayCommand('setText', { type: 'even', paragraph: 0, slot: 0, text: 'Even inspection folio · ' }),
    relayCommand('insertPageNumber', { type: 'even', paragraph: 0 }),
  ]) assert.ok(start.apply(command).changedNodeIds.length, command.action);
  assert.ok(start.undo());
  assert.doesNotMatch(readRelay(start, relayStory(start, 1, 'footer', 'even').partPath), /w:fldSimple/u);
  assert.ok(start.redo());
  const updated = start.serialize();
  const saved = createDocxDocumentSession('reopened.docx', updated);
  const projected = saved.preview().word;
  assert.equal(projected.sections[0].differentFirstPage, false);
  assert.equal(projected.sections[1].differentFirstPage, true);
  assert.equal(projected.evenAndOddHeaders, true);
  assert.deepEqual(relayStory(saved, 1, 'header', 'first').textParagraphs, [['Inspection handover']]);
  assert.equal(relayStory(saved, 1, 'header').inherited, true);
  assert.equal(readRelay(saved, 'word/footer1.xml'), underlying);
  assert.match(readRelay(saved, relayStory(saved, 1, 'footer').partPath), /Section checks/u);
  const even = relayStory(saved, 1, 'footer', 'even');
  assert.equal(even.pageNumber, 'page');
  assert.deepEqual(even.textParagraphs, [['Even inspection folio · ']]);
  assert.match(readRelay(saved, even.partPath), /<w:fldSimple w:instr=" PAGE ">/u);
  assert.match(readRelay(saved, 'word/settings.xml'), /<w:evenAndOddHeaders\b/u);
  assert.match(readRelay(saved, 'word/document.xml'), /<w:titlePg\b/u);
  writeResult('docx-22-page-stories-saved.docx', updated);
});

const valveLayoutFixture = 21;
const valveTables = session => session.preview().word.blocks.filter(block => block.type === 'table');
const valveCells = table => table.rows.flatMap(row => row.cells);
const valveText = cell => cell.blocks.filter(block => block.type === 'paragraph').map(block => block.text).join(' ');
const valveCell = (table, text) => valveCells(table).find(cell => valveText(cell).startsWith(text));
const valveEdit = (session, kind, values, index = 1) => ({ kind: 'word.' + kind, tableId: valveTables(session)[index].id, ...values });
const borderDeclaration = (collection, side) => {
  const node = collection.children.find(child => child.name === side);
  return Object.fromEntries(node.attributes.map(attribute => [attribute.name, attribute.value]));
};

test('DOCX-P152 keeps the original conflicting table, row exception, cell and diagonal declarations', () => {
  const table = valveTables(open('docx', valveLayoutFixture))[1];
  assert.deepEqual(borderDeclaration(table.borderDeclarations, 'top'), { val: 'single', sz: '12', color: '405A73' });
  assert.deepEqual(borderDeclaration(table.rows[1].rowExceptionProperties.borderDeclarations, 'left'), { val: 'double', sz: '12', color: '71635D' });
  const left = valveCell(table, 'Primary seal check');
  const right = valveCell(table, 'Inspect the longest');
  assert.deepEqual(borderDeclaration(left.borderDeclarations, 'right'), { val: 'nil' });
  assert.deepEqual(borderDeclaration(right.borderDeclarations, 'left'), { val: 'thick', sz: '10', color: 'C85356' });
  assert.deepEqual(borderDeclaration(left.borderDeclarations, 'tl2br'), {
    val: 'single', sz: '8', color: '447799', themeColor: 'accent2', themeTint: '8C', shadow: '1',
  });
});
test('DOCX-E156 splits before the selected row with an editable paragraph and preserves both table grids', () => {
  const authored = valveTables(open('docx', valveLayoutFixture))[1];
  const file = nativeChange('docx', valveLayoutFixture, session => valveEdit(session, 'splitTable', { rowId: valveTables(session)[1].rows[2].id }), session => {
    const [, upper, lower] = valveTables(session);
    assert.equal(upper.id, authored.id);
    assert.notEqual(lower.id, upper.id);
    assert.deepEqual(upper.columnWidths, [90, 150, 80, 95]);
    assert.deepEqual(lower.columnWidths, upper.columnWidths);
    assert.deepEqual(upper.rows.map(row => row.id), authored.rows.slice(0, 2).map(row => row.id));
    assert.deepEqual(lower.rows.map(row => row.id), authored.rows.slice(2).map(row => row.id));
    assert.equal(valveText(lower.rows[0].cells[0]), 'Deferred valve check');
    const blocks = session.preview().word.blocks;
    const offset = blocks.findIndex(block => block.id === upper.id);
    assert.deepEqual([blocks[offset + 1].type, blocks[offset + 1].text, blocks[offset + 2].id], ['paragraph', '', lower.id]);
    assert.deepEqual(borderDeclaration(lower.borderDeclarations, 'insideH'), { val: 'dotted', sz: '6', color: '718697' });
  });
  writeResult('valve-split-table.docx', file);
});
test('DOCX-E158 distributes only the selected rows and preserves equal exact height natively', () => {
  const file = nativeChange('docx', valveLayoutFixture, session => {
    const rows = valveTables(session)[1].rows;
    return valveEdit(session, 'distributeTableRows', { startRowId: rows[1].id, endRowId: rows[2].id });
  }, session => {
    const table = valveTables(session)[1];
    assert.deepEqual(table.rows.map(row => row.height), [26, 52, 52, 32]);
    assert.ok(table.rows.every(row => row.heightRule === 'exact'));
    assert.equal(valveText(table.rows[2].cells[0]), 'Deferred valve check');
  });
  writeResult('valve-distributed-rows.docx', file);
});
test('DOCX-E159 averages a selected column range and keeps other tracks and cell widths intact', () => {
  const file = nativeChange('docx', valveLayoutFixture, session => {
    const [first, second] = valveTables(session)[1].rows[0].cells;
    return valveEdit(session, 'distributeTableColumns', { startCellId: first.id, endCellId: second.id });
  }, session => {
    const table = valveTables(session)[1];
    assert.deepEqual(table.columnWidths, [120, 120, 80, 95]);
    assert.equal(table.width.value, 415);
    assert.equal(table.layout, 'fixed');
    assert.ok(table.rows.every(row => row.cells.every((cell, index) => cell.width.value === table.columnWidths[index])));
  });
  writeResult('valve-distributed-columns.docx', file);
});
test('DOCX-E161 releases fixed tracks and retains proportional cells only when fitting the window', () => {
  for (const mode of ['contents', 'window']) {
    const file = nativeChange('docx', valveLayoutFixture, session => valveEdit(session, 'autoFitTable', { mode }), session => {
      const table = valveTables(session)[1];
      assert.equal(table.layout, 'autofit');
      assert.deepEqual(table.width, mode === 'contents' ? { type: 'auto' } : { type: 'percent', value: 100 });
      assert.deepEqual(table.columnWidths, [0, 0, 0, 0]);
      if (mode === 'contents') {
        assert.ok(valveCells(table).every(cell => cell.width.type === 'auto'));
      } else {
        // The authored 90,150,80,95 pt grid has cumulative edges rounded to 1/50%.
        const edges = [0,1084,2892,3855,5000];
        for (const cell of valveCells(table)) {
          const first = cell.gridColumnIndex;
          const end = first + (cell.colSpan ?? 1);
          assert.deepEqual(cell.width,{type:'percent',value:(edges[end] - edges[first])/50});
        }
      }
      assert.equal(valveText(table.rows[2].cells[0]), 'Deferred valve check');
    });
    writeResult('valve-autofit-' + mode + '.docx', file);
  }
});
test('DOCX-E162 stores the authored row keep setting independently of header and other rows', () => {
  const file = nativeChange('docx', valveLayoutFixture, session => valveEdit(session, 'setTableRowProperties', {
    rowId: valveTables(session)[0].rows[1].id, properties: { cantSplit: true },
  }, 0), session => {
    const table = valveTables(session)[0];
    assert.equal(table.rows[1].cantSplit, true);
    assert.equal(table.rows[0].repeatHeader, true);
    assert.equal(table.rows[2].cantSplit, undefined);
    assert.match(valveText(table.rows[1].cells[1]), /Reading 01:[\s\S]*Reading 12:/u);
  });
  writeResult('valve-keep-row.docx', file);
});
test('DOCX-E163 changes only the four perimeter sides and leaves unrelated border markup intact', () => {
  const original = valveTables(open('docx', valveLayoutFixture))[1];
  const edited = { style: 'double', size: 1.5, color: '#445588' };
  const file = nativeChange('docx', valveLayoutFixture, session => valveEdit(session, 'setTableOuterBorders', { border: edited }), session => {
    const table = valveTables(session)[1];
    for (const side of ['top', 'left', 'bottom', 'right']) assert.deepEqual(table.borders[side], edited);
    for (const side of ['insideH', 'insideV']) assert.deepEqual(borderDeclaration(table.borderDeclarations, side), borderDeclaration(original.borderDeclarations, side));
    assert.deepEqual(table.rows[1].rowExceptionProperties.borderDeclarations, original.rows[1].rowExceptionProperties.borderDeclarations);
    assert.deepEqual(valveCell(table, 'Primary seal check').borderDeclarations, valveCell(original, 'Primary seal check').borderDeclarations);
  });
  writeResult('valve-outer-borders.docx', file);
});

const reservoirFixture = 20;
const reservoirTables = session => session.preview().word.blocks.filter(block => block.type === 'table');
const reservoirTexts = cell => cell.blocks.filter(block => block.type === 'paragraph').map(block => block.text);
const reservoirCell = (table, prefix) => table.rows.flatMap(row => row.cells).find(cell => reservoirTexts(cell).some(text => text.startsWith(prefix)));
const reservoirTask = (session, index, kind, fields = {}) => ({
  kind: 'word.' + kind, tableId: reservoirTables(session)[index].id, ...fields,
});
const reservoirMerge = session => {
  const table = reservoirTables(session)[1];
  return reservoirTask(session, 1, 'mergeTableCells', {
    startCellId: reservoirCell(table, 'North inlet task').id, endCellId: reservoirCell(table, 'Seal clearance').id,
  });
};

test('DOCX-P143 preserves leading and trailing omitted columns and each cell logical position', () => {
  const session = open('docx', reservoirFixture);
  const table = reservoirTables(session)[0];
  assert.deepEqual(table.columnWidths, [90, 110, 105, 115]);
  const [label, first, second] = table.rows;
  assert.deepEqual(label.cells.map(cell => cell.gridColumnIndex), [0, 1, 2, 3]);
  assert.deepEqual([first.gridBefore, first.gridAfter], [1, 1]);
  assert.deepEqual([first.widthBefore, first.widthAfter], [{ type: 'points', value: 90 }, { type: 'points', value: 115 }]);
  assert.deepEqual(first.cells.map(cell => cell.gridColumnIndex), [1, 2]);
  assert.deepEqual([second.gridBefore, second.gridAfter], [2, undefined]);
  assert.deepEqual(second.cells.map(cell => cell.gridColumnIndex), [2, 3]);
});
test('DOCX-P146 parses the nested measurement table as its own stable grid and leaves surrounding paragraphs intact', () => {
  const session = open('docx', reservoirFixture);
  const table = reservoirTables(session)[0];
  const cell = reservoirCell(table, 'Drain component');
  const [before, inner, after] = cell.blocks;
  assert.deepEqual([before.text, inner.type, after.text], ['Drain component measurements', 'table', '']);
  assert.deepEqual(inner.columnWidths, [38, 38]);
  assert.notEqual(inner.id, table.id);
  assert.deepEqual(inner.rows.map(row => row.cells.map(cell => reservoirTexts(cell)[0])), [['Part', 'Gap'], ['Seal', '3 mm']]);
});
test('DOCX-P147 cascades table defaults, row exceptions and individual cell padding in points', () => {
  const session = open('docx', reservoirFixture);
  const table = reservoirTables(session)[0];
  assert.deepEqual(table.cellMargins, { top: 6, right: 8, bottom: 5, left: 9 });
  assert.deepEqual(table.rows[1].rowExceptionProperties.cellMargins, { right: 12, left: 11 });
  assert.deepEqual(reservoirCell(table, 'Inlet result').margins, { top: 6, right: 12, bottom: 13, left: 16 });
  assert.deepEqual(reservoirCell(table, 'Inlet clearance').margins, { top: 6, right: 12, bottom: 5, left: 11 });
});
test('DOCX-P148 reads explicit fixed and AutoFit table modes independently of preferred width', () => {
  const [fixed, auto] = reservoirTables(open('docx', reservoirFixture));
  assert.deepEqual([fixed.layout, fixed.width], ['fixed', { type: 'points', value: 420 }]);
  assert.deepEqual([auto.layout, auto.width], ['autofit', { type: 'auto' }]);
});
test('DOCX-P149 retains row pagination flags for explicit no split, explicit split and inherited default', () => {
  const [fixed, auto] = reservoirTables(open('docx', reservoirFixture));
  assert.deepEqual(fixed.rows.map(row => row.cantSplit), [true, false, undefined, undefined]);
  assert.deepEqual(auto.rows.map(row => row.cantSplit), [undefined, true, undefined, undefined]);
});
test('DOCX-P150 distinguishes repeating header rows from explicit ordinary and inherited default rows', () => {
  const [fixed, auto] = reservoirTables(open('docx', reservoirFixture));
  assert.deepEqual(fixed.rows.map(row => row.repeatHeader), [true, false, undefined, undefined]);
  assert.equal(auto.rows[0].repeatHeader, false);
});
test('DOCX-P153 reads the original direction of a vertical cell independently of adjacent cells', () => {
  const [fixed] = reservoirTables(open('docx', reservoirFixture));
  assert.equal(reservoirCell(fixed, 'Intake').textDirection, 'tbRl');
  assert.equal(reservoirCell(fixed, 'Drain component').textDirection, undefined);
});

test('DOCX-E149 inserts the chosen row and column counts after a native paragraph anchor', () => {
  const bytes = nativeChange('docx', reservoirFixture, session => ({
    kind: 'word.insertTable', rows: 2, columns: 4,
    afterParagraphId: session.preview().word.blocks.find(block => block.text?.startsWith('Insert a follow-up')).id,
  }), session => {
    const blocks = session.preview().word.blocks;
    const anchor = blocks.findIndex(block => block.text?.startsWith('Insert a follow-up'));
    const inserted = blocks[anchor + 1];
    assert.equal(inserted.type, 'table');
    assert.equal(inserted.columnWidths.length, 4);
    assert.deepEqual(inserted.rows.map(row => row.cells.length), [4, 4]);
    assert.ok(inserted.rows.every(row => row.cells.every(cell => reservoirTexts(cell)[0] === '')));
    assert.match(blocks[anchor + 2].text, /^Archive the approved/u);
  });
  writeResult('reservoir-inserted-table.docx', bytes);
});
test('DOCX-E150 inserts a full native row at the selected side and preserves neighbor contents', () => {
  nativeChange('docx', reservoirFixture, session => reservoirTask(session, 1, 'insertTableRow', {
    referenceRowId: reservoirTables(session)[1].rows[0].id, position: 'after',
  }), session => {
    const table = reservoirTables(session)[1];
    assert.equal(table.rows.length, 5);
    assert.deepEqual(table.rows[1].cells.map(cell => reservoirTexts(cell)[0]), ['', '', '']);
    assert.equal(reservoirTexts(table.rows[0].cells[0])[0], 'Work order');
    assert.equal(reservoirTexts(table.rows[2].cells[0])[0], 'North inlet task');
  });
});
test('DOCX-E151 inserts a native column while growing omitted grid positions in sparse rows', () => {
  nativeChange('docx', reservoirFixture, session => {
    const table = reservoirTables(session)[0];
    return reservoirTask(session, 0, 'insertTableColumn', { referenceCellId: reservoirCell(table, 'Equipment').id, gridOffset: 0 });
  }, session => {
    const table = reservoirTables(session)[0];
    assert.deepEqual(table.columnWidths, [90, 90, 110, 105, 115]);
    assert.deepEqual(table.rows[0].cells.map(cell => reservoirTexts(cell)[0]), ['', 'Equipment', 'Measured result', 'Clearance', 'Follow-up']);
    assert.deepEqual(table.rows.slice(1, 3).map(row => [row.gridBefore, row.cells.length]), [[2, 2], [3, 2]]);
    assert.deepEqual([table.width.value, table.rows[1].widthBefore.value], [510, 180]);
  });
});
test('DOCX-E152 deletes the selected native row and preserves the identity of the surrounding rows', () => {
  const before = reservoirTables(open('docx', reservoirFixture))[1];
  nativeChange('docx', reservoirFixture, session => reservoirTask(session, 1, 'deleteTableRow', {
    rowId: reservoirTables(session)[1].rows[2].id,
  }), session => {
    const table = reservoirTables(session)[1];
    assert.deepEqual(table.rows.map(row => row.id), [before.rows[0].id, before.rows[1].id, before.rows[3].id]);
    assert.equal(reservoirCell(table, 'Drain response'), undefined);
  });
});
test('DOCX-E153 deletes an actual logical column and contracts the corresponding sparse row gaps', () => {
  nativeChange('docx', reservoirFixture, session => {
    const table = reservoirTables(session)[0];
    return reservoirTask(session, 0, 'deleteTableColumn', { cellId: reservoirCell(table, 'Equipment').id });
  }, session => {
    const table = reservoirTables(session)[0];
    assert.deepEqual(table.columnWidths, [110, 105, 115]);
    assert.equal(reservoirCell(table, 'Equipment'), undefined);
    assert.deepEqual([table.rows[1].gridBefore, table.rows[1].gridAfter, table.rows[1].widthBefore], [undefined, 1, undefined]);
    assert.deepEqual([table.rows[2].gridBefore, table.rows[2].widthBefore.value, table.width.value], [1, 110, 330]);
  });
});
test('DOCX-E154 merges both dimensions of a rectangular cell selection and keeps all four paragraphs', () => {
  const bytes = nativeChange('docx', reservoirFixture, reservoirMerge, session => {
    const table = reservoirTables(session)[1];
    const top = table.rows[1].cells[0];
    const bottom = table.rows[2].cells[0];
    assert.deepEqual([top.colSpan, top.verticalMerge, top.width.value, bottom.colSpan, bottom.verticalMerge], [2, 'restart', 272, 2, 'continue']);
    assert.deepEqual(reservoirTexts(top), ['North inlet task', 'Gauge reading 4.8 bar', 'Drain response task', 'Seal clearance 3 mm']);
    assert.ok(top.blocks[1].runs.some(run => run.bold));
    assert.deepEqual(reservoirTexts(table.rows[2].cells[1]), ['Maintenance desk']);
  });
  writeResult('reservoir-merged-cells.docx', bytes);
});
test('DOCX-E155 splits an ordinary cell into chosen rows and columns and keeps the adjacent cells spanning them', () => {
  const bytes = nativeChange('docx', reservoirFixture, session => {
    const table = reservoirTables(session)[1];
    return reservoirTask(session, 1, 'splitTableCell', { cellId: reservoirCell(table, 'Field team').id, rows: 2, columns: 2 });
  }, session => {
    const table = reservoirTables(session)[1];
    assert.deepEqual(table.columnWidths, [132, 140, 76, 76]);
    assert.equal(table.rows.length, 5);
    assert.equal(table.rows[0].cells[2].colSpan, 2);
    assert.deepEqual(reservoirTexts(table.rows[1].cells[1]), ['Gauge reading 4.8 bar']);
    assert.deepEqual(reservoirTexts(table.rows[1].cells[2]), ['Field team']);
    assert.deepEqual(reservoirTexts(table.rows[1].cells[3]), ['']);
    assert.deepEqual(table.rows[1].cells.map(cell => cell.verticalMerge), ['restart', 'restart', undefined, undefined]);
    assert.deepEqual(table.rows[2].cells.map(cell => cell.verticalMerge), ['continue', 'continue', undefined, undefined]);
    assert.deepEqual(reservoirTexts(table.rows[3].cells[1]), ['Seal clearance 3 mm']);
  });
  writeResult('reservoir-split-cells.docx', bytes);
  const merged = open('docx', reservoirFixture);
  merged.apply(reservoirMerge(merged));
  const table = reservoirTables(merged)[1];
  merged.apply(reservoirTask(merged, 1, 'splitTableCell', { cellId: table.rows[1].cells[0].id }));
  assert.deepEqual(reservoirTables(merged)[1].rows.slice(1, 3).map(row => row.cells.length), [3, 3]);
  assert.ok(reservoirTexts(reservoirTables(merged)[1].rows[1].cells[0]).includes('Seal clearance 3 mm'));
});
test('DOCX-E157 makes the selected leading row repeat and writes the native header flag', () => {
  nativeChange('docx', reservoirFixture, session => reservoirTask(session, 1, 'setTableRowProperties', {
    rowId: reservoirTables(session)[1].rows[0].id, properties: { repeatHeader: true },
  }), session => {
    assert.equal(reservoirTables(session)[1].rows[0].repeatHeader, true);
    assert.equal(reservoirTables(session)[1].rows[1].repeatHeader, undefined);
  });
});
test('DOCX-E160 stores authored cell margins at the correct logical column within a sparse row', () => {
  nativeChange('docx', reservoirFixture, session => reservoirTask(session, 0, 'setTableCellProperties', {
    cellId: reservoirCell(reservoirTables(session)[0], 'Inlet result').id,
    properties: { margins: { top: 8, right: 14, bottom: 13, left: 20 } },
  }), session => {
    const [table] = reservoirTables(session);
    assert.deepEqual(reservoirCell(table, 'Inlet result').margins, { top: 8, right: 14, bottom: 13, left: 20 });
    assert.deepEqual(reservoirCell(table, 'Inlet clearance').margins, { top: 6, right: 12, bottom: 5, left: 11 });
  });
});
test('DOCX-E164 changes native cell shading independently of surrounding cells', () => {
  nativeChange('docx', reservoirFixture, session => reservoirTask(session, 1, 'setTableCellProperties', {
    cellId: reservoirCell(reservoirTables(session)[1], 'Work order').id, properties: { shading: { pattern: 'clear', fill: '#D6E4C7' } },
  }), session => {
    const table = reservoirTables(session)[1];
    assert.equal(reservoirCell(table, 'Work order').shading.fill, '#D6E4C7');
    assert.equal(reservoirCell(table, 'Measurement').shading, undefined);
  });
});
test('DOCX-E165 changes the native text direction of only the selected cell', () => {
  nativeChange('docx', reservoirFixture, session => reservoirTask(session, 0, 'setTableCellProperties', {
    cellId: reservoirCell(reservoirTables(session)[0], 'Intake').id, properties: { textDirection: 'tbRlV' },
  }), session => {
    const [table] = reservoirTables(session);
    assert.equal(reservoirCell(table, 'Intake').textDirection, 'tbRlV');
    assert.equal(reservoirCell(table, 'Drain component').textDirection, undefined);
    assert.match(session.readPart('word/document.xml').toString(), /<w:textDirection w:val="tbRlV"/u);
  });
});

const pumpFixture = 19;
const pumpParagraph = (session, prefix) => session.preview().word.blocks.find(block => block.text?.startsWith(prefix));
const pumpInstance = (session, id) => session.preview().word.numbering.instances.find(instance => instance.id === id);
const pumpCommand = (session, prefix, action, values = {}, through = prefix) => ({
  kind: 'word.editList', action, startParagraphId: pumpParagraph(session, prefix).id, endParagraphId: pumpParagraph(session, through).id, ...values,
});
const pumpLabels = (session, prefixes) => prefixes.map(prefix => pumpParagraph(session, prefix).listMarker?.text);

test('DOCX-P132 exposes distinct native numbering instances and their shared abstract relationship', () => {
  const session = open('docx', pumpFixture);
  const sheet = session.ast().word.numbering;
  assert.equal(sheet.partPath, 'word/numbering.xml');
  assert.equal(sheet.abstracts.find(abstract => abstract.id === '91').multiLevelType, 'multilevel');
  assert.deepEqual(['201', '202', '203', '204'].map(id => pumpInstance(session, id).abstractId), ['91', '91', '91', '92']);
  assert.deepEqual(['Verify the isolation', 'Begin the external', 'Review the reserve'].map(prefix => pumpParagraph(session, prefix).numberingId), ['201', '202', '203']);
});
test('DOCX-P133 projects an authored level, a start-only override and a full level override independently', () => {
  const session = open('docx', pumpFixture);
  const original = pumpInstance(session, '201');
  assert.deepEqual(original.levels.map(level => [level.index, level.format, level.start]), [
    [0, 'decimal', 1], [1, 'upperLetter', 1], [2, 'lowerRoman', 1],
  ]);
  assert.deepEqual(pumpInstance(session, '202').overrides, [{ index: 0, startOverride: 7 }]);
  assert.equal(pumpInstance(session, '202').levels[0].start, 7);
  const localized = pumpInstance(session, '203').overrides[0];
  assert.deepEqual([localized.index, localized.level.format, localized.level.levelText, localized.level.start], [1, 'chineseCounting', '%2、', 3]);
  assert.deepEqual(pumpParagraph(session, 'Confirm the suction').paragraphFormat.tabStops, [{ position: 48, alignment: 'num' }]);
});
test('DOCX-P134 distinguishes continuous, level-based and explicit restart rules', () => {
  const session = open('docx', pumpFixture);
  assert.deepEqual(pumpLabels(session, ['First inspection', 'Second inspection', 'Third inspection']), ['i.', 'ii.', 'iii.']);
  assert.deepEqual(pumpLabels(session, ['Confirm the suction', 'Check the discharge', 'Record the field']), ['1.A)', '1.B)', '2.A)']);
  assert.deepEqual(pumpLabels(session, ['Verify the isolation', 'Run the monitored', 'Continue the readiness', 'Begin the external', 'Record the standby']),
    ['1.', '2.', '3.', '7.', '8.']);
  assert.equal(pumpInstance(session, '201').levels[2].restartAfterLevel, null);
  assert.equal(pumpInstance(session, '201').levels[1].restartAfterLevel, undefined);
});
test('DOCX-P135 resolves picture markers from the numbering relationship with their authored dimensions', () => {
  const session = open('docx', pumpFixture);
  const asset = 'word/media/commissioning-alert.png';
  const marker = pumpParagraph(session, 'The overnight').listMarker;
  assert.deepEqual([marker.kind, marker.id, marker.resourceId, marker.width, marker.height], ['picture', '26', asset, 9, 9]);
  assert.deepEqual(pumpParagraph(session, 'Review the inventory').listMarker, marker);
  assert.deepEqual([...session.readPart(asset).subarray(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10]);
});
test('DOCX-P136 keeps localized formats and renders their original numbering across an unrelated native list write', () => {
  const source = open('docx', pumpFixture);
  nativeChange('docx', pumpFixture, session => pumpCommand(session, 'Draft note Alpha', 'set', { listType: 'number' }), session => {
    assert.deepEqual(pumpLabels(session, ['一号泵', '二号泵', 'Second inspection']), ['三、', '四、', 'ii.']);
    assert.deepEqual(pumpInstance(session, '203'), pumpInstance(source, '203'));
    assert.match(session.readPart('word/numbering.xml').toString(), /<w:numFmt w:val="chineseCounting"\s*\/>/u);
  });
});
test('DOCX-E106 applies one bullet list to a reversed multi-paragraph selection and preserves local content', () => {
  const bytes = nativeChange('docx', pumpFixture, session => pumpCommand(session, 'Draft note Charlie', 'set', { listType: 'bullet' }, 'Draft note Alpha'), session => {
    const paragraphs = ['Alpha', 'Bravo', 'Charlie'].map(name => pumpParagraph(session, 'Draft note ' + name));
    const id = paragraphs[0].numberingId;
    assert.ok(id);
    assert.ok(paragraphs.every(block => block.numberingId === id && block.listType === 'bullet' && block.listMarker.text === '•'));
    assert.equal(paragraphs[0].paragraphFormat.leftIndent, 7);
    assert.ok(paragraphs[0].runs.some(run => run.text.includes('Essential') && run.bold));
    assert.equal(pumpParagraph(session, 'The signed checklist').numberingId, undefined);
    assert.equal(pumpParagraph(session, 'The overnight').listMarker.kind, 'picture');
  });
  writeResult('operating-bullets-saved.docx', bytes);
});
test('DOCX-E107 joins exactly the selected paragraphs into one new native numbered list', () => {
  const bytes = nativeChange('docx', pumpFixture, session => pumpCommand(session, 'Draft note Bravo', 'set', { listType: 'number' }, 'Draft note Charlie'), session => {
    assert.deepEqual(pumpLabels(session, ['Draft note Alpha', 'Draft note Bravo', 'Draft note Charlie', 'Begin the external']), [undefined, '1.', '2.', '7.']);
    const id = pumpParagraph(session, 'Draft note Bravo').numberingId;
    assert.equal(pumpParagraph(session, 'Draft note Charlie').numberingId, id);
    assert.notEqual(id, '201');
    assert.equal(pumpInstance(session, id).levels.length, 9);
  });
  writeResult('operating-numbered-saved.docx', bytes);
});
test('DOCX-E108 promotes one native level within an existing instance', () => {
  const before = open('docx', pumpFixture).readPart('word/numbering.xml').toString();
  nativeChange('docx', pumpFixture, session => pumpCommand(session, 'Confirm the suction', 'level', { delta: -1 }), session => {
    const block = pumpParagraph(session, 'Confirm the suction');
    assert.deepEqual([block.numberingId, block.numberingLevel, block.listMarker.text, block.paragraphFormat.leftIndent], ['201', 0, '2.', 24]);
    assert.equal(session.readPart('word/numbering.xml').toString(), before);
  });
});
test('DOCX-E109 demotes a list paragraph into its authored lower Roman level', () => {
  nativeChange('docx', pumpFixture, session => pumpCommand(session, 'Confirm the suction', 'level', { delta: 1 }), session => {
    const block = pumpParagraph(session, 'Confirm the suction');
    assert.deepEqual([block.numberingId, block.numberingLevel, block.listMarker.text, block.paragraphFormat.leftIndent], ['201', 2, 'i.', 72]);
    assert.equal(pumpParagraph(session, 'Third inspection').listMarker.text, 'iv.');
    const result = session.apply(pumpCommand(session, 'Confirm the suction', 'level', { delta: 1 }));
    assert.equal(result.changed, false);
  });
});
test('DOCX-E110 continues a later sequence on the nearest preceding numbering instance', () => {
  const before = open('docx', pumpFixture).readPart('word/numbering.xml').toString();
  const bytes = nativeChange('docx', pumpFixture, session => pumpCommand(session, 'Begin the external', 'continue'), session => {
    assert.deepEqual(pumpLabels(session, ['Continue the readiness', 'Begin the external', 'Record the standby', 'Review the reserve']), ['3.', '4.', '5.', '1.']);
    assert.ok(['Begin the external', 'Record the standby'].every(prefix => pumpParagraph(session, prefix).numberingId === '201'));
    assert.equal(session.readPart('word/numbering.xml').toString(), before);
  });
  writeResult('operating-continuation-saved.docx', bytes);
});
test('DOCX-E111 restarts at the specified value using a cloned native instance and start override', () => {
  const bytes = nativeChange('docx', pumpFixture, session => pumpCommand(session, 'Record the standby', 'restart', { start: 12 }), session => {
    const restarted = pumpParagraph(session, 'Record the standby');
    assert.deepEqual(pumpLabels(session, ['Begin the external', 'Record the standby', 'Review the reserve']), ['7.', '12.', '1.']);
    assert.notEqual(restarted.numberingId, '202');
    const instance = pumpInstance(session, restarted.numberingId);
    assert.deepEqual(instance.overrides, [{ index: 0, startOverride: 12 }]);
    assert.equal(instance.abstractId, '91');
    assert.equal(pumpInstance(session, '202').overrides[0].startOverride, 7);
    assert.throws(() => session.apply(pumpCommand(session, 'Record the standby', 'restart', { start: -1 })), /integer between/u);
  });
  writeResult('operating-restart-saved.docx', bytes);
});

test('DOCX-C024 DOCX-E516 compiles numbering drafts and validates each visible list instance', () => {
  const path = fixture('docx', pumpFixture);
  const input = readFileSync(path);
  const session = createDocxDocumentSession(basename(path), input);
  const before = session.ast();
  const commands = [pumpCommand(session, 'Draft note Alpha', 'set', { listType: 'bullet' }),
    pumpCommand(session, 'Record the standby', 'restart', { start: 12 })];
  assert.deepEqual(session.apply({ kind: 'document.batch', commands }).changedParts, ['word/document.xml', 'word/numbering.xml']);
  const snapshot = session.ast();
  const numbering = 'word/numbering.xml';
  assert.equal(before.xmlParts.find(part => part.path === numbering)?.modified, false);
  assert.equal(snapshot.xmlParts.find(part => part.path === numbering)?.modified, true);
  const verify = document => {
    const instances = new Set(document.word.numbering.instances.map(instance => instance.id));
    for (const block of document.word.blocks) {
      if (block.numberingId !== undefined && block.numberingId !== '0') assert.ok(instances.has(block.numberingId), block.id);
    }
    for (const id of ['201', '202', '203']) {
      assert.deepEqual(document.word.numbering.instances.find(instance => instance.id === id),
        before.word.numbering.instances.find(instance => instance.id === id));
    }
  };
  verify(snapshot);
  const compiled = compileDocxArchive(snapshot, new Map(Object.entries(unzipSync(input))));
  assert.deepEqual(unzipSync(compiled), unzipSync(session.serialize()));
  verify(createDocxDocumentSession(basename(path), compiled).ast());
});

const airflowParagraph = (session, prefix) => session.preview().word.blocks.find(block => block.text?.trimStart().startsWith(prefix));

test('DOCX-P116 DOCX-P117 reads independent custom stops, authored leaders and the inherited ruler', () => {
  const session = open('docx', 17);
  const field = airflowParagraph(session, 'Intake A');
  assert.deepEqual(field.paragraphFormat.tabStops, [
    { position: 156.25, alignment: 'decimal', leader: 'dot' }, { position: 284, alignment: 'right', leader: 'underscore' },
    { position: 308, alignment: 'bar', leader: 'none' },
  ]);
  assert.equal(session.preview().word.settings.values.decimalSymbol, ',');
  assert.deepEqual(airflowParagraph(session, 'Editable row').paragraphFormat.tabStops, [
    { position: 144, alignment: 'left', leader: 'hyphen' }, { position: 284, alignment: 'right', leader: 'underscore' },
  ]);
});
test('DOCX-P124 reads every authored paragraph side and the between border shared by adjacent paragraphs', () => {
  const document = open('docx', 17).preview().word;
  const index = document.blocks.findIndex(block => block.text?.startsWith('Observed pressure'));
  const first = document.blocks[index].paragraphFormat.borders;
  const second = document.blocks[index + 1].paragraphFormat.borders;
  assert.deepEqual(first, second);
  for (const side of ['top', 'left', 'bottom', 'right']) assert.deepEqual(first[side], { style: 'single', color: '#317390', size: 1.5, space: 3 });
  assert.deepEqual(first.between, { style: 'dashed', color: '#5B8E9D', size: 1, space: 4 });
});
test('DOCX-P125 reads different paragraph shading patterns with authored foreground and background colors', () => {
  const session = open('docx', 17);
  for (const [prefix, pattern] of [['Observed pressure', 'thinDiagStripe'], ['Repeat the reading', 'clear']]) {
    assert.deepEqual(airflowParagraph(session, prefix).paragraphFormat.shading, { pattern, color: '#C5E4EA', fill: '#E8F7F9' });
  }
});
test('DOCX-E089 edits a tab stop, keeps another inherited stop, and can clear the overridden position', () => {
  const source = open('docx', 17);
  const paragraph = airflowParagraph(source, 'Editable row');
  const bytes = nativeChange('docx', 17, { kind: 'word.setParagraphFormat', paragraphId: paragraph.id,
    paragraphFormat: { tabStops: [{ position: 144, alignment: 'decimal', leader: 'middleDot' }] } }, session => {
    const actual = airflowParagraph(session, 'Editable row');
    assert.equal(actual.text, paragraph.text);
    assert.deepEqual(actual.paragraphFormat.tabStops, [{ position: 144, alignment: 'decimal', leader: 'middleDot' },
      { position: 284, alignment: 'right', leader: 'underscore' }]);
    assert.match(session.readPart('word/document.xml').toString(), /<w:tab w:val="decimal" w:pos="2880" w:leader="middleDot"/u);
  });
  const resumed = engine.docx('word-tab-reopen.docx', bytes);
  resumed.apply({ kind: 'word.setParagraphFormat', paragraphId: paragraph.id,
    paragraphFormat: { tabStops: [{ position: 144, alignment: 'clear' }] } });
  assert.deepEqual(airflowParagraph(resumed, 'Editable row').paragraphFormat.tabStops, [{ position: 284, alignment: 'right', leader: 'underscore' }]);
  writeResult('paragraph-tabs-saved.docx', bytes);
});
test('DOCX-E090 updates only the chosen border side and retains the original neighboring paragraph', () => {
  const original = open('docx', 17);
  const paragraph = airflowParagraph(original, 'Observed pressure');
  nativeChange('docx', 17, { kind: 'word.setParagraphFormat', paragraphId: paragraph.id,
    paragraphFormat: { borders: { top: { style: 'double', size: 2.25, color: '#197351', space: 1 } } } }, session => {
    const actual = airflowParagraph(session, 'Observed pressure').paragraphFormat.borders;
    const expected = { ...paragraph.paragraphFormat.borders, top: { style: 'double', color: '#197351', size: 2.25, space: 1 } };
    assert.deepEqual(actual, expected);
    assert.deepEqual(airflowParagraph(session, 'Repeat the reading').paragraphFormat.borders, paragraph.paragraphFormat.borders);
    assert.match(session.readPart('word/document.xml').toString(), /<w:top w:val="double" w:sz="18" w:space="1" w:color="197351"/u);
  });
});
test('DOCX-E091 writes foreground, background and native shading pattern independently of the paragraph border', () => {
  const paragraph = airflowParagraph(open('docx', 17), 'Observed pressure');
  const shade = { pattern: 'pct25', fill: '#FCF2D5', color: '#226E5E' };
  nativeChange('docx', 17, { kind: 'word.setParagraphFormat', paragraphId: paragraph.id, paragraphFormat: { shading: shade } }, session => {
    const actual = airflowParagraph(session, 'Observed pressure');
    assert.deepEqual(actual.paragraphFormat.shading, shade);
    assert.deepEqual(actual.paragraphFormat.borders, paragraph.paragraphFormat.borders);
    assert.match(session.readPart('word/document.xml').toString(), /<w:shd w:val="pct25" w:color="226E5E" w:fill="FCF2D5"/u);
  });
});
test('DOCX-E092 independently sets and removes both native column edges while preserving the paragraph identity and text', () => {
  const original = airflowParagraph(open('docx', 17), 'Pressure gate');
  const edge = (edge, enabled = true) => ({ kind: 'word.setParagraphColumnBreak', paragraphId: original.id, edge, enabled });
  const bytes = nativeChange('docx', 17, { kind: 'document.batch', commands: [edge('before'), edge('after')] }, session => {
    const actual = airflowParagraph(session, 'Pressure gate');
    assert.equal(actual.id, original.id);
    assert.equal(actual.text, '\nPressure gate\n');
    assert.deepEqual(actual.runs.map(run => run.break?.kind ?? run.text), ['column', 'Pressure gate', 'column']);
    assert.equal([...session.readPart('word/document.xml').toString().matchAll(/<w:br w:type="column"/gu)].length, 2);
  });
  const resumed = engine.docx('word-column-edge.docx', bytes);
  resumed.apply(edge('before', false));
  assert.equal(airflowParagraph(resumed, 'Pressure gate').text, 'Pressure gate\n');
  resumed.apply(edge('after', false));
  assert.deepEqual(airflowParagraph(resumed, 'Pressure gate').runs, original.runs);
  writeResult('paragraph-columns-saved.docx', bytes);
});
test('DOCX-E093 changes paragraph direction without reordering text runs or replacing inline bidi attributes', () => {
  const original = airflowParagraph(open('docx', 17), 'درجة الحرارة');
  assert.equal(original.paragraphFormat.bidi, false);
  const bytes = nativeChange('docx', 17, { kind: 'word.setParagraphFormat', paragraphId: original.id, paragraphFormat: { bidi: true } }, session => {
    const actual = airflowParagraph(session, 'درجة الحرارة');
    assert.equal(actual.paragraphFormat.bidi, true);
    assert.deepEqual(actual.runs, original.runs);
    assert.deepEqual(actual.runs.map(run => run.rightToLeft), [true, undefined, true]);
    assert.match(session.readPart('word/document.xml').toString(), /<w:bidi\s*\/>/u);
  });
  const resumed = engine.docx('word-bidi-reopen.docx', bytes);
  resumed.apply({ kind: 'word.setParagraphFormat', paragraphId: original.id, paragraphFormat: { bidi: false } });
  assert.equal(airflowParagraph(resumed, 'درجة الحرارة').paragraphFormat.bidi, false);
});

test('DOCX-E085 DOCX-E086 edits native before and after spacing while retaining the embedded fonts', () => {
  const bytes = nativeChange('docx', 14, source => ({ kind: 'word.setParagraphFormat',
    paragraphId: source.preview().word.blocks.find(block => block.text === 'HANDOFF CHAIN B').id,
    paragraphFormat: { spaceBefore: 7.5, spaceAfter: 16.25 } }), session => {
    const paragraph = session.preview().word.blocks.find(block => block.text === 'HANDOFF CHAIN B');
    assert.deepEqual([paragraph.paragraphFormat.spaceBefore, paragraph.paragraphFormat.spaceAfter, paragraph.paragraphFormat.keepWithNext],
      [7.5, 16.25, true]);
  });
  assert.match(packagePart(bytes, 'word/document.xml'), /w:before="150"[^>]*w:after="325"|w:after="325"[^>]*w:before="150"/u);
  const font = 'word/fonts/gauge-1.odttf';
  assert.deepEqual(unzipSync(bytes)[font], unzipSync(readFileSync(fixture('docx', 14)))[font]);
});
for (const [item, lineRule, height] of [['E087', 'exact', 22.5], ['E088', 'atLeast', 14.25]]) {
  test(`DOCX-${item} sets authored line height in twips and preserves the paragraph runs`, () => {
    const bytes = nativeChange('docx', 15, source => ({ kind: 'word.setParagraphFormat',
      paragraphId: source.preview().word.blocks.find(block => block.text?.startsWith('PAGE FLOW END')).id,
      paragraphFormat: { lineSpacing: height, lineRule } }), session => {
      const current = session.preview().word.blocks.find(block => block.text?.startsWith('PAGE FLOW END'));
      assert.deepEqual([current.paragraphFormat.lineSpacing, current.paragraphFormat.lineRule], [height, lineRule]);
      assert.equal(current.text, 'PAGE FLOW END / large type');
      assert.ok(current.runs.some(run => run.fontSize === 30));
    });
    const source = packagePart(bytes, 'word/document.xml');
    const spacing = source.match(new RegExp('<w:spacing[^>]*w:line="' + height * 20 + '"[^>]*/>'))?.[0];
    assert.ok(spacing?.includes('w:lineRule="' + lineRule + '"'));
  });
}

test('DOCX-V109 keeps the entire length and author formatting of the note linked to its anchor', () => {
  const parsed = word(12);
  const main = parsed.blocks.find(block => block.text.includes('Record anchor for the long footnote'));
  assert.equal(main.runs.find(run => run.noteReference)?.noteReference.noteId, '2');
  const long = parsed.footnotes.find(note => note.id === '2');
  assert.equal(long.paragraphId, main.id);
  assert.equal(long.blocks.length, 6);
  const labels = Array.from(long.blocks[0].text.matchAll(/calibration-(\d{3})/gu), match => Number(match[1]));
  assert.deepEqual(labels, Array.from({ length: 108 }, (_, index) => index + 1));
  assert.match(long.blocks.at(-1).text, /END-OF-LONG-NOTE\./u);
  assert.equal(parsed.noteSpecialStories.find(story => story.kind === 'continuation-separator').text, 'Calibration footnote continued');
});

test('DOCX-P171 parses the explicit continuation separator as its own footnote story', () => {
  const { noteSpecialStories } = word(specialWord('sample1-note-special-stories-e2e.docx'));
  const marker = noteSpecialStories.find(story => story.noteType === 'footnote' && story.kind === 'continuation-separator');
  assert.equal(marker.id, '1');
  assert.equal(marker.text, 'Echo Ink footnote continuation separator E2E');
  assert.equal(marker.blocks[0].runs[0].noteSeparatorMark.kind, 'continuation-separator');
});
test('DOCX-P172 parses document and section note-numbering rules independently', () => {
  const { noteNumbering, sections } = wordWithParts(7, {
    'word/settings.xml': xml => xml.replace('</w:settings>', '<w:footnotePr><w:numFmt w:val="lowerRoman"/><w:numStart w:val="4"/><w:numRestart w:val="eachPage"/></w:footnotePr><w:endnotePr><w:numRestart w:val="continuous"/></w:endnotePr></w:settings>'),
    'word/document.xml': xml => xml.replace(/(<w:sectPr[^>]*>)/u, '$1<w:footnotePr><w:numRestart w:val="eachSect"/></w:footnotePr>'),
  });
  assert.deepEqual(noteNumbering, { footnote: { format: 'lowerRoman', start: 4, restart: 'eachPage' }, endnote: { restart: 'continuous' } });
  assert.deepEqual(sections.at(-1).noteNumbering.footnote, { restart: 'eachSect' });
});
test('DOCX-P174 reads the explicit mirror margin setting without changing the source page margins', () => {
  const preview = wordWithParts(7, {
    'word/settings.xml': xml => xml.replace('</w:settings>', '<w:mirrorMargins/></w:settings>'),
  });
  assert.equal(preview.settings.flags.mirrorMargins, true);
  assert.deepEqual(preview.pageLayout.margins, word(7).pageLayout.margins);
});
test('DOCX-P175 reads explicit default tab stops in both Word twips and displayed points', () => {
  const preview = wordWithParts(7, { 'word/settings.xml': xml => xml.replace('<w:defaultTabStop w:val="720"/>', '<w:defaultTabStop w:val="540"/>') });
  assert.equal(preview.settings.values.defaultTabStop, 540);
  assert.equal(preview.defaultTabStop, 27);
});
test('DOCX-P177 retains the compatibility URI and version distinct from other settings', () => {
  const { compatibility } = word(7).settings;
  assert.deepEqual(compatibility.find(item => item.name === 'compatibilityMode'), {
    name: 'compatibilityMode', uri: 'http://schemas.microsoft.com/office/word', value: '14',
  });
  assert.equal(compatibility.find(item => item.name === 'enableOpenTypeFeatures').value, '1');
});
test('DOCX-P178 reads the automatic hyphenation setting, uppercase exception, zone and consecutive limit', () => {
  const { settings } = wordWithParts(7, {
    'word/settings.xml': xml => xml.replace('</w:settings>', '<w:autoHyphenation/><w:doNotHyphenateCaps w:val="false"/><w:hyphenationZone w:val="156"/><w:consecutiveHyphenLimit w:val="2"/></w:settings>'),
  });
  assert.equal(settings.flags.autoHyphenation, true);
  assert.equal(settings.flags.doNotHyphenateCaps, false);
  assert.equal(settings.values.hyphenationZone, 156);
  assert.equal(settings.values.consecutiveHyphenLimit, 2);
});
test('DOCX-P196 preserves a native bookmark range across two separate body paragraphs', () => {
  const preview = wordWithParts(7, {
    'word/document.xml': xml => {
      const marker = '<w:bookmarkEnd w:id="3"/>';
      const relocated = xml.replace(marker, '');
      const paragraph = [...relocated.matchAll(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/gu)]
        .map(match => match[0]).find(item => item.includes('w:instr=" REF QAChart "'));
      assert.ok(paragraph && relocated !== xml);
      return relocated.replace(paragraph, paragraph.replace('</w:p>', marker + '</w:p>'));
    },
  });
  const bookmark = preview.bookmarks.find(item => item.name === 'QAChart');
  assert.deepEqual([bookmark.startParagraphId, bookmark.startOffset, bookmark.endParagraphId, bookmark.endOffset],
    ['word:para:E0000003', 0, 'word:para:E0000005', '交叉引用 校准趋势图'.length]);
});
const linkedWord = () => word(specialWord('sample1-note-special-stories-e2e.docx'));
test('DOCX-P197 resolves an internal hyperlink to its actual named bookmark instead of an external relationship', () => {
  const preview = linkedWord();
  const run = preview.blocks.flatMap(block => block.runs ?? []).find(run => run.text === 'paragraph level formatting');
  assert.equal(run.href, '#_Paragraph_level_formatting');
  assert.ok(preview.bookmarks.some(item => item.name === run.href.slice(1) && item.startParagraphId));
});
test('DOCX-P198 reads the external hyperlink target from the source relationship', () => {
  const run = linkedWord().blocks.flatMap(block => block.runs ?? []).find(run => run.text === 'calibre download page');
  assert.equal(run.href, 'http://calibre-ebook.com/download');
  assert.match(packagePart(readFileSync(join(source, specialWord('sample1-note-special-stories-e2e.docx'))), 'word/_rels/document.xml.rels'),
    /Target="http:\/\/calibre-ebook\.com\/download" TargetMode="External"/u);
});
const complexWordField = () => word(specialWord('sample1-fields-e2e.docx')).fields.find(item => item.instruction.startsWith('SAVEDATE'));
test('DOCX-P199 distinguishes compound field boundaries from native fldSimple storage', () => {
  assert.equal(complexWordField().representation, 'complex');
  assert.equal(word(7).fields.find(item => item.instruction === 'REF QAChart').representation, 'simple');
});
test('DOCX-P201 keeps the Word field switch and quoted format argument', () => {
  assert.equal(complexWordField().instruction, 'SAVEDATE \\@ "yyyy-MM-dd"');
});
test('DOCX-P202 retains the stored cache of both field representations', () => {
  assert.equal(complexWordField().result, '2026-08-13');
  assert.equal(word(7).fields.find(item => item.instruction === 'REF QAChart').result, '校准趋势图');
});
test('DOCX-P203 reads the complex field lock and an independent update-needed flag on a simple field', () => {
  assert.equal(complexWordField().locked, true);
  const { fields } = wordWithParts(7, {
    'word/document.xml': xml => xml.replace('<w:fldSimple w:instr=" REF QAChart ">', '<w:fldSimple w:instr=" REF QAChart " w:dirty="1" w:fldLock="0">'),
  });
  const field = fields.find(item => item.instruction === 'REF QAChart');
  assert.equal(field.dirty, true);
  assert.equal(field.locked, undefined);
});
test('DOCX-P169 associates a footnote with the paragraph containing its native reference', () => {
  const { footnotes, blocks } = word(7);
  assert.equal(footnotes[0].text.trim(), 'Fixture note 01 records the source calibration window.');
  const paragraph = blocks.find(block => block.id === footnotes[0].paragraphId);
  assert.deepEqual(paragraph.runs.find(run => run.noteReference).noteReference, { noteType: 'footnote', noteId: footnotes[0].id });
});
test('DOCX-P170 keeps endnotes separate from footnotes even when their IDs coincide', () => {
  const { endnotes, footnotes, blocks } = word(specialWord('sample1-notes-e2e.docx'));
  const note = endnotes.find(item => item.text.includes('文档末尾注释验证'));
  assert.notEqual(footnotes.find(item => item.id === note.id).text, note.text);
  assert.ok(blocks.find(block => block.id === note.paragraphId).runs.some(run => run.noteReference?.noteType === 'endnote' && run.noteReference.noteId === note.id));
});
test('DOCX-P213 parses dropdown labels, backing values, and stored selection', () => {
  const control = word(6).contentControls.find(item => item.id === '702');
  assert.equal(control.type, 'dropdown');
  assert.deepEqual(control.listItems.map(item => [item.displayText, item.value]), [['待检查', '待检查'], ['已复核', '已复核'], ['需跟进', '需跟进']]);
  assert.equal(control.text, '待检查');
});
test('DOCX-P226 parses inserted revision text and native attribution', () => {
  assert.deepEqual(word(5).revisions.filter(item => item.type === 'insert').map(item => [item.id, item.text, item.author]), [['11', '复核通过', 'QA Reviewer']]);
});
test('DOCX-P227 parses deleted text as distinct revision', () => {
  assert.deepEqual(word(5).revisions.filter(item => item.type === 'delete').map(item => [item.id, item.text]), [['10', '未复核']]);
});
test('DOCX-P234 attaches comment range and reference to the original paragraph', () => {
  const { blocks, comments } = word(5);
  const comment = comments[0];
  assert.equal(comment.id, '0');
  assert.equal(comment.startParagraphId, comment.endParagraphId);
  const anchor = blocks.find(block => block.id === comment.startParagraphId);
  assert.match(anchor.text, /周五下午/u);
  assert.equal(comment.text, 'Verify the handoff slot against shift R02.');
});
test('DOCX-P263 parses separate native fraction operands from OMML', () => {
  const roots = word(7).blocks.flatMap(block => (block.runs ?? []).flatMap(run => run.math?.ast ? [run.math.ast] : []));
  const nodes = node => [node, ...(node.children ?? []).flatMap(nodes)];
  const fraction = roots.flatMap(nodes).find(node => node.name === 'f');
  const contents = name => nodes(fraction.children.find(node => node.name === name)).filter(node => node.kind === 'text')
    .map(node => node.text).join('');
  assert.deepEqual([contents('num'), contents('den')], ['x+y', '2']);
});
test('DOCX native section edit writes separate page dimensions and margins for the middle section', () => {
  const before = word(2);
  const bytes = nativeChange('docx', 2, {
    kind: 'word.setSectionLayout', sectionId: before.sections[1].id, pageWidth: 756, pageHeight: 576, margins: { left: 48 },
  }, session => {
    const { sections } = session.preview({ resourceUrlBuilder: String }).word;
    assert.deepEqual(sections.map(section => section.pageLayout.width), [612, 756, 612]);
    assert.deepEqual(sections.map(section => section.pageLayout.height), [792, 576, 792]);
    assert.deepEqual(sections.map(section => section.pageLayout.margins.left), [61.2, 48, 61.2]);
  });
  const xml = packagePart(bytes, 'word/document.xml');
  assert.ok(xml.includes('w:w="15120"') && xml.includes('w:h="11520"') && xml.includes('w:left="960"'));
  writeResult('middle-section.docx', bytes);
});
test('DOCX native page numbering can restart in one section and survive undo and reopen', () => {
  const bytes = nativeChange('docx', 2, { kind: 'word.setSectionLayout', sectionId: 'word:section:0', pageNumberStart: 17 }, session => {
    assert.deepEqual(session.preview({ resourceUrlBuilder: String }).word.sections.map(section => section.pageLayout.pageNumberStart),
      [17, undefined, undefined]);
  });
  assert.match(packagePart(bytes, 'word/document.xml'), /<w:pgNumType w:start="17"\s*\/>/u);
  writeResult('section-numbering.docx', bytes);
});

for (const [type, id, label] of [['footnote', 'DOCX-E205', 'Shift handover reference'], ['endnote', 'DOCX-E206', 'Calibration appendix reference']]) {
  test(id + ' inserts a native ' + type + ' at the selected character offset', () => {
    const paragraph = word(7).blocks.find(block => block.type === 'paragraph' && block.text.length > 10 && !block.runs.some(run => run.noteReference));
    const offset = 5;
    const bytes = nativeChange('docx', 7, { kind: 'word.insertNote', paragraphId: paragraph.id, offset, noteType: type, text: label }, session => {
      const after = session.preview({ resourceUrlBuilder: String }).word;
      const note = after[type + 's'].find(entry => entry.text === label);
      assert.ok(note);
      assert.equal(note.paragraphId, paragraph.id);
      const marker = after.blocks.find(block => block.id === paragraph.id).runs;
      const position = marker.findIndex(run => run.noteReference?.noteId === note.id && run.noteReference?.noteType === type);
      assert.ok(position >= 0);
      assert.equal(marker.slice(0, position).map(run => run.text).join('').length, offset);
      assert.equal(marker.map(run => run.text).join(''), paragraph.text);
    });
    assert.match(packagePart(bytes, 'word/document.xml'), new RegExp('<w:' + type + 'Reference (?:[^>]* )?w:id="\\d+"'));
    assert.ok(packagePart(bytes, 'word/' + type + 's.xml').includes(label));
    writeResult('native-' + type + '.docx', bytes);
  });
}
test('DOCX note updates and removal preserve adjacent text and the other native notes', () => {
  const session = open('docx', 7);
  const before = word(7);
  const paragraph = before.blocks.find(block => block.type === 'paragraph' && block.text.length > 10);
  session.apply({ kind: 'word.insertNote', paragraphId: paragraph.id, offset: 2, noteType: 'footnote', text: 'First draft' });
  const fresh = session.ast().word.footnotes.find(note => note.text === 'First draft');
  session.apply({ kind: 'word.updateNote', noteType: 'footnote', noteId: fresh.id, text: 'Revised draft' });
  assert.equal(session.ast().word.footnotes.find(note => note.id === fresh.id).text, 'Revised draft');
  session.apply({ kind: 'word.deleteNote', noteType: 'footnote', noteId: fresh.id });
  assert.ok(session.undo());
  assert.equal(session.ast().word.footnotes.find(note => note.id === fresh.id).text, 'Revised draft');
  assert.ok(session.redo());
  const again = engine.docx('notes.docx', session.serialize()).preview({ resourceUrlBuilder: String }).word;
  assert.deepEqual(again.footnotes.map(note => [note.id, note.text]), before.footnotes.map(note => [note.id, note.text]));
  assert.equal(again.blocks.find(block => block.id === paragraph.id).text, paragraph.text);
});

test('XLSX-P067 reads persisted numeric worksheet IDs separately from stable AST IDs', () => {
  const { workbook } = open('xlsx', 1).ast();
  assert.deepEqual(workbook.sheets.map(sheet => [sheet.sheetId, sheet.id]), [
    [1, 'workbook:sheet:1'], [2, 'workbook:sheet:2'], [3, 'workbook:sheet:3'],
  ]);
});

const formulaContent = (session, name, reference) => {
  const { workbook, worksheets } = session.ast();
  const sheet = workbook.sheets.find(sheet => sheet.name === name);
  assert.ok(sheet, name);
  return worksheets.get(sheet.id).cells.find(cell => cell.reference === reference)?.content;
};
const workbookSheetId = (session, name) => session.ast().workbook.sheets.find(sheet => sheet.name === name).id;

let recalculatedOrderStatistics;
function orderStatisticResults() {
  if (recalculatedOrderStatistics) return recalculatedOrderStatistics;
  const sheetName = 'Distribution review';
  const bytes = nativeChange('xlsx', 14, { kind: 'workbook.recalculate' }, session => {
    assert.equal(formulaContent(session, sheetName, 'C18').value, 3.5);
    assert.equal(formulaContent(session, sheetName, 'C19').value, 2.5);
    assert.equal(formulaContent(session, sheetName, 'C20').value, .381);
    assert.deepEqual(Array.from({ length: 9 }, (_, index) => {
      const value = formulaContent(session, sheetName, 'C' + (index + 21));
      return value.value ?? value.code;
    }), [1.25, 1.75, '#N/A', '#NUM!', 7, 30, '#N/A', 0, '#NUM!']);
  });
  const xml = packagePart(bytes, 'xl/worksheets/sheet1.xml');
  assert.match(xml, /<f>_xlfn\.PERCENTRANK\.EXC\(/u);
  writeResult('order-statistics-cached.xlsx', bytes);
  recalculatedOrderStatistics = engine.xlsx('order-statistics-cached.xlsx', bytes);
  return recalculatedOrderStatistics;
}

let regressionResults;
test('XLSX-P089 reads the last Excel row and column without materializing the intervening grid', () => {
  const model = firstSheetModel(2);
  const edge = model.cells.find(cell => cell.reference === 'XFD1048576');
  assert.deepEqual([edge.row, edge.column, edge.content.value.text], [1_048_576, 16_384, distantCell]);
  assert.equal(model.cells.some(cell => cell.reference === 'A400000'), false);
  assert.ok(model.cells.length < 200);
});
test('XLSX-P090 retains authored dimension separately from the coordinates of stored cells', () => {
  const bytes = unzipSync(readFileSync(fixture('xlsx', 2)));
  const part = 'xl/worksheets/sheet1.xml';
  const source = Buffer.from(bytes[part]).toString();
  const stale = source.replace(/(<(?:[\w-]+:)?dimension[^>]*\bref=")[^"]+/u, '$1A1:F30');
  assert.ok(stale !== source, 'The sparse sample must have a declared dimension');
  bytes[part] = Buffer.from(stale);
  const model = engine.xlsx('stored-dimension.xlsx', zipSync(bytes)).ast();
  const [sparse] = model.worksheets.values();
  assert.equal(sparse.dimension.reference, 'A1:F30');
  const preview = model.preview.workbook.sheets[0];
  assert.deepEqual([preview.maxRow, preview.maxColumn], [1_048_576, 16_384]);
  assert.equal(sparse.cells.find(cell => cell.reference === 'XFD1048576').content.value.text, distantCell);
});
test('XLSX-P091 distinguishes a stored empty cell from an unallocated coordinate', () => {
  const { cells } = firstSheetModel(15);
  const empty = cells.find(cell => cell.reference === 'C39');
  assert.equal(empty.storageType, 'n');
  assert.equal(empty.content, undefined);
  assert.equal(cells.some(cell => cell.reference === 'E39'), false);
});
test('XLSX-P092 retains the explicit style of a stored blank separately from unformatted blanks', () => {
  const { cells } = firstSheetModel(15);
  const formatted = cells.find(cell => cell.reference === 'B39');
  const unformatted = cells.find(cell => cell.reference === 'C39');
  assert.equal(formatted.content, undefined);
  assert.equal(formatted.styleIndex, 6);
  assert.equal(unformatted.content, undefined);
  assert.equal(unformatted.styleIndex, undefined);
});
test('XLSX-P093 retains both kinds of empty literal string separately from no value through native save', () => {
  for (const workbook of [open('xlsx', 15), statisticRegressionWorkbook()]) {
    const { cells } = workbook.ast().worksheets.get(workbookSheetId(workbook, 'Statistics'));
    for (const [ref, storageType] of [['A39', 'str'], ['D39', 'inlineStr']]) {
      const cell = cells.find(cell => cell.reference === ref);
      assert.equal(cell.storageType, storageType);
      assert.equal(cell.content.kind, 'inlineString');
      assert.equal(cell.content.value.text, '');
      assert.equal(cell.formula, undefined);
    }
    assert.equal(cells.find(cell => cell.reference === 'C39').content, undefined);
  }
});
function statisticRegressionWorkbook() {
  if (regressionResults) return regressionResults;
  const bytes = nativeChange('xlsx', 15, { kind: 'workbook.recalculate' }, session => {
    const sheet = session.ast().worksheets.get(workbookSheetId(session, 'Statistics'));
    assert.equal(sheet.cells.find(cell => cell.reference === 'A1').content.value.text, 'Dispatch statistics');
    const result = address => formulaContent(session, 'Statistics', address);
    assert.ok(Math.abs(result('D11').value + .405321309) < 1e-9);
    assert.ok(Math.abs(result('D12').value - .521210269) < 1e-9);
    assert.ok(Math.abs(result('D27').value - 12.25) < 1e-9);
    assert.ok(Math.abs(result('D28').value - 2) < 1e-9);
    assert.ok(Math.abs(result('D29').value - 17) < 1e-9);
    assert.ok(Math.abs(result('D30').value - 2) < 1e-9);
    assert.deepEqual(Array.from({ length: 6 }, (_, index) => result('D' + (31 + index)).code),
      ['#N/A', '#DIV/0!', '#N/A', '#NUM!', '#NUM!', '#NUM!']);
  });
  writeResult('distribution-and-regression-cached.xlsx', bytes);
  regressionResults = engine.xlsx('distribution-and-regression-cached.xlsx', bytes);
  return regressionResults;
}

let engineeringResults;
function engineeringWorkbook() {
  if (engineeringResults) return engineeringResults;
  const source = open('xlsx', 16);
  for (const [sheetName, cases] of xlsxEngineeringSheets) for (const [, rows] of engineeringRows(cases)) {
    for (const { row, formula } of rows) {
      const model = source.ast().worksheets.get(workbookSheetId(source, sheetName));
      const target = model.cells.find(({ reference }) => reference === 'C' + row);
      assert.equal(target.formula.text, formula);
      assert.equal(target.content, undefined, 'the original fixture must not contain a cached result');
    }
  }
  const bytes = nativeChange('xlsx', 16, { kind: 'workbook.recalculate' }, session => {
    const address = 'C5';
    const signed = formulaContent(session, 'Number systems', address);
    const complex = formulaContent(session, 'Complex values', address);
    assert.deepEqual([signed.kind, signed.value], ['number', 7]);
    assert.deepEqual([complex.kind, complex.value], ['formulaString', '-3.5+19.6i']);
  });
  writeResult('engineering-conversions-cached.xlsx', bytes);
  engineeringResults = engine.xlsx('engineering-conversions-cached.xlsx', bytes);
  return engineeringResults;
}

const complexCoefficient = '(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[eE][+-]?\\d+)?';
const complexOutput = new RegExp(`^([+-]?${complexCoefficient})([+-]${complexCoefficient})([ij])$`, 'u');
for (const [sheetName, cases] of xlsxEngineeringSheets) for (const [id, rows] of engineeringRows(cases)) {
  const title = id.startsWith('V') ? `XLSX-${id} recomputes ECMA-376 ${rows[0].formula.split('(')[0]} examples`
    : 'XLSX engineering ' + id + ' cover invalid and dependent inputs';
  test(title, () => {
    const session = engineeringWorkbook();
    for (const { row, formula, expected, tolerance } of rows) {
      const actual = formulaContent(session, sheetName, 'C' + row);
      if (Array.isArray(expected)) {
        assert.equal(actual.kind, 'formulaString', formula);
        const match = complexOutput.exec(actual.value);
        assert.ok(match, `${formula}: ${actual.value}`);
        assert.equal(match[3], expected[2], formula);
        for (let index = 0; index < 2; index++) {
          const delta = Math.abs(Number(match[index + 1]) - expected[index]);
          assert.ok(delta < Math.max(1, Math.abs(expected[index])) * (tolerance ?? 1e-13), `${formula}: ${actual.value}`);
        }
      } else if (typeof expected === 'number') {
        assert.equal(actual.kind, 'number', formula);
        if (tolerance) assert.ok(Math.abs(actual.value - expected) <= tolerance, `${formula}: ${actual.value}`);
        else assert.equal(actual.value, expected, formula);
      } else {
        assert.deepEqual(actual, expected.startsWith('#') ? { kind: 'error', code: expected }
          : { kind: 'formulaString', value: expected }, formula);
      }
    }
  });
}
test('XLSX engineering writes an edited cross-sheet register and its padded dependent cache', () => {
  const before = readFileSync(fixture('xlsx', 16));
  const formula = "DEC2HEX('Signal inputs'!B2,5)";
  const bytes = nativeChange('xlsx', 16, session => ({ kind: 'sheet.setCell',
    sheet: workbookSheetId(session, 'Signal inputs'), cell: 'B2', value: 256 }), session => {
    const inputs = session.ast().worksheets.get(workbookSheetId(session, 'Signal inputs'));
    assert.equal(inputs.cells.find(({ reference }) => reference === 'B2').content.value, 256);
    const conversions = session.ast().worksheets.get(workbookSheetId(session, 'Number systems'));
    const dependent = conversions.cells.find(cell => cell.formula?.text === formula);
    assert.deepEqual(dependent.content, { kind: 'formulaString', value: '00100' });
  });
  assert.equal(packagePart(bytes, 'xl/styles.xml'), packagePart(before, 'xl/styles.xml'));
});

let probabilityResults;
function probabilityWorkbook() {
  if (probabilityResults) return probabilityResults;
  const source = open('xlsx', 17);
  for (const [sheetName, groups] of xlsxProbabilitySheets) {
    const model = source.ast().worksheets.get(workbookSheetId(source, sheetName));
    for (const [, rows] of probabilityRows(groups)) for (const { row, formula } of rows) {
      const target = model.cells.find(({ reference }) => reference === 'C' + row);
      assert.equal(target.formula.text.replace(/^_xlfn\./u, ''), formula);
      assert.equal(target.content, undefined, 'source formula results must be uncached');
    }
  }
  const bytes = nativeChange('xlsx', 17, { kind: 'workbook.recalculate' }, session => {
    assert.equal(formulaContent(session, 'Distributions', 'C5').value, .75);
    assert.ok(Math.abs(formulaContent(session, 'Significance tests', 'C5').value - .477878344488724) < 1e-14);
  });
  writeResult('probability-distributions-cached.xlsx', bytes);
  probabilityResults = engine.xlsx('probability-distributions-cached.xlsx', bytes);
  return probabilityResults;
}

for (const [sheetName, groups] of xlsxProbabilitySheets) for (const [id, rows] of probabilityRows(groups)) {
  test(id.startsWith('V') ? `XLSX-${id} evaluates ECMA-376 ${rows[0].formula.split('(')[0]} cases in the native workbook`
    : `XLSX probability checks ${id} through original formulas and saved caches`, () => {
    const session = probabilityWorkbook();
    const sheet = session.ast().worksheets.get(workbookSheetId(session, sheetName));
    for (const { row, formula, expected, tolerance, independentlyCalculated } of rows) {
      const target = sheet.cells.find(({ reference }) => reference === 'C' + row);
      assert.equal(target.formula.text.replace(/^_xlfn\./u, ''), formula);
      if (typeof expected === 'number') {
        assert.equal(target.content.kind, 'number', formula);
        const actual = target.content.value;
        assert.ok(Math.abs(actual - expected) <= (tolerance ?? Math.max(Math.abs(expected) * 2e-12, 1e-14)), `${formula}: ${actual} differs from ${expected}`);
        if (independentlyCalculated !== undefined) {
          assert.ok(Math.abs(actual - independentlyCalculated) <= Math.abs(independentlyCalculated) * 2e-12,
            `${formula}: ${actual} differs from the independently calculated result ${independentlyCalculated}`);
        }
      } else assert.deepEqual(target.content, { kind: 'error', code: expected }, formula);
    }
  });
}

test('XLSX probability saves a source observation edit and updates its cross-sheet distribution cache', () => {
  const formula = "_xlfn.NORM.DIST('Sample measurements'!L2,40,1.5,TRUE)";
  nativeChange('xlsx', 17, session => ({ kind: 'sheet.setCell',
    sheet: workbookSheetId(session, 'Sample measurements'), cell: 'L2', value: 40 }), session => {
    const form = session.ast().worksheets.get(workbookSheetId(session, 'Distributions'));
    assert.equal(form.cells.find(cell => cell.formula?.text === formula).content.value, .5);
    assert.equal(formulaContent(session, 'Sample measurements', 'L2').value, 40);
  });
});

let financeResults;
function financeWorkbook() {
  if (financeResults) return financeResults;
  const source = open('xlsx', 18);
  for (const [sheetName, groups] of xlsxFinanceSheets) {
    const worksheet = source.ast().worksheets.get(workbookSheetId(source, sheetName));
    for (const [, rows] of financeRows(groups)) for (const { row, formula } of rows) {
      const cell = worksheet.cells.find(({ reference }) => reference === 'C' + row);
      assert.equal(cell.formula.text.replace(/^_xlfn\./u, ''), formula);
      assert.equal(cell.content, undefined, 'source finance formulas must be uncached');
    }
  }
  const bytes = nativeChange('xlsx', 18, { kind: 'workbook.recalculate' }, session => {
    assert.ok(Math.abs(formulaContent(session, 'Cash and rates', 'C5').value + 11135.23) < .005);
    assert.equal(formulaContent(session, 'Coupon dates', 'C11').value, 39217);
  });
  writeResult('financial-schedules-cached.xlsx', bytes);
  financeResults = engine.xlsx('financial-schedules-cached.xlsx', bytes);
  return financeResults;
}

for (const [sheetName, groups] of xlsxFinanceSheets) for (const [id, rows] of financeRows(groups)) {
  test(id.startsWith('V') ? `XLSX-${id} computes ECMA-376 ${rows[0].formula.split('(')[0]} cases and saves their caches`
    : `XLSX finance verifies ${id} through source formulas and updated caches`, () => {
    const session = financeWorkbook();
    const worksheet = session.ast().worksheets.get(workbookSheetId(session, sheetName));
    for (const { row, formula, expected, tolerance } of rows) {
      const cell = worksheet.cells.find(({ reference }) => reference === 'C' + row);
      assert.equal(cell.formula.text.replace(/^_xlfn\./u, ''), formula);
      if (typeof expected === 'number') {
        assert.equal(cell.content.kind, 'number', formula);
        const actual = cell.content.value;
        assert.ok(Math.abs(actual - expected) <= (tolerance ?? Math.max(Math.abs(expected) * 2e-12, 1e-14)), `${formula}: ${actual} differs from ${expected}`);
      } else assert.deepEqual(cell.content, { kind: 'error', code: expected }, formula);
    }
  });
}

test('XLSX finance updates a cross-sheet payment after a native principal edit', () => {
  const formula = "PMT(0,4,'Cash inputs'!G2)";
  nativeChange('xlsx', 18, session => ({
    kind: 'sheet.setCell', sheet: workbookSheetId(session, 'Cash inputs'), cell: 'G2', value: 1600,
  }), session => {
    const inputs = session.ast().worksheets.get(workbookSheetId(session, 'Cash inputs'));
    const calculations = session.ast().worksheets.get(workbookSheetId(session, 'Cash and rates'));
    assert.equal(inputs.cells.find(cell => cell.reference === 'G2').content.value, 1600);
    assert.equal(calculations.cells.find(cell => cell.formula?.text === formula).content.value, -400);
  });
});

test('XLSX finance preserves cash argument positions and handles extreme compounding without spurious overflow', () => {
  const cases = [
    ['NPV(0.1,100,,200)', 100 / 1.1 + 200 / 1.1 ** 3],
    ['NPV(0.1,100,NA(),200)', 100 / 1.1 + 200 / 1.1 ** 2],
    ['NPV(0.1,{100,#N/A,200})', 100 / 1.1 + 200 / 1.1 ** 2],
    ['FV(0.5,10000,0)', 0], ['PV(-0.5,10000,0)', 0], ['IPMT(-0.5,1,2000,1000)', 500],
    ['XNPV(0.1,{100,110},{43000,43365})', '#NUM!'],
  ];
  nativeChange('xlsx', 18, session => {
    const sheet = workbookSheetId(session, 'Cash and rates');
    return { kind: 'document.batch', commands: cases.map(([text], index) => ({
      kind: 'sheet.setCell', sheet, cell: `G${index + 2}`, formula: { kind: 'normal', text }, value: null,
    })) };
  }, session => {
    for (const [index, [source, expected]] of cases.entries()) {
      const cell = formulaContent(session, 'Cash and rates', `G${index + 2}`);
      if (typeof expected === 'number') assert.ok(Math.abs(cell.value - expected) < 1e-10, source);
      else assert.deepEqual(cell, { kind: 'error', code: expected }, source);
    }
  });
});

test('XLSX finance projects and preserves coupon date outputs in the 1904 date system', () => {
  const packageEntries = unzipSync(readFileSync(fixture('xlsx', 18)));
  const workbook = Buffer.from(packageEntries['xl/workbook.xml']).toString();
  const updated = workbook.replace(/<(\w+:)?sheets>/u, (_, prefix = '') =>
    `<${prefix}workbookPr date1904="1"/><${prefix}sheets>`);
  assert.notEqual(updated, workbook, 'fixture has an original sheet list');
  packageEntries['xl/workbook.xml'] = Buffer.from(updated);
  const session = engine.xlsx('1904 finance.xlsx', zipSync(packageEntries));
  session.apply({ kind: 'workbook.recalculate' });
  const saved = engine.xlsx('1904 finance saved.xlsx', session.serialize());
  assert.equal(saved.ast().workbook.properties.dateSystem, '1904');
  assert.equal(formulaContent(saved, 'Coupon dates', 'C11').value, 37755);
  assert.equal(formulaContent(saved, 'Coupon dates', 'C13').value, 37574);
});

let securitiesResults;
function securitiesWorkbook() {
  if (securitiesResults) return securitiesResults;
  const source = open('xlsx', 19);
  for (const [sheetName, groups] of xlsxSecuritiesSheets) {
    const sheet = source.ast().worksheets.get(workbookSheetId(source, sheetName));
    for (const [, rows] of securityRows(groups)) for (const { row, formula } of rows) {
      const cell = sheet.cells.find(({ reference }) => reference === `C${row}`);
      assert.equal(cell.formula.text, formula);
      assert.equal(cell.content, undefined, 'source security formulas must be uncached');
    }
  }
  const bytes = nativeChange('xlsx', 19, { kind: 'workbook.recalculate' }, session => {
    assert.ok(Math.abs(formulaContent(session, 'Coupon bonds', 'C5').value - 94.6344) < .00005);
  });
  writeResult('bonds-and-treasury-securities-cached.xlsx', bytes);
  securitiesResults = engine.xlsx('bonds-and-treasury-securities-cached.xlsx', bytes);
  return securitiesResults;
}

for (const [sheetName, groups] of xlsxSecuritiesSheets) for (const [id, rows] of securityRows(groups)) {
  test(id.startsWith('V') ? `XLSX-${id} computes ECMA-376 ${rows[0].formula.split('(')[0]} security cases and saves their caches`
    : `XLSX securities verifies ${id} through source formulas and updated caches`, () => {
    const session = securitiesWorkbook();
    const sheet = session.ast().worksheets.get(workbookSheetId(session, sheetName));
    for (const { row, formula, expected, tolerance } of rows) {
      const cell = sheet.cells.find(({ reference }) => reference === `C${row}`);
      assert.equal(cell.formula.text, formula);
      if (typeof expected === 'number') {
        assert.equal(cell.content.kind, 'number', formula);
        assert.ok(Math.abs(cell.content.value - expected) <= (tolerance ?? Math.max(Math.abs(expected) * 2e-12, 1e-14)),
          `${formula}: ${cell.content.value} differs from ${expected}`);
      } else assert.deepEqual(cell.content, { kind: 'error', code: expected }, formula);
    }
  });
}

test('XLSX securities updates a cross-sheet bond quote after a native yield edit', () => {
  nativeChange('xlsx', 19, session => ({
    kind: 'sheet.setCell', sheet: workbookSheetId(session, 'Bond inputs'), cell: 'D2', value: .0575,
  }), session => {
    assert.equal(formulaContent(session, 'Bond inputs', 'D2').value, .0575);
    assert.ok(Math.abs(formulaContent(session, 'Coupon bonds', 'C12').value - .0575) < 1e-12);
    // Nineteen and a half remaining semiannual coupon periods at a yield equal to the coupon rate.
    const expected = 100 * (1 + .0575 / 2) ** .5 - 100 * .0575 / 4;
    assert.ok(Math.abs(formulaContent(session, 'Coupon bonds', 'C11').value - expected) < 1e-11);
  });
});

test('XLSX securities calculates and saves the same coupon results under either date epoch', () => {
  const entries = unzipSync(readFileSync(fixture('xlsx', 19)));
  const source = Buffer.from(entries['xl/workbook.xml']).toString();
  const dated = source.replace(/<(\w+:)?sheets>/u, (_, prefix = '') =>
    `<${prefix}workbookPr date1904="1"/><${prefix}sheets>`);
  assert.notEqual(dated, source);
  entries['xl/workbook.xml'] = Buffer.from(dated);
  const session = engine.xlsx('1904 securities.xlsx', zipSync(entries));
  session.apply({ kind: 'workbook.recalculate' });
  const saved = engine.xlsx('1904 securities saved.xlsx', session.serialize());
  const regular = securitiesWorkbook();
  assert.equal(saved.ast().workbook.properties.dateSystem, '1904');
  for (const [sheet, ref] of [['Coupon bonds', 'C5'], ['Discount securities', 'C15'], ['Irregular coupons', 'C11']]) {
    assert.equal(formulaContent(saved, sheet, ref).value, formulaContent(regular, sheet, ref).value, `${sheet}!${ref}`);
  }
});

let databaseResults;
function databaseWorkbook() {
  if (databaseResults) return databaseResults;
  const source = open('xlsx', 20);
  for (const [sheetName, groups] of xlsxDatabaseSheets) {
    const sheet = source.ast().worksheets.get(workbookSheetId(source, sheetName));
    for (const [, rows] of databaseRows(groups)) for (const { row, formula } of rows) {
      const cell = sheet.cells.find(({ reference }) => reference === `C${row}`);
      assert.equal(cell.formula.text, formula);
      assert.equal(cell.content, undefined, 'source database formula is uncached');
    }
  }
  const bytes = nativeChange('xlsx', 20, { kind: 'workbook.recalculate' }, session => {
    assert.equal(formulaContent(session, 'Reference cases', 'C5').value, 12);
    assert.equal(formulaContent(session, 'Filter behavior', 'C24').value, 34);
  });
  writeResult('database-functions-cached.xlsx', bytes);
  databaseResults = engine.xlsx('database-functions-cached.xlsx', bytes);
  return databaseResults;
}

for (const [sheetName, groups] of xlsxDatabaseSheets) for (const [id, rows] of databaseRows(groups)) {
  const title = id.startsWith('V') ? `XLSX-${id} calculates and preserves ECMA-376 ${rows[0].formula.split('(')[0]} database formulas`
    : `XLSX database applies ${id.toLowerCase()} and saves the typed results`;
  test(title, () => {
    const session = databaseWorkbook();
    const sheet = session.ast().worksheets.get(workbookSheetId(session, sheetName));
    for (const { row, formula, expected, tolerance } of rows) {
      const cell = sheet.cells.find(({ reference }) => reference === `C${row}`);
      assert.equal(cell.formula.text, formula);
      if (typeof expected === 'number') {
        assert.equal(cell.content.kind, 'number', formula);
        assert.ok(Math.abs(cell.content.value - expected) <= (tolerance ?? Math.max(Math.abs(expected) * 2e-12, 1e-14)),
          `${formula}: ${cell.content.value} differs from ${expected}`);
      } else if (expected.startsWith('#')) assert.deepEqual(cell.content, { kind: 'error', code: expected }, formula);
      else assert.deepEqual(cell.content, { kind: 'formulaString', value: expected }, formula);
    }
  });
}

test('XLSX database refreshes per-record calculations after a native input edit', () => {
  nativeChange('xlsx', 20, session => ({
    kind: 'sheet.setCell', sheet: workbookSheetId(session, 'Orchard'), cell: 'D8', value: 13,
  }), session => {
    assert.equal(formulaContent(session, 'Reference cases', 'C5').value, 13.5);
    assert.equal(formulaContent(session, 'Filter behavior', 'C24').value, 37);
    assert.equal(formulaContent(session, 'Filter behavior', 'C27').value, 3);
  });
  nativeChange('xlsx', 20, session => ({
    kind: 'sheet.setCell', sheet: workbookSheetId(session, 'Orchard'), cell: 'J2', value: 11,
  }), session => {
    assert.equal(formulaContent(session, 'Filter behavior', 'C24').value, 14);
    const criteria = session.ast().worksheets.get(workbookSheetId(session, 'Orchard')).cells.find(cell => cell.reference === 'H2');
    assert.equal(criteria.formula.text, 'D5>$J$2');
  });
});

let lookupResults;
function lookupWorkbook() {
  if (lookupResults) return lookupResults;
  const source = open('xlsx', 21);
  for (const [sheetName, groups] of xlsxLookupSheets) {
    const sheet = source.ast().worksheets.get(workbookSheetId(source, sheetName));
    for (const [, rows] of lookupRows(groups)) for (const { row, formula } of rows) {
      const cell = sheet.cells.find(({ reference }) => reference === `C${row}`);
      assert.equal(cell.formula.text.replaceAll('_xlfn.', ''), formula);
      assert.equal(cell.content, undefined, 'source lookup formula is uncached');
    }
  }
  const bytes = nativeChange('xlsx', 21, { kind: 'workbook.recalculate' }, session => {
    assert.equal(formulaContent(session, 'Reference cases', 'C5').value, '$G$5');
    assert.equal(formulaContent(session, 'Lookup behavior', 'C13').value, 10);
  });
  writeResult('lookup-and-reference-cached.xlsx', bytes);
  lookupResults = engine.xlsx('lookup-and-reference-cached.xlsx', bytes);
  return lookupResults;
}

for (const [sheetName, groups] of xlsxLookupSheets) for (const [id, rows] of lookupRows(groups)) {
  const title = id.startsWith('V') ? `XLSX-${id} calculates and preserves ${rows[0].formula.split('(')[0]} formula values`
    : `XLSX lookup applies ${id.toLowerCase()} and saves typed results`;
  test(title, () => {
    const session = lookupWorkbook();
    const sheet = session.ast().worksheets.get(workbookSheetId(session, sheetName));
    for (const { row, formula, expected } of rows) {
      const { content } = sheet.cells.find(({ reference }) => reference === `C${row}`);
      if (typeof expected === 'number') {
        assert.equal(content.kind, 'number', formula);
        assert.ok(Math.abs(content.value - expected) <= Math.max(Math.abs(expected) * 2e-12, 1e-14),
          `${formula}: ${content.value} differs from ${expected}`);
      } else if (typeof expected === 'boolean') assert.deepEqual(content, { kind: 'boolean', value: expected }, formula);
      else if (expected.startsWith('#')) assert.deepEqual(content, { kind: 'error', code: expected }, formula);
      else assert.deepEqual(content, { kind: 'formulaString', value: expected }, formula);
    }
  });
}

test('XLSX lookup refreshes dynamic targets and the formulas that depend on them after native edits', () => {
  const verify = (address, value, expected) => nativeChange('xlsx', 21, session => ({
    kind: 'sheet.setCell', sheet: workbookSheetId(session, "Feed's inputs"), cell: address, value,
  }), session => {
    for (const [cell, result] of Object.entries(expected)) assert.equal(formulaContent(session, 'Lookup behavior', cell).value, result);
  });
  verify('B2', 50, { C13: 50, C14: 62, C15: 51, C23: 78 });
  verify('F2', 'B4', { C13: 16, C14: 22, C15: 17 });
  verify('F3', 2, { C13: 10, C14: 28, C15: 11 });
});

for (const [id, row, expected, tolerance = 1e-8] of [
  ['V045', 5, [4.075, 4.075]], ['V077', 7, [-.714976], 5e-7], ['V091', 8, [-1.375374], 5e-7],
  ['V150', 9, [-.459896681, .659454094]], ['V154', 13, [10.60725309]],
  ['V198', 14, [.048387097]], ['V216', 15, [-3.644621343, -3.644621343]], ['V247', 17, [9, 1, 5]],
  ['V275', 20, [.699378606]], ['V311', 21, [.057950192]], ['V320', 22, [.359543071]],
  ['V322', 23, [.305555556]], ['V326', 24, [1.333333333]], ['V331', 25, [3.30571895]], ['V358', 26, [5.857142857, 12.25]],
]) {
  test(`XLSX-${id} matches the standard’s distribution or regression calculation`, () => {
    const session = statisticRegressionWorkbook();
    for (const [index, value] of expected.entries()) {
      const computed = formulaContent(session, 'Statistics', 'D' + (row + index)).value;
      assert.ok(Math.abs(computed - value) <= tolerance, `${computed} differs from ${value}`);
    }
  });
}
for (const [id, name, start, expected] of [
  ['V217', 'LARGE', 5, [5, 4]], ['V323', 'SMALL', 7, [3, 5]], ['V276', 'PERCENTILE', 9, [1.9, 3.25]],
  ['V277', 'PERCENTRANK', 11, [.066, .133]], ['V292', 'QUARTILE', 13, [3.5]], ['V297', 'RANK', 14, [3, 2, 2, 5]],
]) {
  test(`XLSX-${id} recalculates ECMA-376 ${name} cases and reopens the native cached values`, () => {
    const session = orderStatisticResults();
    assert.deepEqual(expected.map((_, offset) => formulaContent(session, 'Distribution review', 'C' + (start + offset)).value), expected);
  });
}
const setFormulaInput = (session, reference, content) => session.apply({
  kind: 'sheet.setTypedCell', sheetId: workbookSheetId(session, 'Inputs'), cell: reference, content,
});

test('XLSX-E163 stores the automatic, manual, and automatic-except-data-tables calculation settings', () => {
  const session = open('xlsx', 5);
  for (const mode of ['manual', 'autoNoTable', 'auto']) {
    session.apply({ kind: 'workbook.setCalculation', mode });
    assert.equal(session.ast().workbook.calculation.mode, mode);
    assert.equal(engine.xlsx('modes.xlsx', session.serialize()).ast().workbook.calculation.mode, mode);
  }
});
test('XLSX-E164 refreshes all sheets and writes cached native values without altering the formula source', () => {
  const session = open('xlsx', 5);
  session.apply({ kind: 'workbook.setCalculation', mode: 'manual' });
  const inputsId = workbookSheetId(session, 'Inputs');
  session.apply({ kind: 'sheet.setTypedCell', sheetId: inputsId, cell: 'E4',
    content: { kind: 'number', value: -10 }, formula: { kind: 'normal', text: 'B5+1' } });
  setFormulaInput(session, 'B5', { kind: 'number', value: 50 });
  assert.equal(formulaContent(session, 'Calculations', 'C4').value, 55);
  session.apply({ kind: 'workbook.recalculate' });
  assert.deepEqual(formulaContent(session, 'Calculations', 'C4'), { kind: 'number', value: 77 });
  assert.deepEqual(formulaContent(session, 'Inputs', 'E4'), { kind: 'number', value: 51 });
  assert.ok(session.undo());
  assert.equal(formulaContent(session, 'Calculations', 'C4').value, 55);
  assert.ok(session.redo());
  const bytes = session.serialize();
  const result = engine.xlsx('recalculated.xlsx', bytes);
  assert.equal(formulaContent(result, 'Inputs', 'E4').value, 51);
  assert.equal(formulaContent(result, 'Calculations', 'C4').value, 77);
  assert.match(packagePart(bytes, 'xl/worksheets/sheet1.xml'), /<(?:x:)?f>SUM\(Inputs!B4:B6\)<\/(?:x:)?f>\s*<(?:x:)?v>77<\/(?:x:)?v>/u);
  writeResult('recalculated.xlsx', bytes);
});
test('XLSX-E165 recalculates the chosen sheet and retains the other worksheet caches', () => {
  const session = open('xlsx', 5);
  session.apply({ kind: 'workbook.setCalculation', mode: 'manual' });
  const inputsId = workbookSheetId(session, 'Inputs');
  const calcId = workbookSheetId(session, 'Calculations');
  session.apply({ kind: 'sheet.setTypedCell', sheetId: inputsId, cell: 'E4',
    content: { kind: 'number', value: -10 }, formula: { kind: 'normal', text: 'B5+1' } });
  setFormulaInput(session, 'B5', { kind: 'number', value: 50 });
  session.apply({ kind: 'sheet.recalculate', sheetId: calcId });
  const result = engine.xlsx('recalculated-sheet.xlsx', session.serialize());
  assert.equal(formulaContent(result, 'Calculations', 'C4').value, 77);
  assert.equal(formulaContent(result, 'Inputs', 'E4').value, -10);
});
test('XLSX-E170 input edits update cross-sheet dependencies and leave unrelated caches untouched', () => {
  const session = open('xlsx', 5);
  session.apply({ kind: 'workbook.setCalculation', mode: 'auto' });
  const original = session.ast().workbook;
  assert.equal(original.calculation.mode, 'auto');
  setFormulaInput(session, 'B5', { kind: 'number', value: 35 });
  const current = engine.xlsx('after-edit.xlsx', session.serialize());
  for (const result of [session, current]) {
    assert.equal(formulaContent(result, 'Calculations', 'C4').value, 62);
    assert.equal(formulaContent(result, 'Calculations', 'C6').value, 24);
    assert.equal(formulaContent(result, 'Calculations', 'C7').value, 'Check');
    assert.equal(formulaContent(result, 'Calculations', 'C9').value, 'NB-35');
    assert.equal(cell(result.ast().preview.workbook.sheets[0], 'C4').value, '62');
  }
});
test('XLSX-E171 persists native calculation errors and keeps an unavailable volatile cache', () => {
  const session = open('xlsx', 5);
  session.apply({ kind: 'workbook.setCalculation', mode: 'auto' });
  const inputsId = workbookSheetId(session, 'Inputs');
  session.apply({ kind: 'sheet.setTypedCell', sheetId: inputsId, cell: 'E4',
    content: { kind: 'number', value: 6 }, formula: { kind: 'normal', text: '1/(B5-28)' } });
  session.apply({ kind: 'sheet.setTypedCell', sheetId: inputsId, cell: 'E5',
    content: { kind: 'number', value: 0.5 }, formula: { kind: 'normal', text: 'RAND()' } });
  session.apply({ kind: 'workbook.recalculate' });
  const result = engine.xlsx('recalculated-errors.xlsx', session.serialize());
  assert.deepEqual(formulaContent(result, 'Inputs', 'E4'), { kind: 'error', code: '#DIV/0!' });
  assert.equal(formulaContent(result, 'Inputs', 'E5').value, 0.5);
});

let workbookWithStandardResults;
function readStandardFormulaResults() {
  if (workbookWithStandardResults) return workbookWithStandardResults;
  const source = buildXlsxStandardExampleWorkbook(readFileSync(fixture('xlsx', 5)));
  const session = engine.xlsx('ecma-376-formulas.xlsx', source, { clock: { now: () => new Date(2006, 0, 2, 12) } });
  session.apply({ kind: 'workbook.recalculate' });
  const bytes = session.serialize();
  writeResult('ecma-376-formulas.xlsx', bytes);
  workbookWithStandardResults = engine.xlsx('ecma-376-formulas.xlsx', bytes);
  return workbookWithStandardResults;
}

for (const [clause, cases] of standardFormulaRows) {
  const id = 'XLSX-V' + String(clause + 28).padStart(3, '0');
  const fn = cases[0].item[0].split('(')[0];
  test(id + ' ECMA-376 §18.17.7.' + clause + ' ' + fn + ' evaluates and reopens with the expected native cache', () => {
    const session = readStandardFormulaResults();
    for (const { row, item: [formula, expected, tolerance] } of cases) {
      const content = formulaContent(session, 'Inputs', 'K' + row);
      const actual = content?.value ?? content?.code;
      if (typeof expected === 'number' && (!Number.isInteger(expected) || tolerance !== undefined)) {
        assert.equal(content?.kind, 'number', formula);
        assert.ok(Math.abs(actual - expected) <= Math.max(Math.abs(expected) * (tolerance ?? 2e-9), 5.1e-10),
          formula + ': expected ' + expected + ', received ' + actual);
      } else assert.equal(actual, expected, formula);
    }
  });
}
test('XLSX-V048 XLSX-V084 XLSX-V335 XLSX-V337 calculate ECMA criteria examples and array products into native caches', () => {
  const assertSheet = (session, name, expected, start = 2) => {
    expected.forEach((value, index) => {
      const content = formulaContent(session, name, 'G' + (start + index));
      const actual = content?.value ?? content?.code;
      if (typeof value === 'number' && !Number.isInteger(value)) assert.ok(Math.abs(actual - value) < 1e-10, name + ' ' + index);
      else assert.equal(actual, value, name + ' G' + (start + index));
    });
  };
  const verify = session => {
    assertSheet(session, 'Averages', [25, '#DIV/0!']);
    assertSheet(session, 'Grades', [80.5, 87.5, '#VALUE!', 84.5]);
    assertSheet(session, 'Thresholds', [2, 3, 2, 3, 2, 2, 20, 27, 10, 10]);
    assertSheet(session, 'Quotas', [1, 2, 1, '#VALUE!']);
    // SUMIFS aligns the result area at B2 to the first criterion range.
    // G2 and G5 use one column. G4 has two one-cell criteria, both true.
    assertSheet(session, 'Sales', [353, 0, 34, 366, 353, 90]);
    // Part 1 §18.17.7.309 specifies #NUM! for the mismatched arrays in G19.
    assertSheet(session, 'Range checks', [113, 1048569, 4, 12, 125, 125 / 3, 377, 26, 26, 23, 12, 36, 1, 5, 23, 46, 42, '#NUM!', 16, 11]);
  };
  const bytes = nativeChange('xlsx', 12, { kind: 'workbook.recalculate' }, verify);
  writeResult('xlsx-criteria-native-results.xlsx', bytes);
  const reopened = engine.xlsx('xlsx-criteria-native-results.xlsx', bytes);
  const sales = workbookSheetId(reopened, 'Sales');
  reopened.apply({ kind:'sheet.setCell', sheet:sales, cell:'B3', value:354 });
  assertSheet(reopened, 'Sales', [354, 0, 34, 367, 354, 90]);
  reopened.undo();
  assertSheet(reopened, 'Sales', [353, 0, 34, 366, 353, 90]);
  reopened.redo();
  assertSheet(reopened, 'Sales', [354, 0, 34, 367, 354, 90]);
  const sheet = workbookSheetId(reopened, 'Range checks');
  reopened.apply({ kind: 'sheet.setCell', sheet, cell: 'B4', value: 33 });
  assertSheet(reopened, 'Range checks', [19, 146, 146 / 3], 5);
  assertSheet(reopened, 'Range checks', [33, 57], 12);
  const published = reopened.serialize();
  writeResult('xlsx-saved-criteria-update.xlsx', published);
  const saved = engine.xlsx('xlsx-saved-criteria-update.xlsx', published);
  assertSheet(saved, 'Sales', [354, 0, 34, 367, 354, 90]);
  assertSheet(saved, 'Range checks', [33, 57], 12);
  assertSheet(saved, 'Range checks', ['#NUM!'], 19);
  assert.ok(reopened.undo());
  assertSheet(reopened, 'Range checks', [12, 36], 12);
});

test('XLSX-V047 XLSX-V117 XLSX-V163 XLSX-V328 XLSX-V330 XLSX-V340 XLSX-V341 XLSX-V367 XLSX-V369 compute typed statistics and paired arrays through AST save and reload', () => {
  const values = [
    ['Statistics', [10,5.5,5,4/3,3,6.906666667,6.906666667,5.444454702,6.633780588,6.12422217920201,5.6173600913689015,
      1,0,0,0,1.9663841605003503,1.7950549357115013,58/15,29/9,23.72902583,21.66153785,2683.2,2146.56,'#NUM!','#NUM!']],
    ['Pairs', [-55,-64,521,480,79,78,88,97,'#N/A']],
  ];
  const verify = session => {
    for (const [name, expected] of values) for (const [index, target] of expected.entries()) {
      const cell = 'D' + (index + 2);
      const content = formulaContent(session, name, cell);
      const actual = content?.value ?? content?.code;
      if (typeof target === 'number' && !Number.isInteger(target)) {
        assert.ok(Math.abs(actual - target) < 5e-8, name + '!' + cell + ' expected ' + target + ', received ' + actual);
      } else assert.equal(actual, target, name + '!' + cell);
    }
  };
  const bytes = nativeChange('xlsx', 13, { kind: 'workbook.recalculate' }, verify);
  writeResult('xlsx-typed-statistics-native-results.xlsx', bytes);
  const reopened = engine.xlsx('xlsx-typed-statistics-native-results.xlsx', bytes);
  reopened.apply({ kind: 'sheet.setCell', sheet: workbookSheetId(reopened, 'Pairs'), cell: 'B11', value: 4 });
  assert.equal(formulaContent(reopened, 'Pairs', 'D8').value, 95);
  assert.equal(formulaContent(reopened, 'Pairs', 'D9').value, 104);
});

test('Recalculate authored uncached calendar formulas with real holiday references in the 1904 date system', () => {
  const source = open('xlsx', 9);
  const title = 'Calendar cases';
  assert.match(packagePart(source.serialize(), 'xl/worksheets/sheet1.xml'), /<c r="B4"><f>YEAR\(30000\)<\/f><v><\/v><\/c>/u);
  const id = workbookSheetId(source, title);
  assert.equal(source.ast().worksheets.get(id).opaqueSource, undefined);
  assert.equal(formulaContent(source, title, 'B4'), undefined);
  assert.equal(source.ast().workbook.properties.dateSystem, '1904');
  const bytes = nativeChange('xlsx', 9, { kind: 'workbook.recalculate' }, session => {
    assert.equal(session.ast().workbook.properties.dateSystem, '1904');
    for (let row = 4; row <= 18; row++) {
      const actual = formulaContent(session, title, 'B' + row);
      const expected = formulaContent(session, title, 'C' + row);
      assert.equal(actual?.kind, 'number', 'formula at B' + row);
      assert.equal(actual.value, expected.value, 'formula at B' + row);
    }
    assert.equal(session.ast().worksheets.get(id).cells.find(cell => cell.reference === 'B14').formula.text,
      'NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"0000110",\'Public holidays\'!A2:A3)');
  });
  writeResult('calendar-recalculated.xlsx', bytes);
});
const auditName = 'Reference audit';
function nativeFormula(session, name, ref) {
  const worksheet = session.ast().worksheets.get(workbookSheetId(session, name));
  return worksheet.cells.find(item => item.reference === ref)?.formula;
}

test('XLSX-P175 XLSX-P176 XLSX-P177 XLSX-P178 XLSX-P179 records original syntax and distinguishes constants and omitted arguments', async () => {
  const read = await reader('xlsx', 10);
  const sheet = workbookSheetId(open('xlsx', 10), auditName);
  const inspect = async cell => (await read({ view: 'formulaAudit', sheet, cell, direction: 'precedents' })).syntax;
  const quoted = await inspect('B19');
  assert.equal(quoted.source, 'IF(FALSE,#DIV/0!,"Brackets [keep text] and a ""quote""")');
  assert.deepEqual(quoted.expression.arguments.map(argument => [argument.kind, argument.code ?? argument.value]), [
    ['boolean', false], ['error', '#DIV/0!'], ['text', 'Brackets [keep text] and a "quote"'],
  ]);
  assert.deepEqual(quoted.tokens.slice(2, 5).map(token => quoted.source.slice(token.start, token.end)), ['FALSE', ',', '#DIV/0!']);
  const display = inspectXlsxFormula('=  ' + quoted.source);
  assert.equal(display.tokens[0].start, 3);
  assert.equal(display.source.slice(display.tokens[4].start, display.tokens[4].end), '#DIV/0!');
  const matrix = (await inspect('B20')).expression.arguments[0];
  assert.equal(matrix.kind, 'array');
  assert.deepEqual(matrix.rows.map(row => row.map(node => [node.kind, node.value])), [[['number', 1], ['number', 2.5]], [['number', 3], ['number', 4]]]);
  const arguments_ = (await inspect('B17')).expression.arguments;
  assert.deepEqual(arguments_.map(argument => [argument.kind, argument.value]), [['boolean', true], ['missing', undefined], ['text', '']]);
});

test('XLSX-P178 reads signed and mixed literal arrays and retains unsupported authored expressions on save', () => {
  const sourcePath = fixture('xlsx', 10);
  const original = readFileSync(sourcePath);
  const openSample = bytes => engine.xlsx(sourcePath, bytes);
  const numeric = 'SUM({-1.25E+1,2.5;3,4})';
  const mixed = 'IFERROR(INDEX({TRUE,"cargo";#N/A,-1.25E+1},2,1),"blocked")';
  for (const invalid of ['{A1,2}', '{1+2,3}', '{12%,3}', '{(1),2}', '{{1,2},{3,4}}', '{SUM(A1:A2),2}', '{1,2;3}']) {
    assert.throws(() => inspectXlsxFormula(invalid), /array entries must be scalar constants|rows must have equal width/u, invalid);
  }
  const workbook = openSample(original);
  const sheet = workbookSheetId(workbook, auditName);
  const edit = (cell, text) => ({ kind: 'sheet.setCell', sheet, cell, value: null, formula: { kind: 'normal', text } });
  workbook.apply({ kind: 'document.batch', commands: [edit('B20', numeric), edit('B25', mixed)] });
  workbook.apply({ kind: 'workbook.recalculate' });
  const saved = workbook.save();
  const reopened = openSample(saved);
  assert.equal(nativeFormula(reopened, auditName, 'B20').text, numeric);
  assert.equal(formulaContent(reopened, auditName, 'B20').value, -3);
  assert.equal(nativeFormula(reopened, auditName, 'B25').text, mixed);
  assert.equal(formulaContent(reopened, auditName, 'B25').value, 'blocked');
  const array = inspectXlsxFormula(mixed).expression.arguments[0].arguments[0];
  assert.deepEqual(array.rows.map(row => row.map(value => value.kind)), [['boolean','text'],['error','unary']]);
  assert.equal(array.rows[1][1].operand.lexical, '1.25E+1');

  const parts = unzipSync(original);
  const part = workbook.ast().workbook.sheets[0].partPath;
  const source = Buffer.from(parts[part]).toString();
  const malformedText = 'SUM({A1,2;3,4})';
  assert.ok(source.includes('SUM({1,2.5;3,4})'));
  parts[part] = Buffer.from(source.replace('SUM({1,2.5;3,4})', malformedText));
  const malformed = openSample(zipSync(parts));
  const syntax = malformed.readWorkbookView({ view: 'formulaAudit', sheet, cell: 'B20', direction: 'precedents' });
  assert.equal(syntax.formula, malformedText);
  assert.match(syntax.diagnostic.message, /array entries must be scalar constants/u);
  malformed.apply({ kind: 'sheet.setCell', sheet, cell: 'A25', value: 'An unrelated value edit' });
  const preserved = openSample(malformed.save());
  assert.equal(nativeFormula(preserved, auditName, 'B20').text, malformedText);
  writeResult('xlsx-10-array-constants-reopened.xlsx', saved);
});

test('XLSX-P180 XLSX-P181 XLSX-P182 XLSX-P183 XLSX-P184 parses Excel precedence, explicit groups and all four axis combinations', () => {
  const workbook = open('xlsx', 10);
  const source = nativeFormula(workbook, auditName, 'B18').text;
  const { expression } = inspectXlsxFormula(source);
  assert.deepEqual([expression.operator, expression.left.operator, expression.right.operator], ['+', '^', '*']);
  assert.equal(expression.left.left.kind, 'group');
  assert.equal(expression.left.left.expression.operator, '-');
  assert.equal(expression.right.right.kind, 'group');
  assert.equal(serializeXlsxFormula(expression), source);
  const refs = inspectXlsxFormula(nativeFormula(workbook, auditName, 'B22').text).tokens.filter(token => token.type === 'reference');
  assert.deepEqual(refs.map(token => token.value), ['$B3', 'B$3', '$B$3', 'B3']);
  assert.match(serializeXlsxFormula(inspectXlsxFormula('2^3^2').expression), /^2\^3\^2$/u);
  assert.equal(inspectXlsxFormula('2^3^2').expression.left.operator, '^');
});

test('XLSX-P185 XLSX-P186 XLSX-P187 XLSX-P188 XLSX-P189 XLSX-P190 XLSX-P191 XLSX-P192 XLSX-P193 XLSX-V018 resolves authored reference grammar and recalculates saved copies', async () => {
  const original = open('xlsx', 10);
  const id = workbookSheetId(original, auditName);
  const read = await reader('xlsx', 10);
  const view = cell => read({ view: 'formulaAudit', sheet: id, cell, direction: 'precedents' });
  const [column, rows, threeD, external, table, local, union, intersection, direct] = await Promise.all(
    ['B5','B6','B7','B14','B23','B12','B9','B10','B4'].map(view));
  assert.deepEqual(column.targets.map(({ start, end }) => [start, end]), [['B1', 'B1048576']]);
  assert.deepEqual(rows.targets.map(({ start, end }) => [start, end]), [['A4', 'XFD5']]);
  assert.deepEqual(threeD.targets.map(({ name, start, end }) => [name, start, end]), [['Q1 data', 'B4', 'B6'], ['Q2 data', 'B4', 'B6'], ['Q3 data', 'B4', 'B6']]);
  assert.deepEqual(external.syntax.expression, { kind: 'reference', reference: '$B$4', sheet: 'Remote', workbook: '1' });
  assert.deepEqual(external.targets, []);
  const selector = table.syntax.expression.arguments[0];
  assert.equal(selector.table, 'ReadingsData');
  assert.deepEqual(selector.selector, { sections: ['headers', 'data'], firstColumn: 'Hours', lastColumn: 'Rate#USD' });
  assert.deepEqual(table.targets.map(({ start, end }) => [start, end]), [['B3', 'C6']]);
  assert.deepEqual(local.syntax.expression, { kind: 'name', name: 'ShiftHours', sheet: 'Q2 data' });
  assert.deepEqual(local.targets.map(({ name, start }) => [name, start]), [['Q2 data', 'B4']]);
  assert.equal(union.syntax.expression.arguments[0].expression.kind, 'union');
  assert.deepEqual(union.targets.map(({ start, end }) => [start, end]), [['B4', 'B5'], ['B6', 'B6']]);
  assert.equal(intersection.syntax.expression.arguments[0].kind, 'intersection');
  assert.deepEqual(intersection.targets.map(({ start, end }) => [start, end]), [['C5', 'C5']]);
  assert.equal(direct.syntax.expression.left.arguments[0].kind, 'range');
  assert.deepEqual(direct.targets.map(({ name, start, end }) => [name, start, end]), [['Q2 data', 'B4', 'B6'], [auditName, 'B3', 'B3']]);
  const saved = nativeChange('xlsx', 10, { kind: 'workbook.recalculate' }, session => {
    for (let row = 4; row <= 24; row++) {
      const actual = formulaContent(session, auditName, 'B' + row);
      const expected = formulaContent(session, auditName, 'C' + row);
      assert.equal(actual?.value ?? actual?.code, expected.value?.text ?? expected.value ?? expected.code, 'formula in B' + row);
    }
    assert.equal(formulaContent(session, 'Q2 data', 'D4').value, 12);
    assert.equal(formulaContent(session, 'Q2 data', 'F4').value, 2);
    assert.equal(formulaContent(session, auditName, 'B14').value, 52);
  });
  assert.equal(packagePart(saved, 'xl/externalLinks/externalLink1.xml'), packagePart(readFileSync(fixture('xlsx', 10)), 'xl/externalLinks/externalLink1.xml'));
  const edited = engine.xlsx('reference-audit.xlsx', saved);
  const q2 = workbookSheetId(edited, 'Q2 data');
  for (const [value, total] of [[23,43], [null,20]]) {
    edited.apply({ kind: 'sheet.setCell', sheet: q2, cell: 'B70000', value });
    assert.equal(formulaContent(edited, auditName, 'B5').value, total);
  }
  const empty = await read({ view: 'formulaAudit', sheet: q2, cell: 'B70000', direction: 'dependents' });
  assert.ok(empty.targets.some(item => item.name === auditName && item.start === 'B5'));
  writeResult('formula-audit-recalculated.xlsx', saved);
});

test('XLSX-P194 XLSX-P195 XLSX-P196 XLSX-P197 XLSX-P198 reads shared followers, legacy arrays and both data-table input modes', async () => {
  const source = open('xlsx', 10);
  const sheet = 'Q3 data';
  const follower = nativeFormula(source, sheet, 'F5');
  assert.deepEqual([follower.role, follower.masterCell, follower.range.reference, follower.masterText], ['follower','F4','F4:F5','B4+$B$4+B$4+$B4']);
  const read = await reader('xlsx', 10);
  const { formula } = await read({ view: 'formulaAudit', sheet: workbookSheetId(source, sheet), cell: 'F5', direction: 'precedents' });
  assert.equal(formula, 'B5+$B$4+B$4+$B5');
  assert.equal(nativeFormula(source, sheet, 'H4').range.reference, 'H4:H5');
  const single = nativeFormula(source, sheet, 'J4');
  const double = nativeFormula(source, sheet, 'L4');
  assert.deepEqual([single.kind, single.range.reference, single.twoDimensional, single.rowInput, single.inputCell1], ['dataTable','J4:J5',false,false,'B4']);
  assert.deepEqual([double.kind, double.range.reference, double.twoDimensional, double.inputCell1, double.inputCell2], ['dataTable','L4:M5',true,'B4','C4']);
  source.apply({ kind: 'workbook.recalculate' });
  const saved = engine.xlsx('grouped-formulas.xlsx', source.serialize());
  assert.equal(formulaContent(saved, sheet, 'F5').value, 58);
  assert.equal(nativeFormula(saved, sheet, 'F5').masterCell, 'F4');
  assert.equal(nativeFormula(saved, sheet, 'H4').range.reference, 'H4:H5');
});

test('XLSX-P197 writes a row-oriented input table and calculates against its parsed range before saving', () => {
  const workbook = open('xlsx', 10);
  const name = 'Q3 data';
  const sheet = workbookSheetId(workbook, name);
  assert.equal(workbook.ast().metadataCatalog, undefined);
  const result = workbook.apply({ kind: 'document.batch', commands: [
    { kind: 'sheet.setCell', sheet, cell: 'O4', value: null, formula: { kind: 'normal', text: 'B4*2' } },
    { kind: 'sheet.setCell', sheet, cell: 'P3', value: 16 },
    { kind: 'sheet.setCell', sheet, cell: 'Q3', value: 19 },
    { kind: 'sheet.setTypedCell', sheetId: sheet, cell: 'P4', content: { kind: 'number', value: 0 },
      formula: { kind: 'dataTable', range: 'P4:Q4', rowInput: true, inputCell1: 'B4' } },
  ] });
  assert.equal(result.changed, true);
  const verify = session => {
    const master = nativeFormula(session, name, 'P4');
    assert.deepEqual([master.kind, master.range.reference, master.range.startCell, master.rowInput, master.inputCell1],
      ['dataTable','P4:Q4','P4',true,'B4']);
    assert.equal(formulaContent(session, name, 'P4').value, 32);
    assert.equal(formulaContent(session, name, 'Q4').value, 38);
  };
  verify(workbook);
  const bytes = workbook.save();
  verify(engine.xlsx('row-input-table.xlsx', bytes));
  assert.match(packagePart(bytes, 'xl/worksheets/sheet4.xml'), /<f\b(?=[^>]*\bt="dataTable")(?=[^>]*\bref="P4:Q4")(?=[^>]*\bdtr="1")/u);
  writeResult('xlsx-10-row-input-data-table-reopened.xlsx', bytes);
});

test('XLSX-E150 XLSX-E151 cycles a shared parser reference span and writes the qualified formula into its original cell', () => {
  const picked = "=SUM('Shift''s notes'!B3:B5)";
  const cursor = picked.indexOf('B3') + 1;
  assert.deepEqual(xlsxFormulaPointSpan('=SUM(', 5, 5), { start: 5, end: 5 });
  assert.equal(xlsxFormulaPointSpan('=SUM("B3:B5")', 7, 7), undefined);
  assert.equal(cycleXlsxFormulaReference('=SUM("B3:B5")', 7, 7), undefined);
  const fixed = cycleXlsxFormulaReference(picked, cursor, cursor);
  assert.equal(fixed.replacement, "'Shift''s notes'!$B$3:$B$5");
  assert.equal(cycleXlsxFormulaReference("=SUM('Q West'!$A:$B)", 18, 18).replacement, "'Q West'!A:B");
  const text = picked.slice(1, fixed.span.start) + fixed.replacement + picked.slice(fixed.span.end);
  const bytes = nativeChange('xlsx', 11, session => ({ kind: 'sheet.setCell', sheet: workbookSheetId(session, 'Dispatch'), cell: 'D4',
    value: null, formula: { kind: 'normal', text } }), session => {
    assert.equal(nativeFormula(session, 'Dispatch', 'D4').text, "SUM('Shift''s notes'!$B$3:$B$5)");
    assert.equal(formulaContent(session, 'Dispatch', 'D4').value, 73);
    assert.equal(formulaContent(session, "Shift's notes", 'B3').value, 13);
  });
  assert.match(packagePart(bytes, 'xl/worksheets/sheet1.xml'), /<f>SUM\('Shift''s notes'!\$B\$3:\$B\$5\)<\/f><v>73<\/v>/u);
  writeResult('formula-picked-across-sheets.xlsx', bytes);
});

test('XLSX-V070 XLSX-V309 verifies coordinates and full row and column arrays in the standard cases', () => {
  const source = open('xlsx', 10);
  const name = 'Q1 data';
  const sheet = workbookSheetId(source, name);
  source.apply({ kind: 'document.batch', commands: xlsxCoordinateExamples.map(([,cell,text]) => ({
    kind: 'sheet.setCell', sheet, cell, formula: { kind:'normal',text }, value: null,
  })) });
  source.apply({ kind: 'workbook.recalculate' });
  const reopened = engine.xlsx('coordinates.xlsx', source.serialize());
  for (const [,cell,,expected] of xlsxCoordinateExamples) assert.equal(formulaContent(reopened, name, cell).value, expected);
});
test('XLSX-P068 retains the workbook tab order', () => {
  assert.deepEqual(open('xlsx', 1).ast().workbook.sheets.map(sheet => sheet.name), ['Summary', 'Readings', 'Stations']);
});
test('XLSX-P069 reads the saved active sheet from workbookView', () => {
  const { workbook } = open('xlsx', 'files/sample2.xlsx').ast();
  const active = workbook.views[0].activeSheet;
  assert.equal(active, 0);
  assert.equal([...open('xlsx', 'files/sample2.xlsx').ast().worksheets.values()][active].views[0].tabSelected, true);
});
test('XLSX-P070 distinguishes ordinary hidden and veryHidden sheets', () => {
  assert.equal(open('xlsx', 6).ast().workbook.sheets[1].state, 'hidden');
  assert.equal(open('xlsx', 8).ast().workbook.sheets[1].state, 'veryHidden');
});
test('XLSX-P075 reads the stored window geometry and sheet-tab ratio', () => {
  const { x, y, width, height, tabRatio } = open('xlsx', 'files/sample2.xlsx').ast().workbook.views[0];
  assert.deepEqual([x, y, width, height, tabRatio], [7080, 320, 25360, 15300, 500]);
});
test('XLSX-P078 parses saved freeze split, corner and pane', () => {
  assert.deepEqual(firstSheetModel(6).views[0].pane, { state: 'frozen', xSplit: 1, ySplit: 3, topLeftCell: 'B4', activePane: 'bottomRight' });
});
test('XLSX-P080 parses the saved active cell and selected range', () => {
  const [sheet] = open('xlsx', 'files/sample2.xlsx').ast().worksheets.values();
  assert.deepEqual(sheet.views[0].selections[0], { pane: 'topLeft', activeCell: 'C8', activeCellId: 0, ranges: ['C8'] });
});
test('XLSX-P082 reads both visible and hidden grid lines from sheet views', () => {
  const [sheet] = open('xlsx', 'files/sample2.xlsx').ast().worksheets.values();
  assert.equal(firstSheetModel(6).views[0].showGridLines, false);
  assert.equal(sheet.views[0].showGridLines, true);
});
const paneFixtureView = (session, name) => session.ast().worksheets.get(workbookSheetId(session, name)).views[0];
test('XLSX-P081 parses authored right-to-left sheet direction independently from other sheets', () => {
  const session = open('xlsx', 22);
  assert.equal(paneFixtureView(session, 'Readings').rightToLeft, false);
  assert.equal(paneFixtureView(session, 'Review').rightToLeft, true);
});
test('XLSX-P083 parses explicit hidden headings and the default visible headings', () => {
  const session = open('xlsx', 22);
  assert.equal(paneFixtureView(session, 'Readings').showRowColumnHeaders, true);
  assert.equal(paneFixtureView(session, 'Review').showRowColumnHeaders, false);
});
test('XLSX-P084 reads multiple authored grid scales including both native zoom boundaries', () => {
  const session = open('xlsx', 22);
  const sheets = ['Readings', 'Review', 'Archive', 'Restricted controls'];
  assert.deepEqual(sheets.map(name => paneFixtureView(session, name).zoomScale), [100, 125, 400, 10]);
});
test('XLSX-P085 parses normal and page layout sheet view modes', () => {
  const session = open('xlsx', 22);
  assert.equal(paneFixtureView(session, 'Readings').view, 'normal');
  assert.equal(paneFixtureView(session, 'Review').view, 'pageLayout');
});

test('XLSX-E115 hides the selected worksheet with no legacy fallback and protects the last visible sheet', () => {
  nativeChange('xlsx', 22, session => ({ kind: 'workbook.setSheetState', sheetId: workbookSheetId(session, 'Review'), state: 'hidden' }), session => {
    assert.deepEqual(session.ast().workbook.sheets.map(sheet => sheet.state), ['visible', 'hidden', 'hidden', 'veryHidden']);
    assert.equal(cell(session.ast().preview.workbook.sheets[1], 'A1').value, 'Review log');
  });
  const only = open('xlsx', 22);
  only.apply({ kind: 'workbook.setSheetState', sheetId: workbookSheetId(only, 'Review'), state: 'hidden' });
  assert.throws(() => only.apply({ kind: 'workbook.setSheetState', sheetId: workbookSheetId(only, 'Readings'), state: 'hidden' }), /at least one visible sheet/u);
  assert.equal(only.ast().workbook.sheets[0].state, 'visible');
});

test('XLSX-E116 changes the eligible Hidden sheet to Visible and preserves the VeryHidden sheet', () => {
  nativeChange('xlsx', 22, session => ({ kind: 'workbook.setSheetState', sheetId: workbookSheetId(session, 'Archive'), state: 'visible' }), session => {
    assert.deepEqual(session.ast().workbook.sheets.map(sheet => sheet.state), ['visible', 'visible', 'visible', 'veryHidden']);
    assert.equal(cell(session.ast().preview.workbook.sheets[2], 'A1').value, 'Archive index');
  });
});

for (const [id, description, fields, verify] of [
  ['E141', 'freezes several top rows in the native sheet view', { pane: { state: 'frozen', xSplit: 0, ySplit: 4, topLeftCell: 'A5', activePane: 'bottomLeft' } },
    view => assert.deepEqual(view.pane, { state: 'frozen', xSplit: 0, ySplit: 4, topLeftCell: 'A5', activePane: 'bottomLeft' })],
  ['E142', 'freezes several initial columns in the native sheet view', { pane: { state: 'frozen', xSplit: 3, ySplit: 0, topLeftCell: 'D1', activePane: 'topRight' } },
    view => assert.deepEqual(view.pane, { state: 'frozen', xSplit: 3, ySplit: 0, topLeftCell: 'D1', activePane: 'topRight' })],
  ['E143', 'removes a pre-existing two-axis frozen pane and its XML', { pane: null },
    (view, bytes) => { assert.equal(view.pane, undefined); assert.doesNotMatch(packagePart(bytes, 'xl/worksheets/sheet1.xml'), /<(?:\w+:)?pane\b/u); }],
  ['E144', 'persists hidden row and column headings at the chosen sheet only', { showRowColumnHeaders: false },
    (view, bytes) => { assert.equal(view.showRowColumnHeaders, false); assert.match(packagePart(bytes, 'xl/worksheets/sheet1.xml'), /showRowColHeaders="(?:0|false)"/u); }],
]) {
  test(`XLSX-${id} ${description}`, () => {
    const original = open('xlsx', 22);
    nativeChange('xlsx', 22, session => ({
      kind: 'sheet.setViewState', sheetId: workbookSheetId(session, 'Readings'), workbookViewId: 0, ...fields,
    }), (session, bytes, reopened) => {
      const view = paneFixtureView(session, 'Readings');
      verify(view, reopened ? bytes : session.serialize());
      assert.deepEqual(paneFixtureView(session, 'Review'), paneFixtureView(original, 'Review'));
      assert.deepEqual(formulaContent(session, 'Readings', 'T4'), formulaContent(original, 'Readings', 'T4'));
    });
  });
}
test('XLSX-P086 reads the 1904 epoch and resolves a known 1904 date serial', () => {
  const { workbook } = open('xlsx', 8).ast();
  assert.equal(workbook.properties.dateSystem, '1904');
  assert.equal(cell(sheet(8), 'B4').rawValue, '44440');
  assert.equal(cell(sheet(8), 'B4').value, '2025-09-02');
  assert.equal(open('xlsx', 1).ast().workbook.properties.dateSystem, '1900');
});
test('XLSX-P087 parses identical names independently at workbook and worksheet scope', () => {
  const model = open('xlsx', 1);
  const read = () => model.ast().workbook.definedNames;
  model.apply({ kind: 'workbook.upsertDefinedName', name: 'ReadingWindow', formula: "'Readings'!$B$4:$C$6" });
  model.apply({ kind: 'workbook.upsertDefinedName', name: 'ReadingWindow', formula: "'Summary'!$A$4:$A$5",
    scopeSheetId: model.ast().workbook.sheets[1].id });
  const expected = [
    [{ kind: 'workbook' }, "'Readings'!$B$4:$C$6"],
    [{ kind: 'sheet', sheetId: 'workbook:sheet:2' }, "'Summary'!$A$4:$A$5"],
  ];
  assert.deepEqual(read().map(item => [item.scope, item.formula]), expected);
  assert.deepEqual(createXlsxDocumentSession('scoped-names.xlsx', model.serialize()).ast().workbook.definedNames
    .map(item => [item.scope, item.formula]), expected);
});
test('XLSX-P088 preserves a hidden name with its original quoted sheet reference', () => {
  const model = open('xlsx', 1);
  model.apply({ kind: 'workbook.upsertDefinedName', name: 'HiddenWindow', formula: "'Stations'!$A$1:$C$4", hidden: true });
  const result = createXlsxDocumentSession('hidden-name.xlsx', model.serialize()).ast().workbook.definedNames[0];
  assert.deepEqual([result.name, result.hidden, result.formula], ['HiddenWindow', true, "'Stations'!$A$1:$C$4"]);
});
function numberFormatFrom(session, address) {
  const presentation = [...session.ast().worksheets.values()][0].cellPresentations.get(address);
  return parseXlsxNumberFormat(presentation.resolvedStyle.numberFormat.code);
}
function formatRange(session, range, code) {
  return { kind: 'sheet.setRangeStyle', sheetId: session.ast().workbook.sheets[1].id, range, style: { numberFormat: code } };
}
function formatGrid(session, tab = 0) {
  const sheet = session.ast().workbook.sheets[tab].id;
  return session.readWorkbookView({ view: 'grid', sheet, rowStart: 5, rowCount: 18, columnStart: 2, columnCount: 2 });
}
const styledNumberCode = '#,##0.00;[Red](#,##0.00);"-";"Ref: "@';
test('XLSX-P135 preserves the separate numeric, negative, zero, and text sections', () => {
  const format = numberFormatFrom(open('xlsx', 23), 'C14');
  assert.deepEqual(format.sections.map(section => section.kind), ['number', 'number', 'literal', 'text']);
  assert.equal(serializeXlsxNumberFormat(format), styledNumberCode);
});
test('XLSX-P136 parses the relational condition and numeric threshold', () => {
  assert.deepEqual(numberFormatFrom(open('xlsx', 23), 'C17').sections[0].condition, { operator: '>=', value: 1000 });
});
test('XLSX-P137 parses LCID separately from the currency symbol', () => {
  const source = open('xlsx', 23);
  assert.deepEqual(numberFormatFrom(source, 'C7').sections[0].locale, { localeId: '804', currency: '' });
  assert.deepEqual(numberFormatFrom(source, 'C11').sections[0].locale, { localeId: '407', currency: '€' });
});
test('XLSX-P138 retains the color and the separate parenthetical and quoted affixes', () => {
  const format = numberFormatFrom(open('xlsx', 23), 'C14');
  assert.equal(format.sections[1].color, 'Red');
  assert.equal(format.sections[1].tokens.at(1).raw, '(');
  assert.equal(format.sections[1].tokens.at(-1).raw, ')');
  assert.equal(format.sections[3].tokens[0].value, 'Ref: ');
});
test('XLSX-P139 distinguishes spacer alignment from a displayed closing parenthesis', () => {
  assert.deepEqual(numberFormatFrom(open('xlsx', 23), 'C17').sections[0].tokens.at(-1),
    { kind: 'spacing', raw: '_)', value: ')' });
});
test('XLSX-P140 recognizes elapsed hours independently of minute and second tokens', () => {
  const format = numberFormatFrom(open('xlsx', 23), 'C8');
  assert.deepEqual(format.sections[0].tokens[0], { kind: 'elapsedTime', raw: '[h]', width: 1, symbol: 'h' });
  assert.deepEqual(format.sections[0].tokens.filter(token => token.kind === 'dateTime').map(token => [token.symbol, token.width]),
    [['m', 2], ['s', 2]]);
});
test('XLSX-P141 preserves an opaque format marker through a native edit and independent reopen', () => {
  const saved = nativeChange('xlsx', 23, session => formatRange(session, 'B6', '0.00%'), session => {
    const format = numberFormatFrom(session, 'C18');
    assert.deepEqual(format.sections[0].tokens[0], { kind: 'modifier', raw: '[future]', value: 'future' });
    assert.equal(serializeXlsxNumberFormat(format), '[future]0.0');
  });
  assert.match(packagePart(saved, 'xl/styles.xml'), /formatCode="\[future\]0\.0"/u);
});
for (const [id, expected] of [
  ['R037', { C5: 'Montag, 4. März 2024', C6: 'lundi 4 mars 2024', C7: '2024年3月4日 星期一', C21: 'M' }],
  ['R038', { C8: '30:00:00' }],
  ['R039', { C9: '2 1/4', C10: '4/8' }],
  ['R040', { C11: '€1,234.50', C17: '€1200.00' }],
  ['R041', { C12: '3.5%' }],
  ['R042', { C13: '1.23E+05' }],
  ['R043', { C14: '(1,234.50)', C19: '-', C20: '' }],
  ['R044', { C15: 'Ref: AX-19', C16: '@KEY', C22: 'Raw text' }],
]) {
  test(`XLSX-${id} resolves the authored format in the worksheet grid projection`, () => {
    const grid = formatGrid(open('xlsx', 23));
    for (const [address, text] of Object.entries(expected)) assert.equal(cell(grid, address).value, text, address);
    if (id === 'R043') assert.equal(cell(grid, 'C14').style.color.toLowerCase(), '#ff0000');
    if (id === 'R044') {
      assert.equal(cell(grid, 'C15').formulaBarValue, 'AX-19');
      const bytes = readFileSync(fixture('xlsx', 23));
      const entries = unzipSync(bytes);
      const worksheet = 'xl/worksheets/sheet1.xml';
      const source = packagePart(bytes, worksheet);
      entries[worksheet] = Buffer.from(source
        .replace(/(<x:c r="C15" s="\d+") t="str"><x:v>AX-19<\/x:v>/u, '$1 t="s"><x:v>0</x:v>')
        .replace(/(<x:c r="C16" s="\d+") t="str"><x:v>KEY<\/x:v>/u, '$1 t="inlineStr"><x:is><x:t>KEY</x:t></x:is>'));
      const stringTable = 'xl/sharedStrings.xml';
      entries[stringTable] = Buffer.from(packagePart(bytes, stringTable)
        .replace(/\s*\/>$/u, '><x:si><x:t>AX-19</x:t></x:si></x:sst>'));
      const variant = createXlsxDocumentSession('number-format-text-storage.xlsx', zipSync(entries));
      const model = [...variant.ast().worksheets.values()][0];
      assert.equal(model.cells.find(cell => cell.reference === 'C15').content.kind, 'sharedString');
      assert.equal(model.cells.find(cell => cell.reference === 'C16').content.kind, 'inlineString');
      const stored = formatGrid(variant);
      assert.deepEqual(['C15', 'C16'].map(address => [cell(stored, address).value, cell(stored, address).formulaBarValue]),
        [['Ref: AX-19', 'AX-19'], ['@KEY', 'KEY']]);
    }
  });
}
test('XLSX-E092 edits one native number-format range, keeps distinct styles, and preserves the linked formula', () => {
  const saved = nativeChange('xlsx', 23, session => formatRange(session, 'B5:C5', styledNumberCode), (session, bytes, reopened) => {
    const grid = formatGrid(session, 1);
    assert.equal(cell(grid, 'B5').value, '(1,234.50)');
    assert.equal(cell(grid, 'B5').style.fontWeight, 700);
    assert.equal(cell(grid, 'C5').style.fontStyle, 'italic');
    assert.equal(cell(grid, 'C5').value, '(617.25)');
    assert.equal(cell(grid, 'C5').formulaBarValue, '=B5/2');
    if (reopened) assert.match(packagePart(bytes, 'xl/worksheets/sheet2.xml'),
      /<(?:\w+:)?f>B5\/2<\/(?:\w+:)?f><(?:\w+:)?v>-617\.25<\/(?:\w+:)?v>/u);
    else assert.equal(session.ast().numberFormatRanges.at(-1).format.sections[3].tokens.at(-1).kind, 'text');
  });
  writeResult('xlsx-23-format-range.xlsx', saved);
  const session = createXlsxDocumentSession('xlsx-23-format-range.xlsx', saved);
  const sheetId = session.ast().workbook.sheets[1].id;
  session.apply({ kind: 'sheet.setCell', sheet: sheetId, cell: 'B5', value: 1000 });
  assert.equal(cell(formatGrid(session, 1), 'C5').value, '500.00');
  assert.equal(cell(formatGrid(session, 1), 'C5').style.color, '#000000');
  session.apply(formatRange(session, 'B8:B10', '0.00%'));
  assert.equal(cell(formatGrid(session, 1), 'B10').style.numberFormat, '0.00%');
  assert.equal(cell(formatGrid(session, 1), 'B10').value, '');
  session.apply({ kind: 'sheet.setCell', sheet: sheetId, cell: 'B10', value: 0.125 });
  assert.equal(cell(formatGrid(session, 1), 'B10').value, '12.50%');
});
test('XLSX-E097 shows the active number and text correctly without mutating the file', () => {
  const source = open('xlsx', 23);
  const sheet = source.ast().workbook.sheets[1].id;
  const preview = (cell, code) => source.readWorkbookView({ view: 'number-format', sheet, cell, code });
  const before = Buffer.from(source.serialize());
  assert.deepEqual(preview('B5', styledNumberCode), { text: '(1,234.50)', color: '#FF0000', sample: false });
  assert.equal(preview('B6', '0.00%').text, '3.50%');
  assert.equal(preview('B7', styledNumberCode).text, 'Ref: AX-19');
  assert.equal(preview('B8', '0.00').sample, true);
  assert.throws(() => preview('B5', '"unterminated'), /unterminated quote/u);
  assert.equal(source.state().dirty, false);
  assert.deepEqual(Buffer.from(source.serialize()), before);
});

function geometryModel(session, tab = 0) {
  return session.ast().worksheets.get(session.ast().workbook.sheets[tab].id);
}
const geometryRow = (sheet, row) => sheet.rows.find(item => item.index === row);
const geometryColumn = (sheet, column) => sheet.columnRanges.find(item => item.min <= column && item.max >= column);
const geometryCell = (sheet, address) => sheet.cells.find(item => item.reference === address);
const geometryRowCommand = (sheetId, row, change) => ({ kind: 'sheet.setRowProperties', sheetId, row, ...change });
const geometryColCommand = (sheetId, column, change) => ({ kind: 'sheet.setColumnProperties', sheetId, min: column, max: column, ...change });
function geometryLayout(session, tab = 0) {
  return session.readWorkbookView({ view: 'workbench' }).workbook.sheets[tab].layout;
}
test('XLSX-P106 reads default row point height and explicit heights without reallocating hidden and inherited rows', () => {
  const workbook = open('xlsx', 24);
  const sheet = geometryModel(workbook);
  assert.equal(sheet.format.defaultRowHeight, 18);
  assert.equal(geometryModel(workbook, 1).format.defaultRowHeight, 20);
  assert.deepEqual([5, 6, 7, 8].map(row => {
    const item = geometryRow(sheet, row);
    return [item.height, item.customHeight, item.hidden];
  }), [[32.25, true, false], [37.5, true, true], [undefined, false, false], [12.75, true, false]]);
});
test('XLSX-P107 distinguishes explicit column ranges, defaultColWidth, and baseColWidth', () => {
  const workbook = open('xlsx', 24);
  const sheet = geometryModel(workbook);
  assert.deepEqual(sheet.columnRanges.map(({ min, max, width }) => [min, max, width]), [[1, 1, 15], [2, 3, 12.5], [4, 4, 19.75], [5, 5, 13]]);
  assert.equal(sheet.format.defaultColumnWidth, 11.25);
  assert.equal(sheet.format.baseColumnWidth, 9);
  assert.equal(geometryModel(workbook, 1).format.defaultColumnWidth, undefined);
  assert.equal(geometryModel(workbook, 1).format.baseColumnWidth, 6);
});
test('XLSX-P109 reads authored nested outline levels on both axes', () => {
  const sheet = geometryModel(open('xlsx', 24), 2);
  assert.deepEqual([6, 7, 8, 9, 10].map(row => geometryRow(sheet, row).outlineLevel), [1, 1, 2, 2, 0]);
  assert.deepEqual([2, 3, 4, 5, 6].map(col => geometryColumn(sheet, col).outlineLevel), [1, 2, 2, 0, 0]);
  assert.equal(sheet.format.outlineLevelRow, 2);
  assert.equal(sheet.format.outlineLevelColumn, 2);
});
test('XLSX-P110 keeps collapsed summaries distinct from hidden detail through a native save', () => {
  nativeChange('xlsx', 24, session => geometryRowCommand(geometryModel(session).id, 5, { height: 30 }), (session, bytes) => {
    const sheet = geometryModel(session, 2);
    assert.equal(geometryRow(sheet, 7).hidden, true);
    assert.equal(geometryRow(sheet, 7).collapsed, false);
    assert.equal(geometryRow(sheet, 10).hidden, false);
    assert.equal(geometryRow(sheet, 10).collapsed, true);
    assert.equal(geometryColumn(sheet, 4).hidden, true);
    assert.equal(geometryColumn(sheet, 4).collapsed, false);
    assert.equal(geometryColumn(sheet, 5).hidden, false);
    assert.equal(geometryColumn(sheet, 5).collapsed, true);
    const original = readFileSync(fixture('xlsx', 24));
    assert.equal(packagePart(bytes, 'xl/worksheets/sheet3.xml'), packagePart(original, 'xl/worksheets/sheet3.xml'));
  });
});
test('XLSX-R029 uses two actual workbook Normal digit widths for grid and print proportions', async () => {
  const read = await reader('xlsx', 24);
  const courier = (await read({ view: 'workbench' })).workbook.sheets;
  const filename = 'xlsx-24b-axis-geometry-arial.xlsx';
  const path = join(work, filename);
  copyFileSync(join(source, '__echoink_document_fixtures__', 'xlsx', filename), path);
  const { id } = await runtime.dispatch('document.open', { workspace: workspace.id, path });
  const arial = (await runtime.dispatch('document.preview', { id, view: 'workbench' })).content.workbook.sheets;
  assert.equal(geometryModel(open('xlsx', 24)).layout.normalFont.name, 'Courier New');
  assert.equal(geometryModel(open('xlsx', 24)).cellPresentations.get('B5').resolvedStyle.font.name, 'Arial');
  assert.equal(courier[0].layout.columnDigitWidth, 14);
  assert.equal(arial[0].layout.columnDigitWidth, 8);
  assert.equal(sheetAxes(courier[0].layout).columns.size(2), 175);
  assert.equal(sheetAxes(arial[0].layout).columns.size(2), 100);
  assert.equal(sheetAxes(courier[0].layout).columns.size(6), 157);
  assert.equal(sheetAxes(courier[1].layout).columns.size(2), 89);
  assert.equal(sheetColumnPixels(8.7109375, 7), 61);
  const printed = await read({ view: 'print', sheet: courier[0].id, page: 1 });
  assert.equal(printed.columns.find(item => item.index === 2).size, 175);
});
test('XLSX-R030 projects row heights as points to CSS pixels, with hidden rows contributing zero', () => {
  const axis = sheetAxes(geometryLayout(open('xlsx', 24))).rows;
  assert.deepEqual([4, 5, 6, 7, 8].map(index => axis.size(index)), [24, 43, 0, 24, 17]);
});
test('XLSX-E123 writes a native column-resize split and keeps neighboring width, styles and original frozen view', () => {
  const saved = nativeChange('xlsx', 24, session => geometryColCommand(geometryModel(session).id, 2, { width: 15.5, bestFit: false }), session => {
    const sheet = geometryModel(session);
    assert.equal(geometryColumn(sheet, 2).width, 15.5);
    assert.equal(geometryColumn(sheet, 2).customWidth, true);
    assert.equal(geometryColumn(sheet, 3).width, 12.5);
    assert.equal(geometryCell(sheet, 'B5').content.value, 81);
    assert.equal(sheet.cellPresentations.get('B5').resolvedStyle.border.top.style, 'thin');
    assert.equal(sheet.views[0].pane.topLeftCell, 'B4');
  });
  writeResult('xlsx-24-column-resize.xlsx', saved);
});
test('XLSX-E124 writes a native point height beside an independent custom and hidden row', () => {
  const saved = nativeChange('xlsx', 24, session => geometryRowCommand(geometryModel(session).id, 5, { height: 47.25 }), session => {
    const sheet = geometryModel(session);
    assert.equal(geometryRow(sheet, 5).height, 47.25);
    assert.equal(geometryRow(sheet, 5).customHeight, true);
    assert.equal(geometryRow(sheet, 6).height, 37.5);
    assert.equal(geometryRow(sheet, 6).hidden, true);
    assert.equal(geometryRow(sheet, 8).height, 12.75);
  });
  writeResult('xlsx-24-row-resize.xlsx', saved);
});
for (const hidden of [true, false]) {
  const [row, column] = hidden ? [7, 3] : [6, 4];
  test(`XLSX-${hidden ? 'E127' : 'E128'} changes native hidden axes and preserves cells, dimensions and cross-sheet caches`, () => {
    const saved = nativeChange('xlsx', 24, session => {
      const id = geometryModel(session).id;
      return { kind: 'document.batch', commands: [geometryRowCommand(id, row, { hidden }), geometryColCommand(id, column, { hidden })] };
    }, session => {
      const sheet = geometryModel(session);
      const axes = sheetAxes(geometryLayout(session));
      assert.equal(geometryRow(sheet, row).hidden, hidden);
      assert.equal(geometryColumn(sheet, column).hidden, hidden);
      assert.equal(geometryRow(sheet, 6).height, 37.5);
      assert.equal(geometryColumn(sheet, 4).width, 19.75);
      assert.equal(axes.rows.size(row), hidden ? 0 : 50);
      assert.equal(axes.columns.size(column), hidden ? 0 : 138);
      assert.equal(geometryCell(sheet, 'D6').content.value, 135);
      const audit = geometryModel(session, 1);
      assert.equal(geometryCell(audit, 'B5').formula.text, 'Measurements!D6');
      assert.equal(geometryCell(audit, 'B5').content.value, 135);
    });
    writeResult(`xlsx-24-${hidden ? 'hide' : 'reveal'}-dimensions.xlsx`, saved);
  });
}

const xlsxMetadataCell = (session, tab, ref) => geometryCell(geometryModel(session, tab), ref);
const xlsxMetadataNames = block => block?.records.map(({ type, valueIndex }) => [type.name, valueIndex]) ?? [];
const xlsxMetadataCommands = session => {
  const sheetId = geometryModel(session).id;
  return {
    merge: { kind: 'sheet.mergeCells', sheetId, range: 'B5:D6', discardCoveredContent: true },
    split: { kind: 'sheet.unmergeCells', sheetId, range: 'B9:C10' },
  };
};
function zeroBasedMetadataPackage() {
  const entries = unzipSync(readFileSync(fixture('xlsx',26)));
  for (const [part, bytes] of Object.entries(entries)) if (/^xl\/worksheets\/sheet\d+\.xml$/u.test(part)) {
    entries[part] = Buffer.from(Buffer.from(bytes).toString().replace(/(\s[cv]m=")(\d+)"/gu,
      (_, prefix, index) => prefix + String(Number(index)-1) + '"'));
  }
  return entries;
}

test('XLSX-P112 reads cell metadata and both worksheet index conventions without losing dynamic-array references', () => {
  const source = open('xlsx', 26);
  const b5 = xlsxMetadataCell(source, 0, 'B5');
  assert.equal(b5.cellMetadataIndex, 2);
  assert.deepEqual(xlsxMetadataNames(b5.metadata.cell), [['ReviewKeep',0], ['ReviewReplicate',0], ['ReviewDrop',0]]);
  assert.equal(xlsxMetadataCell(source, 1, 'B5').metadata.cell, b5.metadata.cell);
  assert.equal(xlsxMetadataCell(source, 2, 'G5').formula.kind, 'dynamicArray');

  const zero = engine.xlsx('iso-zero-based.xlsx', zipSync(zeroBasedMetadataPackage()));
  assert.equal(xlsxMetadataCell(zero,0,'B5').cellMetadataIndex,1);
  assert.deepEqual(xlsxMetadataNames(xlsxMetadataCell(zero,0,'B5').metadata.cell), xlsxMetadataNames(b5.metadata.cell));
  assert.equal(xlsxMetadataCell(zero,2,'G5').cellMetadataIndex,0);
  assert.equal(xlsxMetadataCell(zero,2,'G5').formula.kind,'dynamicArray');
  assert.equal(xlsxMetadataCell(zero,1,'B8').metadata.richValue.index,2);

  const malformed = unzipSync(readFileSync(fixture('xlsx',26)));
  const path = 'xl/worksheets/sheet1.xml';
  malformed[path] = Buffer.from(Buffer.from(malformed[path]).toString().replace(/ cm="2"/u,' cm="25"'));
  const invalid = engine.xlsx('invalid-metadata-index.xlsx',zipSync(malformed));
  assert.ok(invalid.ast().parseDiagnostics.some(item => /metadata index is out of range: 25/u.test(item.message)));
});

test('XLSX-P112 preserves metadata identities on reopen when a Transitional edit removes its last zero-based binding', () => {
  const entries = zeroBasedMetadataPackage();
  const file = index => `xl/worksheets/sheet${index}.xml`;
  const change = (index, from, to) => { entries[file(index)] = Buffer.from(Buffer.from(entries[file(index)]).toString().replace(from,to)); };
  change(1,/ vm="0"/u,' vm="6"');
  change(1,/ vm="1"/u,' vm="0"');
  change(2,/ vm="0"/u,' vm="6"');
  change(3,/ cm="0"/u,'');
  const session = engine.xlsx('iso-zero-based-edit.xlsx',zipSync(entries));
  assert.equal(session.ast().metadataCatalog.indexBase,0);
  assert.equal(xlsxMetadataCell(session,0,'C6').valueMetadataIndex,0);
  const { merge, split } = xlsxMetadataCommands(session);
  session.apply({kind:'document.batch',commands:[merge,split]});
  const reopened = engine.xlsx('iso-rebased.xlsx',session.serialize());
  assert.equal(reopened.ast().metadataCatalog.indexBase,1);
  assert.equal(xlsxMetadataCell(reopened,0,'B5').metadata.richValue.displayText,'Anchor clearance');
  assert.equal(xlsxMetadataCell(reopened,0,'C6').metadata,undefined);
  assert.equal(xlsxMetadataCell(reopened,0,'B9').metadata.richValue.displayText,'Split review');
  assert.equal(xlsxMetadataCell(reopened,1,'B8').metadata.richValue.displayText,'Anchor clearance');
  assert.deepEqual(xlsxMetadataNames(xlsxMetadataCell(reopened,0,'C10').metadata.value),[['ValueReplicate',1]]);
});

test('XLSX-P113 resolves nonidentity rich bindings, typed fallbacks and nested references in a complete workbook', () => {
  const session = open('xlsx', 26);
  const b5 = xlsxMetadataCell(session,0,'B5');
  const c6 = xlsxMetadataCell(session,0,'C6');
  const b9 = xlsxMetadataCell(session,0,'B9');
  assert.deepEqual([b5.valueMetadataIndex,b5.metadata.value.records[0].valueIndex,b5.metadata.richValue.index], [1,0,2]);
  assert.deepEqual([c6.valueMetadataIndex,c6.metadata.value.records[0].valueIndex,c6.metadata.richValue.index], [2,1,0]);
  assert.deepEqual([b9.metadata.richValue.displayText,b9.metadata.richValue.entries.at(-1).value], ['Split review',{kind:'richValueReference',index:1}]);
  assert.deepEqual([b5.metadata.richValue.fallback,c6.metadata.richValue.fallback], [
    {type:'string',value:'Anchor clearance fallback'}, {type:'string',value:'Support clamp fallback'}]);
  assert.equal(xlsxMetadataCell(session,1,'B8').metadata.richValue,b5.metadata.richValue);
  assert.notEqual(xlsxMetadataCell(session,1,'B8').metadata.value,b5.metadata.value);
  const { rows } = session.readWorkbookView({view:'grid',sheet:geometryModel(session).id,rowStart:5,rowCount:2,columnStart:2,columnCount:3});
  assert.equal(rows[0].cells.find(cell => cell.ref === 'B5').value,'Anchor clearance');

  const entries = unzipSync(readFileSync(fixture('xlsx',26)));
  entries['xl/metadata.xml'] = Buffer.from(Buffer.from(entries['xl/metadata.xml']).toString().replace(/(<xlrd:rvb i=")2"/u, (_, prefix) => prefix + '99"'));
  const malformed = engine.xlsx('invalid-rich-binding.xlsx',zipSync(entries));
  assert.ok(malformed.ast().parseDiagnostics.some(item => /rich value binding index is out of range: 99/u.test(item.message)));
});

test('XLSX-P113 writes and compacts both rich indexes while preserving shared and nested records and arbitrary vm types', () => {
  const session = open('xlsx', 26);
  const sourceType = geometryModel(session,1).id;
  const [edited, cleared] = ['B7','B5'];
  session.apply({kind:'sheet.setRichValue',sheetId:sourceType,cell:edited,richValue:{
    type:'HarborComponent', entries:[
      {key:'_DisplayString',valueType:'string',value:'Adjusted checkpoint'},
      {key:'Asset code',valueType:'string',value:'CTRL-09'},
      {key:'Inspection count',valueType:'integer',value:9},
    ], fallback:{type:'string',value:'Adjusted checkpoint fallback'},
  }});
  const adjusted = xlsxMetadataCell(session,1,edited);
  assert.equal(adjusted.metadata.richValue.displayText,'Adjusted checkpoint');
  const remaining = xlsxMetadataCell(session,0,'B9').metadata.richValue.entries.at(-1).value.index;
  assert.equal(session.ast().metadataCatalog.richValues.values[remaining].displayText,'Unrelated checkpoint');
  session.apply({kind:'sheet.setRichValue',sheetId:sourceType,cell:cleared,richValue:null});
  const saved = session.serialize();
  const reopened = engine.xlsx('rich-rewritten.xlsx',saved);
  assert.equal(xlsxMetadataCell(reopened,1,edited).metadata.richValue.displayText,'Adjusted checkpoint');
  assert.equal(xlsxMetadataCell(reopened,1,cleared).metadata.richValue,undefined);
  assert.deepEqual(xlsxMetadataNames(xlsxMetadataCell(reopened,1,cleared).metadata.value), [['ValueReplicate',0],['ValueDrop',0]]);
  assert.equal(xlsxMetadataCell(reopened,0,'B5').metadata.richValue.displayText,'Anchor clearance');
  assert.equal(xlsxMetadataCell(reopened,1,'B8').metadata.richValue.displayText,'Anchor clearance');
  assert.match(packagePart(saved,'xl/metadata.xml'),/futureMetadata name="XLRICHVALUE"/u);
  writeResult('xlsx-26-rich-value-copy-on-write.xlsx',saved);
});

test('XLSX-E133 retains merge-enabled metadata and styled covered cells, and recalculates dependent formulas through native AST', () => {
  const result = nativeChange('xlsx',26,session => xlsxMetadataCommands(session).merge,(session, bytes) => {
    const anchor = xlsxMetadataCell(session,0,'B5');
    const covered = xlsxMetadataCell(session,0,'C5');
    assert.deepEqual(xlsxMetadataNames(anchor.metadata.cell), [['ReviewKeep',0],['ReviewReplicate',0]]);
    assert.deepEqual(xlsxMetadataNames(anchor.metadata.value), [['XLRICHVALUE',0],['ValueReplicate',0]]);
    assert.equal(anchor.metadata.richValue.displayText,'Anchor clearance');
    assert.equal(covered.styleIndex > 0,true);
    assert.equal(covered.content,undefined);
    assert.equal(covered.metadata,undefined);
    const formerlyRich = xlsxMetadataCell(session,0,'C6');
    assert.equal(formerlyRich.styleIndex > 0,true);
    assert.equal(formerlyRich.content,undefined);
    assert.equal(formerlyRich.metadata,undefined);
    assert.deepEqual(['B5','B6','B7','B8','B9'].map(ref => xlsxMetadataCell(session,2,ref).content.value), [0,0,11,11,true]);
    assert.equal(xlsxMetadataCell(session,1,'B5').metadata.richValue.displayText,'Anchor clearance');
    assert.equal(packagePart(bytes,'xl/worksheets/sheet2.xml'),packagePart(readFileSync(fixture('xlsx',26)),'xl/worksheets/sheet2.xml'));
    assert.equal(packagePart(bytes,'xl/richData/rdrichvalue.xml'),packagePart(readFileSync(fixture('xlsx',26)),'xl/richData/rdrichvalue.xml'));
  });
  writeResult('xlsx-26-native-metadata-merge.xlsx', result);
});

test('XLSX-E134 retains split-first metadata, propagates split-all metadata to blanks and replaces only competing type records', () => {
  const result = nativeChange('xlsx',26,session => xlsxMetadataCommands(session).split,(session, bytes) => {
    const anchor = xlsxMetadataCell(session,0,'B9');
    assert.deepEqual(xlsxMetadataNames(anchor.metadata.cell), [['ReviewKeep',0],['ReviewReplicate',0]]);
    assert.deepEqual(xlsxMetadataNames(anchor.metadata.value), [['XLRICHVALUE',2],['ValueReplicate',1]]);
    assert.equal(anchor.metadata.richValue.displayText,'Split review');
    const competing = xlsxMetadataCell(session,0,'C9');
    assert.deepEqual(xlsxMetadataNames(competing.metadata.cell), [['ReviewNeighbor',0],['ReviewReplicate',0]]);
    assert.deepEqual(xlsxMetadataNames(competing.metadata.value), [['ValueNeighbor',0],['ValueReplicate',1]]);
    for (const ref of ['B10','C10']) {
      const blank = xlsxMetadataCell(session,0,ref);
      assert.equal(blank.content,undefined);
      assert.deepEqual(xlsxMetadataNames(blank.metadata.cell),[['ReviewReplicate',0]]);
      assert.deepEqual(xlsxMetadataNames(blank.metadata.value),[['ValueReplicate',1]]);
    }
    assert.equal(geometryModel(session).mergedRanges.some(item => item.reference === 'B9:C10'),false);
    assert.equal(packagePart(bytes,'xl/richData/rdrichvalue.xml'),packagePart(readFileSync(fixture('xlsx',26)),'xl/richData/rdrichvalue.xml'));
  });
  writeResult('xlsx-26-native-metadata-unmerge.xlsx',result);
});

test('XLSX-E134 replays metadata split, repeated scalar edits and metadata merge in a single native revision', () => {
  const result = nativeChange('xlsx',26,session => {
    const { merge, split } = xlsxMetadataCommands(session);
    return { kind: 'document.batch', commands: [
      split,
      { kind: 'sheet.setCell', sheet: split.sheetId, cell: 'C9', value: 94 },
      { kind: 'sheet.setCell', sheet: split.sheetId, cell: 'B9', value: 'Local note' },
      { kind: 'sheet.setCell', sheet: split.sheetId, cell: 'B9', value: 'Confirmed note' },
      merge,
    ] };
  }, session => {
    const treated = ['B9', 'C9', 'C10'].map(ref => xlsxMetadataCell(session,0,ref));
    assert.equal(treated[0].metadata.richValue,undefined);
    assert.equal(cell(session.preview().workbook.sheets[0],'B9').value,'Confirmed note');
    assert.deepEqual(xlsxMetadataNames(treated[0].metadata.cell),[['ReviewKeep',0],['ReviewReplicate',0]]);
    assert.equal(treated[1].content.value,94);
    assert.deepEqual(xlsxMetadataNames(treated[1].metadata.cell),[['ReviewNeighbor',0],['ReviewReplicate',0]]);
    assert.deepEqual(xlsxMetadataNames(treated[1].metadata.value),[['ValueNeighbor',0],['ValueReplicate',1]]);
    assert.deepEqual(xlsxMetadataNames(treated[2].metadata.value),[['ValueReplicate',1]]);
    assert.equal(xlsxMetadataCell(session,0,'B5').metadata.richValue.displayText,'Anchor clearance');
    assert.equal(xlsxMetadataCell(session,2,'G5').formula.kind,'dynamicArray');
  });
  writeResult('xlsx-26-native-ordered-edits.xlsx',result);
});

const filterWorkbookDirectory = '__echoink_document_fixtures__/xlsx/';
const filterBaseline = filterWorkbookDirectory + 'unfiltered-29-pressure-register-filters.xlsx';
const clearedFilterComparison = filterWorkbookDirectory + 'comparison-29-pressure-register-filters.xlsx';
const pressureFilter = (min, max) => ({
  kind: 'custom', and: true, conditions: [
    { operator: 'greaterThanOrEqual', value: String(min) }, { operator: 'lessThanOrEqual', value: String(max) },
  ],
});
const filterRows = session => {
  const worksheet = geometryModel(session);
  return worksheet.rows.filter(row => row.hidden).map(row => row.index);
};

test('XLSX-P146 XLSX-P147 XLSX-P153 reads range-relative AutoFilter columns, blanks and both inclusive comparisons', () => {
  const session = open('xlsx', 29);
  assert.deepEqual(session.ast().parseDiagnostics, []);
  const source = geometryModel(session);
  const { sheets: [outline] } = session.readWorkbookView({ view: 'workbench' }).workbook;
  assert.equal(source.properties.filterMode, true);
  assert.equal(source.autoFilter.reference, 'B4:H18');
  assert.deepEqual(outline.autoFilter, source.autoFilter);
  assert.deepEqual(outline.autoFilter.columns.map(column => column.columnId), [2, 4]);
  const [status, bound] = outline.autoFilter.columns.map(column => column.criteria);
  assert.deepEqual([status.blank, status.values, status.dateGroups], [true, ['Released'], []]);
  assert.deepEqual(bound, pressureFilter(60, 90));
  assert.equal(source.cells.find(cell => cell.reference === 'D9'), undefined);
  const calculatedBlank = source.cells.find(cell => cell.reference === 'D17');
  assert.equal(calculatedBlank.content.value, '');
  assert.equal(calculatedBlank.formula.text, '""');
  const inclusive = ['F5', 'F10', 'F13', 'F18'].map(ref => source.cells.find(cell => cell.reference === ref).content.value);
  assert.deepEqual(inclusive, [65, 90, 60, 59.95]);
  for (const [column, diagnostic] of [[7,/outside autoFilter range width 7/],[2,/Duplicate XLSX filter column colId: 2/]]) {
    const parts = unzipSync(readFileSync(fixture('xlsx', 29)));
    const part = 'xl/worksheets/sheet1.xml';
    parts[part] = Buffer.from(Buffer.from(parts[part]).toString().replace('colId="4"', 'colId="' + column + '"'));
    const invalid = engine.xlsx('invalid-filter-column.xlsx', zipSync(parts));
    assert.ok(invalid.ast().parseDiagnostics.some(record => diagnostic.test(record.message)));
  }
});

test('XLSX-R012 keeps authored row addresses and actual heights after filtered gaps', () => {
  const rowsFor = session => {
    const { sheets: [sheet] } = session.readWorkbookView({ view: 'workbench' }).workbook;
    const axis = sheetAxes(sheet.layout).rows;
    const picture = session.readWorkbookView({view:'print', sheet:sheet.id, page:1});
    return { axis, visible: picture.rows.map(row => row.index) };
  };
  const saved = rowsFor(open('xlsx', 29));
  const compared = rowsFor(open('xlsx', clearedFilterComparison));
  assert.deepEqual(saved.visible, [1,3,4,5,9,10,13,15,17,19,20,22]);
  assert.deepEqual(compared.visible, [1,3,4,5,8,9,10,11,13,15,17,18,19,20,22]);
  assert.equal(saved.axis.offset(9), saved.axis.offset(6));
  assert.equal(saved.axis.offset(17), saved.axis.offset(16));
  assert.ok(Math.abs(saved.axis.size(15) - 34 * 4 / 3) < 0.01);
  assert.ok(Math.abs(compared.axis.offset(9) - saved.axis.offset(9) - 32 * 4 / 3) < 0.01);
});

test('XLSX-E190 XLSX-E191 sets and clears a column through native AST with a separate manual visibility mask', () => {
  const session = open('xlsx', filterBaseline);
  const before = readFileSync(join(source, filterBaseline));
  const id = geometryModel(session).id;
  const manual = filterRows(session);
  const edit = (columnId, criteria) => {
    const result = session.apply({ kind:'sheet.setAutoFilterColumn', sheetId:id, columnId, criteria });
    assert.equal(result.changed, true);
    assert.deepEqual(result.changedParts, ['xl/worksheets/sheet1.xml']);
    return result;
  };
  assert.deepEqual(manual, [2,6,14,21]);
  edit(2,{kind:'values',values:['Released'],blank:true});
  assert.deepEqual(filterRows(session), filterRows(open('xlsx', clearedFilterComparison)));
  const filtered = edit(4,pressureFilter(60,90));
  assert.ok(filtered.changedNodeIds.some(id => id.startsWith('xlsx:autofilter:')));
  assert.deepEqual(filterRows(session), filterRows(open('xlsx',29)));
  assert.deepEqual([...geometryModel(session).filterVisibility.manual], manual);
  assert.ok(geometryModel(session).filterVisibility.excluded.has(14));
  assert.equal(session.apply({ kind:'sheet.setAutoFilterColumn', sheetId:id, columnId:4, criteria:pressureFilter(60,90) }).changed, false);
  assert.equal(session.state().revision, 2);
  const saved = session.serialize();
  assert.deepEqual(filterRows(engine.xlsx('reopened-filter.xlsx', saved)), filterRows(session));
  const parts = unzipSync(saved);
  for (const [part, input] of Object.entries(unzipSync(before))) {
    if (part !== 'xl/worksheets/sheet1.xml') assert.deepEqual(parts[part], input, part);
  }
  edit(4,pressureFilter(65,85));
  const narrow = geometryModel(session).rows.filter(row => row.index >= 5 && row.index <= 18 && !row.hidden).map(row => row.index);
  assert.deepEqual(narrow, [5,9,15]);
  session.undo();
  assert.deepEqual(filterRows(session), filterRows(open('xlsx',29)));
  session.redo();
  assert.equal(geometryModel(session).autoFilter.columns[1].criteria.conditions[0].value, '65');
  session.undo();
  session.apply({ kind:'sheet.setRowProperties', sheetId:id, row:8, hidden:true });
  assert.ok(geometryModel(session).filterVisibility.manual.has(8));
  assert.ok(geometryModel(session).filterVisibility.excluded.has(8));
  session.apply({ kind:'sheet.setRowProperties', sheetId:id, row:8, hidden:false });
  assert.ok(!geometryModel(session).filterVisibility.manual.has(8));
  assert.ok(filterRows(session).includes(8));
  edit(4,null);
  assert.deepEqual(geometryModel(session).autoFilter.columns.map(column => column.columnId), [2]);
  assert.deepEqual(filterRows(session), filterRows(open('xlsx',clearedFilterComparison)));
  const cleared = engine.xlsx('reopened-cleared-filter.xlsx', session.serialize());
  assert.deepEqual(filterRows(cleared), filterRows(session));
  assert.equal(geometryModel(cleared).rows.find(row => row.index === 8).height, 32);
  assert.equal(geometryModel(cleared).cells.find(cell => cell.reference === 'F5').formula.text, '60+5');
  edit(2,null);
  assert.deepEqual(filterRows(session), manual);
  assert.equal(geometryModel(session).properties.filterMode,false);
});

test('XLSX-E190 writes and restores previously unmaterialized filtered rows in bulk', () => {
  const session = open('xlsx', filterBaseline);
  const id = geometryModel(session).id;
  session.apply({kind:'sheet.setAutoFilterColumn', sheetId:id, reference:'B4:H90', columnId:4, criteria:pressureFilter(60,90)});
  assert.ok(filterRows(session).includes(60));
  const saved = engine.xlsx('expanded-filter.xlsx',session.serialize());
  assert.ok(filterRows(saved).includes(60));
  assert.equal(saved.ast().workbook.definedNames.find(name=>name.name.endsWith('_FilterDatabase')).formula, "'Pressure register'!$B$4:$H$90");
  session.apply({kind:'sheet.setAutoFilterColumn', sheetId:id, columnId:4, criteria:null});
  assert.equal(geometryModel(session).rows.some(row=>row.index===60),false);
  const reopened = engine.xlsx('expanded-filter-cleared.xlsx',session.serialize());
  assert.equal(geometryModel(reopened).rows.some(row=>row.index===60),false);
  assert.deepEqual(filterRows(reopened),[2,6,14,21]);
});

test('XLSX-E191 keeps observed manual overlap after an unrelated worksheet style edit', () => {
  const session = open('xlsx',filterBaseline);
  const id = geometryModel(session).id;
  session.apply({kind:'sheet.setAutoFilterColumn', sheetId:id, columnId:4, criteria:pressureFilter(60,90)});
  session.apply({kind:'sheet.setRangeStyle', sheetId:id, range:'E10:E10', style:{font:{bold:true}}});
  assert.ok(geometryModel(session).filterVisibility.manual.has(14));
  session.apply({kind:'sheet.setAutoFilterColumn', sheetId:id, columnId:4, criteria:null});
  assert.deepEqual(filterRows(session),[2,6,14,21]);
});

const rtlWorkbookControl = '__echoink_document_fixtures__/xlsx/comparison-28-rtl-worksheet-and-split-view.xlsx';

test('XLSX-R011 preserves logical references and merge anchors in RTL grid and hands worksheet direction to print', () => {
  for (const [sample, rightToLeft] of [[28, true], [rtlWorkbookControl, false]]) {
    const session = open('xlsx', sample);
    assert.deepEqual(session.ast().parseDiagnostics, []);
    const { sheets, definedNames } = session.readWorkbookView({ view: 'workbench' }).workbook;
    const [east, west] = sheets;
    assert.deepEqual([east.view.rightToLeft, west.view.rightToLeft], [rightToLeft, false]);
    assert.deepEqual([east.view.pane.xSplit, east.view.pane.ySplit, east.view.pane.topLeftCell], [2, 3, 'C4']);
    const read = (sheet, rowStart, columnStart) =>
      session.readWorkbookView({ view: 'grid', sheet: sheet.id, rowStart, columnStart, rowCount: 1, columnCount: 1 });
    assert.deepEqual(read(east, 4, 4).mergeAnchors.map(({ ref, value }) => [ref, value]), [['B3', 'GATE REVIEW B3']]);
    assert.equal(String(cell(read(east, 9, 5), 'E9').value), '36');
    assert.equal(cell(read(east, 9, 5), 'E9').formulaBarValue, '=B8+C8*2');
    assert.equal(cell(read(east, 32, 11), 'K32').value, 'NAV TARGET K32');
    assert.equal(cell(read(west, 10, 5), 'E10').formulaBarValue, "='East Locks'!E9+1");
    const named = definedNames.find(record => record.name === 'EastConnector');
    assert.deepEqual([named.sheet, named.start, named.end], [east.id, 'C7', 'E9']);
    for (const [sheet, expected] of [[east, rightToLeft], [west, false]]) {
      const print = session.readWorkbookView({ view: 'print', sheet: sheet.id, page: 1 });
      assert.equal(print.rightToLeft, expected);
      assert.equal(print.headings, true);
      assert.deepEqual(print.columns.map(({ index }) => index), [1, 2, 3, 4, 5, 6, 7, 8]);
      assert.ok(print.merges.some(merge => merge.reference === 'B3:D4'));
    }
  }
});

test('XLSX-R007 converts the two native viewport origins and physical split sizes without freezing either band', () => {
  for (const [sample, dimensions, positions, active] of [
    [28, [210, 184], [[7, 3], [7, 8], [27, 3], [27, 8]], 'bottomRight'],
    [rtlWorkbookControl, [158, 224], [[12, 5], [12, 10], [31, 5], [31, 10]], 'topRight'],
  ]) {
    const session = open('xlsx', sample);
    const split = session.readWorkbookView({ view: 'workbench' }).workbook.sheets.find(sheet => sheet.name === 'Split Log');
    const axes = sheetAxes(split.layout);
    const projected = sheetSplitPanes(split.view, axes);
    assert.deepEqual([projected.x, projected.y], dimensions);
    assert.deepEqual(projected.panes.map(({ row, column }) => [row, column]), positions);
    assert.equal(projected.activePane.name, active);
    assert.equal(sheetSplitPanes({ ...split.view, pane: { ...split.view.pane, ySplit: 0 } }, axes).panes.length, 2);
    assert.equal(sheetSplitPanes({ ...split.view, pane: { ...split.view.pane, xSplit: 0 } }, axes).panes.length, 2);
    assert.equal(sheetSplitPanes({ ...split.view, pane: { ...split.view.pane, state: 'frozen' } }, axes).panes.length, 1);
  }
});

function textLayoutWorkbook() {
  const path = fixture('xlsx', 27);
  const bytes = readFileSync(path);
  const context = createCanvas(1, 1).getContext('2d');
  const options = { layoutMetrics: { measureText: ({ text, font }) => {
    context.font = sheetTextFont({ fontFamily: font.family, fontSize: font.sizePoints,
      fontWeight: font.bold ? 700 : 400, fontStyle: font.italic ? 'italic' : 'normal' });
    return context.measureText(text).width;
  } } };
  return { name: basename(path), bytes, options, session: engine.xlsx(basename(path), bytes, options) };
}

test('XLSX-R032 XLSX-R033 XLSX-R034 XLSX-R035 XLSX-R036 projects sparse occupancy, wrapping, shrinking, rotation, rich runs and phonetic offsets', () => {
  const { name, bytes, options, session } = textLayoutWorkbook();
  assert.deepEqual(session.ast().parseDiagnostics, []);
  const [overflow, typography, fit] = session.readWorkbookView({ view: 'workbench' }).workbook.sheets;
  const read = (sheet, request = {}) => session.readWorkbookView({
    view: 'grid', sheet: sheet.id, rowStart: 1, rowCount: 15, columnStart: 1, columnCount: 10, ...request,
  });
  const area = read(overflow);
  assert.equal(cell(area, 'C5'), undefined);
  assert.equal(cell(area, 'C7').occupied, true);
  assert.equal(cell(area, 'C7').value, '');
  assert.equal(cell(area, 'C12').occupied, false);
  assert.equal(cell(area, 'B13').textKind, 'text');
  assert.equal(cell(area, 'B10').textKind, 'number');
  const narrow = read(overflow, { columnStart: 3, columnCount: 2, includeTextNeighbors: true });
  assert.deepEqual(narrow.textNeighbors.filter(({ row }) => row === 5).map(({ ref }) => ref), ['B5', 'E5']);

  const samples = read(typography);
  const widths = sheetAxes(typography.layout).columns;
  const measure = (value, style) => ({ width: options.layoutMetrics.measureText({ text: value, font: { family: style.fontFamily,
    sizePoints: style.fontSize ?? 11, bold: style.fontWeight >= 600, italic: style.fontStyle === 'italic' } }),
    height: (style.fontSize ?? 11) * 4 / 3 * 1.15 });
  const shape = (ref, width = widths.size(cell(samples, ref).column)) => {
    const { value, style, richText } = cell(samples, ref);
    return sheetTextLayout(value, style, richText, width, measure);
  };
  assert.ok(shape('B5').lines.length >= 2);
  assert.equal(shape('B5', 350).lines.length, 1);
  assert.equal(shape('C5').lines.length, 2);
  assert.equal(shape('D5').lines.length, 1);
  assert.ok(shape('D5').scale < 0.8);
  assert.equal(shape('D5', 350).scale, 1);
  assert.equal(shape('D6').scale, 1);
  assert.ok(shape('D6').lines.length >= 2);
  assert.deepEqual(['B8', 'C8', 'D8', 'E8'].map(ref => shape(ref).angle), [-45, 45, -90, 90]);
  assert.deepEqual(shape('F8').lines.map(line => line.units.flatMap(unit => unit.runs.map(run => run.text)).join('')), ['縦','A','B']);
  const rich = cell(samples, 'B10').richText.runs;
  assert.deepEqual(rich.map(run => run.text), ['Hot', ' / ', 'Cold']);
  assert.deepEqual([rich[0].style.fontWeight, rich[2].style.fontStyle, rich[2].style.textDecoration], [700, 'italic', 'underline']);
  assert.notEqual(rich[0].style.color, rich[2].style.color);
  for (const [shown, hidden, value] of [['C10','D10','検品 記録'], ['E10','F10','東京 便']]) {
    assert.equal(cell(samples, shown).value, value);
    assert.equal(cell(samples, shown).formulaBarValue, value);
    assert.equal(cell(samples, hidden).value, value);
    assert.equal(cell(samples, shown).richText.pronunciations.length, 2);
    assert.equal(cell(samples, hidden).richText.pronunciations, undefined);
  }
  const hint = shape('B11').lines.flatMap(line => line.units).find(item => item.pronunciation);
  assert.deepEqual([hint.pronunciation.start, hint.pronunciation.end, hint.runs.map(run => run.text).join('')], [1, 3, '東京']);
  assert.equal(shape('B12').lines.length, 2);
  assert.ok(fit.layout.rows.find(entry => entry.row === 8).height > 20);
  const altered = unzipSync(bytes);
  altered['xl/styles.xml'] = Buffer.from(String(Buffer.from(altered['xl/styles.xml'])).replace('textRotation="255"', 'textRotation="181"'));
  assert.ok(engine.xlsx(name, zipSync(altered), options).ast().parseDiagnostics.some(({ message }) => message.includes('rotation: 181')));
});

test('XLSX-E125 XLSX-E126 fits formatted content through native geometry, then preserves both revisions through undo and reopen', () => {
  const { name, bytes, options, session } = textLayoutWorkbook();
  const sheetId = geometryModel(session, 2).id;
  const geometry = value => ({
    columns: geometryModel(value, 2).columnRanges.map(({ id, ...range }) => range),
    rows: geometryModel(value, 2).rows,
  });
  const original = geometry(session);
  const columns = session.apply({ kind: 'sheet.autoFitColumns', sheetId, min: 2, max: 3 });
  assert.equal(columns.revision, 1);
  assert.deepEqual(columns.changedParts, ['xl/worksheets/sheet3.xml']);
  const widths = geometry(session).columns.filter(item => item.min === item.max && [2, 3].includes(item.min));
  assert.equal(widths.length, 2);
  assert.ok(widths[0].width > 10 && widths[1].width < 22 && widths.every(item => item.bestFit && item.customWidth));
  const rows = session.apply({ kind: 'sheet.autoFitRows', sheetId, min: 8, max: 10 });
  assert.equal(rows.revision, 2);
  assert.deepEqual(rows.changedParts, ['xl/worksheets/sheet3.xml']);
  const fitted = geometry(session);
  const heights = fitted.rows.filter(item => item.index >= 8 && item.index <= 10).map(item => item.height);
  assert.ok(heights[0] >= 26 && heights[1] < 30 && heights[2] >= 35, JSON.stringify(heights));
  const printed = session.readWorkbookView({ view: 'print', sheet: sheetId, page: 1 });
  assert.ok(printed.scale > 0 && printed.scale < 1);
  assert.ok(printed.columns.find(item => item.index === 2).size > printed.columns.find(item => item.index === 3).size);
  assert.ok(printed.rows.find(item => item.index === 8).size > printed.rows.find(item => item.index === 9).size);
  session.undo(); session.undo();
  assert.deepEqual(geometry(session), original);
  session.redo(); session.redo();
  assert.deepEqual(geometry(session), fitted);
  const saved = session.serialize();
  const normalized = text => text.replace(/^<\?xml[^?]*\?>\s*/u, '').replace(/\s+\/>/gu, '/>')
    .replace(/\s(?:ht|customHeight)="[^"]*"/g, '').replace(/<x:cols\b[^>]*>[\s\S]*?<\/x:cols>/u, '');
  assert.equal(normalized(packagePart(saved, 'xl/worksheets/sheet3.xml')), normalized(packagePart(bytes, 'xl/worksheets/sheet3.xml')));
  const source = unzipSync(bytes);
  const resulting = unzipSync(saved);
  for (const path of Object.keys(source)) {
    if (path !== 'xl/worksheets/sheet3.xml') assert.deepEqual(resulting[path], source[path], path);
  }
  assert.deepEqual(geometry(engine.xlsx(name, saved, options)), fitted);
  writeResult('xlsx-27-native-text-auto-fit.xlsx', saved);
});

test('XLSX-P111 reads normalized merge anchors, ranges, and spans from all sheets', () => {
  const workbook = open('xlsx', 25);
  const layout = geometryModel(workbook);
  const editing = geometryModel(workbook, 1);
  assert.deepEqual(layout.mergedRanges.map(({ reference, topLeftCell, rowCount, columnCount }) =>
    [reference, topLeftCell, rowCount, columnCount]), [
    ['A1:H1', 'A1', 1, 8], ['A2:H2', 'A2', 1, 8], ['B5:D7', 'B5', 3, 3],
    ['F7:H7', 'F7', 1, 3], ['B9:B11', 'B9', 3, 1], ['G14:U70', 'G14', 57, 15],
  ]);
  assert.deepEqual(editing.mergedRanges.map(({ topLeftCell }) => topLeftCell), ['A1', 'A2']);
  assert.equal(layout.views[0].pane.topLeftCell, 'C6');
  const projected = workbook.preview().workbook.sheets[0];
  assert.equal(cell(projected, 'B5').rowSpan, 3);
  assert.equal(cell(projected, 'B5').colSpan, 3);
  assert.equal(projected.merges[2].topLeftCell, 'B5');
});
test('XLSX-R031 loads original anchor content for clipped grid windows and print', () => {
  const workbook = open('xlsx', 25);
  const sheet = geometryModel(workbook).id;
  const get = request => workbook.readWorkbookView({ sheet, ...request });
  const logical = get({ view: 'grid', rowStart: 57, rowCount: 5, columnStart: 14, columnCount: 7 });
  assert.equal(logical.rows.flatMap(row => row.cells).some(cell => cell.ref === 'G14'), false);
  assert.deepEqual(logical.mergeAnchors.map(({ ref, value }) => [ref, value]), [['G14', 'Distant survey corridor']]);
  const print = get({ view: 'print', page: 1 });
  assert.deepEqual(print.merges.find(merge => merge.reference === 'B5:D7'), {
    reference: 'B5:D7', topLeftCell: 'B5', startRow: 5, startColumn: 2, endRow: 7, endColumn: 4,
  });
  assert.equal(cell({ rows: print.cells }, 'B5').value, 'P1 transfer clearance');
});
test('XLSX-E048 keeps imported merged coverage read-only while editing its true anchor', () => {
  const source = open('xlsx', 25);
  const layout = geometryModel(source);
  const setCell = (sheet, cell, value) => ({ kind: 'sheet.setCell', sheet, cell, value });
  assert.throws(() => source.apply(setCell(layout.id, 'D7', 'Covered cannot be edited')), /covered by merged range B5:D7/u);
  assert.equal(source.state().dirty, false);
  nativeChange('xlsx', 25, session => setCell(geometryModel(session).id, 'B5', 'P1 transfer clearance reviewed'), session => {
    assert.equal(cell(session.preview().workbook.sheets[0], 'B5').value, 'P1 transfer clearance reviewed');
    assert.equal(geometryModel(session).mergedRanges.find(merge => merge.reference === 'B5:D7').topLeftCell, 'B5');
    assert.equal(geometryCell(geometryModel(session), 'D7')?.content, undefined);
  });
});
test('XLSX-E133 rejects implicit loss and retains upper-left content, covered styling and dependent formula caches after explicit native merge', () => {
  const original = readFileSync(fixture('xlsx', 25));
  const workbook = open('xlsx', 25);
  const editing = geometryModel(workbook, 1);
  const command = { kind: 'sheet.mergeCells', sheetId: editing.id, range: 'B5:D6' };
  const style = geometryCell(editing, 'C5').styleIndex;
  const auditNow = value => [5, 6, 7, 8, 9].map(row => geometryCell(geometryModel(value, 2), 'B' + row).content.value);
  assert.throws(() => workbook.apply(command), /covers cell content.*C5.*D5/u);
  assert.equal(workbook.state().dirty, false);
  assert.deepEqual(auditNow(workbook), [74, 11, 14, 99, 11]);
  const result = workbook.apply({ ...command, discardCoveredContent: true });
  assert.ok(result.changedNodeIds.includes('xlsx:cell:' + editing.id + ':D5'));
  assert.deepEqual(result.changedParts.slice().sort(), ['xl/workbook.xml', editing.partPath, geometryModel(workbook, 2).partPath].sort());
  const check = value => {
    const merged = geometryModel(value, 1);
    assert.equal(merged.mergedRanges.find(range => range.reference === 'B5:D6').topLeftCell, 'B5');
    assert.equal(geometryCell(merged, 'B5').formula.text, 'A11+3');
    assert.equal(geometryCell(merged, 'C5').content, undefined);
    assert.equal(geometryCell(merged, 'C5').styleIndex, style);
    assert.equal(geometryCell(merged, 'D5')?.formula, undefined);
    assert.deepEqual(auditNow(value), [74, 0, 0, 74, 11]);
    assert.equal(value.readWorkbookView({ view: 'workbench' }).workbook.sheets[1].merges.at(-1).reference, 'B5:D6');
    assert.equal(cell(value.preview().workbook.sheets[1], 'B5').colSpan, 3);
    assert.equal(cell(value.preview().workbook.sheets[1], 'B5').rowSpan, 2);
  };
  check(workbook);
  assert.ok(workbook.undo());
  assert.equal(geometryCell(geometryModel(workbook, 1), 'D5').formula.text, 'C5+3');
  assert.deepEqual(auditNow(workbook), [74, 11, 14, 99, 11]);
  assert.ok(workbook.redo());
  check(workbook);
  const saved = workbook.serialize();
  const reopened = engine.xlsx('xlsx-25-merged.xlsx', saved);
  check(reopened);
  assert.deepEqual(reopened.ast().workbook.definedNames, open('xlsx', 25).ast().workbook.definedNames);
  for (const part of [geometryModel(workbook).partPath, 'xl/styles.xml']) {
    assert.equal(packagePart(saved, part), packagePart(original, part));
  }
  writeResult('xlsx-25-merged.xlsx', saved);
});
test('XLSX-E134 replays native merge, unmerge and subsequent covered-cell edits in order', () => {
  const saved = nativeChange('xlsx', 25, session => {
    const layout = geometryModel(session).id;
    const editing = geometryModel(session, 1).id;
    return { kind: 'document.batch', commands: [
      { kind: 'sheet.mergeCells', sheetId: editing, range: 'B5:D6', discardCoveredContent: true },
      { kind: 'sheet.unmergeCells', sheetId: editing, range: 'B5:D6' },
      { kind: 'sheet.setCell', sheet: editing, cell: 'C5', value: 31 },
      { kind: 'sheet.unmergeCells', sheetId: layout, range: 'B5:D7' },
      { kind: 'sheet.setCell', sheet: layout, cell: 'D7', value: 'Independent after split' },
    ] };
  }, session => {
    const [layout, editing] = session.readWorkbookView({ view: 'workbench' }).workbook.sheets;
    assert.equal(editing.merges.some(merge => merge.reference === 'B5:D6'), false);
    assert.equal(layout.merges.some(merge => merge.reference === 'B5:D7'), false);
    assert.equal(layout.merges.some(merge => merge.reference === 'B9:B11'), true);
    assert.equal(cell(session.preview().workbook.sheets[0], 'B5').colSpan, undefined);
    assert.equal(cell(session.preview().workbook.sheets[0], 'D7').value, 'Independent after split');
    assert.equal(geometryCell(geometryModel(session, 1), 'C5').content.value, 31);
    assert.equal(geometryCell(geometryModel(session, 1), 'D5')?.formula, undefined);
    assert.equal(geometryCell(geometryModel(session, 2), 'B8').content.value, 105);
  });
  writeResult('xlsx-25-split-and-edited.xlsx', saved);
});
test('XLSX-E133 allows a safe native merge across styled blanks without changing unrelated formulas', () => {
  const saved = nativeChange('xlsx', 25, session => ({
    kind: 'sheet.mergeCells', sheetId: geometryModel(session, 1).id, range: 'B8:C8',
  }), session => {
    const model = geometryModel(session, 1);
    assert.equal(model.mergedRanges.find(merge => merge.reference === 'B8:C8').topLeftCell, 'B8');
    assert.equal(geometryCell(model, 'C8').content, undefined);
    assert.ok(geometryCell(model, 'C8').styleIndex > 0);
    assert.equal(geometryCell(geometryModel(session, 2), 'B8').content.value, 99);
  });
  writeResult('xlsx-25-safe-merge.xlsx', saved);
});

test('XLSX-P094 keeps numeric lexical values independently of formatting', () => {
  assert.equal(cell(sheet(5), 'B5').rawValue, '18.3333333333333');
  assert.equal(cell(sheet(8), 'B4').rawValue, '44440');
});
test('XLSX-P098 interprets a stored boolean rather than numeric 1', () => {
  assert.equal(cell(sheet(8), 'B6').value, 'TRUE');
  assert.equal(firstSheetModel(8).cells.find(cell => cell.reference === 'B6').content.kind, 'boolean');
});
test('XLSX-P099 retains the error code separate from its formula', () => {
  assert.equal(cell(sheet(5), 'C10').value, '#DIV/0!');
  assert.equal(cell(sheet(5), 'C10').formula, '1/0');
});
test('XLSX-P100 distinguishes a cached number and identical literal', () => {
  const first = sheet(5);
  assert.equal(cell(first, 'C4').rawValue, cell(first, 'B4').rawValue);
  assert.equal(cell(first, 'B4').formula, undefined);
  assert.equal(cell(first, 'C4').formula, 'SUM(Inputs!B4:B6)');
});
test('XLSX-P101 preserves the raw indexes of cells backed by shared strings', () => {
  const [sheet] = open('xlsx', 'files/sample2.xlsx').ast().worksheets.values();
  assert.deepEqual(sheet.cells.filter(cell => cell.reference === 'A1' || cell.reference === 'B1')
    .map(cell => [cell.reference, cell.content.kind, cell.content.index]), [['A1', 'sharedString', 4], ['B1', 'sharedString', 9]]);
});
test('XLSX-P102 reads the entire inline text value including leading zeroes', () => {
  const value = firstSheetModel(8).cells.find(cell => cell.reference === 'B5');
  assert.deepEqual([value.storageType, value.content.kind, value.content.value.text], ['inlineStr', 'inlineString', '00123']);
});
// XLSX-NATIVE-VALIDATION-BEGIN
test('XLSX-P156 XLSX-P157 XLSX-P158 XLSX-P159 reads independent source, formula, message and severity controls', async () => {
  const read = await reader('xlsx', 30, true);
  const model = (await read({ view: 'workbench' })).workbook.sheets;
  const [register,, preferences] = model;
  assert.equal(register.dataValidations.length, 9);
  const options = cell => read({ view: 'validationOptions', sheet: register.id, cell }).then(result => result.options);
  assert.deepEqual(await options('B11'), ['Ready', 'Hold', 'Blocked']);
  assert.deepEqual(await options('C6'), ['Hydrostatic', 'Visual, assisted', '液压', 'Witness test']);
  assert.deepEqual(await options('K11'), ['Digital gauge', 'Torque wrench', 'Depth probe']);
  assert.deepEqual(await options('L11'), []);
  assert.equal(register.dataValidations.find(rule => rule.source === 'x14').formula1, "'Inspection codes'!$B$4:$B$7");
  const pressure = register.dataValidations.find(rule => rule.type === 'custom' && rule.errorStyle === 'stop');
  assert.deepEqual(pressure.ranges, ['D5:D8', 'D11:D12']);
  assert.equal(pressure.formula1, 'AND(ISNUMBER(D5),D5>=$G5,D5<=$H5)');
  assert.deepEqual(register.dataValidations.filter(rule => rule.showErrorMessage).map(rule => rule.errorStyle),
    ['stop', 'stop', 'stop', 'warning', 'information', 'stop', 'stop']);
  assert.equal(register.dataValidations.find(rule => rule.promptTitle === 'Inspection method').showInputMessage, true);
  assert.equal(register.dataValidations.find(rule => rule.promptTitle === 'Stored but hidden').showInputMessage, false);
  assert.equal(preferences.dataValidationCollections.base.disablePrompts, true);
});
test('XLSX-E192 XLSX-E193 XLSX-E194 XLSX-E195 configures lists, formulas, alerts and prompts as native worksheet edits', () => {
  const directory = '__echoink_document_fixtures__/xlsx/';
  const comparison = open('xlsx', directory + 'comparison-30-validation-release-register.xlsx');
  const blank = open('xlsx', directory + 'unvalidated-30-validation-release-register.xlsx');
  const original = open('xlsx', 30);
  const sheetOf = session => [...session.ast().worksheets.values()][0];
  const sheet = sheetOf(original).id;
  const value = (session, cell) => sheetOf(session).cells.find(item => item.reference === cell).content;
  const configure = (session, previous, fields) => session.apply({
    ...previous, kind: 'sheet.setDataValidation', sheetId: sheet, ...(previous && { validationId: previous.id }), ...fields,
  });
  function input(session, cell, value, formula) {
    const command = { kind: 'sheet.setCell', sheet, cell, value, ...(formula ? { formula: { kind: 'normal', text: formula } } : {}) };
    return { command, ...session.readWorkbookView({ view: 'validateInput', command }) };
  }
  for (const [cell, candidate, style] of [
    ['C6', 'Visual', 'stop'], ['C6', 'Visual, assisted', undefined],
    ['D6', 79, 'stop'], ['D7', 80, 'stop'], ['D11', 79, 'stop'], ['D11', 74, undefined],
    ['E5', 99, 'warning'], ['F5', 'LONG-LABEL-000', 'information'], ['F11', 'LONG-LABEL-000', undefined],
    ['L11', 'Removed', 'stop'], ['L11', 'Optical reader', undefined],
  ]) assert.equal(input(original, cell, candidate).issues[0]?.severity, style, cell);
  assert.equal(input(original, 'D5', null, '80+2').issues[0]?.severity, 'stop');
  assert.equal(input(original, 'D5', null, '70+10').issues.length, 0);
  const warning = input(original, 'E5', 99);
  assert.throws(() => original.apply(warning.command), /Torque outside limits/u);
  assert.throws(() => original.apply({ ...warning.command, validationApproval: null }), /warning was accepted/u);
  assert.throws(() => original.apply({ ...warning.command, value: 102, validationApproval: warning.approval }), /warning was accepted/u);
  assert.equal(original.state().revision, 0);
  original.apply({ ...warning.command, validationApproval: warning.approval });
  assert.equal(value(original, 'E5').value, 99);
  assert.equal(original.undo(), true);
  assert.equal(value(original, 'E5').value, 42);
  assert.throws(() => original.apply({ ...warning.command, validationApproval: warning.approval }), /warning was accepted/u);
  const staged = open('xlsx', 30);
  const source = title => sheetOf(staged).dataValidations.find(rule => rule.promptTitle === title);
  const oldPromptId = source('Inspection method').id;
  for (const [title, fields] of [
    ['Review status', { formula1: '"Ready,Hold,Escalate"', error: 'Choose Ready, Hold, or Escalate.' }],
    ['Inspection method', { promptTitle: '核验方法 / Method', prompt: '从受控清单中选择。\nChoose a controlled inspection method.' }],
    ['Pressure window', { formula1: 'AND(ISNUMBER(D5),D5>=$G5,D5<=$H5+2)' }],
    ['Torque window', { errorStyle: 'information' }],
  ]) assert.deepEqual(configure(staged, source(title), fields).changedParts, ['xl/worksheets/sheet1.xml']);
  assert.equal(source('核验方法 / Method').id, oldPromptId);
  assert.equal(value(staged, 'B7').value.text, 'Blocked');
  assert.equal(input(staged, 'D11', 79).issues.length, 0);
  assert.equal(input(staged, 'E5', 99).issues[0]?.severity, 'information');
  assert.ok(staged.undo());
  assert.equal(input(staged, 'E5', 99).issues[0]?.severity, 'warning');
  assert.ok(staged.redo());
  const roundTrip = createXlsxDocumentSession('validation.xlsx', staged.serialize());
  assert.deepEqual(sheetOf(roundTrip).dataValidations, sheetOf(comparison).dataValidations);
  for (const path of staged.entries().keys()) {
    if (path !== 'xl/worksheets/sheet1.xml') assert.deepEqual(staged.readPart(path), comparison.readPart(path), path);
  }
  for (const [type, ranges, formula1] of [
    ['list', ['B5:B8', 'B11:B12'], '"Ready,Hold,Blocked"'],
    ['custom', ['D5:D8', 'D11:D12'], 'AND(ISNUMBER(D5),D5>=$G5,D5<=$H5)'],
  ]) configure(blank, undefined, { source: 'base', type, ranges, formula1, showErrorMessage: true });
  assert.equal(input(blank, 'B11', 'Escalate').issues[0].severity, 'stop');
  assert.equal(input(blank, 'D11', 79).issues[0].severity, 'stop');
  assert.equal(sheetOf(createXlsxDocumentSession('validation.xlsx', blank.serialize())).dataValidations.length, 9);
});
// XLSX-NATIVE-VALIDATION-END

// XLSX-CONDITIONAL-NATIVE-BEGIN
test('XLSX-P120 XLSX-P160 XLSX-P161 XLSX-P162 XLSX-P163 XLSX-P164 XLSX-P165 XLSX-P166 XLSX-P167 reads differential styles, conditional precedence, mixed formulas and visual thresholds', () => {
  const workbook = open('xlsx', 31);
  const [chain, carrier] = [...workbook.ast().worksheets.values()];
  assert.deepEqual(workbook.ast().parseDiagnostics, []);
  const rules = chain.conditionalFormattingRules;
  assert.deepEqual(rules.map(rule => rule.priority), [1, 2, 3, 4]);
  assert.deepEqual(rules.map(rule => rule.dxfId), [3, 1, 2, 0]);
  assert.deepEqual(rules.map(rule => rule.stopIfTrue), [true, false, false, false]);
  assert.deepEqual(rules[0].ranges, ['D5:D11', 'D13:D14']);
  assert.equal(rules[0].formulas[0], 'AND($B5="Hold",ISNUMBER($D5),$D5>$E5)');
  assert.equal(rules[0].differentialStyle.fill.background.rgb, 'FFF5B6B1');
  assert.equal(rules[2].differentialStyle.font.color.rgb, 'FF144D8D');
  assert.equal(rules[2].differentialStyle.font.bold, true);
  const [bar, scale, icons, rank, duplicate] = carrier.conditionalFormattingRules;
  assert.deepEqual(bar.visual.thresholds.map(entry => [entry.type, Number(entry.value)]), [['num', 0], ['num', 100]]);
  assert.deepEqual([bar.visual.minLength, bar.visual.maxLength, bar.visual.showValue], [0, 100, true]);
  assert.deepEqual(scale.visual.colors.map(color => color.rgb), ['FFF8696B', 'FFFFEB84', 'FF63BE7B']);
  assert.deepEqual(icons.visual.thresholds.map(entry => [Number(entry.value), entry.greaterThanOrEqual !== false]), [[0, true], [50, true], [80, false]]);
  assert.equal(icons.visual.showValue, false);
  assert.equal(rank.rank, 2);
  assert.equal(duplicate.type, 'duplicateValues');
});
test('XLSX-R046 XLSX-R047 XLSX-R048 XLSX-R049 XLSX-R050 resolves rule priority, stop, live data bars, midpoint color and exclusive icons', async () => {
  const read = await reader('xlsx', 31);
  const [chain, carrier] = (await read({ view: 'workbench' })).workbook.sheets;
  const region = async sheet => new Map((await read({ view: 'grid', sheet: sheet.id, rowStart: 5, rowCount: 10,
    columnStart: 2, columnCount: 5 })).rows.flatMap(row => row.cells).map(cell => [cell.ref, cell]));
  const rendered = await region(chain);
  const formatting = address => rendered.get(address).conditionalFormatting;
  const rgb = value => value?.toUpperCase();
  const background = address => rgb(formatting(address)?.style?.backgroundColor);
  assert.deepEqual(['D5', 'D6', 'D8', 'D9', 'D10', 'D13', 'D14'].map(background),
    ['#F5B6B1', '#FFE09B', '#F5B6B1', '#FFE09B', '#CEF0D9', '#F5B6B1', '#CEF0D9']);
  assert.equal(formatting('D5').style.color, undefined);
  assert.equal(rgb(formatting('D6').style.color), '#144D8D');
  assert.equal(formatting('D5').ruleIds.length, 1);
  assert.equal(formatting('D5').matchedRuleIds.length, 3);
  const score = await region(carrier);
  const ratings = Array.from({ length: 5 }, (_, i) => i + 5);
  assert.deepEqual(ratings.map(row => score.get('B' + row).conditionalFormatting.visuals[0].percentage), [0, 20, 45, 75, 100]);
  assert.deepEqual(ratings.map(row => score.get('C' + row).conditionalFormatting.visuals[0].color), ['#F8696B', '#FCAA78', '#FFEB84', '#B1D580', '#63BE7B']);
  assert.deepEqual(ratings.map(row => score.get('D' + row).conditionalFormatting.visuals[0].iconIndex), [0, 1, 1, 1, 2]);
  assert.deepEqual(ratings.filter(row => score.get('E' + row).conditionalFormatting?.ruleIds.length), [5, 7, 8]);
  assert.deepEqual(ratings.filter(row => score.get('F' + row).conditionalFormatting?.ruleIds.length), [5, 6]);
  const print = await read({ view: 'print', sheet: carrier.id, page: 1 });
  assert.equal(print.cells.flatMap(row => row.cells).find(cell => cell.ref === 'B7').conditionalFormatting.visuals[0].percentage, 45);
  const edit = open('xlsx', 31);
  edit.apply({ kind: 'sheet.setCell', sheet: carrier.id, cell: 'B6', value: 40 });
  const recalculated = edit.readWorkbookView({ view: 'grid', sheet: carrier.id, rowStart: 7, rowCount: 1, columnStart: 2, columnCount: 1 });
  assert.equal(recalculated.rows[0].cells[0].conditionalFormatting.visuals[0].percentage, 65);
});
test('XLSX-E196 XLSX-E197 XLSX-E199 XLSX-E200 authors, reorders, retargets and removes native rules', () => {
  const path = '__echoink_document_fixtures__/xlsx/';
  const openCase = prefix => open('xlsx', path + prefix + '-31-cold-chain-rule-priorities.xlsx');
  const first = session => [...session.ast().worksheets.values()][0];
  const selection = (session, dxf) => first(session).conditionalFormattingRules.find(rule => rule.dxfId === dxf);
  const writes = (session, before, fields) => session.apply({
    ...before, kind: 'sheet.setConditionalFormattingRule', sheetId: first(session).id, ...(before && { ruleId: before.id }), ...fields,
  });
  const semantic = session => first(session).conditionalFormattingRules.map(rule => [rule.priority, rule.ranges, rule.dxfId, rule.formulas, rule.stopIfTrue]);
  const reopen = session => createXlsxDocumentSession('reopened.xlsx', session.serialize());
  const authored = openCase('unformatted');
  const result = writes(authored, undefined, { type: 'expression', priority: 1, ranges: ['D5:D11', 'D13:D14'],
    formulas: ['AND($B5="Hold",ISNUMBER($D5),$D5>$E5)'], stopIfTrue: true, format: { fill: '#D2E7FA' } });
  assert.deepEqual(result.changedParts, ['xl/styles.xml', 'xl/worksheets/sheet1.xml']);
  assert.equal(selection(reopen(authored), 6).differentialStyle.fill.background.rgb, 'FFD2E7FA');
  const priority = openCase('xlsx');
  const watch = selection(priority, 1);
  writes(priority, watch, { priority: 1 });
  assert.equal(selection(priority, 1).id, watch.id);
  assert.deepEqual(semantic(reopen(priority)), semantic(openCase('comparison')));
  assert.ok(priority.undo());
  assert.deepEqual(semantic(priority), semantic(openCase('xlsx')));
  assert.ok(priority.redo());
  const rerange = openCase('xlsx');
  writes(rerange, selection(rerange, 3), { ranges: ['D5:D10', 'D14'] });
  assert.deepEqual(semantic(reopen(rerange)), semantic(openCase('range-edited')));
  const removal = openCase('xlsx');
  removal.apply({ kind: 'sheet.deleteConditionalFormattingRule', sheetId: first(removal).id, ruleId: selection(removal, 3).id });
  assert.deepEqual(semantic(reopen(removal)), semantic(openCase('removed')));
  assert.deepEqual(removal.readPart('xl/worksheets/sheet2.xml'), openCase('xlsx').readPart('xl/worksheets/sheet2.xml'));
});
// XLSX-CONDITIONAL-NATIVE-END
// XLSX-DATA-TOOLS-NATIVE-BEGIN
test('XLSX-E201 previews delimited fields and commits typed native cells', async () => {
  const read = await reader('xlsx', 32, true);
  const [inbound] = (await read({ view: 'workbench' })).workbook.sheets;
  const params = { sheetId: inbound.id, range: 'B5:B10', destination: 'D5', delimiter: ',',
    columns: ['text', 'text', 'number', 'date', 'text', 'logical'] };
  const preview = await read({ view: 'textToColumns', ...params });
  assert.equal(preview.rowCount, 6);
  assert.equal(preview.collisionCount, 0);
  assert.deepEqual(preview.rows[0].fields.map(field => [field.type, field.value]), [
    ['inlineString', '00017'], ['inlineString', 'Dock, east'], ['number', 12], ['date', '2026-01-07T00:00:00.000Z'],
    ['inlineString', 'Gate "A"'], ['boolean', true],
  ]);
  assert.equal(preview.rows[2].fields[4].value, 'line one\nline two');
  assert.equal(preview.rows[2].fields[5].type, 'blank');
  assert.deepEqual((await read({ view: 'textToColumns', ...params, destination: 'D6' })).collisions, ['I11']);
  await assert.rejects(() => read({ view: 'textToColumns', ...params, range: 'B12' }), /B12.*Unclosed quote/u);
  const semi = await read({ view: 'textToColumns', ...params, range: 'B13', delimiter: ';', columns: ['text', 'text', 'text'] });
  assert.deepEqual(semi.rows[0].fields.map(field => field.value), ['00024', 'Wharf; gate', '007']);
  const original = open('xlsx', 32);
  assert.throws(() => original.apply({ kind: 'sheet.textToColumns', ...params, destination: 'D6' }), /overwrite I11/u);
  assert.equal(original.state().revision, 0);
  original.apply({ kind: 'sheet.textToColumns', ...params });
  const model = session => [...session.ast().worksheets.values()][0];
  const cell = (session, ref) => model(session).cells.find(item => item.reference === ref);
  const saved = createXlsxDocumentSession('manifest.xlsx', original.serialize());
  assert.equal(cell(saved, 'H8').formula, undefined);
  assert.equal(cell(saved, 'H8').content.value.text, '=2+3');
  assert.equal(cell(saved, 'G5').content.kind, 'date');
  assert.equal(cell(saved, 'J5').content.value, 24.5);
  for (const ref of ['B5', 'B7', 'B12', 'I11']) assert.deepEqual(cell(saved, ref).content, cell(open('xlsx', 32), ref).content);
  assert.equal(original.undo(), true);
  assert.equal(cell(original, 'J5').content.value, 0);
  assert.equal(original.redo(), true);
  assert.equal(cell(original, 'J5').content.value, 24.5);
});
test('XLSX-E202 selects duplicate key columns and compacts styled formula records as a native worksheet edit', () => {
  const session = open('xlsx', 32);
  const model = session => [...session.ast().worksheets.values()][1];
  const cell = (session, ref) => model(session).cells.find(item => item.reference === ref);
  const params = { sheetId: model(session).id, range: 'B5:H18', hasHeader: true, columns: [1, 3] };
  const preview = edit => session.readWorkbookView({ view: 'duplicateRows', ...params, ...edit });
  assert.equal(preview().retained, 9);
  assert.equal(preview().removed, 4);
  assert.deepEqual(preview().groups.map(group => group.rows), [[6, 7, 18], [9, 10], [11, 12]]);
  assert.equal(preview({ columns: [1, 2, 3, 4, 5, 6, 7] }).removed, 0);
  assert.equal(preview({ caseSensitive: true }).removed, 1);
  assert.equal(session.state().revision, 0);
  session.apply({ kind: 'sheet.removeDuplicates', ...params });
  assert.equal(cell(session, 'J6').content.value, 132);
  assert.equal(session.undo(), true);
  assert.equal(cell(session, 'J6').content.value, 208);
  assert.equal(session.redo(), true);
  const saved = createXlsxDocumentSession('ledger.xlsx', session.serialize());
  const expected = open('xlsx', '__echoink_document_fixtures__/xlsx/deduplicated-32-manifest-and-deposit-ledger.xlsx');
  for (const ref of ['B10', 'B11', 'B13', 'C7', 'D14', 'G7', 'J6', 'J10']) {
    assert.deepEqual(cell(saved, ref).content, cell(expected, ref).content, ref);
    assert.equal(cell(saved, ref).formula?.text, cell(expected, ref).formula?.text, ref);
  }
  assert.equal(cell(saved, 'G7').formula.text, 'E7*2+$K$3');
  assert.equal(cell(saved, 'B15')?.content, undefined);
  assert.equal(cell(saved, 'A7').content.value.text, 'LINE-7');
  assert.equal(model(saved).cellPresentations.get('H7').resolvedStyle.fill.foreground.rgb, 'FFFFF0CB');
  assert.deepEqual(saved.readPart('xl/worksheets/sheet1.xml'), open('xlsx', 32).readPart('xl/worksheets/sheet1.xml'));
});
test('XLSX-E203 inspects typed repeated values and blank control without changing the document', async () => {
  const read = await reader('xlsx', 32);
  const [, deposit] = (await read({ view: 'workbench' })).workbook.sheets;
  const request = { view: 'duplicateCells', sheetId: deposit.id, range: 'B6:B18' };
  const before = open('xlsx', 32);
  assert.deepEqual((await read(request)).groups.map(group => group.cells), [
    ['B6', 'B7', 'B8', 'B17', 'B18'], ['B9', 'B10'], ['B11', 'B12'], ['B15', 'B16'],
  ]);
  assert.equal((await read({ ...request, includeBlank: false })).total, 3);
  before.readWorkbookView(request);
  assert.equal(before.state().revision, 0);
});
// XLSX-DATA-TOOLS-NATIVE-END
// XLSX-RECORD-FORM-NATIVE-BEGIN
test('XLSX-P142/P143/P144 parses the actual native table range, headers, totals, and calculated column', async () => {
  const book=open('xlsx',33);
  const [log,stage]=[...book.ast().worksheets.values()];
  const [table]=log.tables;
  assert.deepEqual([table.name,table.displayName,table.range,table.headerRowCount,table.totalsRowCount,table.totalsRowShown],
    ['TideTransfer','TideTransfer','B4:H8',1,1,true]);
  assert.deepEqual(table.columns.map(column=>column.name),['Manifest ID','Berth','Received','Pallets','Released','Charge','Notes']);
  assert.equal(table.columns[0].totalsRowLabel,'TOTAL');
  assert.equal(table.columns[3].totalsRowFunction,'sum');
  assert.deepEqual(table.columns[5].calculatedColumnFormula,{text:'TideTransfer[@Pallets]*$K$2',array:false});
  assert.equal(stage.tables.length,0);
  const read=await reader('xlsx',33);
  const [projected]= (await read({view:'workbench'})).workbook.sheets;
  assert.ok(projected.tables.some(item=>item.range==='B4:H8' && item.name==='TideTransfer'));
});
test('XLSX-E207 projects a typed data-entry form from a plain worksheet range without creating a table', async () => {
  const book=open('xlsx',33);
  const [,stage]=[...book.ast().worksheets.values()];
  const params={sheetId:stage.id,range:'B4:F6'};
  const read=await reader('xlsx',33,true);
  const form=await read({view:'recordForm',...params});
  assert.equal(form.destination,'B7');
  assert.equal(form.table,undefined);
  assert.deepEqual(form.fields.map(({header,type})=>[header,type]),[
    ['Request ID','text'],['Mass','number'],['Processed','logical'],['Scheduled','date'],['Notes','text'],
  ]);
  assert.deepEqual(form.records[1].values,['00072',10.5,false,'2026-01-24','Awaiting inspection.']);
  assert.throws(()=>book.readWorkbookView({view:'recordForm',...params,range:'A4:B6'}),/need a header: A4/u);
  assert.equal(book.state().revision,0);
  const values=['00007','11.25','false','2026-02-03','Follow up on next shift'];
  book.apply({kind:'sheet.appendRecord',...params,destination:form.destination,values});
  const persisted=createXlsxDocumentSession('plain-range.xlsx',book.serialize());
  const updated=persisted.ast().worksheets.get(stage.id);
  const at=ref=>updated.cells.find(cell=>cell.reference===ref);
  assert.equal(updated.tables.length,0);
  assert.equal(at('B7').content.value.text,'00007');
  assert.equal(at('C7').content.value,11.25);
  assert.equal(at('D7').content.value,false);
  assert.equal(updated.cellPresentations.get('E7').resolvedStyle.numberFormat.code,'yyyy-mm-dd');
  assert.equal(at('F7').content.value.text,values[4]);
  assert.equal(at('G6').content.value.text,'Outside form range');
});
test('XLSX-E208 appends validated native table records, retains totals and typed caches, and rejects occupied expansion atomically', () => {
  const book=open('xlsx',33);
  const [log]=[...book.ast().worksheets.values()];
  const read=session=>session.readWorkbookView({view:'recordForm',sheetId:log.id,range:'C6'});
  const form=read(book);
  assert.equal(form.destination,'B8');
  assert.deepEqual(form.table,{name:'TideTransfer',range:'B4:H8',headerRows:1,totalRows:1});
  assert.deepEqual(form.records[2].values,['00039','Long quay','2026-01-31',8,true,100,'Pallet wrapping intact.']);
  assert.equal(form.fields[5].type,'calculated');
  const blocked=open('xlsx','__echoink_document_fixtures__/xlsx/blocked-33-tide-transfer-record-form.xlsx');
  const before=blocked.readPart('xl/tables/table1.xml');
  const command={kind:'sheet.appendRecord',sheetId:log.id,range:'C6',destination:form.destination,
    values:['00044','East C','2026-02-02','7','false','Second shift\nSeals intact.']};
  assert.match(read(blocked).blockers.join(),/H9/u);
  assert.throws(()=>blocked.apply(command),/H9/u);
  assert.deepEqual(blocked.readPart('xl/tables/table1.xml'),before);
  assert.equal(blocked.state().revision,0);
  const invalid={...command,values:command.values.map((value,index)=>index===3?'0':value)};
  assert.equal(book.readWorkbookView({view:'validateInput',command:invalid}).issues[0].cell,'E8');
  assert.throws(()=>book.apply(invalid),/Invalid pallets/u);
  assert.equal(book.state().revision,0);
  const applied=book.apply(command);
  assert.ok(applied.changedParts.includes('xl/tables/table1.xml'));
  assert.equal(read(book).destination,'B9');
  assert.equal(book.undo(),true);
  assert.equal(read(book).destination,'B8');
  assert.equal(book.redo(),true);
  const expected=open('xlsx','__echoink_document_fixtures__/xlsx/appended-33-tide-transfer-record-form.xlsx');
  const persisted=createXlsxDocumentSession('native-table.xlsx',book.serialize());
  assert.equal(read(persisted).range,'B4:H9');
  assert.deepEqual(read(persisted).records,read(expected).records);
  for(const ref of ['B9','E9','G9','I8','I9','K5']) {
    const get=session=>session.ast().worksheets.get(log.id).cells.find(cell=>cell.reference===ref);
    assert.deepEqual(get(persisted).content,get(expected).content,ref);
    assert.equal(get(persisted).formula?.text,get(expected).formula?.text,ref);
  }
  const part=Buffer.from(persisted.readPart('xl/tables/table1.xml')).toString();
  assert.match(part,/<(?:[\w-]+:)?autoFilter\b[^>]*\bref="B4:H8"/u);
  assert.deepEqual(persisted.readPart('xl/worksheets/sheet2.xml'),open('xlsx',33).readPart('xl/worksheets/sheet2.xml'));
});
// XLSX-RECORD-FORM-NATIVE-END

// XLSX-ANALYSIS-TOOLS-NATIVE-BEGIN
test('XLSX-E204 groups an unsorted selection by the specified field and writes linked native subtotal and grand total formulas', async () => {
  const book=open('xlsx',34);
  const [board]=[...book.ast().worksheets.values()];
  const read=await reader('xlsx',34,true);
  const params={sheetId:board.id,range:'B4:F10',destination:'K5',operation:'AVERAGE',groupColumn:1,columns:[3,4]};
  const preview=await read({view:'categorizedSubtotal',...params});
  assert.deepEqual(preview.schema,['Depot','Family','Pieces','Hours','Batch']);
  assert.equal(preview.groups,3);
  assert.equal(preview.destination,'K5:O15');
  assert.equal(preview.collisionCount,0);
  assert.deepEqual(preview.rows.filter(row=>row.kind==='subtotal').map(row=>row.fields[0].value),['Cedar Total','Ash Total','Brine Total']);
  const last=preview.rows.at(-1);
  assert.equal(last.kind,'grand-total');
  assert.equal(last.fields[2].value,7);
  assert.ok(Math.abs(last.fields[3].value-21.5/6)<1e-12);
  assert.equal(last.fields[3].formula,'SUBTOTAL(1,N6:N14)');
  const alternate=await read({view:'categorizedSubtotal',...params,operation:'COUNT',groupColumn:2,columns:[3]});
  assert.deepEqual(alternate.rows.filter(row=>row.kind==='subtotal').map(row=>[row.fields[1].value,row.fields[2].value]),[
    ['Priority Total',2],['Standard Total',2],['Economy Total',1],
  ]);
  const origins=book.readPart(board.partPath);
  assert.throws(()=>book.apply({kind:'sheet.categorizedSubtotal',...params,destination:'C5'}),/overlaps a source/u);
  assert.equal(book.state().revision,0);
  const command={kind:'sheet.categorizedSubtotal',...params};
  book.apply(command);
  assert.equal(book.undo(),true);
  assert.deepEqual(book.readPart(board.partPath),origins);
  assert.equal(book.redo(),true);
  const bytes=book.serialize();
  const saved=createXlsxDocumentSession('categorized.xlsx',bytes);
  const expected=open('xlsx','__echoink_document_fixtures__/xlsx/expected-34-transfer-rollups-and-cleanup.xlsx');
  const at=(session,ref)=>session.ast().worksheets.get(board.id).cells.find(cell=>cell.reference===ref);
  for(const ref of ['M9','N9','M12','N12','M14','N14','M15','N15']) {
    assert.equal(at(saved,ref).formula.text,at(expected,ref).formula.text,ref);
    assert.ok(Math.abs(at(saved,ref).content.value-at(expected,ref).content.value)<1e-12,ref);
  }
  assert.equal(at(saved,'K7').formula.text,"'Route board'!B7");
  assert.equal(at(saved,'F9').formula.text,'"  keep   formula  "');
  assert.equal(at(saved,'G6').content.value.text,'Outside original range');
  writeResult('xlsx-34-native-categorized.xlsx',bytes);
});
test('XLSX-E205 consolidates multiple ranges by labels and by position with linked native formulas and atomic collision checks', async () => {
  const book=open('xlsx',34);
  const [, north, wharf, report]=[...book.ast().worksheets.values()];
  const read=await reader('xlsx',34,true);
  const fields={sheetId:report.id,destination:'B5',useTopRow:true,useLeftColumn:true,operation:'SUM',sources:[
    {sheetId:north.id,range:'B4:D7'},{sheetId:wharf.id,range:'E5:G8'},
  ]};
  const preview=await read({view:'consolidateRanges',...fields});
  assert.equal(preview.sources,2);
  assert.deepEqual(preview.rows.map(row=>row.fields.map(cell=>cell.value)),[
    ['Depot','Boxes','Crates'],['Cedar',19,5],['Ash',6,12],['Brine',0,3],['Delta',6,8],
  ]);
  assert.equal(preview.rows[1].fields[1].formula,"SUM('North run'!C5,'O''Keefe Wharf'!G7)");
  const blocked=open('xlsx','__echoink_document_fixtures__/xlsx/blocked-34-transfer-rollups-and-cleanup.xlsx');
  assert.deepEqual(blocked.readWorkbookView({view:'consolidateRanges',...fields}).collisions,['C6']);
  const command={kind:'sheet.consolidateRanges',...fields};
  assert.throws(()=>blocked.apply(command),/overwrite C6/u);
  assert.equal(blocked.state().revision,0);
  blocked.apply({...command,allowOverwrite:true});
  assert.equal(blocked.state().revision,1);
  const position={...command,destination:'G5',useTopRow:false,useLeftColumn:false,sources:[
    {sheetId:north.id,range:'C5:D7'}, {sheetId:wharf.id,range:'F6:G8'},
  ]};
  book.apply(command);
  book.apply(position);
  const bytes=book.serialize();
  const saved=createXlsxDocumentSession('consolidated.xlsx',bytes);
  const expected=open('xlsx','__echoink_document_fixtures__/xlsx/expected-34-transfer-rollups-and-cleanup.xlsx');
  const get=(session,sheet,ref)=>session.ast().worksheets.get(sheet.id).cells.find(cell=>cell.reference===ref);
  for (const ref of ['C6','D6','C7','D7','C8','D8','C9','D9','G5','H5','G6','H6','G7','H7']) {
    assert.equal(get(saved,report,ref).formula.text,get(expected,report,ref).formula.text,ref);
    assert.equal(get(saved,report,ref).content.value,get(expected,report,ref).content.value,ref);
  }
  assert.deepEqual(saved.readPart(north.partPath),book.readPart(north.partPath));
  assert.deepEqual(saved.readPart(wharf.partPath),book.readPart(wharf.partPath));
  assert.equal(get(saved,report,'E6').content.value.text,'Outside report output');
  saved.apply({kind:'sheet.setCell',sheet:wharf.id,cell:'G7',value:12});
  assert.equal(get(saved,report,'C6').content.value,21);
  writeResult('xlsx-34-native-consolidated.xlsx',bytes);
});
test('XLSX-E206 previews variable ordered cleanup rules, preserves formula cells and keeps the workbook read-only', async () => {
  const book=open('xlsx',34);
  const [board]=[...book.ast().worksheets.values()];
  const read=await reader('xlsx',34,true);
  const params={view:'cleanupPreview',sheetId:board.id,range:'F4:F10',hasHeader:true};
  const rules=[{kind:'trim'},{kind:'collapse-space'},{kind:'lower'},{kind:'replace',find:'--',replace:'-'},{kind:'convert-number'}];
  const response=await read({...params,rules});
  assert.equal(response.totalChanges,4);
  assert.deepEqual(response.changes.map(({cell,after,type})=>[cell,after,type]),[
    ['F5','ced-17','string'],['F7','ced-27','string'],['F8','back bay','string'],['F10',4.5,'number'],
  ]);
  const override=await read({...params,rules:[{kind:'convert-number',preserveLeadingZeros:false}]});
  assert.deepEqual(override.changes.map(({cell,after})=>[cell,after]),[['F6',7],['F10',4.5]]);
  const original=book.readPart(board.partPath);
  book.readWorkbookView({...params,rules});
  assert.deepEqual(book.readPart(board.partPath),original);
  assert.equal(book.state().revision,0);
  assert.equal(book.state().dirty,false);
});
// XLSX-ANALYSIS-TOOLS-NATIVE-END

test('XLSX-P155 identifies validation range and native list source', () => {
  const rule = sheet(4).dataValidations[0];
  assert.deepEqual(rule.ranges, ['D4:D21']);
  assert.equal(rule.type, 'list');
  assert.equal(rule.formula1, '"Pending,Reviewed,Follow-up"');
});
test('XLSX search finds formulas only in formula scope and far cells without loading their grid', async () => {
  const formula = await reader('xlsx', 5);
  assert.deepEqual((await formula({ view: 'search', queryMode: 'formula', query: 'SUM(Inputs!B4:B6)' })).matches.map(hit => hit.ref), ['C4']);
  assert.deepEqual((await formula({ view: 'search', queryMode: 'value', query: 'SUM(Inputs!B4:B6)' })).matches, []);
  const review = await reader('xlsx', 4);
  assert.ok((await review({ view: 'search', queryMode: 'annotation', query: 'confirmed against field inventory' })).matches
    .some(hit => hit.ref === 'F4'));
  const sparse = await reader('xlsx', 2);
  assert.deepEqual((await sparse({ view: 'search', query: distantCell })).matches.map(hit => hit.ref), ['XFD1048576']);
});
test('XLSX-V015 reads the final legal grid coordinate and rejects the next row and column', async () => {
  const read = await reader('xlsx', 2);
  const { workbook } = await read({ view: 'workbench' });
  const { id } = workbook.sheets.find(sheet => sheet.name === 'Distant cells');
  const request = { view: 'grid', sheet: id, rowStart: 1048576, rowCount: 1, columnStart: 16384, columnCount: 1 };
  const { rows } = await read(request);
  assert.equal(rows[0].index, 1048576);
  assert.deepEqual(rows[0].cells.map(cell => [cell.ref, cell.column, cell.value]), [['XFD1048576', 16384, distantCell]]);
  for (const coordinate of [{ rowStart: 1048577 }, { columnStart: 16385 }]) {
    await assert.rejects(read({ ...request, ...coordinate }), /无效的工作表窗口参数/u);
  }
});
test('XLSX native chart series is projected from the current data region after an edit', () => {
  const chart = session => session.readWorkbookView({ view: 'workbench' }).workbook.sheets[0].drawings[0].chart.plots[0].series[0];
  assert.equal(Number(chart(open('xlsx', 7)).values[0]), 34);
  const bytes = nativeChange('xlsx', 7, { kind: 'sheet.setCell', sheet: 'Trend', cell: 'B4', value: 137 },
    session => assert.equal(Number(chart(session).values[0]), 137));
  assert.match(packagePart(bytes, 'xl/worksheets/sheet1.xml'), /<(?:\w+:)?c\b[^>]*\br="B4"[^>]*><(?:\w+:)?v>137<\/(?:\w+:)?v>/u);
  writeResult('chart-source.xlsx', bytes);
});

test('PPTX-P066 reads the source 4:3 slide dimensions', () => {
  assert.deepEqual(slides(4).slideSize, { width: 9753600, height: 7315200 });
});
test('PPTX-E035 edits only the active slide’s notes and saves a native notesSlide part', () => {
  const source = readFileSync(fixture('pptx', 14));
  const revised = 'Verified at the north gate.';
  const bytes = nativeChange('pptx', 14, session => ({ kind: 'presentation.setNotesText',
    slideId: session.ast().presentation.slides[3].id, paragraphs: [{ runs: [{ text: revised }] }, { runs: [{ text: 'Release at 14:00.' }] }],
  }), session => {
    const { slides, sections } = session.ast().presentation;
    assert.equal(slides[3].notes.text, revised + '\nRelease at 14:00.');
    assert.match(slides[2].notes.text, /Speaker note 3 \/ Exception drill/u);
    assert.deepEqual(sections.map(section => section.slideIds.length), [3, 2]);
  });
  assert.equal(packagePart(bytes, 'ppt/slides/slide4.xml'), packagePart(source, 'ppt/slides/slide4.xml'));
  assert.match(packagePart(bytes, 'ppt/notesSlides/notesSlide4.xml'), /Verified at the north gate\./u);
});

const sectionSample = slides(15);
const sectionSlides = sectionSample.slides.map(slide => slide.id);
const sectionIds = sectionSample.sections.map(section => section.id);
const idsInDeck = session => session.ast().presentation.slides.map(slide => slide.id);
function checkSectionEdit(id, command, verify) {
  test(`PPTX-${id} preserves the native slide identities and remaining package parts after organization`, () => {
    const bytes = nativeChange('pptx', 15, command, verify);
    const source = packagePart(bytes, 'ppt/presentation.xml');
    assert.match(source, /id="paper-copy"/u, 'An unrelated presentation extension must survive');
  });
}
checkSectionEdit('E045', session => {
  const layout = session.ast().presentation.layouts.find(item => item.name === 'Title Only');
  return { kind: 'presentation.addSlide', position: 1, layoutPartPath: layout.partPath, name: 'Open record' };
}, session => {
  const deck = session.ast().presentation;
  assert.equal(deck.slides[1].name, 'Open record');
  assert.equal(deck.slides[1].layout.name, 'Title Only');
  assert.deepEqual(deck.slides[1].elements.map(element=>[element.placeholder?.type,element.text]),[['title','']]);
  assert.deepEqual(deck.sections[0].slideIds, [sectionSlides[0], deck.slides[1].id, sectionSlides[1]]);
});
checkSectionEdit('E047', { kind: 'presentation.moveSlide', slideId: sectionSlides[0], position: 2 }, session => {
  assert.deepEqual(idsInDeck(session), [sectionSlides[1], sectionSlides[2], sectionSlides[0], ...sectionSlides.slice(3)]);
  assert.deepEqual(session.ast().presentation.sections[1].slideIds, [sectionSlides[2], sectionSlides[0], sectionSlides[3]]);
});
checkSectionEdit('E048', { kind: 'presentation.deleteSlide', slideId: sectionSlides[3] }, session => {
  assert.deepEqual(idsInDeck(session), sectionSlides.filter(id => id !== sectionSlides[3]));
  assert.deepEqual(session.ast().presentation.sections[1].slideIds, [sectionSlides[2]]);
});
for (const [id, slideId, hidden] of [['E049', sectionSlides[1], true], ['E050', sectionSlides[3], false]]) {
  test(`PPTX-${id} saves slide visibility in the selected slide part only`, () => {
    const bytes = nativeChange('pptx', 15, { kind: 'presentation.setSlideHidden', slideId, hidden }, session => {
      const deck = session.ast().presentation;
      assert.equal(deck.slides.find(slide => slide.id === slideId).hidden, hidden);
      assert.deepEqual(deck.sections.map(section => section.slideIds), sectionSample.sections.map(section => section.slideIds));
    });
    const path = sectionSample.slides.find(slide => slide.id === slideId).partPath;
    assert.equal(/<p:sld[^>]*?\bshow="0"/u.test(packagePart(bytes, path)), hidden);
  });
}
checkSectionEdit('E051', { kind: 'presentation.addSection', startSlideId: sectionSlides[1], name: 'Preparation' }, session => {
  const deck = session.ast().presentation;
  assert.deepEqual(deck.sections.map(section => [section.name, section.slideIds]), [
    ['Intake', [sectionSlides[0]]], ['Preparation', [sectionSlides[1]]], ['Calibration', sectionSlides.slice(2, 4)], ['Review', sectionSlides.slice(4)],
  ]);
});
checkSectionEdit('E052', { kind: 'presentation.updateSection', sectionId: sectionIds[1], name: 'Channel checks' }, session => {
  assert.deepEqual(session.ast().presentation.sections.map(section => [section.id, section.name]),
    [[sectionIds[0], 'Intake'], [sectionIds[1], 'Channel checks'], [sectionIds[2], 'Review']]);
});
checkSectionEdit('E053', { kind: 'presentation.moveSection', sectionId: sectionIds[2], position: 0 }, session => {
  assert.deepEqual(idsInDeck(session), [...sectionSlides.slice(4), ...sectionSlides.slice(0, 4)]);
  assert.deepEqual(session.ast().presentation.sections.map(section => section.id), [sectionIds[2], ...sectionIds.slice(0, 2)]);
  assert.deepEqual(session.ast().presentation.customShows[0].slideIds, sectionSample.customShows[0].slideIds);
});
checkSectionEdit('E054', { kind: 'presentation.mergeSections', sectionId: sectionIds[1], targetSectionId: sectionIds[0] }, session => {
  const deck = session.ast().presentation;
  assert.deepEqual(deck.sections.map(section => [section.id, section.slideIds]), [[sectionIds[0], sectionSlides.slice(0, 4)], [sectionIds[2], sectionSlides.slice(4)]]);
  assert.deepEqual(idsInDeck(session), sectionSlides);
});
const crossFileSlides = (theme, slideNumbers = [1, 2], sourceIndex = 16) => ({
  kind: 'presentation.importSlides', position: 1, theme, slideNumbers, dataBase64: readFileSync(fixture('pptx', sourceIndex)).toString('base64'),
});
const sourceSwatch = slide => slide.elements.find(shape => shape.name === 'Theme swatch');
const sourceJump = slide => slide.elements.find(shape => shape.name === 'Internal link');
test('PPTX-E055 inserts selected native pages, speaker notes and editable shapes into the destination section', () => {
  const bytes = nativeChange('pptx', 15, crossFileSlides('source'), (session, _, reopened) => {
    const deck = session.ast().presentation;
    const added = deck.slides.slice(1, 3);
    assert.deepEqual(added.map(({ id, name, notes }) => [id, name, notes.text]), [
      ['262', 'Source control desk', 'Verify the illustrated intake procedure before departure.'],
      ['263', 'Handoff record', 'Retain this note with the imported second slide.'],
    ]);
    assert.deepEqual(deck.sections[0].slideIds, [sectionSlides[0], ...added.map(({ id }) => id), sectionSlides[1]]);
    assert.deepEqual(deck.slides.filter(slide => !added.includes(slide)).map(({ id }) => id), sectionSlides);
    assert.deepEqual(deck.customShows[0].slideIds, sectionSample.customShows[0].slideIds);
    assert.equal(sourceSwatch(added[0]).type, 'shape');
    assert.equal(added[0].meta.dirtyState, reopened ? 'clean' : 'created');
  });
  assert.match(packagePart(bytes, 'ppt/presentation.xml'), /id="paper-copy"/u);
  const withPicture = open('pptx', 15);
  withPicture.apply(crossFileSlides('source', [1], 6));
  const clean = engine.pptx('imported.pptx', withPicture.serialize());
  const image = clean.ast().presentation.slides[1].elements.find(shape => shape.imageResourceId || shape.resourceId);
  const sourceImage = open('pptx', 6).ast().presentation.slides[0].elements.find(shape => shape.imageResourceId || shape.resourceId);
  assert.ok(image && sourceImage, 'selected page retains a native image');
  assert.deepEqual(clean.readPart(image.imageResourceId ?? image.resourceId), open('pptx', 6).readPart(sourceImage.imageResourceId ?? sourceImage.resourceId));
});
test('PPTX-E056 preserves source master layout and published theme colors in the saved deck', () => {
  const bytes = nativeChange('pptx', 15, crossFileSlides('source'), session => {
    const deck = session.ast().presentation;
    assert.equal(deck.masters.length, sectionSample.masters.length + 1);
    assert.equal(deck.slides[1].layout.name, 'Blank');
    assert.notEqual(deck.slides[1].master.partPath, deck.slides[0].master.partPath);
    assert.equal(sourceSwatch(deck.slides[1]).fill.color, '#156082');
    assert.equal(sourceSwatch(deck.slides[1]).fill.scheme, 'accent1');
    assert.equal(deck.slides[0].theme.colors.accent1, '#4F81BD');
  });
  writeResult('pptx-import-source-theme.pptx', bytes);
});
test('PPTX-E057 rebinds inherited theme properties to the destination without copying a second master', () => {
  const bytes = nativeChange('pptx', 15, crossFileSlides('destination'), session => {
    const deck = session.ast().presentation;
    assert.equal(deck.masters.length, sectionSample.masters.length);
    assert.equal(deck.slides[1].layout.name, 'Blank');
    assert.equal(deck.slides[1].master.partPath, deck.slides[0].master.partPath);
    assert.equal(sourceSwatch(deck.slides[1]).fill.color, '#4F81BD');
    assert.equal(sourceSwatch(deck.slides[1]).fill.scheme, 'accent1');
    assert.equal(sourceJump(deck.slides[1]).fill.color, '#183C30');
  });
  writeResult('pptx-import-destination-theme.pptx', bytes);
});
test('PPTX-E058 rebinds slide actions and keeps omitted targets unresolved without a live relationship', () => {
  for (const theme of ['source', 'destination']) {
    nativeChange('pptx', 15, crossFileSlides(theme), session => {
      const [first, second] = session.ast().presentation.slides.slice(1, 3);
      assert.equal(sourceJump(first).clickAction.target, second.partPath);
      assert.equal(sourceJump(second).clickAction.target, first.partPath);
      const hover=sourceJump(first).hoverAction;
      assert.equal(hover.kind,'unresolved');
      assert.equal(hover.rawAction,'ppaction://hlinksldjump');
      assert.equal(hover.requiresRebind,true);
      assert.equal(hover.target,undefined);
      assert.equal(hover.relationshipId,undefined);
      const file = open('pptx', 16).ast().presentation.slides;
      assert.notEqual(sourceJump(file[0]).clickAction.target, second.partPath);
      assert.equal(sourceJump(file[0]).hoverAction.target, file[2].partPath);
    });
  }
});
const designMaster = (session, name = 'Calibration master') => session.ast().presentation.masters.find(part => part.name === name);
const designLayout = (session, name = 'Calibration worksheet') => session.ast().presentation.layouts.find(part => part.name === name);
const designPlaceholder = session => designLayout(session).elements.find(shape => shape.placeholder?.index === 1);
const withMaster = (kind, fields = {}, name) => session => ({ kind: 'presentation.' + kind, masterPartPath: designMaster(session, name).partPath, ...fields });
const withLayout = (kind, fields = {}, name) => session => ({ kind: 'presentation.' + kind, layoutPartPath: designLayout(session, name).partPath, ...fields });
test('PPTX-E060 adds a new native master, its independent theme, and default blank layout', () => {
  nativeChange('pptx', 17, withMaster('addSlideMaster', { name: 'Instrument checkout' }), session => {
    const master = designMaster(session, 'Instrument checkout');
    assert.ok(master);
    assert.equal(session.ast().presentation.masters.length, 3);
    assert.notEqual(master.theme.partPath, designMaster(session).theme.partPath);
    const layout = session.ast().presentation.layouts.find(part => part.partPath === master.layoutPartPaths[0]);
    assert.deepEqual([layout.type, layout.name, layout.master.partPath], ['blank', 'Blank', master.partPath]);
  });
  const parts = unzipSync(readFileSync(fixture('pptx', 17)));
  const main = 'ppt/presentation.xml';
  parts[main] = Buffer.from(Buffer.from(parts[main]).toString()
    .replace(/<p:sldMasterIdLst(?:\s[^>]*)?>[\s\S]*?<\/p:sldMasterIdLst>/u, ''));
  const removeRelations = (part, kind) => {
    const xml = Buffer.from(parts[part]).toString();
    parts[part] = Buffer.from(xml.replace(/<(?:[\w-]+:)?Relationship\b[^>]*\/>/gu, node => node.includes('/' + kind + '"') ? '' : node));
  };
  removeRelations('ppt/_rels/presentation.xml.rels', 'slideMaster');
  for (const part of Object.keys(parts).filter(name => /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/u.test(name))) {
    removeRelations(part, 'slideLayout');
  }
  const masterless = engine.pptx('masterless.pptx', zipSync(parts));
  assert.deepEqual(masterless.ast().presentation.masters, []);
  const initial = masterless.apply({ kind: 'presentation.addSlideMaster', name: 'First master' });
  assert.equal(initial.changed, true);
  const { masters, layouts } = engine.pptx('first-master.pptx', masterless.serialize()).ast().presentation;
  assert.deepEqual([masters[0].name, masters[0].theme.fonts.majorLatin], ['First master', 'Arial']);
  assert.equal(layouts.find(part => part.partPath === masters[0].layoutPartPaths[0]).master.name, 'First master');
});
test('PPTX-E061 copies the source master with all owned layout parts and independent theme', () => {
  nativeChange('pptx', 17, withMaster('duplicateSlideMaster', { name: 'Dispatch template copy' }, 'Dispatch master'), session => {
    const source = designMaster(session, 'Dispatch master');
    const copy = designMaster(session, 'Dispatch template copy');
    assert.notEqual(copy.theme.partPath, source.theme.partPath);
    assert.deepEqual(copy.theme.colors, source.theme.colors);
    assert.equal(copy.layoutPartPaths.length, source.layoutPartPaths.length);
    assert.ok(copy.layoutPartPaths.every(part => !source.layoutPartPaths.includes(part)));
    const deck = session.ast().presentation;
    const names = master => master.layoutPartPaths.map(path => deck.layouts.find(part => part.partPath === path).name);
    assert.deepEqual(names(copy), names(source));
    assert.ok(deck.layouts.filter(layout => copy.layoutPartPaths.includes(layout.partPath)).every(part => part.master.partPath === copy.partPath));
    assert.ok(deck.slides.every(slide => slide.master.partPath === source.partPath));
  });
});
test('PPTX-E062 renames the authored master while retaining its native identity on dependent pages', () => {
  nativeChange('pptx', 17, withMaster('renameSlideMaster', { name: 'Regional dispatch' }, 'Dispatch master'), session => {
    const renamed = designMaster(session, 'Regional dispatch');
    assert.ok(renamed);
    assert.ok(session.ast().presentation.slides.every(slide => slide.master.name === renamed.name && slide.master.partPath === renamed.partPath));
  });
});
test('PPTX-E063 removes an unused master and safeguards an authored master in use', () => {
  const sample = open('pptx', 17);
  assert.throws(() => sample.apply(withMaster('deleteSlideMaster', {}, 'Dispatch master')(sample)), /in use/u);
  assert.equal(sample.state().dirty, false);
  const removed = designMaster(sample);
  const bytes = nativeChange('pptx', 17, withMaster('deleteSlideMaster'), session => {
    assert.deepEqual(session.ast().presentation.masters.map(part => part.name), ['Dispatch master']);
  });
  const files = unzipSync(bytes);
  assert.equal(files[removed.partPath], undefined);
  assert.equal(files[removed.theme.partPath], undefined);
  assert.ok(removed.layoutPartPaths.every(part => !files[part]));
});
test('PPTX-E064 writes the explicit preserve flag for the unused selected master', () => {
  const bytes = nativeChange('pptx', 17, withMaster('setSlideMasterPreserve', { preserve: true }), session => {
    const master = designMaster(session);
    assert.equal(master.preserve, true);
    assert.equal(session.ast().presentation.slides.some(slide => slide.master.partPath === master.partPath), false);
    assert.equal(master.layoutPartPaths.length, 2);
  });
  assert.match(packagePart(bytes, designMaster(open('pptx', 17)).partPath), /<p:sldMaster\b[^>]*\bpreserve="1"/u);
  writeResult('pptx-preserved-unused-master.pptx', bytes);
});
test('PPTX-E065 adds an owned slide layout visible in the master order', () => {
  nativeChange('pptx', 17, withMaster('addSlideLayout', { name: 'Hazard map' }), session => {
    const master = designMaster(session);
    const layout = designLayout(session, 'Hazard map');
    assert.equal(master.layoutPartPaths.at(-1), layout.partPath);
    assert.equal(layout.master.partPath, master.partPath);
    assert.deepEqual([layout.type, layout.elements.length], ['cust', 0]);
  });
});
test('PPTX-E066 reads and writes the authored layout declaration order independently of relationships', () => {
  nativeChange('pptx', 17, withLayout('moveSlideLayout', { position: 0 }), (session, original, reopened) => {
    const master = designMaster(session);
    const target = designLayout(session);
    assert.equal(master.layoutPartPaths[0], target.partPath);
    if (!reopened) {
      const relationPart = master.partPath.replace(/\/([^/]+)$/u, '/_rels/$1.rels');
      assert.equal(packagePart(session.serialize(), relationPart), packagePart(original, relationPart));
    }
  });
});
test('PPTX-E067 renames a layout while preserving its original placeholder and association', () => {
  nativeChange('pptx', 17, withLayout('renameSlideLayout', { name: 'Checklist diagram' }), session => {
    const renamed = designLayout(session, 'Checklist diagram');
    assert.equal(renamed.master.partPath, designMaster(session).partPath);
    assert.equal(renamed.elements[0].placeholder.type, 'body');
  });
});
test('PPTX-E068 removes an unused layout part and protects a layout bound to a real slide', () => {
  const original = open('pptx', 17);
  const usedLayout = original.ast().presentation.slides[0].layout.partPath;
  assert.throws(() => original.apply({ kind: 'presentation.deleteSlideLayout', layoutPartPath: usedLayout }), /in use/u);
  assert.equal(original.state().dirty, false);
  const removed = designLayout(original).partPath;
  const bytes = nativeChange('pptx', 17, withLayout('deleteSlideLayout'), session => {
    assert.equal(designMaster(session).layoutPartPaths.length, 1);
    assert.equal(designLayout(session), undefined);
    assert.ok(session.ast().presentation.layouts.some(part => part.partPath === usedLayout));
  });
  assert.equal(unzipSync(bytes)[removed], undefined);
});
const layoutBounds = { x: 1651000, y: 2159000, width: 4699000, height: 1905000 };
test('PPTX-E069 adds a second uniquely indexed native placeholder to the chosen layout', () => {
  const bytes = nativeChange('pptx', 17, withLayout('addLayoutPlaceholder', { type: 'chart', bounds: layoutBounds }), session => {
    const elements = designLayout(session).elements;
    assert.deepEqual(elements.map(({ placeholder }) => [placeholder.index, placeholder.type]), [[1, 'body'], [2, 'chart']]);
    assert.deepEqual(elements[1].bounds, layoutBounds);
  });
  assert.match(packagePart(bytes, designLayout(open('pptx', 17)).partPath), /<p:ph\b[^>]*type="chart"[^>]*idx="2"/u);
});
test('PPTX-E070 changes placeholder type without replacing its stable identity or geometry', () => {
  const before = designPlaceholder(open('pptx', 17));
  nativeChange('pptx', 17, session => withLayout('setLayoutPlaceholder',
    { shapeId: before.id, type: 'pic' })(session), session => {
    const after = designPlaceholder(session);
    assert.deepEqual([after.id, after.placeholder.type, after.bounds], [before.id, 'pic', before.bounds]);
  });
});
test('PPTX-E071 round-trips native placeholder movement and sizing', () => {
  const before = designPlaceholder(open('pptx', 17));
  const bytes = nativeChange('pptx', 17, withLayout('setLayoutPlaceholder', { shapeId: before.id, bounds: layoutBounds }), session => {
    const after = designPlaceholder(session);
    assert.deepEqual([after.id, after.placeholder.type, after.bounds], [before.id, 'body', layoutBounds]);
  });
  assert.match(packagePart(bytes, designLayout(open('pptx', 17)).partPath), /<a:off x="1651000" y="2159000"\/>/u);
  writeResult('pptx-layout-position.pptx', bytes);
});
test('PPTX-E072 updates the native major/minor font scheme and resolves theme-driven text after reopen', () => {
  const sample = open('pptx', 17);
  const dispatch = designMaster(sample, 'Dispatch master');
  const otherTheme = designMaster(sample).theme;
  const fonts = {
    majorLatin: 'Georgia', minorLatin: 'Arial', majorEastAsian: 'Songti SC', minorEastAsian: 'PingFang SC',
    majorComplexScript: 'Arial', minorComplexScript: 'Tahoma',
  };
  const command = withMaster('setSlideMasterFonts', { name: 'Shift typography', fonts }, 'Dispatch master');
  const check = session => {
    const updated = designMaster(session, 'Dispatch master').theme;
    assert.equal(updated.fontSchemeName, 'Shift typography');
    assert.deepEqual(updated.fonts, fonts);
    const first = session.ast().presentation.slides[0].elements[0].textBody.paragraphs[0].runs[0];
    assert.deepEqual([first.fontFamily, first.resolvedFontFamily], ['+mj-lt', 'Georgia']);
  };
  const bytes = nativeChange('pptx', 17, command, session => {
    check(session);
    assert.deepEqual(designMaster(session).theme, otherTheme);
  });
  assert.equal(packagePart(bytes, 'ppt/slides/slide1.xml'), packagePart(readFileSync(fixture('pptx', 17)), 'ppt/slides/slide1.xml'));
  const shared = unzipSync(readFileSync(fixture('pptx', 17)));
  const other = designMaster(sample).partPath.replace(/\/([^/]+)$/u, '/_rels/$1.rels');
  const rels = Buffer.from(shared[other]).toString();
  const sameTheme = rels.replace('../theme/' + otherTheme.partPath.split('/').at(-1), '../theme/' + dispatch.theme.partPath.split('/').at(-1));
  assert.ok(sameTheme !== rels, 'the second master now points to the exact same theme part');
  shared[other] = Buffer.from(sameTheme);
  const clone = engine.pptx('shared-themes.pptx', zipSync(shared));
  assert.equal(designMaster(clone).theme.partPath, dispatch.theme.partPath);
  clone.apply(command(clone));
  assert.deepEqual(designMaster(clone).theme, dispatch.theme);
  assert.notEqual(designMaster(clone, 'Dispatch master').theme.partPath, dispatch.theme.partPath);
  check(engine.pptx('copied-theme.pptx', clone.serialize()));
  writeResult('pptx-master-font-scheme.pptx', bytes);
});
test('PPTX-E073 switches native layouts and preserves preceding unsaved text editing', () => {
  nativeChange('pptx', 17, session => {
    const slide = session.ast().presentation.slides[0];
    return { kind: 'document.batch', commands: [
      { kind: 'presentation.setShapeText', slideId: slide.id, shapeId: slide.elements[0].id, paragraphs: [{ runs: [{ text: 'Checked at intake' }] }] },
      { kind: 'presentation.setSlideLayout', slideId: slide.id, layoutPartPath: designLayout(session).partPath },
    ] };
  }, session => {
    const slide = session.ast().presentation.slides[0];
    assert.equal(slide.layout.partPath, designLayout(session).partPath);
    assert.equal(slide.master.partPath, designMaster(session).partPath);
    assert.equal(slide.elements[0].text, 'Checked at intake');
    assert.equal(session.ast().presentation.slides[1].layout.name, 'Title Only');
  });
});
const canvasSample = 18;
const canvasFirst = session => session.ast().presentation.slides[0];
const canvasObject = (page, name = 'Intake gate') => page.elements.find(shape => shape.name === name);
const canvasStations = ['Intake gate', 'Process check', 'Release bay'];
const canvasTarget = (kind, input = {}, name) => session => {
  const page = canvasFirst(session);
  const shape = canvasObject(page, name);
  return { kind: 'presentation.' + kind, slideId: page.id, shapeId: shape.id,
    ...(typeof input === 'function' ? input(shape, page, session) : input) };
};
const canvasTransform = (updates, transform = {}) => canvasTarget('setShapeTransform',
  ({ bounds }) => ({ bounds: { ...bounds, ...updates }, ...transform }));
const canvasAssertBounds = expected => session => {
  const actual = canvasObject(canvasFirst(session)).bounds;
  for (const [key, value] of Object.entries(expected)) assert.equal(actual[key], value, key);
};

test('PPTX-E092 edits the existing shape text body and preserves its native name', () => {
  nativeChange('pptx', canvasSample, canvasTarget('setShapeText', shape => ({
    paragraphs: shape.textBody.paragraphs.map(paragraph => ({ ...paragraph,
      runs: paragraph.runs.map(run => ({ ...run, text: 'Intake north' })) })),
  })), session => {
    const shape = canvasObject(canvasFirst(session));
    assert.equal(shape.text, 'Intake north');
    assert.equal(shape.textBody.paragraphs[0].runs[0].bold, true);
  });
});
test('PPTX-E093 nudges an existing drawing one point in the native transform', () => {
  const page = slides(canvasSample).slides[0];
  const object = canvasObject(page);
  nativeChange('pptx', canvasSample, { kind: 'presentation.nudgeShapes', slideId: page.id,
    shapeIds: [object.id], dx: 12700, dy: 0 },
  canvasAssertBounds({ ...object.bounds, x: object.bounds.x + 12700 }));
});
test('PPTX-E094 stores the precise position independently of dimensions', () => {
  const placement = { x: 12700 * 92.5, y: 12700 * 139.25 };
  nativeChange('pptx', canvasSample, canvasTransform(placement), canvasAssertBounds(placement));
});
test('PPTX-E095 stores precise independent width and height in EMUs', () => {
  const dimensions = { width: Math.round(12700 * 162.25), height: Math.round(12700 * 68.125) };
  nativeChange('pptx', canvasSample, canvasTransform(dimensions), canvasAssertBounds(dimensions));
});
test('PPTX-E096 applies the resized extents about the retained left-top corner', () => {
  const bounds = canvasObject(slides(canvasSample).slides[0]).bounds;
  const expected = { ...bounds, width: bounds.width + 40920, height: bounds.height + 10230 };
  nativeChange('pptx', canvasSample, canvasTransform(expected), canvasAssertBounds(expected));
});
test('PPTX-E097 persists aspect locking and accepts the proportional resize rounded to EMUs', () => {
  const locked = nativeChange('pptx', canvasSample, canvasTarget('setShapeLocks', { locks: { noChangeAspect: true } }),
    session => assert.equal(canvasObject(canvasFirst(session)).locks.noChangeAspect, true));
  const session = engine.pptx('aspect.pptx', locked);
  const bounds = canvasObject(canvasFirst(session)).bounds;
  assert.throws(() => session.apply(canvasTransform({ width: bounds.width + 3000 })(session)), /aspect/u);
  const width = bounds.width + 32111;
  const height = Math.round(bounds.height * width / bounds.width);
  session.apply(canvasTransform({ width, height })(session));
  const reopened = engine.pptx('aspect.pptx', session.serialize());
  canvasAssertBounds({ width, height })(reopened);
});
for (const [id, prop, value] of [['E098', 'rotation', 18.375], ['E099', 'flipHorizontal', true], ['E100', 'flipVertical', true]]) {
  test('PPTX-' + id + ' applies ' + prop + ' through the original DrawingML transform', () => {
    nativeChange('pptx', canvasSample, canvasTransform({}, { [prop]: value }), session => {
      assert.equal(canvasObject(canvasFirst(session))[prop], value);
    });
  });
}
test('PPTX-E101 renames the drawing without replacing its source identity', () => {
  const original = canvasObject(slides(canvasSample).slides[0]);
  nativeChange('pptx', canvasSample, canvasTarget('setShapeName', { name: 'North intake marker' }), session => {
    const shape = canvasObject(canvasFirst(session), 'North intake marker');
    assert.deepEqual([shape.id, shape.text], [original.id, original.text]);
  });
});
test('PPTX-E102 locks the object’s geometry position and rejects an attempted move', () => {
  const locked = nativeChange('pptx', canvasSample, canvasTarget('setShapeLocks', { locks: { noMove: true } }),
    session => assert.equal(canvasObject(canvasFirst(session)).locks.noMove, true));
  const session = engine.pptx('locked.pptx', locked);
  assert.throws(() => session.apply(canvasTransform({ x: 0 })(session)), /locked.*noMove/u);
  assert.equal(session.state().dirty, false);
});
test('PPTX-E103 toggles the native hidden property and retains the object', () => {
  const hidden = nativeChange('pptx', canvasSample, canvasTarget('setShapeHidden', { hidden: true }), session => {
    assert.equal(canvasObject(canvasFirst(session)).hidden, true);
    assert.equal(canvasObject(canvasFirst(session)).text, 'Intake gate');
  });
  const session = engine.pptx('hidden.pptx', hidden);
  session.apply(canvasTarget('setShapeHidden', { hidden: false })(session));
  assert.equal(canvasObject(canvasFirst(session)).hidden, false);
});
for (const [id, order] of [
  ['E104', (index, count) => index + 1], ['E105', (index, count) => index - 1],
  ['E106', (index, count) => count - 1], ['E107', () => 0],
]) {
  test('PPTX-' + id + ' moves the shape to its exact original drawing-tree order position', () => {
    const page = slides(canvasSample).slides[0];
    const ids = page.elements.map(({ id }) => id);
    const original = ids.indexOf(canvasObject(page).id);
    const position = order(original, ids.length);
    ids.splice(position, 0, ...ids.splice(original, 1));
    nativeChange('pptx', canvasSample, canvasTarget('reorderShape', { position }), session => {
      assert.deepEqual(canvasFirst(session).elements.map(shape => shape.id), ids);
    });
  });
}
test('PPTX-E108 groups original child identities in a native group and preserves their visual transform', () => {
  const page = slides(canvasSample).slides[0];
  const originals = canvasStations.slice(0, 2).map(name => canvasObject(page, name));
  const shapeIds = originals.map(({ id }) => id);
  nativeChange('pptx', canvasSample, { kind: 'presentation.groupShapes', slideId: page.id, shapeIds }, (session, bytes, reopened) => {
    const target = canvasFirst(session);
    const group = target.elements.find(shape => shape.type === 'group');
    assert.deepEqual(group.children.map(({ id, bounds }) => [id, bounds]), originals.map(({ id, bounds }) => [id, bounds]));
    assert.deepEqual(group.bounds, group.childBounds);
    assert.ok(shapeIds.every(id => !target.elements.some(shape => shape.id === id)));
    if (reopened) assert.match(packagePart(bytes, page.partPath), /<p:grpSp\b/u);
  });
});
test('PPTX-E109 ungrouping a moved, rotated and mirrored group retains its child centers and orientation', () => {
  const page = slides(canvasSample).slides[1], group = canvasObject(page, 'Interlock assembly');
  assert.equal(group.flipHorizontal, true);
  assert.equal(group.rotation, 20);
  const { bounds, childBounds } = group;
  const radians = group.rotation * Math.PI / 180;
  const expected = group.children.map(child => {
    const x = -(child.bounds.x + child.bounds.width / 2 - childBounds.x - childBounds.width / 2) * bounds.width / childBounds.width;
    const y = (child.bounds.y + child.bounds.height / 2 - childBounds.y - childBounds.height / 2) * bounds.height / childBounds.height;
    return { id: child.id, x: bounds.x + bounds.width / 2 + Math.cos(radians) * x - Math.sin(radians) * y,
      y: bounds.y + bounds.height / 2 + Math.sin(radians) * x + Math.cos(radians) * y };
  });
  nativeChange('pptx', canvasSample, { kind: 'presentation.ungroupShape', slideId: page.id, shapeId: group.id },
    (session, bytes, reopened) => {
      const target = session.ast().presentation.slides[1];
      assert.ok(target.elements.every(shape => shape.id !== group.id));
      for (const center of expected) {
        const shape = target.elements.find(({ id }) => id === center.id);
        assert.ok(Math.abs(shape.bounds.x + shape.bounds.width / 2 - center.x) <= 1);
        assert.ok(Math.abs(shape.bounds.y + shape.bounds.height / 2 - center.y) <= 1);
        assert.equal(shape.rotation, 20);
        assert.equal(shape.flipHorizontal, true);
      }
      if (reopened) writeResult('pptx-18-ungrouped.pptx', bytes);
    });
});
const arrangeCanvas = (kind, extra, names = canvasStations) => session => {
  const slide = canvasFirst(session);
  return { kind: 'presentation.' + kind, slideId: slide.id, shapeIds: names.map(name => canvasObject(slide, name).id), ...extra };
};
for (const [id, alignment] of [['E110', 'left'], ['E111', 'center']]) {
  test('PPTX-' + id + ' aligns ' + alignment + ' against the original selected-object bounds', () => {
    nativeChange('pptx', canvasSample, arrangeCanvas('alignShapes', { alignment }), session => {
      const starts = canvasStations.map(name => canvasObject(canvasFirst(session), name).bounds);
      const positions = starts.map(rect => rect.x + (alignment === 'center' ? rect.width / 2 : 0));
      assert.ok(Math.max(...positions) - Math.min(...positions) <= 1);
    });
  });
}
test('PPTX-E112 centers a single shape on both axes of the native slide size', () => {
  const original = slides(canvasSample);
  nativeChange('pptx', canvasSample, session => ({ kind: 'document.batch', commands: ['center', 'middle'].map(alignment =>
    arrangeCanvas('alignShapes', { alignment, relativeTo: 'slide' }, [canvasStations[0]])(session)) }), session => {
    const { x, y, width, height } = canvasObject(canvasFirst(session)).bounds;
    assert.ok(Math.abs(x + width / 2 - original.slideSize.width / 2) <= 1);
    assert.ok(Math.abs(y + height / 2 - original.slideSize.height / 2) <= 1);
  });
});
for (const [id, direction, axis, extent] of [['E113', 'horizontal', 'x', 'width'], ['E114', 'vertical', 'y', 'height']]) {
  test('PPTX-' + id + ' distributes unequal objects at equal ' + direction + ' intervals', () => {
    nativeChange('pptx', canvasSample, arrangeCanvas('distributeShapes', { direction }), session => {
      const [first, middle, last] = canvasStations.map(name => canvasObject(canvasFirst(session), name).bounds);
      assert.ok(Math.abs((middle[axis] - first[axis] - first[extent]) - (last[axis] - middle[axis] - middle[extent])) <= 1);
    });
  });
}

const clipboardNames = ['Transfer trigger', 'Transfer destination', 'Transfer path', 'Transfer diagram'];
const clipboardItems = slide => clipboardNames.map(name => slide.elements.find(item => item.name === name));
const clipboardCapture = (session, names = clipboardNames) => {
  const slide = session.ast().presentation.slides[0];
  const revision = session.state().revision;
  const clip = session.preview({ view: 'shape-clipboard', slideId: slide.id,
    shapeIds: names.map(name => slide.elements.find(item => item.name === name).id) });
  assert.equal(session.state().revision, revision, 'Copy is a read-only operation');
  assert.equal(clip.count, names.length);
  return clip.dataBase64;
};
const clipboardPaste = (dataBase64, sameDocument = false) => session => ({
  kind: 'presentation.pasteShapes', slideId: session.ast().presentation.slides[1].id, dataBase64, sameDocument,
});

test('PPTX-E119 copies selected native objects between pages while leaving the source page intact', () => {
  const original = slides(19);
  const expected = clipboardItems(original.slides[0]);
  const bytes = nativeChange('pptx', 19, session => clipboardPaste(clipboardCapture(session), true)(session), session => {
    const current = session.ast().presentation;
    assert.deepEqual(current.slides[0].elements.map(shape => shape.id), original.slides[0].elements.map(shape => shape.id));
    assert.deepEqual(current.slides[0].animations, original.slides[0].animations);
    const copied = clipboardItems(current.slides[1]);
    assert.deepEqual(copied.map(({ name, type, bounds }) => [name, type, bounds]), expected.map(({ name, type, bounds }) => [name, type, bounds]));
    assert.equal(new Set(current.slides[1].elements.map(({ id }) => id)).size, current.slides[1].elements.length);
    assert.equal(current.slides[1].elements.some(shape => shape.name === 'Unselected tracking label'), false);
  });
  writeResult('pptx-19-copied-to-next-slide.pptx', bytes);
});
test('PPTX-E120 copies an embedded drawing resource and its external link to a different presentation', () => {
  const source = open('pptx', 19);
  const clip = clipboardCapture(source);
  const original = clipboardItems(source.ast().presentation.slides[0]).at(-1);
  const expected = source.readPart(original.resourceId);
  const bytes = nativeChange('pptx', 18, clipboardPaste(clip), session => {
    const picture = clipboardItems(session.ast().presentation.slides[1]).at(-1);
    assert.equal(picture.type, 'image');
    assert.notEqual(picture.resourceId, original.resourceId);
    assert.deepEqual(session.readPart(picture.resourceId), expected);
    assert.deepEqual([picture.clickAction.kind, picture.clickAction.target, picture.clickAction.tooltip],
      ['external', 'https://example.org/dispatch', 'Read the dispatcher guide']);
  });
  writeResult('pptx-19-pasted-into-other-deck.pptx', bytes);
});
test('PPTX-E120 retains the transitive native chart and embedded workbook relationship when pasting', () => {
  const source = open('pptx', 7);
  const slide = source.ast().presentation.slides.find(slide => slide.elements.some(shape => shape.type === 'chart'));
  const original = slide.elements.find(shape => shape.type === 'chart');
  const clip = source.preview({ view: 'shape-clipboard', slideId: slide.id, shapeIds: [original.id] });
  nativeChange('pptx', 18, clipboardPaste(clip.dataBase64), session => {
    const chart = session.ast().presentation.slides[1].elements.at(-1);
    assert.equal(chart.type, 'chart');
    assert.equal(chart.editableData, true);
    assert.notEqual(chart.partPath, original.partPath);
    assert.notEqual(chart.sourceWorkbook.partPath, original.sourceWorkbook.partPath);
    assert.deepEqual(chart.series, original.series);
    assert.deepEqual(session.readPart(chart.sourceWorkbook.partPath), source.readPart(original.sourceWorkbook.partPath));
  });
});
test('PPTX-E123 remaps both native connector sites to the copied shapes in both documents', () => {
  const clip = clipboardCapture(open('pptx', 19));
  for (const sample of [18, 19]) nativeChange('pptx', sample, clipboardPaste(clip, sample === 19), session => {
    const [parent, child, connector] = clipboardItems(session.ast().presentation.slides[1]);
    assert.deepEqual(connector.startConnection, { shapeId: parent.id, index: 1 });
    assert.deepEqual(connector.endConnection, { shapeId: child.id, index: 3 });
    assert.notEqual(parent.id, '4');
    assert.notEqual(child.id, '5');
  });
  const connectorOnly = clipboardCapture(open('pptx', 19), ['Transfer path']);
  nativeChange('pptx', 18, clipboardPaste(connectorOnly), session => {
    const connector = session.ast().presentation.slides[1].elements.at(-1);
    assert.deepEqual([connector.type, connector.startConnection, connector.endConnection], ['connector', undefined, undefined]);
  });
});
test('PPTX-E124 remaps the click condition and target and preserves animation timing across save and reopen', () => {
  const source = open('pptx', 19);
  const clip = clipboardCapture(source);
  const paste = clipboardPaste(clip);
  nativeChange('pptx', 18, session => {
    const slide = session.ast().presentation.slides[1];
    return { kind: 'document.batch', commands: [
      { kind: 'presentation.addAnimation', slideId: slide.id, shapeId: slide.elements[0].id, preset: 'appear', durationMs: 275 },
      paste(session),
    ] };
  }, session => {
    const slide = session.ast().presentation.slides[1];
    const [trigger, target] = clipboardItems(slide);
    const animation = slide.animations.find(animation => animation.preset === 'fade');
    assert.deepEqual([animation.trigger, animation.triggerShapeId, animation.targetShapeId, animation.durationMs, animation.delayMs],
      ['shapeClick', trigger.id, target.id, 725, 150]);
    const other = slide.animations.find(animation => animation.preset === 'appear');
    assert.equal(other.durationMs, 275);
    assert.notEqual(other.id, animation.id);
    assert.equal(slide.animations.length, 2);
  });
  const targetOnly = clipboardCapture(source, ['Transfer destination']);
  nativeChange('pptx', 18, clipboardPaste(targetOnly), session => {
    assert.equal(session.ast().presentation.slides[1].animations.length, 0,
      'Pasting without the referenced click source leaves no dangling or global animation trigger');
  });
});

const painterItems = session => {
  const [from, into] = session.ast().presentation.slides;
  return { from, into, source: from.elements.find(shape => shape.name === 'Release design'),
    target: into.elements.find(shape => shape.name === 'Receiving target') };
};
const brushCommand = kind => session => {
  const { from, into, source, target } = painterItems(session);
  const clip = session.preview({ view: 'shape-clipboard', slideId: from.id, shapeIds: [source.id], includeTiming: kind === 'Animation' });
  assert.equal(session.state().dirty, false);
  assert.equal(clip.hasTiming, kind === 'Animation');
  return { kind: 'presentation.paintShape' + kind, slideId: into.id, shapeId: target.id, dataBase64: clip.dataBase64 };
};
test('PPTX-E121 applies source fill, line and native shadow without changing receiving text or ellipse geometry', () => {
  const before = painterItems(open('pptx', 20));
  const bytes = nativeChange('pptx', 20, brushCommand('Format'), session => {
    const { source, target } = painterItems(session);
    assert.deepEqual(target.fill, source.fill);
    assert.deepEqual(target.line, source.line);
    assert.deepEqual(target.effects, source.effects);
    assert.equal(target.effects[0].type, 'outerShdw');
    for (const key of ['id', 'text', 'geometry', 'bounds', 'textBox']) assert.deepEqual(target[key], before.target[key], key);
    assert.deepEqual(painterItems(session).into.animations, before.into.animations);
  });
  writeResult('pptx-20-format-painted.pptx', bytes);
});
test('PPTX-E121 applies only group-compatible drawing effects while preserving the group and its children', () => {
  const authored = open('pptx', 20);
  const { from, source } = painterItems(authored);
  const clip = authored.preview({ view: 'shape-clipboard', slideId: from.id, shapeIds: [source.id], includeTiming: false });
  const original = slides(18).slides[1].elements.find(shape => shape.type === 'group');
  nativeChange('pptx', 18, session => ({
    kind: 'presentation.paintShapeFormat', slideId: session.ast().presentation.slides[1].id, shapeId: original.id,
    dataBase64: clip.dataBase64,
  }), (session, bytes, reopened) => {
    const slide = session.ast().presentation.slides[1];
    const group = slide.elements.find(shape => shape.id === original.id);
    assert.deepEqual(group.bounds, original.bounds);
    assert.deepEqual(group.children.map(({ id, bounds }) => [id, bounds]), original.children.map(({ id, bounds }) => [id, bounds]));
    assert.deepEqual([group.fill, group.effects], [source.fill, source.effects]);
    if (reopened) {
      const xml = packagePart(bytes, slide.partPath);
      const groupProperties = [...xml.matchAll(/<p:grpSpPr(?:\s[^>]*)?>[\s\S]*?<\/p:grpSpPr>/gu)].map(match => match[0])
        .find(value => value.includes('outerShdw'));
      assert.ok(groupProperties);
      assert.doesNotMatch(groupProperties, /<a:(?:ln|sp3d)\b/u);
    }
  });
});
test('PPTX-E122 replaces the target animation with the original native preset, delay and duration in timeline order', () => {
  const before = painterItems(open('pptx', 20));
  const bytes = nativeChange('pptx', 20, brushCommand('Animation'), session => {
    const { source, target, from, into } = painterItems(session);
    const [copied, preserved] = into.animations;
    assert.equal(into.animations.length, 2);
    assert.equal(copied.targetShapeId, target.id);
    const authored = from.animations.find(effect => effect.targetShapeId === source.id);
    for (const key of ['preset', 'presetClass', 'durationMs', 'delayMs', 'trigger']) assert.equal(copied[key], authored[key], key);
    assert.notEqual(copied.id, preserved.id);
    assert.deepEqual(preserved, before.into.animations[1]);
    assert.deepEqual(target.bounds, before.target.bounds);
    assert.deepEqual(target.effects, before.target.effects);
  });
  writeResult('pptx-20-animation-painted.pptx', bytes);
});
test('PPTX-E125 creates an editable native text box at the drawn position with independent runs', () => {
  const bounds = { x: 422400, y: 3800100, width: 3945000, height: 522000 };
  const bytes = nativeChange('pptx', 20, session => ({
    kind: 'presentation.addTextShape', slideId: painterItems(session).into.id, name: 'Editable placement note', bounds,
    paragraphs: [{ runs: [{ text: 'Confirm ' }, { text: 'seal', bold: true }] }, { runs: [{ text: 'before dispatch' }] }],
  }), (session, saved, reopened) => {
    const slide = painterItems(session).into;
    const box = slide.elements.find(shape => shape.name === 'Editable placement note');
    assert.deepEqual([box.textBox, box.bounds, box.text], [true, bounds, 'Confirm seal\nbefore dispatch']);
    assert.equal(box.textBody.paragraphs[0].runs[1].bold, true);
    if (reopened) assert.match(packagePart(saved, slide.partPath), /<p:cNvSpPr txBox="1"\/>/u);
  });
  writeResult('pptx-20-textbox-edited.pptx', bytes);
});
test('PPTX-E168 inserts an editable native oval preset without converting it to artwork', () => {
  const bounds = { x: 623000, y: 4846000, width: 1676000, height: 810000 };
  nativeChange('pptx', 20, session => ({
    kind: 'presentation.addShape', slideId: painterItems(session).into.id, name: 'Status oval', preset: 'ellipse', bounds,
  }), session => {
    const item = painterItems(session).into.elements.find(shape => shape.name === 'Status oval');
    assert.deepEqual([item.type, item.geometry.preset, item.bounds], ['shape', 'ellipse', bounds]);
  });
});
test('PPTX-E174 inserts a native straight connector and preserves its dragged endpoint direction', () => {
  const bounds = { x: 2145000, y: 3951000, width: 1350000, height: 530000 };
  nativeChange('pptx', 20, session => ({
    kind: 'presentation.addConnector', slideId: painterItems(session).into.id, name: 'Return connector',
    preset: 'straightConnector1', bounds, flipHorizontal: true, flipVertical: false,
  }), (session, bytes, reopened) => {
    const slide = painterItems(session).into;
    const item = slide.elements.find(shape => shape.name === 'Return connector');
    assert.deepEqual([item.type, item.bounds, item.flipHorizontal, item.flipVertical], ['connector', bounds, true, false]);
    if (reopened) assert.match(packagePart(bytes, slide.partPath), /<p:cxnSp\b/u);
  });
});

const textRangeSlide = session => session.ast().presentation.slides[0];
const textRangeShape = (session, name = 'Working note') => textRangeSlide(session).elements.find(shape => shape.name === name);
const selectedDraftWord = { start: 6, end: 8 };
const rangeCommand = (kind, payload, name) => session => ({
  kind: 'presentation.' + kind, slideId: textRangeSlide(session).id, shapeId: textRangeShape(session, name).id, ...payload,
});
const runStyles = [
  [135, 'fontFamily', 'Georgia'], [136, 'fontSize', 32], [137, 'bold', true], [138, 'italic', true],
  [139, 'underline', 'single'], [140, 'strike', 'sngStrike'], [141, 'baseline', 30], [142, 'baseline', -25],
  [143, 'spacing', 2.25], [144, 'highlight', '#FFE188'], [145, 'color', '#623D88'],
];
for (const [id, style, value] of runStyles) {
  test('PPTX-E' + id + ' writes precisely selected DrawingML ' + style + ' across two source runs', () => {
    const initial = open('pptx', 21);
    const original = textRangeShape(initial);
    const bytes = nativeChange('pptx', 21, rangeCommand('formatTextRange', { range: selectedDraftWord, style: { [style]: value } }), session => {
      const label = textRangeShape(session);
      const runs = label.textBody.paragraphs[0].runs;
      assert.deepEqual(runs.map(({ text }) => text), ['Keep ', 'S', 'A', 'F', 'E', ' exactly']);
      assert.equal(label.text, original.text);
      assert.deepEqual(label.bounds, original.bounds);
      assert.deepEqual(label.textBody.paragraphs[1], original.textBody.paragraphs[1]);
      assert.deepEqual(runs.slice(2, 4).map(run => [run[style], run.language]), [[value, 'en-GB'], [value, 'en-AU']]);
      assert.deepEqual([runs[1][style], runs[4][style]], [original.textBody.paragraphs[0].runs[1][style],
        original.textBody.paragraphs[0].runs[2][style]]);
      assert.equal(runs[0].color, '#304D42');
      assert.equal(runs.at(-1).italic, true);
    });
    if (id === 135) writeResult('pptx-21-format-range.pptx', bytes);
  });
}
test('PPTX-E131 range formatting preserves graphemes across run and line boundaries', () => {
  const session = open('pptx', 21);
  const note = textRangeShape(session);
  const offset = note.text.indexOf('𐐷');
  const format = range => rangeCommand('formatTextRange', { range, style: { italic: true } })(session);
  assert.throws(() => session.apply(format({ start: offset + 1, end: offset + 2 })), /displayed character/u);
  assert.equal(session.state().dirty, false);
  nativeChange('pptx', 21, format({ start: 15, end: offset + 2 }), edited => {
    const shape = textRangeShape(edited);
    assert.equal(shape.text, note.text);
    assert.equal(shape.textBody.paragraphs[1].runs.at(-1).text.endsWith('𐐷'), true);
    assert.equal(shape.textBody.paragraphs[1].runs.at(-1).italic, true);
  });
});
test('PPTX-E127 inserts a saved native Unicode symbol at the current text position', () => {
  const bytes = nativeChange('pptx', 21, rangeCommand('insertTextToken', {
    range: { start: 5, end: 5 }, token: { kind: 'symbol', text: 'Ω' },
  }), session => {
    const note = textRangeShape(session);
    assert.equal(note.text, 'Keep ΩSAFE exactly\n交接 Ω号 𐐷');
    const [prefix, symbol, next] = note.textBody.paragraphs[0].runs;
    assert.deepEqual([prefix.text, symbol.text, next.text, symbol.language], ['Keep ', 'Ω', 'SA', 'en-US']);
    assert.equal(symbol.fieldType, undefined);
  });
  writeResult('pptx-21-inserted-symbol.pptx', bytes);
});
test('PPTX-E128 inserts an editable DrawingML date field rather than flattening it to a text string', () => {
  const bytes = nativeChange('pptx', 21, rangeCommand('insertTextToken', {
    token: { kind: 'date', text: '12/2/2026' },
  }, 'Evidence stamp'), (session, zip, reopened) => {
    const stamp = textRangeShape(session, 'Evidence stamp');
    const [previous, field] = stamp.textBody.paragraphs[0].runs;
    assert.equal(previous.text.trim(), 'Audit stamp:');
    assert.equal(field.text, '12/2/2026');
    assert.equal(field.fieldType, 'datetime1');
    assert.match(field.fieldId, /^\{[0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/u);
    if (reopened) assert.match(packagePart(zip, textRangeSlide(session).partPath), /<a:fld\b[^>]*\btype="datetime1"/u);
  });
  writeResult('pptx-21-date-field-edited.pptx', bytes);
});

const paragraphFixture = 22;
const firstFlow = { start: 0, end: 4 };
const paragraphCases = [
  [157, 'flow-margins', 'Flow note', 'setTextBoxProperties', { properties: { topInset: 18, rightInset: 21, bottomInset: 11, leftInset: 23 } },
    shape => assert.deepEqual(shape.textBody.properties, { ...textRangeShape(open('pptx', paragraphFixture), 'Flow note').textBody.properties,
      topInset: 18, rightInset: 21, bottomInset: 11, leftInset: 23 }), /\btIns="228600"/u],
  [158, 'vertical-anchor', 'Flow note', 'setTextBoxProperties', { properties: { anchor: 'bottom' } },
    shape => assert.equal(shape.textBody.properties.anchor, 'bottom'), /\banchor="b"/u],
  [159, 'paragraph-alignment', 'Flow note', 'setParagraphProperties', { range: { start: 8, end: 8 }, properties: { alignment: 'right' } },
    shape => assert.equal(shape.textBody.paragraphs[0].alignment, 'right'), /\balgn="r"/u],
  [160, 'hanging-indent', 'Flow note', 'setParagraphProperties', { range: firstFlow, properties: { marginLeft: 34, indent: -14 } },
    shape => assert.deepEqual([shape.textBody.paragraphs[0].marginLeft, shape.textBody.paragraphs[0].indent], [34, -14]), /\bindent="-177800"/u],
  [162, 'exact-line-spacing', 'Flow note', 'setParagraphProperties', { range: firstFlow, properties: { lineSpacing: { kind: 'points', value: 26.75 } } },
    shape => assert.deepEqual(shape.textBody.paragraphs[0].lineSpacing, { kind: 'points', value: 26.75 }), /<a:spcPts val="2675"/u],
  [165, 'numbered-list', 'Decision steps', 'setParagraphProperties', { range: { start: 0, end: 'Verify manifest\nCheck trailer seal'.length },
    properties: { bullet: { kind: 'number', type: 'romanUcPeriod', startAt: 5 } } }, shape => {
    assert.deepEqual(shape.textBody.paragraphs.map(({ bullet }) => [bullet.kind, bullet.type, bullet.explicitStart]),
      [['number', 'romanUcPeriod', 5], ['number', 'romanUcPeriod', undefined], ['number', 'arabicPeriod', 7]]);
  }, /\btype="romanUcPeriod" startAt="5"/u],
  [166, 'character-bullet', 'Decision steps', 'setParagraphProperties', { range: { start: 36, end: 36 },
    properties: { bullet: { kind: 'character', character: '◆' } } }, shape => {
    assert.deepEqual(shape.textBody.paragraphs.map(({ bullet }) => [bullet.kind, bullet.character]),
      [['number', undefined], ['number', undefined], ['character', '◆']]);
  }, /<a:buChar\b[^>]*\bchar="◆"/u],
  [167, 'clear-direct-style', 'Flow note', 'clearTextFormatting', { range: { start: 5, end: 'Read quay labels at the north gate.\n12/2/2026'.length } }, shape => {
    const [prefix, selected, tail, lineBreak, field] = shape.textBody.paragraphs[0].runs;
    assert.deepEqual([prefix.text, prefix.bold, prefix.color, prefix.fontFamily], ['Read ', true, '#067068', 'Georgia']);
    assert.deepEqual([selected.text, selected.bold, selected.fontSize, selected.color, selected.fontFamily],
      ['quay labels', undefined, undefined, undefined, undefined]);
    assert.deepEqual(selected.hyperlink, prefix.hyperlink);
    assert.deepEqual([selected.language, selected.alternativeLanguage, selected.tooltip], ['en-GB', 'fr-CA', 'Route guide']);
    assert.deepEqual([tail.italic, lineBreak.break, field.italic, field.fontSize, field.fieldId, field.fieldType],
      [undefined, true, undefined, undefined, '{EA093D93-76B0-46FD-8DD4-4A255B03D1FB}', 'datetime1']);
  }, /<a:rPr lang="en-GB" altLang="fr-CA"><a:hlinkClick r:id="rIdRouteGuide" tooltip="Route guide"\s*\//u],
];

for (const [id, artifact, name, kind, values, verify, xml] of paragraphCases) {
  test('PPTX-E' + id + ' edits native DrawingML ' + artifact + ' and preserves unrelated content', () => {
    const original = open('pptx', paragraphFixture);
    const originalShape = textRangeShape(original, name);
    const originalZip = unzipSync(readFileSync(fixture('pptx', paragraphFixture)));
    const variant = nativeChange('pptx', paragraphFixture, rangeCommand(kind, values, name), (session, bytes, reopened) => {
      const shape = textRangeShape(session, name);
      const paragraphs = shape.textBody.paragraphs;
      assert.deepEqual([shape.id, shape.text, shape.bounds], [originalShape.id, originalShape.text, originalShape.bounds]);
      assert.deepEqual(textRangeShape(session, 'Untouched rail'), textRangeShape(original, 'Untouched rail'));
      if (name === 'Flow note') assert.deepEqual(paragraphs[1], originalShape.textBody.paragraphs[1]);
      if (id !== 167) assert.deepEqual(paragraphs.map(item => item.runs), originalShape.textBody.paragraphs.map(item => item.runs));
      verify(shape);
      if (!reopened) return;
      const part = textRangeSlide(session).partPath;
      const slideXml = packagePart(bytes, part);
      assert.match(slideXml, xml);
      assert.match(slideXml, /<a:tab\b[^>]*\bpos="445000"/u);
      assert.match(slideXml, /<a:spcPts\b[^>]*\bval="550"/u);
      assert.match(slideXml, /<a:fld\b[^>]*\btype="datetime1"/u);
      assert.match(slideXml, /<a:br\b/u);
      const after = unzipSync(bytes);
      assert.deepEqual(Object.keys(after).sort(), Object.keys(originalZip).sort());
      assert.deepEqual(Object.keys(after).filter(path => Buffer.compare(Buffer.from(after[path]), Buffer.from(originalZip[path]))), [part]);
    });
    writeResult('pptx-22-' + artifact + '.pptx', variant);
  });
}

test('PPTX-E162 line spacing replaces exact points with percentage without removing other paragraph choices', () => {
  const session = open('pptx', paragraphFixture);
  const lineSpacing = value => rangeCommand('setParagraphProperties', { range: firstFlow, properties: { lineSpacing: value } }, 'Flow note')(session);
  session.apply(lineSpacing({ kind: 'points', value: 24 }));
  session.apply(lineSpacing({ kind: 'percent', value: 135 }));
  const result = packagePart(session.serialize(), textRangeSlide(session).partPath);
  assert.match(result, /<a:lnSpc[^>]*><a:spcPct val="135000"\s*\/><\/a:lnSpc>/u);
  assert.doesNotMatch(result, /<a:spcPts val="2400"/u);
  assert.deepEqual(textRangeShape(session, 'Flow note').textBody.paragraphs[0].spaceAfter, { kind: 'points', value: 5.5 });
});

test('PPTX-E167 clearing partial field text preserves the indivisible native field and is a no-op', () => {
  const session = open('pptx', paragraphFixture);
  const shape = textRangeShape(session, 'Flow note');
  const date = shape.text.indexOf('12/2/2026');
  const result = session.apply(rangeCommand('clearTextFormatting', { range: { start: date + 2, end: date + 4 } }, 'Flow note')(session));
  assert.equal(result.changed, false);
  assert.equal(session.state().dirty, false);
});

const pictureFixture = 23;
const picture23 = (session, name = 'Gauge original', index = 0) => session.ast().presentation.slides[index].elements.find(item => item.name === name);
const pictureCommand23 = (kind, values, name) => session => ({ ...rangeCommand(kind, values, name ?? 'Gauge original')(session) });
const revisionPicture23 = () => {
  const bytes = unzipSync(readFileSync(fixture('pptx', pictureFixture)))['ppt/media/image5.png'];
  return { mimeType: 'image/png', dataBase64: Buffer.from(bytes).toString('base64') };
};
const jpegPicture23 = () => ({ mimeType: 'image/jpeg',
  dataBase64: readFileSync(join(source, 'files', 'monalisa-500x500.jpg')).toString('base64') });

test('PPTX-E187 embeds the image package part and fits a new editable picture into the insertion slot', () => {
  const asset = revisionPicture23();
  const output = nativeChange('pptx', pictureFixture, session => ({
    kind: 'presentation.addImage', slideId: textRangeSlide(session).id, name: 'Alternative pressure diagram', ...asset,
    bounds: { x: 900_000, y: 500_000, width: 4_000_000, height: 2_000_000 }, fitImage: true,
  }), (session, archive, reopened) => {
    const picture = picture23(session, 'Alternative pressure diagram');
    assert.equal(picture.type, 'image');
    assert.deepEqual(picture.bounds, { x: 1_400_000, y: 500_000, width: 3_000_000, height: 2_000_000 });
    assert.equal(picture.mimeType, 'image/png');
    if (reopened) {
      assert.equal(Buffer.from(unzipSync(archive)[picture.resourceId]).toString('base64'), asset.dataBase64);
      assert.match(packagePart(archive, textRangeSlide(session).partPath), new RegExp(`r:embed="${picture.relationshipId}"`, 'u'));
    }
  });
  writeResult('pptx-23-embedded-picture.pptx', output);
});

test('PPTX-E187 checks the original image format and obtains fit dimensions from the embedded JPEG', () => {
  const session = open('pptx', pictureFixture);
  const command = { kind: 'presentation.addImage', slideId: textRangeSlide(session).id, name: 'JPEG check',
    bounds: { x: 200_000, y: 600_000, width: 4_000_000, height: 2_000_000 }, fitImage: true, ...jpegPicture23() };
  assert.throws(() => session.apply({ ...command, dataBase64: revisionPicture23().dataBase64 }), /does not match/u);
  assert.equal(session.state().dirty, false);
  nativeChange('pptx', pictureFixture, command, saved => {
    const image = picture23(saved, 'JPEG check');
    assert.equal(image.mimeType, 'image/jpeg');
    assert.deepEqual(image.bounds, { x: 1_200_000, y: 600_000, width: 2_000_000, height: 2_000_000 });
  });
});

test('PPTX-E189 replacing a picture retains transform, crop, link, alt text, and its shared image peers', () => {
  const original = open('pptx', pictureFixture);
  const picture = picture23(original);
  assert.deepEqual([picture.rotation, picture.flipHorizontal, picture.crop.left, picture.title, picture.clickAction.target],
    [11, true, 12.5, 'Calibrated gauge A-17', 'https://example.com/inspection/17']);
  const asset = revisionPicture23();
  const output = nativeChange('pptx', pictureFixture, pictureCommand23('replaceImage', asset), (session, archive, reopened) => {
    const replacement = picture23(session);
    const retained = ['id', 'name', 'bounds', 'rotation', 'flipHorizontal', 'flipVertical', 'crop', 'title', 'description', 'clickAction', 'effects'];
    assert.deepEqual(retained.map(key => replacement[key]), retained.map(key => picture[key]));
    assert.notEqual(replacement.resourceId, picture.resourceId);
    assert.notEqual(replacement.relationshipId, picture.relationshipId);
    for (const [name, index] of [['Gauge spare', 0], ['Gauge locked', 0], ['Gauge archive', 1]]) {
      assert.equal(picture23(session, name, index).resourceId, picture.resourceId);
      assert.equal(picture23(session, name, index).relationshipId, picture23(original, name, index).relationshipId);
    }
    if (reopened) {
      const entries = unzipSync(archive);
      assert.equal(Buffer.from(entries[replacement.resourceId]).toString('base64'), asset.dataBase64);
      assert.deepEqual(entries[picture.resourceId], unzipSync(readFileSync(fixture('pptx', pictureFixture)))[picture.resourceId]);
    }
  });
  writeResult('pptx-23-replaced-picture.pptx', output);
});

test('PPTX-E189 releases only the replaced image part that no package owner still uses', () => {
  const original = open('pptx', pictureFixture);
  const prior = picture23(original, 'Replacement diagram', 1);
  const peer = picture23(original, 'Gauge archive', 1);
  nativeChange('pptx', pictureFixture, session => ({ kind: 'presentation.replaceImage',
    slideId: session.ast().presentation.slides[1].id, shapeId: prior.id, ...jpegPicture23() }), (session, archive, reopened) => {
    const replaced = picture23(session, 'Replacement diagram', 1);
    assert.equal(replaced.mimeType, 'image/jpeg');
    assert.deepEqual(replaced.bounds, prior.bounds);
    assert.deepEqual(picture23(session, 'Gauge archive', 1), peer);
    if (reopened) {
      const parts = unzipSync(archive);
      assert.equal(parts[prior.resourceId], undefined);
      assert.ok(parts[peer.resourceId]?.length > 0);
    }
  });
});

test('PPTX-E187/E189 updates the live picture AST and preserves independent resources across a dirty slide copy', async () => {
  const compliantSample = '__echoink_document_fixtures__/pptx/regressions/pptx-88-picture-anchors-and-shared-assets.pptx';
  const session = open('pptx', compliantSample);
  try {
    const before = session.ast();
    const [original, unaffected] = before.presentation.slides;
    const png = revisionPicture23();
    const jpeg = jpegPicture23();
    const name = 'Staged pressure diagram';
    const bounds = { x: 450_000, y: 500_000, width: 3_000_000, height: 2_000_000 };
    const findPicture = (document, slideId) => document.ast().presentation.slides.find(slide => slide.id === slideId)
      .elements.find(picture => picture.name === name);
    assert.equal(session.apply({ kind: 'presentation.addImage', slideId: original.id, name, bounds, ...png }).changed, true);
    const added = findPicture(session, original.id);
    assert.strictEqual(session.ast().source, before.source);
    assert.strictEqual(session.ast().presentation.slides[1], unaffected);
    assert.deepEqual(session.readPreviewResource(added.resourceId).bytes, Buffer.from(png.dataBase64, 'base64'));
    session.apply({ kind: 'presentation.duplicateSlide', slideId: original.id, name: 'Staged picture copy' });
    const copyId = session.ast().presentation.slides.at(-1).id;
    const copied = findPicture(session, copyId);
    assert.equal(copied.resourceId, added.resourceId);
    session.apply({ kind: 'presentation.replaceImage', slideId: copyId, shapeId: copied.id, ...jpeg });
    const replaced = findPicture(session, copyId);
    assert.notEqual(replaced.resourceId, added.resourceId);
    assert.strictEqual(findPicture(session, original.id), added);
    assert.strictEqual(session.ast().source, before.source);
    const fromAgent = () => session.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', slideId: copyId, shapeId: copied.id } }).pptx.shape;
    assert.equal(fromAgent().pictureSources.embedded.resourceId, replaced.resourceId);
    assert.deepEqual(fromAgent().bounds, bounds);
    assert.deepEqual(session.readPreviewResource(replaced.resourceId).bytes, Buffer.from(jpeg.dataBase64, 'base64'));
    assert.equal(session.undo(), true);
    assert.equal(fromAgent().resourceId, copied.resourceId);
    assert.equal(session.redo(), true);
    assert.equal(fromAgent().resourceId, replaced.resourceId);
    const bytes = session.save();
    const cold = createPptxDocumentSession('picture-copy.pptx', bytes);
    try {
      for (const [slideId, live, asset] of [[original.id, added, png], [copyId, replaced, jpeg]]) {
        const picture = findPicture(cold, slideId);
        assert.deepEqual(picture.bounds, bounds);
        assert.deepEqual(picture.pictureSources, live.pictureSources);
        assert.deepEqual(cold.readPreviewResource(picture.resourceId).bytes, Buffer.from(asset.dataBase64, 'base64'));
      }
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
      writeResult('pptx-88-staged-picture-slide-copy.pptx', bytes);
    } finally { cold.close(); }
  } finally { session.close(); }
});

const imageCrop23 = { left: 22, top: 12.75, right: 10, bottom: 4 };
test('PPTX-E190 saves image crop percentages in srcRect without baking them into the image', () => {
  const baseline = open('pptx', pictureFixture);
  const output = nativeChange('pptx', pictureFixture, pictureCommand23('setImageCrop', { crop: imageCrop23 }), (session, archive, reopened) => {
    assert.deepEqual(picture23(session).crop, imageCrop23);
    assert.deepEqual(picture23(session).bounds, picture23(baseline).bounds);
    assert.equal(picture23(session).resourceId, picture23(baseline).resourceId);
    assert.deepEqual(picture23(session, 'Gauge spare'), picture23(baseline, 'Gauge spare'));
    if (reopened) assert.match(packagePart(archive, textRangeSlide(session).partPath), /<a:srcRect\b[^>]*l="22000" t="12750" r="10000" b="4000"/u);
  });
  writeResult('pptx-23-cropped-picture.pptx', output);
});

test('PPTX-E191 crops only selected images in one native undo step and rolls back an invalid locked selection', () => {
  const batch = (session, names) => ({ kind: 'document.batch', commands: names.map(name =>
    pictureCommand23('setImageCrop', { crop: imageCrop23 }, name)(session)) });
  const output = nativeChange('pptx', pictureFixture, session => batch(session, ['Gauge original', 'Gauge spare']), session => {
    assert.deepEqual(picture23(session).crop, imageCrop23);
    assert.deepEqual(picture23(session, 'Gauge spare').crop, imageCrop23);
    assert.deepEqual(picture23(session, 'Gauge locked').crop, { left: 0, top: 0, right: 0, bottom: 0 });
  });
  writeResult('pptx-23-batch-crop.pptx', output);
  const testSession = open('pptx', pictureFixture);
  const before = testSession.serialize();
  assert.throws(() => testSession.apply(batch(testSession, ['Gauge original', 'Gauge locked'])), /noCrop/u);
  assert.equal(testSession.state().dirty, false);
  assert.deepEqual(testSession.serialize(), before);
});

test('PPTX-E197 persists a DrawingML outline color, width and dash independently from the existing picture effects', () => {
  const original = open('pptx', pictureFixture);
  const line = { color: '#8A3260', width: 5.25, dash: 'dash' };
  const output = nativeChange('pptx', pictureFixture, pictureCommand23('setShapeStyle', { line }), (session, archive, reopened) => {
    const picture = picture23(session);
    for (const key of Object.keys(line)) assert.equal(picture.line[key], line[key]);
    assert.deepEqual(picture.effects, picture23(original).effects);
    assert.deepEqual(picture.bounds, picture23(original).bounds);
    if (reopened) assert.match(packagePart(archive, textRangeSlide(session).partPath),
      /<a:ln\b[^>]*w="66675"[^>]*>.*?<a:srgbClr val="8A3260".*?<a:prstDash val="dash".*?<\/a:ln>\s*<a:effectLst\b/su);
  });
  writeResult('pptx-23-picture-outline.pptx', output);
});

test('PPTX-E198 edits percent transparency as alphaModFix while preserving the original binary and crop', () => {
  const original = open('pptx', pictureFixture);
  const output = nativeChange('pptx', pictureFixture, pictureCommand23('setImageTransparency', { transparency: 37.5 }), (session, archive, reopened) => {
    const picture = picture23(session);
    assert.equal(picture.transparency, 37.5);
    assert.deepEqual([picture.crop, picture.resourceId], [picture23(original).crop, picture23(original).resourceId]);
    if (reopened) {
      assert.match(packagePart(archive, textRangeSlide(session).partPath), /<a:alphaModFix\b[^>]*amt="62500"/u);
      assert.deepEqual(unzipSync(archive)[picture.resourceId], unzipSync(readFileSync(fixture('pptx', pictureFixture)))[picture.resourceId]);
    }
  });
  writeResult('pptx-23-picture-transparency.pptx', output);
  const session = createPptxDocumentSession('saved.pptx', output);
  session.apply(pictureCommand23('setImageTransparency', { transparency: 0 })(session));
  assert.equal(picture23(session).transparency, undefined);
  assert.doesNotMatch(packagePart(session.serialize(), textRangeSlide(session).partPath), /<a:alphaModFix\b/u);
});

const effectFixture = 24;
const effectPicture = (session, name = 'Working plate', index = 0) => session.ast().presentation.slides[index].elements.find(item => item.name === name);
const effectCommand = (kind, values, name = 'Working plate', index = 0) => session => ({
  kind: 'presentation.' + kind, slideId: session.ast().presentation.slides[index].id,
  shapeId: effectPicture(session, name, index).id, ...values,
});
const appearanceParts = (bytes, part) => {
  const original = unzipSync(readFileSync(fixture('pptx', effectFixture)));
  const saved = unzipSync(bytes);
  assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
  assert.deepEqual(Object.keys(saved).filter(name => Buffer.compare(Buffer.from(saved[name]), Buffer.from(original[name]))), [part]);
};

const pictureSources25 = 25;
const picture25 = (session, name, page = 0) => session.ast().presentation.slides[page].elements.find(item => item.name === name);
const fixtureSvg25 = () => readFileSync(join(source, '__echoink_document_fixtures__', 'pptx', 'pptx-25-replacement-route.svg'));

test('PPTX-P172 gives both cached and uncached linked images their native external relationship', () => {
  const session = open('pptx', pictureSources25);
  const cached = picture25(session, 'Cached supplier image');
  assert.deepEqual(cached.pictureSources.link, { relationshipId: 'rIdSupplierExternal',
    target: 'https://example.com/pump/record-17.png', targetMode: 'External' });
  assert.equal(cached.pictureSources.embedded.resourceId, 'ppt/media/supplier-preview.png');
  assert.equal(cached.externalSource, cached.pictureSources.link.target);
  const pending = picture25(session, 'Pending supplier image');
  assert.equal(pending.type, 'image');
  assert.equal(pending.resourceId, undefined);
  assert.equal(pending.pictureSources.link.relationshipId, 'rIdPendingExternal');
  assert.equal(pending.pictureSources.link.target, '../supplier/awaiting-proof.png');
  assert.equal(pending.pictureSources.link.targetMode, 'External');
  assert.ok(!Object.keys(session.preview().resources).some(id => id.includes('supplier/awaiting-proof')));
});

test('PPTX-P173 distinguishes an embedded SVG from its PNG fallback and records the linked variant', () => {
  const session = open('pptx', pictureSources25);
  const native = picture25(session, 'North marker');
  assert.equal(native.pictureSources.vector.relationshipId, 'rIdNorthVector');
  assert.equal(native.pictureSources.vector.resourceId, 'ppt/media/route-original.svg');
  assert.equal(native.pictureSources.fallbackResourceId, 'ppt/media/route-fallback.png');
  assert.equal(native.resourceId, native.pictureSources.fallbackResourceId);
  assert.deepEqual(native.naturalSize, { width: 2286000, height: 1143000 });
  const vector = session.readPreviewResource(native.pictureSources.vector.resourceId);
  assert.equal(vector.mimeType, 'image/svg+xml');
  assert.match(vector.bytes.toString(), /<svg .*viewBox="0 0 240 120"/u);
  const linked = picture25(session, 'Linked SVG proof', 1);
  assert.equal(linked.pictureSources.vector, undefined);
  assert.deepEqual(linked.pictureSources.vectorLink,
    { relationshipId: 'rIdLinkedSvg', target: 'https://example.com/pump/sign.svg', targetMode: 'External' });
  assert.equal(linked.pictureSources.fallbackResourceId, native.resourceId);
});

test('PPTX-P173 keeps an embedded fallback while an unreadable SVG is retained without a preview asset', () => {
  const contents = unzipSync(readFileSync(fixture('pptx', pictureSources25)));
  contents['ppt/media/route-original.svg'] = Buffer.from('<unreadable />');
  const damaged = engine.pptx('invalid-vector.pptx', zipSync(contents));
  const picture = picture25(damaged, 'North marker');
  assert.equal(picture.resourceId, 'ppt/media/route-fallback.png');
  assert.equal(picture.pictureSources.fallbackResourceId, picture.resourceId);
  assert.equal(picture.pictureSources.vector.relationshipId, 'rIdNorthVector');
  assert.equal(picture.pictureSources.vector.resourceId, undefined);
  assert.equal(damaged.preview().resources['ppt/media/route-original.svg'], undefined);
  assert.deepEqual(damaged.readPart('ppt/media/route-original.svg'), Buffer.from('<unreadable />'));
});

test('PPTX-P177 preserves ICC pixels and the separated Office photo source during native size editing', () => {
  const incoming = unzipSync(readFileSync(fixture('pptx', pictureSources25)));
  const unchanged = 'ppt/media/photo-source.png';
  assert.match(Buffer.from(incoming[unchanged]).toString('latin1'), /iCCP/u);
  const saved = nativeChange('pptx', pictureSources25, session => ({
    kind: 'presentation.restoreImageSize', slideId: session.ast().presentation.slides[1].id, shapeId: picture25(session, 'Rendition plate', 1).id,
  }), (session, bytes, reopened) => {
    const original = picture25(session, 'Rendition plate', 1).pictureSources.original;
    assert.equal(original.relationshipId, 'rIdOriginalBitmap');
    assert.equal(original.resourceId, unchanged);
    const stored = session.readPreviewResource(unchanged);
    assert.deepEqual(stored.bytes, Buffer.from(incoming[unchanged]));
    assert.equal(stored.mimeType, 'image/png');
    if (!reopened) return;
    const after = unzipSync(bytes);
    assert.deepEqual(Object.keys(after).sort(), Object.keys(incoming).sort());
    assert.deepEqual(Object.keys(after).filter(path => !Buffer.from(after[path]).equals(Buffer.from(incoming[path]))), ['ppt/slides/slide2.xml']);
    assert.match(packagePart(bytes, 'ppt/slides/slide2.xml'), /<a14:imgLayer r:embed="rIdOriginalBitmap">/u);
  });
  writeResult('pptx-25-original-resources-retained.pptx', saved);
});

test('PPTX-E199 restores SVG intrinsic size and PNG source DPI with native transform, retaining crop and frame centres', () => {
  const original = open('pptx', pictureSources25);
  const commands = [['North marker', 0, 2286000, 1143000],
    ['Rendition plate', 1, Math.round(660 * 36_000_000 / 11811), Math.round(440 * 36_000_000 / 9843)]];
  for (const [name, index, width, height] of commands) {
    const before = picture25(original, name, index);
    nativeChange('pptx', pictureSources25, session => ({ kind: 'presentation.restoreImageSize',
      slideId: session.ast().presentation.slides[index].id, shapeId: before.id }), (session, bytes, reopened) => {
      const picture = picture25(session, name, index);
      const bounds = before.bounds;
      assert.deepEqual(picture.bounds, {width, height,
        x: Math.round((2*bounds.x+bounds.width-width)/2),
        y: Math.round((2*bounds.y+bounds.height-height)/2)});
      assert.deepEqual(picture.crop, before.crop);
      assert.deepEqual(picture.pictureSources, before.pictureSources);
      if (reopened) assert.match(packagePart(bytes, session.ast().presentation.slides[index].partPath),
        new RegExp(`<a:ext cx="${width}" cy="${height}"\\s*/>`, 'u'));
    });
  }
});

async function replacementGraphic25() {
  const vector = fixtureSvg25();
  const raster = await loadImage(vector);
  const pixel = createCanvas(raster.width, raster.height);
  pixel.getContext('2d').drawImage(raster, 0, 0);
  return { mimeType: 'image/png', dataBase64: pixel.toBuffer('image/png').toString('base64'), svgBase64: vector.toString('base64') };
}

test('PPTX-E201 inserts a native SVG image relationship with the standard embedded PNG fallback', async () => {
  const asset = await replacementGraphic25();
  const saved = nativeChange('pptx', pictureSources25, session => ({
    kind: 'presentation.addImage', slideId: session.ast().presentation.slides[0].id, name: 'Vector replacement route', ...asset,
    bounds: { x: 10000, y: 20000, width: 4000000, height: 2500000 }, fitImage: true,
  }), (session, bytes, reopened) => {
    const picture = picture25(session, 'Vector replacement route');
    assert.deepEqual(picture.bounds, { x: 10000, y: 270000, width: 4000000, height: 2000000 });
    assert.equal(picture.pictureSources.fallbackResourceId, picture.resourceId);
    assert.deepEqual(picture.naturalSize, { width: 2743200, height: 1371600 });
    assert.equal(session.readPreviewResource(picture.resourceId).bytes.toString('base64'), asset.dataBase64);
    assert.equal(session.readPreviewResource(picture.pictureSources.vector.resourceId).bytes.toString('base64'), asset.svgBase64);
    if (!reopened) return;
    const xml = packagePart(bytes, 'ppt/slides/slide1.xml');
    const svgRef = picture.pictureSources.vector.relationshipId;
    assert.match(xml, new RegExp(`<asvg:svgBlip[^>]*r:embed="${svgRef}"`, 'u'));
    assert.match(xml, /96DAC541-7B7A-43D3-8B79-37D633B846F1/u);
  });
  writeResult('pptx-25-native-vector-inserted.pptx', saved);
});

test('PPTX-E202 replaces a vector and its fallback while retaining crop, identity and the shared peer', async () => {
  const asset = await replacementGraphic25();
  const original = open('pptx', pictureSources25);
  const first = picture25(original, 'North marker');
  const peer = picture25(original, 'Repeated north marker', 1);
  const saved = nativeChange('pptx', pictureSources25, session => ({
    kind: 'presentation.replaceImage', slideId: session.ast().presentation.slides[0].id, shapeId: first.id, ...asset,
  }), (session, bytes, reopened) => {
    const picture = picture25(session, 'North marker');
    assert.deepEqual([picture.bounds, picture.crop, picture.id, picture.description], [first.bounds, first.crop, first.id, first.description]);
    assert.notEqual(picture.pictureSources.vector.resourceId, first.pictureSources.vector.resourceId);
    assert.notEqual(picture.resourceId, first.resourceId);
    assert.deepEqual(picture25(session, peer.name, 1), peer);
    assert.deepEqual(session.readPreviewResource(peer.resourceId), original.readPreviewResource(peer.resourceId));
    assert.deepEqual(session.readPreviewResource(peer.pictureSources.vector.resourceId), original.readPreviewResource(peer.pictureSources.vector.resourceId));
    assert.equal(session.readPreviewResource(picture.pictureSources.vector.resourceId).bytes.toString('base64'), asset.svgBase64);
    if (!reopened) return;
    assert.doesNotMatch(packagePart(bytes, 'ppt/slides/_rels/slide1.xml.rels'), /rIdNorthVector/u);
    assert.equal(packagePart(bytes, 'ppt/slides/slide2.xml'), original.readPart('ppt/slides/slide2.xml').toString());
  });
  writeResult('pptx-25-native-vector-replaced.pptx', saved);
});

test('PPTX-E201 rejects a mismatched SVG or a non-PNG fallback transactionally', async () => {
  const asset = await replacementGraphic25();
  const session = open('pptx', pictureSources25);
  const command = { kind: 'presentation.addImage', slideId: session.ast().presentation.slides[0].id,
    name: 'Vector conformance', bounds: { x: 1, y: 2, width: 3, height: 4 }, ...asset };
  assert.throws(() => session.apply({ ...command, svgBase64: Buffer.from('<svg xmlns="invalid"/>').toString('base64') }), /not a valid SVG/u);
  assert.throws(() => session.apply({ ...command, ...jpegPicture23() }), /PNG fallback/u);
  assert.equal(session.state().revision, 0);
});

const iconPaintFixture = '__echoink_document_fixtures__/pptx/regressions/pptx-90-icon-paint-and-shared-vector-resources.pptx';
const paintIcon = (session, page = 0, name = 'Working gate icon') => picture25(session, name, page);
function paintedSvgNodes(xml) {
  const elements = node => node.children.filter(child => child.kind === 'element');
  const document = parseOoxmlXml(xml, 'fixture SVG');
  const root = elements(document)[0];
  const flatten = node => [node, ...elements(node).flatMap(flatten)];
  const nodes = flatten(root);
  const attributes = node => Object.fromEntries(node.attributes.map(({ name, value }) => [name.qualifiedName, value]));
  const ids = new Map(nodes.flatMap((node, ordinal) => {
    const fields = attributes(node);
    return fields.id ? [[fields.id, { node, ordinal, fields }]] : [];
  }));
  return { root, ids, nodes };
}

const prepareIconPaint = async (session, paint, names, icon = paintIcon(session), slide = 0) => {
  const resourceId = icon.pictureSources.vector.resourceId;
  const vector = session.readPart(resourceId);
  const sourceHash = createHash('sha256').update(vector).digest('hex');
  const { ids } = paintedSvgNodes(vector.toString());
  const spec = { slideId: session.ast().presentation.slides[slide].id, shapeId: icon.id,
    resourceId, sourceHash, paint, targets: names.map(name => ids.get(name).ordinal) };
  const prepared = session.preview({ view: 'svg-paint', ...spec });
  const decoded = await loadImage(Buffer.from(prepared.svgBase64, 'base64'));
  const output = createCanvas(decoded.width, decoded.height);
  output.getContext('2d').drawImage(decoded, 0, 0);
  return { kind: 'presentation.setSvgPaint', ...spec, paintedHash: prepared.hash, mimeType: 'image/png', dataBase64: output.toBuffer('image/png').toString('base64') };
};

function assertAstIconPaint(session, command) {
  const before = session.ast();
  const applied = session.apply(command);
  const live = session.ast();
  const slideIndex = live.presentation.slides.findIndex(({ id }) => id === command.slideId);
  const icon = live.presentation.slides[slideIndex].elements.find(({ id }) => id === command.shapeId);
  const nodeId = `pptx:shape:${command.slideId}:${command.shapeId}`;
  assert.strictEqual(live.source, before.source, 'icon paint retains the authored package source');
  assert.strictEqual(live.presentation.slides.find((slide, index) => index !== slideIndex),
    before.presentation.slides.find((slide, index) => index !== slideIndex));
  assert.deepEqual(applied.changedNodeIds, [nodeId]);
  assert.ok(applied.structuralChanges.some(change => change.nodeId === nodeId && change.property === command.paint.channel));
  assert.equal(live.shapeStructureEdits.at(-1).kind, 'paintPicture');
  assert.equal(createHash('sha256').update(session.readPreviewResource(icon.pictureSources.vector.resourceId).bytes).digest('hex'), command.paintedHash);
  assert.deepEqual(session.readPreviewResource(icon.pictureSources.fallbackResourceId).bytes, Buffer.from(command.dataBase64, 'base64'));
  const query = session.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', slideId: command.slideId, shapeId: command.shapeId } });
  assert.deepEqual(query.pptx.shape.pictureSources, icon.pictureSources);
  return icon;
}

test('PPTX-E203 edits only native fill declarations, keeps masking and references and isolates same-slide and cross-slide sharing', async () => {
  const sourceSession = open('pptx', iconPaintFixture);
  const original = paintIcon(sourceSession);
  const peers = [paintIcon(sourceSession, 0, 'Same slide peer'), paintIcon(sourceSession, 0, 'Theme outline peer'),
    paintIcon(sourceSession, 1, 'Cross slide peer')];
  const oldVector = sourceSession.readPart(original.pictureSources.vector.resourceId);
  const oldRaster = sourceSession.readPart(original.pictureSources.fallbackResourceId);
  const targets = ['case', 'meter', 'ready', 'latch', 'upper-bolt', 'lower-bolt'];
  const command = await prepareIconPaint(sourceSession, { channel: 'fill', color: '#e05c4f' }, targets);
  assert.equal(sourceSession.state().revision, 0, 'paint preparation never mutates the session');
  const live = assertAstIconPaint(sourceSession, command);
  const saved = nativeChange('pptx', iconPaintFixture, command, (session, bytes, reopened) => {
    const icon = paintIcon(session);
    assert.deepEqual(icon.pictureSources, live.pictureSources);
    assert.notEqual(icon.pictureSources.vector.resourceId, original.pictureSources.vector.resourceId);
    assert.notEqual(icon.pictureSources.fallbackResourceId, original.pictureSources.fallbackResourceId);
    for (const key of ['id', 'bounds', 'crop', 'rotation', 'clickAction']) assert.deepEqual(icon[key], original[key], key);
    for (const [index, peer] of peers.entries()) assert.deepEqual(paintIcon(session, index === 2 ? 1 : 0, peer.name), peer);
    assert.deepEqual(session.readPart(original.pictureSources.vector.resourceId), oldVector);
    assert.deepEqual(session.readPart(original.pictureSources.fallbackResourceId), oldRaster);
    const updated = paintedSvgNodes(session.readPart(icon.pictureSources.vector.resourceId).toString());
    const artifact = paintedSvgNodes(oldVector.toString());
    for (const [name, before] of artifact.ids) {
      const after = updated.ids.get(name);
      assert.equal(after.ordinal, before.ordinal);
      if (targets.includes(name)) assert.match(after.fields.style, /fill:#e05c4f !important;$/u);
      else assert.deepEqual(after.fields, before.fields, name);
    }
    assert.equal(updated.ids.get('upper-bolt').fields.href, '#boltSymbol');
    assert.equal(updated.ids.get('meter').fields.fill, 'url(#display) #438f80');
    assert.match(updated.ids.get('latch').fields.style, /fill-opacity:\.75;stroke:#58365d;stroke-width:3/u);
    if (reopened) {
      const pagePart = packagePart(bytes, 'ppt/slides/slide1.xml');
      assert.match(pagePart, /(?:rot="84000"|r:id="rIdGateReviewPage")/u);
      assert.match(pagePart, /useLocalDpi/u);
      for (const slide of [2, 3]) assert.equal(packagePart(bytes, `ppt/slides/slide${slide}.xml`), sourceSession.readPart(`ppt/slides/slide${slide}.xml`).toString());
    }
  });
  assert.equal((await sourceSession.validateSchema({})).invalidParts, 0);
  writeResult('pptx-90-native-icon-fill.pptx', saved);
});

test('PPTX-E204 independently edits stroke color and native width without painting the interior of a stroke-only icon', async () => {
  const sourceSession = open('pptx', iconPaintFixture);
  const original = paintIcon(sourceSession, 1, 'Stroke-only bore sight');
  assert.ok(original, 'the fixture contains an outline-only SVG');
  const command = await prepareIconPaint(sourceSession, { channel: 'stroke', color: '#643e89', width: 6 }, ['bracket', 'ring', 'ticks'], original, 1);
  const live = assertAstIconPaint(sourceSession, command);
  const saved = nativeChange('pptx', iconPaintFixture, command, (session, bytes, reopened) => {
    const icon = paintIcon(session, 1, original.name);
    assert.deepEqual(icon.pictureSources, live.pictureSources);
    const updated = paintedSvgNodes(session.readPart(icon.pictureSources.vector.resourceId).toString());
    assert.equal(updated.root.attributes.find(item => item.name.localName === 'fill').value, 'none');
    for (const name of ['bracket', 'ring', 'ticks']) assert.match(updated.ids.get(name).fields.style, /stroke:#643e89 !important;stroke-width:6 !important;$/u);
    assert.equal(updated.ids.get('ring').fields['stroke-dasharray'], '15 10');
    assert.equal(updated.ids.get('sight').fields['stroke-linecap'], 'round');
    assert.equal(updated.ids.get('ticks').fields.style.split('fill:none').length, 2);
    if (reopened) assert.deepEqual(session.readPart('ppt/slides/slide1.xml'), sourceSession.readPart('ppt/slides/slide1.xml'));
  });
  assert.equal((await sourceSession.validateSchema({})).invalidParts, 0);
  writeResult('pptx-90-native-icon-outline.pptx', saved);
});

test('PPTX-E203/E204 reject stale, resource-internal or mismatched fallback edits transactionally', async () => {
  const session = open('pptx', iconPaintFixture);
  const command = await prepareIconPaint(session, { channel: 'fill', color: '#e05c4f' }, ['case', 'meter']);
  const baseline = session.serialize();
  const { ids } = paintedSvgNodes(session.readPart(command.resourceId).toString());
  assert.throws(() => session.apply({ ...command, sourceHash: '0'.repeat(64) }), /source changed/u);
  assert.throws(() => session.apply({ ...command, targets: [ids.get('clip-geometry').ordinal] }), /nonpaintable/u);
  assert.throws(() => session.apply({ ...command, targets: [ids.get('latch-mask-hole').ordinal] }), /nonpaintable/u);
  assert.throws(() => session.apply({ ...command, paintedHash: '1'.repeat(64) }), /Fallback|fallback/u);
  const malformed = createCanvas(288, 22).toBuffer('image/png').toString('base64');
  assert.throws(() => session.apply({ ...command, dataBase64: malformed }), /aspect ratio/u);
  const ast = session.ast();
  assert.throws(() => session.apply({ kind: 'document.batch', commands: [command, { ...command, paintedHash: '1'.repeat(64) }] }),
    /current embedded SVG/u);
  assert.strictEqual(session.ast(), ast);
  assert.equal(session.state().revision, 0);
  assert.deepEqual(session.serialize(), baseline);
});

test('PPTX-E203/E204 retain a copied icon at the staged fill revision while the source receives an independent stroke', async () => {
  const session = open('pptx', iconPaintFixture);
  const original = paintIcon(session);
  const first = session.ast().presentation.slides[0];
  const fill = await prepareIconPaint(session, { channel: 'fill', color: '#e05c4f' }, ['case', 'meter']);
  const filled = assertAstIconPaint(session, fill);
  session.apply({ kind: 'presentation.duplicateSlide', slideId: first.id, position: 1, name: 'Channels before outline' });
  const copy = session.ast().presentation.slides[1];
  const stroke = await prepareIconPaint(session, { channel: 'stroke', color: '#643e89', width: 8 }, ['route'], filled);
  const combined = assertAstIconPaint(session, stroke);
  assert.notEqual(combined.pictureSources.vector.resourceId, filled.pictureSources.vector.resourceId);
  const content = session.save();
  const reopened = engine.pptx('pptx-90-icon-copy-reopened.pptx', content);
  try {
    assert.equal(reopened.ast().presentation.slides[1].id, copy.id);
    const coldSource = paintIcon(reopened);
    const coldCopy = paintIcon(reopened, 1);
    assert.deepEqual(coldSource.pictureSources, combined.pictureSources);
    assert.deepEqual(coldCopy.pictureSources, filled.pictureSources);
    for (const [icon, outlined] of [[coldSource, true], [coldCopy, false]]) {
      const vector = reopened.readPreviewResource(icon.pictureSources.vector.resourceId).bytes.toString();
      const { ids } = paintedSvgNodes(vector);
      assert.match(ids.get('case').fields.style, /fill:#e05c4f !important/u);
      assert.equal((ids.get('route').fields.style ?? '').includes('stroke-width:8 !important'), outlined);
    }
    assert.deepEqual(reopened.readPreviewResource(original.pictureSources.vector.resourceId).bytes,
      session.readPreviewResource(original.pictureSources.vector.resourceId).bytes);
    assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    writeResult('pptx-90-icon-copy-reopened.pptx', content);
  } finally { reopened.close(); session.close() }
});

test('PPTX-E203 edits the active compatibility icon without changing the inactive raster branch', async () => {
  const fixture = '__echoink_document_fixtures__/pptx/regressions/pptx-92-icon-paint-retains-compatibility-fallback.pptx';
  const session = open('pptx', fixture);
  try {
    const slide = session.ast().presentation.slides[0];
    const icon = paintIcon(session);
    const { vector, embedded } = icon.pictureSources;
    const original = session.readPreviewResource(vector.resourceId).bytes;
    const fallback = session.readPreviewResource(embedded.resourceId).bytes;
    const fallbackMarkup = xml => xml.match(/<mc:Fallback>.*?<\/mc:Fallback>/gu);
    const prior = fallbackMarkup(session.readPart(slide.partPath).toString());
    assert.ok(prior?.some(markup => markup.includes(embedded.relationshipId)));
    const findFallback = ast => ast.source.relationshipSets.find(set => set.sourcePart === slide.partPath)
      .relationships.find(relation => relation.id === embedded.relationshipId);
    const link = findFallback(session.ast());
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    const command = await prepareIconPaint(session, { channel: 'fill', color: '#e05c4f' }, ['case']);
    const updated = assertAstIconPaint(session, command);
    assert.notEqual(updated.pictureSources.vector.resourceId, vector.resourceId);
    assert.notEqual(updated.pictureSources.embedded.resourceId, embedded.resourceId);
    const bytes = session.save();
    const reopened = engine.pptx('pptx-92-icon-fallback-branch-reopened.pptx', bytes);
    try {
      assert.deepEqual(paintIcon(reopened).pictureSources, updated.pictureSources);
      assert.deepEqual(fallbackMarkup(reopened.readPart(slide.partPath).toString()), prior);
      assert.deepEqual(findFallback(reopened.ast()), link);
      assert.deepEqual(reopened.readPreviewResource(vector.resourceId).bytes, original);
      assert.deepEqual(reopened.readPreviewResource(embedded.resourceId).bytes, fallback);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      writeResult('pptx-92-icon-fallback-branch-reopened.pptx', bytes);
    } finally { reopened.close() }
  } finally { session.close() }
});

test('PPTX-P174 reads the authored signed source crop separately from the picture frame', () => {
  const session = open('pptx', effectFixture);
  const cropped = effectPicture(session, 'Imported luminance plate', 1);
  const shared = effectPicture(session, 'Archive control', 1);
  assert.deepEqual(cropped.crop, { left: -8, top: 12.5, right: 18, bottom: 5 });
  assert.deepEqual(shared.crop, { left: 0, top: 0, right: 0, bottom: 0 });
  assert.equal(cropped.resourceId, shared.resourceId);
  assert.deepEqual([cropped.bounds.width, cropped.bounds.height], [shared.bounds.width, shared.bounds.height]);
  const view = session.preview({ view:'pptx-agent-ast', selector:{ scope:'shape', page:2, shapeId:cropped.id } }).pptx.shape;
  assert.deepEqual(view.crop, cropped.crop);
  assert.deepEqual(view.bounds, cropped.bounds);
});

test('PPTX-P175 reads authored opacity steps and their product without merging image identities', () => {
  const session = open('pptx', effectFixture);
  const plate = effectPicture(session, 'Imported luminance plate', 1);
  assert.deepEqual(plate.pictureEffects.filter(effect => effect.kind === 'alphaModFix').map(effect => effect.amount), [80, 75]);
  assert.equal(plate.transparency, 40);
  assert.equal(effectPicture(session, 'Archive control', 1).transparency, undefined);
  const read = shapeId => session.preview({ view:'pptx-agent-ast', selector:{ scope:'shape', page:2, shapeId } }).pptx.shape;
  assert.equal(read(plate.id).transparency, 40);
  assert.equal(read(effectPicture(session, 'Archive control', 1).id).transparency, undefined);
});

test('PPTX-P176 reads ordered authored colour and luminance effects with signed fields, per-colour alpha, and blend modes', () => {
  const session = open('pptx', effectFixture);
  assert.deepEqual(effectPicture(session, 'Imported luminance plate', 1).pictureEffects, [
    { kind: 'alphaModFix', amount: 80 },
    { kind: 'clrChange', useAlpha: false, from: { color: '#FF00FF' }, to: { color: '#22BBAA', transparency: 70 } },
    { kind: 'lum', brightness: 14, contrast: -20 },
    { kind: 'alphaModFix', amount: 75 },
  ]);
  assert.deepEqual(effectPicture(session, 'Imported colour modes', 1).pictureEffects, [
    { kind: 'grayscl' }, { kind: 'duotone', colors: [{ color: '#163B50' }, { color: '#E3C064' }] },
    { kind: 'hsl', hue: 30, saturation: -12, luminance: 8 }, { kind: 'tint', hue: 20, amount: 15 },
    { kind: 'biLevel', threshold: 65 }, { kind: 'clrRepl', to: { color: '#35667F' } },
    { kind: 'fillOverlay', blend: 'mult', fill: { kind: 'solid', color: '#F0DDB2', transparency: 15 } },
  ]);
  const plate = effectPicture(session, 'Imported colour modes', 1);
  const selector = {scope:'shape', page:2, shapeId:plate.id};
  const read = options => session.preview({view:'pptx-agent-ast',selector:{...selector,...options}});
  const first = read({limit:3});
  assert.deepEqual(first.pptx.shape.pictureEffects.items,plate.pictureEffects.slice(0,3));
  assert.throws(()=>read({offset:3,limit:2}),/snapshot/u);
  const view = read({offset:first.pptx.shape.pictureEffects.nextOffset, limit:2, snapshot:first.snapshot}).pptx.shape;
  assert.deepEqual(view.pictureEffects, { total:7, offset:3, nextOffset:5, items:plate.pictureEffects.slice(3, 5) });
});

test('PPTX-E192 keeps a native alpha-sensitive colour key on the selected drawing without rewriting any shared picture data', () => {
  const bytes = nativeChange('pptx', effectFixture, effectCommand('setImageTransparentColor', { color: '#ff00ff', sourceOpacity: 100 }),
    (session, archive, reopened) => {
      const picture = effectPicture(session);
      const peer = effectPicture(session, 'Local control');
      assert.deepEqual(picture.pictureEffects, [{ kind: 'clrChange', useAlpha: true, from: { color: '#FF00FF' },
        to: { color: '#FF00FF', transparency: 100 } }]);
      assert.equal(peer.pictureEffects, undefined);
      assert.equal(picture.resourceId, peer.resourceId);
      if (reopened) {
        const part = textRangeSlide(session).partPath;
        appearanceParts(archive, part);
        assert.match(packagePart(archive, part), /<a:clrChange\b[^>]*useA="1"[^>]*>.*?<a:clrTo>.*?<a:alpha val="0"/su);
      }
    });
  writeResult('pptx-24-transparent-colour.pptx', bytes);
});

test('PPTX-E192 changes and removes only the selected transparent key among existing colour effects', () => {
  const session = open('pptx', effectFixture);
  const named = 'Imported luminance plate';
  const source = effectPicture(session, named, 1).pictureEffects;
  const set = values => effectCommand('setImageTransparentColor', values, named, 1)(session);
  session.apply(set({ color: '#ff00ff', sourceOpacity: 50.196 }));
  assert.deepEqual(effectPicture(session, named, 1).pictureEffects[0].from, { color: '#FF00FF', transparency: 49.804 });
  session.apply(set({ color: '#4080c0' }));
  const amended = effectPicture(session, named, 1).pictureEffects;
  assert.equal(amended.length, source.length + 1);
  assert.deepEqual(amended.slice(1), source);
  session.apply(set({ color: null }));
  assert.deepEqual(effectPicture(session, named, 1).pictureEffects, source);
});

test('PPTX-E193 writes exact luminance, preserving authored contrast, crop, and neighboring colour effects', () => {
  const named = 'Imported luminance plate';
  const baseline = effectPicture(open('pptx', effectFixture), named, 1);
  const bytes = nativeChange('pptx', effectFixture, effectCommand('setImageLuminance', { brightness: -16.375 }, named, 1),
    (session, archive, reopened) => {
      const picture = effectPicture(session, named, 1);
      assert.deepEqual(picture.pictureEffects, baseline.pictureEffects.map(effect => effect.kind === 'lum' ? { ...effect, brightness: -16.375 } : effect));
      assert.deepEqual(picture.crop, baseline.crop);
      if (reopened) {
        const part = session.ast().presentation.slides[1].partPath;
        assert.match(packagePart(archive, part), /<a:lum bright="-16375" contrast="-20000"/u);
        appearanceParts(archive, part);
      }
    });
  writeResult('pptx-24-imported-brightness.pptx', bytes);
});

test('PPTX-E194 reopens an independent contrast adjustment alongside the native brightness value', () => {
  const brightness = effectCommand('setImageLuminance', { brightness: 20 });
  const contrast = effectCommand('setImageLuminance', { contrast: 30 });
  const bytes = nativeChange('pptx', effectFixture, session => ({ kind: 'document.batch', commands: [brightness(session), contrast(session)] }),
    (session, archive, reopened) => {
      assert.deepEqual(effectPicture(session).pictureEffects, [{ kind: 'lum', brightness: 20, contrast: 30 }]);
      if (reopened) {
        const part = textRangeSlide(session).partPath;
        assert.match(packagePart(archive, part), /<a:lum\b(?=[^>]*\bbright="20000")(?=[^>]*\bcontrast="30000")/u);
        appearanceParts(archive, part);
      }
    });
  writeResult('pptx-24-compound-luminance.pptx', bytes);
});

test('PPTX-E074 resets the explicit title transform to its inherited layout without changing content', () => {
  const original = open('pptx', 17);
  const slide = original.ast().presentation.slides[0];
  const layout = original.ast().presentation.layouts.find(part => part.partPath === slide.layout.partPath);
  const expected = layout.effectiveElements.find(shape => shape.placeholder?.type === 'title').bounds;
  assert.notDeepEqual(slide.elements[0].bounds, expected);
  nativeChange('pptx', 17, { kind: 'presentation.resetSlidePlaceholders', slideId: slide.id }, session => {
    const current = session.ast().presentation.slides[0];
    assert.equal(current.directElements[0].transformExplicit, false);
    assert.equal(current.elements[0].text, slide.elements[0].text);
    assert.deepEqual(current.elements[0].bounds, expected);
    assert.deepEqual(current.elements[2].bounds, slide.elements[2].bounds);
  });
});
test('PPTX-P067 reads independent portrait notes dimensions', () => {
  assert.deepEqual(slides(4).notesSize, { width: 6858000, height: 9144000 });
});
test('PPTX-P068 uses the presentation list order, including a hidden slide', () => {
  assert.deepEqual(slides(5).slides.map(slide => slide.id), ['256', '257', '258', '259', '260']);
});
test('PPTX-P069 distinguishes slide ID from physical slide part', () => {
  assert.deepEqual(slides(5).slides.slice(0, 2).map(slide => [slide.id, slide.partPath]), [['256', 'ppt/slides/slide1.xml'], ['257', 'ppt/slides/slide2.xml']]);
  const entries = unzipSync(readFileSync(fixture('pptx', 5)));
  const main = 'ppt/presentation.xml';
  const original = Buffer.from(entries[main]).toString();
  const xml = original.replace(/(<p:sldId\b[^>]*?) id="256" (r:id="[^"]+")/u, '$1 $2 id="256"');
  assert.ok(xml !== original, 'the relationship attribute is declared before the numeric ID');
  entries[main] = Buffer.from(xml);
  const reordered = engine.pptx('attribute-order.pptx', zipSync(entries));
  assert.equal(reordered.ast().presentation.slides[0].id, '256');
});
test('PPTX-P070 uses section IDs and includes their full ranges', () => {
  assert.deepEqual(slides(5).sections.map(section => [section.name, section.slideIds]), [
    ['Field checks', ['256', '257', '258']], ['Review window', ['259', '260']],
  ]);
});
test('PPTX-P071 reads the hidden flag, preserving physical order', () => {
  assert.deepEqual(slides(5).slides.map(slide => slide.hidden), [false, false, true, false, false]);
});
test('PPTX-P073 PPTX-P078 PPTX-P079 reads the print preferences, saved range, and loop flag in presProps.xml', () => {
  const data = slides(9);
  assert.deepEqual(data.printProperties, { printWhat: 'notes', colorMode: 'gray', frameSlides: true, printHiddenSlides: true, scaleToFitPaper: false });
  assert.deepEqual(data.showProperties.selection, { kind: 'range', start: 2, end: 4 });
  assert.equal(data.showProperties.loop, true);
  assert.equal(slides(5).showProperties.loop, false);
});
test('PPTX-P074 PPTX-P075 reads the active view and the layout of both normal view portions', () => {
  const view = slides(10).viewProperties;
  assert.equal(view.lastView, 'sldSorterView');
  assert.deepEqual(view.normalView, {
    horizontalSplitter: 'restored', verticalSplitter: 'minimized',
    showOutlineIcons: false, snapVerticalSplitter: true, preferSingleView: true,
    left: { percentage: 21, autoAdjust: false }, top: { percentage: 72, autoAdjust: true },
  });
});
test('PPTX-P076 PPTX-P081 reads independent sorter scale and normal view origin', () => {
  const view = slides(10).viewProperties;
  assert.deepEqual(view.sorterViewport, { variableScale: true, origin: { x: 100, y: 200 },
    scale: { x: { numerator: 3, denominator: 8 }, y: { numerator: 1, denominator: 2 } } });
  assert.deepEqual(view.slideViewport, { variableScale: false, origin: { x: -310, y: 620 },
    scale: { x: { numerator: 4, denominator: 5 }, y: { numerator: 4, denominator: 5 } } });
});
test('PPTX-P077 reads horizontal and vertical guide coordinates at native precision', () => {
  const view = slides(10).viewProperties;
  assert.equal(view.showGuides, true);
  assert.deepEqual(view.gridSpacing, { width: 914400, height: 457200 });
  assert.deepEqual(view.guides, [{ orientation: 'vertical', position: 1828800 }, { orientation: 'horizontal', position: 1220787.5 }]);
});
test('PPTX-E116 saves edited guide coordinates while preserving unrelated authored view properties', () => {
  const original = slides(10).viewProperties;
  const guides = [{ orientation: 'vertical', position: 2133600 }, original.guides[1]];
  const bytes = nativeChange('pptx', 10, { kind: 'presentation.setViewProperties', ...original, guides }, session => {
    assert.deepEqual(session.ast().presentation.viewProperties, { ...original, guides });
  });
  const xml = packagePart(bytes, 'ppt/viewProps.xml');
  assert.match(xml, /lastView="sldSorterView"/u);
  assert.match(xml, /<p:guide orient="vert" pos="1344"\s*\/>/u);
  assert.match(xml, /<p:guide orient="horz" pos="769"\s*\/>/u);
  writeResult('edited-guide.pptx', bytes);
});
test('PPTX-P080 distinguishes presenter, browser, and kiosk show settings', () => {
  assert.equal(slides(9).showProperties.mode, 'browse');
  assert.equal(slides(9).showProperties.showScrollbar, false);
  const parts = unzipSync(readFileSync(fixture('pptx', 9)));
  const props = 'ppt/presProps.xml';
  const original = Buffer.from(parts[props]).toString();
  for (const [mode, fragment] of [['present', '<p:present/>'], ['kiosk', '<p:kiosk restart="14500"/>']]) {
    parts[props] = Buffer.from(original.replace('<p:browse showScrollbar="0"/>', fragment));
    const data = engine.pptx('modes.pptx', zipSync(parts)).ast().presentation.showProperties;
    assert.equal(data.mode, mode);
    if (mode === 'kiosk') assert.equal(data.restartMilliseconds, 14500);
  }
});
test('PPTX-E308 PPTX-E309 edits the saved range and loop through the native AST and retains extensions and pen color transforms', () => {
  const relation = 'ppt/_rels/presentation.xml.rels';
  const part = 'ppt/presProps.xml';
  const input = readFileSync(fixture('pptx', 9));
  const bytes = nativeChange('pptx', 9, { kind: 'presentation.setShowProperties', selection: { kind: 'range', start: 3, end: 5 }, loop: false }, session => {
    const { showProperties, printProperties } = session.ast().presentation;
    assert.deepEqual(showProperties, { mode: 'browse', showScrollbar: false, showNarration: true, useTimings: false, showAnimation: true,
      loop: false, selection: { kind: 'range', start: 3, end: 5 }, penColor: '#336699' });
    assert.equal(printProperties.printWhat, 'notes');
  });
  const result = packagePart(bytes, part);
  assert.match(result, /<p:sldRg st="3" end="5"\s*\/>/u);
  assert.match(result, /<a:shade val="80000"\s*\/>/u);
  assert.match(result, /p15:chartTrackingRefBased val="1"/u);
  assert.equal(packagePart(bytes, relation), packagePart(input, relation));
  assert.equal(packagePart(bytes, 'ppt/presentation.xml'), packagePart(input, 'ppt/presentation.xml'));
  writeResult('slide-native-show-settings.pptx', bytes);
});
test('Migrates legacy show properties and creates the native presProps relationship when needed', () => {
  const parts = unzipSync(readFileSync(fixture('pptx', 9)));
  const props = 'ppt/presProps.xml';
  const main = 'ppt/presentation.xml';
  const relation = 'ppt/_rels/presentation.xml.rels';
  const contentTypes = '[Content_Types].xml';
  const show = Buffer.from(parts[props]).toString().match(/<p:showPr\b.*?<\/p:showPr>/us)[0];
  parts[main] = Buffer.from(Buffer.from(parts[main]).toString().replace('</p:presentation>', show + '</p:presentation>'));
  parts[relation] = Buffer.from(Buffer.from(parts[relation]).toString().replace(/<Relationship\b[^>]*?\/presProps"[^>]*?\/>/u, ''));
  parts[contentTypes] = Buffer.from(Buffer.from(parts[contentTypes]).toString().replace(/<Override\b[^>]*?\/presProps\.xml"[^>]*?\/>/u, ''));
  delete parts[props];
  const session = engine.pptx('legacy-settings.pptx', zipSync(parts));
  assert.equal(session.ast().presentation.showProperties.mode, 'browse');
  session.apply({ kind: 'presentation.setShowProperties', mode: 'kiosk', restartMilliseconds: 24600 });
  const saved = session.serialize();
  assert.doesNotMatch(packagePart(saved, main), /<p:showPr/u);
  assert.match(packagePart(saved, props), /<p:kiosk restart="24600"\s*\/>/u);
  assert.match(packagePart(saved, relation), /\/presProps" Target="presProps\.xml"/u);
  assert.equal(engine.pptx('reopened.pptx', saved).ast().presentation.showProperties.restartMilliseconds, 24600);
});
test('PPTX-E306 PPTX-E307 writes custom show sequences in arbitrary page order', () => {
  const source = slides(9);
  const slideIds = [source.slides[4].id, source.slides[1].id, source.slides[4].id, source.slides[0].id];
  const bytes = nativeChange('pptx', 9, { kind: 'presentation.addCustomShow', name: 'Commissioning', slideIds }, session => {
    const { customShows } = session.ast().presentation;
    assert.deepEqual(customShows.find(item => item.name === 'Commissioning').slideIds, slideIds);
    assert.deepEqual(customShows.find(item => item.name === 'Short briefing').slideIds, source.customShows[0].slideIds);
  });
  const session = engine.pptx('new-show.pptx', bytes);
  const { id } = session.ast().presentation.customShows.find(item => item.name === 'Commissioning');
  const updated = [slideIds[1], slideIds[0], slideIds[1]];
  session.apply({ kind: 'presentation.updateCustomShow', customShowId: id, name: 'Updated commissioning', slideIds: updated });
  session.apply({ kind: 'presentation.setShowProperties', selection: { kind: 'customShow', id } });
  const { presentation } = engine.pptx('updated-show.pptx', session.serialize()).ast();
  assert.deepEqual(presentation.customShows.find(show => show.id === id).slideIds, updated);
  assert.equal(presentation.customShows.find(show => show.id === id).name, 'Updated commissioning');
  assert.deepEqual(presentation.showProperties.selection, { kind: 'customShow', id });
  session.apply({ kind: 'presentation.deleteCustomShow', customShowId: id });
  assert.deepEqual(engine.pptx('deleted-show.pptx', session.serialize()).ast().presentation.showProperties.selection, { kind: 'all' });
});
test('PPTX-P072 reads the non-contiguous custom show list in playback order', () => {
  assert.deepEqual(slides(5).customShows.map(show => [show.name, show.slideIds]), [['Short briefing', ['256', '259', '260']]]);
});
test('PPTX-P089 links original slide to the corresponding layout part', () => {
  const deck = slides(4);
  const layout = deck.layouts.find(layout => layout.partPath === 'ppt/slideLayouts/slideLayout6.xml');
  assert.ok(layout);
  assert.ok(deck.slides.every(slide => slide.layout.partPath === layout.partPath));
});
test('PPTX-P090 links layout to its original slide master', () => {
  const deck = slides(4);
  const layout = deck.layouts.find(layout => layout.partPath === deck.slides[0].layout.partPath);
  assert.equal(layout.master.partPath, 'ppt/slideMasters/slideMaster1.xml');
  assert.equal(deck.slides[0].master.partPath, layout.master.partPath);
});
test('PPTX-P091 links the slide master to its theme and scheme colors', () => {
  const deck = slides(4);
  const master = deck.masters.find(master => master.partPath === deck.slides[0].master.partPath);
  assert.equal(master.theme.partPath, 'ppt/slideMasters/theme/theme2.xml');
  assert.match(master.theme.colors.accent1, /^#[A-F0-9]{6}$/iu);
});
test('PPTX-P102 associates speaker notes with the hidden slide', () => {
  assert.match(slides(5).slides[2].notes.text, /Speaker note 3 \/ Hidden verification slide/u);
  assert.equal(slides(5).slides[2].notes.partPath, 'ppt/notesSlides/notesSlide3.xml');
});
test('PPTX-P119 recognizes a picture as a distinct node in its host shape tree', () => {
  assert.deepEqual(slides(6).slides[0].elements.filter(element => element.type === 'image').map(element => element.id), ['5']);
});
test('PPTX-P120 distinguishes table and chart frames in the shape tree', () => {
  const deck = slides(7);
  assert.deepEqual(deck.slides.map(slide => slide.elements.at(-1).type), ['table', 'chart', 'chart']);
  assert.ok(deck.slides.every(slide => 'graphicUri' in slide.elements.at(-1)));
});
test('PPTX-P121 retains children under the group rather than flattening them', () => {
  const group = slides(2).slides[2].elements.find(element => element.type === 'group');
  assert.equal(group.id, '8');
  assert.deepEqual(group.children.map(element => element.id), ['5', '6']);
});
test('PPTX-P124 reads overlapping shapes in their authored stacking order', () => {
  assert.deepEqual(slides(2).slides[0].elements.map(element => element.id), ['9', '2', '3', '4', '5', '6', '7', '8']);
});
test('PPTX-P128 reads the native EMU position of the rotated object', () => {
  const { x, y } = slides(2).slides[1].elements.find(element => element.id === '6').bounds;
  assert.deepEqual([x, y], [6019800, 2781300]);
});
test('PPTX-P129 reads the native width and height before rotation', () => {
  const { width, height } = slides(2).slides[1].elements.find(element => element.id === '6').bounds;
  assert.deepEqual([width, height], [3371850, 990600]);
});
test('PPTX-P130 converts the stored drawing rotation into 22 degrees', () => {
  assert.equal(slides(2).slides[1].elements.find(element => element.id === '6').rotation, 22);
});
test('PPTX-P171 resolves the embedded PNG relationship and keeps its bytes', () => {
  const presentation = open('pptx', 6);
  const picture = presentation.preview({ resourceUrlBuilder: String }).presentation.slides[0].elements.find(element => element.type === 'image');
  assert.equal(picture.resourceId, 'ppt/media/image.png');
  assert.match(picture.relationshipId, /^R/u);
  const asset = unzipSync(readFileSync(fixture('pptx', 6)))[picture.resourceId];
  assert.deepEqual(Buffer.from(asset).subarray(0, 8), Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]));
});
test('PPTX-P184 reads the cache order and numeric series values', () => {
  const chart = slides(7).slides[1].elements.find(element => element.type === 'chart');
  assert.deepEqual(chart.series.map(series => series.categories), [
    ['North Pier', 'Outer Bay', 'Tide Beacon'], ['North Pier', 'Outer Bay', 'Tide Beacon'],
  ]);
  assert.deepEqual(chart.series.map(series => series.values), [[42, 38, 50], [40, 35, 46]]);
});
test('PPTX-P183 reads native chart formulas for a series name, categories and values', () => {
  const chart = slides(7).slides[1].elements.find(element => element.type === 'chart');
  const source = chart.series[0];
  assert.deepEqual([source.nameFormula, source.categoryFormula, source.valueFormula], [
    "'Chart Data'!$B$1", "'Chart Data'!$A$2:$A$4", "'Chart Data'!$B$2:$B$4",
  ]);
});
test('PPTX-P185 resolves the chart relationship to the actual nested XLSX package', () => {
  const chart = slides(7).slides[1].elements.find(element => element.type === 'chart');
  assert.deepEqual(chart.sourceWorkbook, { kind: 'embedded', relationshipId: 'rId1', partPath: 'ppt/embeddings/fixture-chart-1.xlsx' });
  const nested = unzipSync(readFileSync(fixture('pptx', 7)))[chart.sourceWorkbook.partPath];
  assert.deepEqual([...nested.subarray(0, 4)], [80, 75, 3, 4]);
});
test('PPTX native chart edit keeps the embedded workbook, shared categories, and both caches in sync', () => {
  const chartOf = session => session.ast().presentation.slides[1].elements.find(element => element.type === 'chart');
  const change = session => {
    const chart = chartOf(session);
    assert.equal(chart.editableData, true);
    return { kind: 'presentation.setChartData', slideId: session.ast().presentation.slides[1].id, shapeId: chart.id,
      series: [
        { index: 0, name: 'QA readings', categories: ['QA pier', 'Outer Bay', 'Tide Beacon'], values: [137, 38, 50] },
        { index: 1, categories: ['North Pier', 'Outer Bay', 'Tide Beacon'], values: [40, 35, 46] },
      ] };
  };
  const bytes = nativeChange('pptx', 7, change, session => {
    const chart = chartOf(session);
    assert.equal(chart.series[0].name, 'QA readings');
    assert.deepEqual(chart.series[0].values, [137, 38, 50]);
    assert.deepEqual(chart.series.map(series => series.categories[0]), ['QA pier', 'QA pier']);
  });
  const parts = unzipSync(bytes);
  const nested = createXlsxDocumentSession('chart.xlsx', parts['ppt/embeddings/fixture-chart-1.xlsx']);
  const snapshot = nested.ast().preview.workbook.sheets[0];
  assert.equal(cell(snapshot, 'A2').value, 'QA pier');
  assert.equal(cell(snapshot, 'B1').value, 'QA readings');
  assert.equal(cell(snapshot, 'B2').rawValue, '137');
  assert.equal(cell(snapshot, 'C2').rawValue, '40');
  assert.deepEqual(parts['ppt/embeddings/fixture-chart-2.xlsx'],
    unzipSync(readFileSync(fixture('pptx', 7)))['ppt/embeddings/fixture-chart-2.xlsx']);
  writeResult('chart-data.pptx', bytes);
});

const linkShape = session => session.ast().presentation.slides[0].elements.find(item => item.name === 'Public inert help link');
const sourcePptxLink = 'https://example.com/';
function shapeLinkCommand(session, action, event = 'click') {
  return { kind: 'presentation.setShapeAction', slideId: session.ast().presentation.slides[0].id,
    shapeId: linkShape(session).id, event, action };
}
const idOfSlideTwo = session => session.ast().presentation.slides[1].id;
test('PPTX-P125 preserves the source shape name independently of its visible text and hyperlink', () => {
  const session = open('pptx', 6);
  const shape = linkShape(session);
  assert.equal(shape.id, '6');
  assert.equal(shape.name, 'Public inert help link');
  assert.notEqual(shape.text, shape.name);
  assert.match(packagePart(readFileSync(fixture('pptx', 6)), 'ppt/slides/slide1.xml'), /name="Public inert help link"/u);
});
test('PPTX-P228 parses an object click action separately from text-run links', () => {
  const shape = linkShape(open('pptx', 6));
  assert.equal(shape.clickAction.kind, 'external');
  assert.equal(shape.clickAction.relationshipId, 'R799eee81635e4b9f');
  assert.ok(!shape.textBody.paragraphs.some(paragraph => paragraph.runs.some(run => run.hyperlink)));
});
test('PPTX-R016 searches the native slide tree for individual matches across runs, nested shapes and tables', async () => {
  const read = await reader('pptx', 12);
  const query = 'calibration Ω-17';
  const { matches } = await read({ view: 'search', query });
  assert.deepEqual(matches.map(({ page, name, offset, length }) => [page, name, offset, length]), [
    [16, 'Grouped calibration note', 12, query.length], [16, 'Grouped calibration note', 31, query.length],
    [18, 'Hidden appendix results', 0, query.length],
  ]);
  assert.equal(matches[0].paragraph, 0);
  assert.equal(matches[2].cell, matches[2].shape + ':cell:1:1');
  assert.deepEqual((await read({ view: 'search', query, page: 18 })).matches, [matches[2]]);
  assert.deepEqual((await read({ view: 'search', query, page: 1 })).matches, []);
});

test('PPTX-P235/P236 retains native object order and writes a decorative marker from the live AST', async () => {
  const sample = 52;
  const session = open('pptx', sample);
  try {
    const before = session.ast();
    const slide = before.presentation.slides[0];
    const ids = ['7', '2', '3', '4', '5', '6'];
    assert.deepEqual(slide.elements.map(shape => shape.id), ids);
    const target = slide.elements.find(shape => shape.id === '2');
    const result = session.apply({ kind: 'presentation.setShapeDecorative', slideId: slide.id, shapeId: target.id, decorative: true });
    assert.ok(result.changed);
    assert.strictEqual(session.ast().source, before.source);
    assert.strictEqual(session.ast().presentation.slides[1], before.presentation.slides[1]);
    assert.equal(session.ast().presentation.slides[0].elements[1].decorative, true);
    const bytes = session.save();
    const reopened = createPptxDocumentSession('review-order-and-decoration.pptx', bytes);
    try {
      const page = reopened.ast().presentation.slides[0];
      assert.deepEqual(page.elements.map(shape => shape.id), ids);
      assert.equal(page.elements[1].decorative, true);
      assert.match(packagePart(bytes, slide.partPath), /<adec:decorative\b[^>]+val="1"/u);
      const original = unzipSync(readFileSync(fixture('pptx', sample)));
      const written = unzipSync(bytes);
      assert.deepEqual(Object.keys(written).filter(part => !Buffer.from(written[part]).equals(original[part])), [slide.partPath]);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      writeResult('pptx-52-native-reading-order-and-decoration-reopened.pptx', bytes);
    } finally { reopened.close(); }
  } finally { session.close(); }
});

test('PPTX-E133 PPTX-E134 replaces every authored occurrence while preserving original run attributes and relationships', () => {
  const source = open('pptx', 13);
  const part = 'ppt/slides/slide1.xml';
  const relationships = 'ppt/slides/_rels/slide1.xml.rels';
  const original = source.serialize();
  const first = source.ast().presentation.slides[0];
  const get = (slide, name) => slide.elements.find(shape => shape.name === name);
  const textShape = get(first, 'Mixed run note');
  const originalProperties = textShape.textBody.paragraphs[0].runs.map(({ text, ...properties }) => properties);
  const paragraphs = session => get(session.ast().presentation.slides[0], 'Mixed run note').textBody.paragraphs;
  const before = revision => packagePart(revision, part).match(/<a:rPr\b[^>]*(?:\/>|>[\s\S]*?<\/a:rPr>)/gu);
  const bytes = nativeChange('pptx', 13, { kind: 'presentation.replaceText', search: 'calibration', replacement: 'Verification' },
    (session, _, reopened) => {
      const slides = session.ast().presentation.slides;
      assert.deepEqual(paragraphs(session)[0].runs.map(run => run.text),
        ['Before ', 'Verification', ' / ', 'Verification after','\n','Calibration cached field']);
      assert.deepEqual(paragraphs(session)[0].runs.map(({ text, ...properties }) => properties), originalProperties);
      assert.equal(paragraphs(session)[1].text, 'Signed by the field technician.');
      assert.equal(get(slides[0], 'Reference label with text lock').text, 'Calibration controlled label');
      assert.equal(slides[1].hidden, true);
      assert.equal(slides[1].elements.find(shape => shape.type === 'group').children[0].text, 'Verification worksheet');
      assert.equal(get(slides[2], 'Approval table').rows[1].cells[1].text, 'Verification accepted');
      assert.equal(get(slides[2], 'Approval table').rows[1].cells[1].textBody.paragraphs[0].runs[0].bold, true);
      if (reopened) {
        const saved = session.serialize();
        assert.deepEqual(before(saved), before(original));
        assert.equal(packagePart(saved, relationships), packagePart(original, relationships));
        assert.match(packagePart(saved, part), /type="slidenum"[\s\S]*?<a:t>Calibration cached field<\/a:t>/u);
      }
    });
  writeResult('pptx-replace-native-runs.pptx', bytes);
  source.apply({ kind: 'presentation.replaceText', search: 'Calibration', replacement: 'Probe', all: false });
  assert.equal(paragraphs(source)[0].text, 'Before Probe / Calibration after\nCalibration cached field');
  assert.equal(source.apply({ kind: 'presentation.replaceText', search: 'Never appears', replacement: 'unused' }).changed, false);
});

test('PPTX-P231 retains the original external action target from the owning slide relationships', () => {
  const shape = linkShape(open('pptx', 6));
  assert.equal(shape.clickAction.target, sourcePptxLink);
  assert.match(packagePart(readFileSync(fixture('pptx', 6)), 'ppt/slides/_rels/slide1.xml.rels'), /Target="https:\/\/example\.com\/" TargetMode="External"/u);
});
test('PPTX-E205 edits title and descriptive alternative text without changing shape text or links', () => {
  const title = 'Maintenance portal';
  const description = 'Button for the inspection checklist';
  const bytes = nativeChange('pptx', 6, session => ({
    kind: 'presentation.setShapeAltText', slideId: session.ast().presentation.slides[0].id,
    shapeId: linkShape(session).id, title, description,
  }), session => {
    const shape = linkShape(session);
    assert.equal(shape.title, title);
    assert.equal(shape.description, description);
    assert.equal(shape.clickAction.target, sourcePptxLink);
  });
  assert.match(packagePart(bytes, 'ppt/slides/slide1.xml'), /title="Maintenance portal" descr="Button for the inspection checklist"/u);
  writeResult('slide-alternative-text.pptx', bytes);
});
test('PPTX-P126 reads both attributes and keeps existing alternative text through an unrelated shape edit', () => {
  const entries = unzipSync(readFileSync(fixture('pptx', 6)));
  const part = 'ppt/slides/slide1.xml';
  const xml = Buffer.from(entries[part]).toString();
  entries[part] = Buffer.from(xml.replace('name="Public inert help link"', 'name="Public inert help link" title="Help entry" descr="Opens the maintenance reference"'));
  const session = engine.pptx('alt-text.pptx', zipSync(entries));
  const shape = linkShape(session);
  assert.equal(shape.title, 'Help entry');
  assert.equal(shape.description, 'Opens the maintenance reference');
  session.apply({ kind: 'presentation.setShapeHidden', slideId: session.ast().presentation.slides[0].id, shapeId: shape.id, hidden: true });
  const saved = linkShape(engine.pptx('alt-text.pptx', session.serialize()));
  assert.equal(saved.description, shape.description);
  assert.equal(saved.title, shape.title);
});
const accessDrawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const accessPresentation = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const accessDecorative = 'http://schemas.microsoft.com/office/drawing/2017/decorative';
const accessMarkUri = '{C183D7F6-B498-43B3-948B-1728B52AA6E4}';
const accessChildren = (node, namespace, name) => node?.children.filter(child => child.kind === 'element'
  && child.name.namespaceUri === namespace && (name === undefined || child.name.localName === name)) ?? [];
const accessAttribute = (element, name) => element?.attributes.find(attr => attr.name.namespaceUri === '' && attr.name.localName === name)?.value;
const accessId = shape => accessAttribute(accessChildren(accessChildren(shape, accessPresentation)[0], accessPresentation, 'cNvPr')[0], 'id');
const accessTree = xml => {
  const root = accessChildren(parseOoxmlXml(xml), accessPresentation, 'sld')[0];
  return accessChildren(accessChildren(root, accessPresentation, 'cSld')[0], accessPresentation, 'spTree')[0];
};
const accessSlides = session => session.ast().presentation.slides;
const accessOrder = elements => elements.map(({ id }) => id).join(',');
const accessShape = (session, page, id) => accessSlides(session)[page - 1].elements.find(shape => shape.id === id);
const accessPart = page => 'ppt/slides/slide' + page + '.xml';
function accessArchiveChanged(original, changed, page) {
  const a = unzipSync(original), b = unzipSync(changed);
  assert.deepEqual(Object.keys(b).sort(), Object.keys(a).sort());
  assert.deepEqual(Object.keys(a).filter(id => !Buffer.from(a[id]).equals(Buffer.from(b[id]))), [accessPart(page)]);
}
test('PPTX-E206 preserves placement-scoped alt text, click links and native extension siblings when changing the marker', () => {
  const path = fixture('pptx', 27);
  const original = readFileSync(path);
  const source = open('pptx', 27);
  assert.equal(accessShape(source, 1, '99').decorative, true);
  assert.equal(accessShape(source, 1, '23').decorative, true);
  assert.equal(accessShape(source, 2, '58').decorative, false);
  assert.equal(accessShape(source, 3, '23').decorative, undefined);
  assert.equal(accessShape(source, 3, '23').resourceId, accessShape(source, 1, '23').resourceId);
  for (const [page, id, decorative, suffix] of [[1, '23', false, 'decorative-off'], [2, '58', true, 'decorative-on'], [3, '23', true, 'decorative-create']]) {
    const before = accessShape(source, page, id);
    const saved = nativeChange('pptx', 27, { kind: 'presentation.setShapeDecorative', slideId: accessSlides(source)[page - 1].id, shapeId: id, decorative },
      session => {
        const result = accessShape(session, page, id);
        assert.equal(result.decorative, decorative);
        for (const key of ['title', 'description', 'clickAction', 'bounds', 'resourceId']) assert.deepEqual(result[key], before[key]);
        assert.equal(accessOrder(accessSlides(session)[page - 1].elements), accessOrder(accessSlides(source)[page - 1].elements));
      });
    accessArchiveChanged(original, saved, page);
    const shape = tree => accessChildren(tree, accessPresentation).find(node => accessId(node) === id);
    const mask = tree => {
      const identity = accessChildren(accessChildren(shape(tree), accessPresentation)[0], accessPresentation, 'cNvPr')[0];
      assert.equal(accessAttribute(identity, 'decorative'), undefined);
      const list = accessChildren(identity, accessDrawing, 'extLst')[0];
      const extension = accessChildren(list, accessDrawing, 'ext').find(node => accessAttribute(node, 'uri') === accessMarkUri);
      const [value] = accessChildren(extension, accessDecorative, 'decorative');
      if (extension) list.children.splice(list.children.indexOf(extension), 1);
      return accessAttribute(value, 'val');
    };
    const beforeTree = accessTree(packagePart(original, accessPart(page)));
    const afterTree = accessTree(packagePart(saved, accessPart(page)));
    assert.equal(mask(beforeTree), [null, 'true', '0'][page] ?? undefined);
    assert.equal(mask(afterTree), decorative ? '1' : '0');
    assert.deepEqual(afterTree, beforeTree);
    writeResult('pptx-27-native-' + suffix + '.pptx', saved);
  }
  const session = open('pptx', 27);
  const command = { kind: 'presentation.setShapeDecorative', slideId: accessSlides(session)[2].id, shapeId: '23', decorative: true };
  assert.throws(() => session.apply({ ...command, decorative: null }), /boolean/u);
  assert.throws(() => session.apply({ ...command, shapeId: '123456' }), /not found/u);
  assert.equal(session.state().dirty, false);
  session.apply(command);
  session.undo();
  assert.equal(accessShape(session, 3, '23').decorative, undefined);
  assert.equal(packagePart(session.serialize(), accessPart(3)), packagePart(original, accessPart(3)));
});
test('PPTX-E207 uses native sibling order, preserves nested groups and crosses unnumbered decorative objects', () => {
  const original = readFileSync(fixture('pptx', 27));
  const source = open('pptx', 27);
  const cases = [
    { page: 1, id: '22', anchor: '43', order: '66,29,99,22,43,23,59', suffix: 'overlap' },
    { page: 2, id: '82', anchor: '27', order: '66,29,99,82,27,74,36,58,53', suffix: 'disjoint' },
  ];
  for (const { page, id, anchor, order, suffix } of cases) {
    const saved = nativeChange('pptx', 27, { kind: 'presentation.reorderShape', slideId: accessSlides(source)[page - 1].id,
      shapeId: id, relativeToShapeId: anchor, placement: 'before' },
    session => assert.equal(accessOrder(accessSlides(session)[page - 1].elements), order));
    accessArchiveChanged(original, saved, page);
    const previous = accessTree(packagePart(original, accessPart(page)));
    const edited = accessTree(packagePart(saved, accessPart(page)));
    const siblings = tree => accessChildren(tree, accessPresentation).filter(node => accessId(node) !== undefined);
    assert.equal(siblings(edited).map(accessId).join(','), order);
    const [moving] = siblings(previous).filter(node => accessId(node) === id);
    const [neighbor] = siblings(previous).filter(node => accessId(node) === anchor);
    previous.children.splice(previous.children.indexOf(moving), 1);
    previous.children.splice(previous.children.indexOf(neighbor), 0, moving);
    assert.deepEqual(edited, previous, 'native ordering keeps each original object and its descendants in their drawing parent');
    writeResult('pptx-27-native-' + suffix + '.pptx', saved);
  }
  const slideId = accessSlides(source)[0].id;
  const change = { kind: 'presentation.reorderShape', slideId, shapeId: '22', relativeToShapeId: '54', placement: 'before' };
  assert.throws(() => source.apply(change), /same drawing parent/u);
  assert.throws(() => source.apply({ ...change, relativeToShapeId: '43', placement: 'between' }), /before or after/u);
  assert.equal(source.state().dirty, false);
});
const pptx28Table = (session, index = 0) => accessSlides(session)[index].elements.find(({ type }) => type === 'table');
const pptx28Rows = [3810301,3810302,3810303,3810304,3810305];
const pptx28Columns = [4821401,4821402,4821403,4821404,4821405];
const pptx28Link = 'https://example.org/valves/inspection-register';
function pptx28MergeSummary(table) {
  return table.rows.flatMap(row => row.cells.filter(cell => !cell.horizontalMerge && !cell.verticalMerge
    && (cell.rowSpan > 1 || cell.columnSpan > 1)).map(cell => [cell.row, cell.column, cell.rowSpan, cell.columnSpan]));
}
test('PPTX-E223 inserts a native standalone table with the interoperable table graphic URI', () => {
  const original = readFileSync(fixture('pptx', 28));
  const staging = open('pptx', 28);
  const authored = staging.ast();
  const slideId = accessSlides(staging)[1].id;
  const change = { kind: 'presentation.addTable', slideId, rows: 2, columns: 2,
    bounds: { x: 1828800, y: 1234440, width: 4000001, height: 2606041 },
    cells: [[' Valve ', 'Flow'], [' P17 ', '']] };
  assert.throws(() => staging.apply({ ...change, cells: [['incomplete']] }), /exactly 2 rows/u);
  staging.apply(change);
  assert.equal(staging.ast().source, authored.source, 'Table insertion must preserve the authored AST source');
  assert.equal(accessSlides(staging)[0], authored.presentation.slides[0]);
  const staged = pptx28Table(staging, 1);
  assert.equal(staged.meta.dirtyState, 'created');
  assert.deepEqual(staged.columns.map(column => column.width), [2000001, 2000000]);
  assert.deepEqual(staged.rows.map(row => row.height), [1303021, 1303020]);
  staging.apply({ kind: 'presentation.setTableCellText', slideId, shapeId: staged.id,
    cellId: staged.rows[1].cells[1].id, paragraphs: [{ runs: [{ text: 'Verified' }] }] });
  assert.equal(accessSlides(staging)[1].directElements.find(shape => shape.id === staged.id), pptx28Table(staging, 1));
  const stagedArchive = staging.serialize();
  assert.match(packagePart(stagedArchive, accessPart(2)), /<a:t> Valve <\/a:t>/u);
  assert.deepEqual(pptx28Table(engine.pptx('staged-table.pptx', stagedArchive), 1).rows.map(row => row.cells.map(cell => cell.text)),
    [[' Valve ', 'Flow'], [' P17 ', 'Verified']]);
  const inserted = nativeChange('pptx', 28, session => ({
    kind: 'presentation.addTable', slideId: accessSlides(session)[1].id, rows: 3, columns: 4,
    bounds: { x: 1828800, y: 1234440, width: 7559040, height: 2606040 },
  }), session => {
    const table = pptx28Table(session, 1);
    assert.deepEqual(table.rows.map(row => [row.height, row.cells.length]), [[868680,4],[868680,4],[868680,4]]);
    assert.deepEqual(table.columns.map(column => column.width), [1889760,1889760,1889760,1889760]);
    assert.ok(table.rows.every(row => row.cells.every(cell => cell.text === '')));
  });
  accessArchiveChanged(original, inserted, 2);
  const slide = packagePart(inserted, accessPart(2));
  assert.match(slide, /<a:graphicData uri="http:\/\/schemas\.openxmlformats\.org\/drawingml\/2006\/table"><a:tbl>/u);
  assert.match(slide, /<a:tableStyleId>\{5C22544A-7EE6-4342-B048-85BDC9FD1C3A\}<\/a:tableStyleId>/u);
  writeResult('pptx-28-native-e223.pptx', inserted);
  const reopened = engine.pptx('native-table.pptx', inserted);
  const table = pptx28Table(reopened, 1);
  reopened.apply({ kind: 'presentation.setTableCellText', slideId: accessSlides(reopened)[1].id, shapeId: table.id,
    cellId: table.rows[0].cells[0].id, paragraphs: [{ runs: [{ text: 'Witness recorded' }] }] });
  assert.equal(pptx28Table(engine.pptx('native-table.pptx', reopened.serialize()), 1).rows[0].cells[0].text, 'Witness recorded');
});
test('PPTX-E223 inserts into a slide whose existing drawings declare their namespaces locally', () => {
  const source = open('pptx', 36);
  const slideId = accessSlides(source)[1].id;
  const authored = source.ast();
  source.apply({ kind: 'presentation.addTable', slideId, rows: 1, columns: 2,
    bounds: { x: 1200000, y: 1700000, width: 3400000, height: 1200000 },
    cells: [['North', 'Station']] });
  assert.equal(source.ast().source, authored.source);
  const bytes = source.serialize();
  assert.match(packagePart(bytes, accessPart(2)), /<p:graphicFrame[^>]+xmlns:a=/u);
  assert.deepEqual(pptx28Table(engine.pptx('local-namespaces.pptx', bytes), 1).rows[0].cells.map(cell => cell.text),
    ['North', 'Station']);
});
test('PPTX-E224/E225 edit a copied group table using the copied track identities', () => {
  const source = open('pptx', 28);
  const slide = () => accessSlides(source)[0];
  const { id: slideId } = slide();
  const apply = (kind, fields) => source.apply({ kind: `presentation.${kind}`, slideId, ...fields });
  const second = slide().elements.find(shape => shape.type === 'shape' && !shape.locks?.noGrp);
  apply('addTable', { shapeId: '90', rows: 3, columns: 3,
    bounds: { x: 1200000, y: 1700000, width: 3400000, height: 1200000 } });
  const originalTable = slide().elements.find(shape => shape.id === '90');
  apply('groupShapes', { shapeIds: [originalTable.id, second.id], name: 'Valve handover group' });
  const group = slide().elements.find(shape => shape.name === 'Valve handover group');
  apply('duplicateShape', { shapeId: group.id, name: 'Copied valve handover group' });
  const copy = slide().elements.find(shape => shape.name === 'Copied valve handover group');
  const copiedTable = copy.children.find(shape => shape.type === 'table');
  assert.equal(copiedTable.rows[1].id, `${copiedTable.id}:row:1`);
  assert.equal(copiedTable.columns[1].id, `${copiedTable.id}:column:1`);
  apply('insertTableRow', { shapeId: copiedTable.id, referenceRowId: copiedTable.rows[1].id, position: 'after' });
  apply('insertTableColumn', { shapeId: copiedTable.id, referenceColumnId: copiedTable.columns[1].id, position: 'after' });
  const updated = slide().elements.find(shape => shape.id === copy.id).children.find(shape => shape.id === copiedTable.id);
  assert.equal(slide().directElements.find(shape => shape.id === copy.id).children.find(shape => shape.id === copiedTable.id), updated);
  const cold = accessSlides(engine.pptx('copied-table-tracks.pptx', source.serialize()))[0];
  const reopened = cold.elements.find(shape => shape.id === copy.id).children.find(shape => shape.id === copiedTable.id);
  const unchanged = cold.elements.find(shape => shape.id === group.id).children.find(shape => shape.id === originalTable.id);
  assert.deepEqual([reopened.rows.length, reopened.columns.length, unchanged.rows.length, unchanged.columns.length], [4, 4, 3, 3]);
  assert.deepEqual(pptx28MergeSummary(reopened), pptx28MergeSummary(updated));
});
test('PPTX-E224 inserts a blank row through a merged region and persists one fresh native row identity', () => {
  const original = readFileSync(fixture('pptx', 28));
  let newId;
  const inserted = nativeChange('pptx', 28, session => {
    const table = pptx28Table(session);
    return { kind: 'presentation.insertTableRow', slideId: accessSlides(session)[0].id,
      shapeId: table.id, referenceRowId: table.rows[1].id, position: 'after' };
  }, session => {
    const table = pptx28Table(session);
    newId ??= table.rows[2].nativeId;
    assert.ok(Number.isInteger(newId) && !pptx28Rows.includes(newId));
    assert.deepEqual(table.rows.map(row => row.nativeId), [3810301,3810302,newId,3810303,3810304,3810305]);
    assert.deepEqual(table.rows.map(row => row.height), [57,74,74,69,65,67].map(value => value * 9525));
    assert.equal(table.bounds.height, 3867150);
    assert.ok(table.rows[2].cells.every(cell => cell.text === ''));
    assert.deepEqual(pptx28MergeSummary(table), [[0,1,1,2],[1,1,3,2],[4,0,2,1]]);
  });
  accessArchiveChanged(original, inserted, 1);
  writeResult('pptx-28-native-e224.pptx', inserted);
});
test('PPTX-E225 inserts a native column with conserved width and fresh identity through both authored spans', () => {
  const original = readFileSync(fixture('pptx', 28));
  let newId;
  const inserted = nativeChange('pptx', 28, session => {
    const table = pptx28Table(session);
    return { kind: 'presentation.insertTableColumn', slideId: accessSlides(session)[0].id,
      shapeId: table.id, referenceColumnId: table.columns[1].id, position: 'after' };
  }, session => {
    const table = pptx28Table(session);
    newId ??= table.columns[2].nativeId;
    assert.ok(Number.isInteger(newId) && !pptx28Columns.includes(newId));
    assert.deepEqual(table.columns.map(column => column.nativeId), [4821401,4821402,newId,4821403,4821404,4821405]);
    assert.deepEqual(table.columns.map(column => column.width), [176,85,85,178,135,148].map(value => value * 9525));
    assert.equal(table.bounds.width, 7686675);
    assert.ok(table.rows.every(row => row.cells.length === 6 && row.cells[2].text === ''));
    assert.deepEqual(pptx28MergeSummary(table), [[0,1,1,3],[1,1,2,3],[3,0,2,1]]);
  });
  accessArchiveChanged(original, inserted, 1);
  writeResult('pptx-28-native-e225.pptx', inserted);
});
for (const config of [
  { item: 'E226', axis: 'Row', key: 'rowId', gone: ['V-31','N. Chen','09:25'], shape: [4,5], height: 2457450,
    merges: [[0,1,1,2],[1,1,1,2],[2,0,2,1]], rows: [3810301,3810303,3810304,3810305], columns: pptx28Columns },
  { item: 'E227', axis: 'Column', key: 'columnId', gone: ['Tag set','Sign-off'], shape: [5,4], height: 3162300,
    merges: [[1,1,2,1],[3,0,2,1]], rows: pptx28Rows, columns: [4821401,4821403,4821404,4821405] },
]) {
  test('PPTX-' + config.item + ' deletes the selected track and promotes merged content with its styling and link', () => {
    const original = readFileSync(fixture('pptx', 28));
    const removed = nativeChange('pptx', 28, session => {
      const table = pptx28Table(session);
      return { kind: 'presentation.deleteTable' + config.axis, slideId: accessSlides(session)[0].id,
        shapeId: table.id, [config.key]: (config.axis === 'Row' ? table.rows : table.columns)[1].id };
    }, session => {
      const table = pptx28Table(session);
      assert.deepEqual([table.rows.length,table.columns.length], config.shape);
      assert.deepEqual(table.rows.map(row => row.nativeId), config.rows);
      assert.deepEqual(table.columns.map(column => column.nativeId), config.columns);
      assert.equal(table.bounds.height, config.height);
      assert.deepEqual(pptx28MergeSummary(table), config.merges);
      const anchor = table.rows[1].cells[1];
      assert.equal(anchor.text, 'WEST BAY\nPressure isolated');
      assert.equal(anchor.fill.color.toLowerCase(), '#f9e3cc');
      assert.equal(anchor.textBody.paragraphs[1].runs[0].hyperlink.target, pptx28Link);
      const texts = table.rows.flatMap(row => row.cells.map(cell => cell.text));
      for (const lost of config.gone) assert.ok(!texts.includes(lost), lost);
      if (config.axis === 'Column') assert.deepEqual(table.columns.map(column => column.width), [346,178,135,148].map(value => value * 9525));
    });
    accessArchiveChanged(original, removed, 1);
    writeResult('pptx-28-native-' + config.item.toLowerCase() + '.pptx', removed);
  });
}
test('PPTX-E224/E225/E226/E227 guard the last track and support an older table with no Office track extensions', () => {
  const session = open('pptx', 28);
  const slide = accessSlides(session)[2];
  const minimum = pptx28Table(session, 2);
  const command = (kind, table, fields) => ({ kind: 'presentation.' + kind, slideId: slide.id, shapeId: table.id, ...fields });
  assert.throws(() => session.apply(command('deleteTableRow', minimum, { rowId: minimum.rows[0].id })), /at least one row/u);
  assert.throws(() => session.apply(command('deleteTableColumn', minimum, { columnId: minimum.columns[0].id })), /at least one column/u);
  assert.equal(session.state().dirty, false);
  const prior = slide.elements.find(shape => shape.name === 'Historical handover copy');
  assert.throws(() => session.apply(command('insertTableRow', prior, { referenceRowId: minimum.rows[0].id, position: 'before' })), /row was not found/u);
  session.apply(command('insertTableRow', prior, { referenceRowId: prior.rows[0].id, position: 'before' }));
  session.apply(command('insertTableColumn', prior, { referenceColumnId: prior.columns[0].id, position: 'before' }));
  const saved = engine.pptx('old-table.pptx', session.serialize());
  const edited = accessSlides(saved)[2].elements.find(shape => shape.id === prior.id);
  assert.equal(edited.rows[1].cells[1].text, 'Check');
  for(const axis of ['rows','columns']) {
    assert.ok(prior[axis].every(track=>track.nativeId===undefined));
    const ids=edited[axis].map(track=>track.nativeId);
    assert.equal(ids.length,prior[axis].length+1);
    assert.ok(ids.every(id=>Number.isInteger(id)&&id>0&&id<=0xffffffff));
    assert.equal(new Set(ids).size,ids.length);
    assert.deepEqual(ids,accessSlides(session)[2].elements.find(shape=>shape.id===prior.id)[axis].map(track=>track.nativeId));
  }
});
const pptx29Text = ['Pressure stable','Seal verified','WO record','Barrier fitted','Rotor isolated','Mate confirmed'];
for (const item of [
  { code: 228, page: 0, kind: 'mergeTableCells', fields: table => ({
    startCellId: table.rows[2].cells[3].id, endCellId: table.rows[1].cells[1].id,
  }) },
  { code: 229, page: 1, kind: 'splitTableCell', fields: table => ({ cellId: table.rows[1].cells[1].id }) },
  { code: 230, page: 1, kind: 'distributeTableRows', fields: table => ({ startId: table.rows[1].id, endId: table.rows[3].id }) },
  { code: 231, page: 1, kind: 'distributeTableColumns', fields: table => ({ startId: table.columns[3].id, endId: table.columns[1].id }) },
  { code: 232, page: 1, kind: 'setTableCellStyle', fields: table => ({
    cellId: table.rows[2].cells[5].id, marginLeft: 0, marginRight: 18.75, marginTop: 13.5, marginBottom: 0,
  }) },
]) {
  test('PPTX-E' + item.code + ' edits the selected native table range and preserves neighboring content', () => {
    const input = readFileSync(fixture('pptx', 29));
    const source = open('pptx', 29);
    const original = pptx28Table(source, item.page);
    const bytes = nativeChange('pptx', 29, session => ({
      kind: 'presentation.' + item.kind, slideId: accessSlides(session)[item.page].id, shapeId: original.id, ...item.fields(original),
    }), session => {
      const table = pptx28Table(session, item.page);
      assert.deepEqual(table.bounds, original.bounds);
      assert.deepEqual(table.rows.map(row => row.nativeId), original.rows.map(row => row.nativeId));
      assert.deepEqual(table.columns.map(col => col.nativeId), original.columns.map(col => col.nativeId));
      const anchor = table.rows[1].cells[1];
      if (item.code === 228) {
        assert.deepEqual([anchor.rowSpan, anchor.columnSpan], [2,3]);
        assert.deepEqual(anchor.textBody.paragraphs.map(p => p.text), pptx29Text);
        assert.equal(anchor.textBody.paragraphs[2].runs[0].hyperlink.target, 'https://example.org/intake/work-order-2917');
        assert.equal(table.rows[1].cells[4].rowSpan, 2);
        assert.equal(table.rows[2].cells[3].text, '');
      } else if (item.code === 229) {
        assert.deepEqual([anchor.rowSpan, anchor.columnSpan], [1,1]);
        assert.equal(anchor.text, 'SOUTH GATE\nSequence controlled');
        assert.equal(table.rows[3].cells[0].rowSpan, 2);
        assert.equal(table.rows[2].cells[3].marginLeft, original.rows[2].cells[3].marginLeft);
      } else if (item.code === 230) {
        assert.deepEqual(table.rows.map(row => row.height), [628650,1003301,1003300,1003300,619125]);
        assert.deepEqual(table.columns, original.columns);
      } else if (item.code === 231) {
        assert.deepEqual(table.columns.map(col => col.width), [933450,1504951,1504951,1504950,1285875,1066800]);
        assert.deepEqual(table.rows, original.rows);
      } else {
        const cell = table.rows[2].cells[5];
        assert.deepEqual([cell.marginLeft, cell.marginRight, cell.marginTop, cell.marginBottom], [0,18.75,13.5,0]);
        assert.equal(cell.text, 'Witness');
      }
    });
    accessArchiveChanged(input, bytes, item.page + 1);
    writeResult('pptx-29-native-e' + item.code + '.pptx', bytes);
  });
}
test('PPTX-E228/E229/E230/E231/E232 reject unsafe ranges, keep equal tracks clean, and distinguish absent and zero', () => {
  const source = open('pptx', 29);
  const pages = accessSlides(source);
  const first = pptx28Table(source), second = pptx28Table(source, 1), equal = pptx28Table(source, 2);
  const run = (page, shape, kind, fields) => source.apply({ kind: 'presentation.' + kind, slideId: pages[page].id, shapeId: shape.id, ...fields });
  assert.throws(() => run(0, first, 'mergeTableCells', { startCellId: first.rows[1].cells[1].id, endCellId: first.rows[2].cells[5].id }), /overlaps/u);
  assert.throws(() => run(1, second, 'splitTableCell', { cellId: second.rows[1].cells[2].id }), /top-left/u);
  const single = second.rows[2].cells[5].id;
  assert.throws(() => run(1, second, 'splitTableCell', { cellId:single, rows:1, columns:1 }), /at least two cells/u);
  assert.equal(run(1,second,'splitTableCell',{cellId:single}).changed,true);
  assert.equal(pptx28Table(source,1).columns.length,second.columns.length+1);
  assert.equal(source.undo(),true);
  assert.equal(pptx28Table(source,1).columns.length,second.columns.length);
  assert.equal(run(2, equal, 'distributeTableRows', { startId: equal.rows[0].id, endId: equal.rows[2].id }).changed, false);
  assert.equal(run(2, equal, 'distributeTableColumns', { startId: equal.columns[0].id, endId: equal.columns[2].id }).changed, false);
  assert.equal(source.state().dirty, false);
  assert.equal(equal.rows[1].cells[1].marginLeft, 0);
  assert.equal(equal.rows[1].cells[2].marginLeft, undefined);
  const cellId = second.rows[2].cells[5].id;
  assert.throws(() => run(1, second, 'setTableCellStyle', { cellId, marginLeft: -1 }), /nonnegative/u);
  run(1, second, 'setTableCellStyle', { cellId, marginLeft: null, marginRight: 18.75, marginTop: 13.5, marginBottom: 0 });
  const result = source.serialize();
  assert.equal(pptx28Table(engine.pptx('margins.pptx', result), 1).rows[2].cells[5].marginLeft, undefined);
  writeResult('pptx-29-native-e232-default.pptx', result);
});
{
  const cell = (table, row, col) => table.rows[row].cells[col];
  const merge = [[1,1],[1,2],[2,1],[2,2]];
  const kind = 'setTableCellPaint';
  const preset = '{4979EA45-A50F-4C83-9EFB-151D836DB509}';
  const cases = [
    ['e233',0,kind,{ border: { target: 'outside', line: { width: 2.5, color: '#aa3056', dash: 'dash' } } }],
    ['e233-none',0,kind,{ border: { target: 'outside', line: { kind: 'none' } } }],
    ['e234',0,kind,{ fill: { scheme: 'accent4' } }],
    ['e234-rgb',0,kind,{ fill: { color: '#a9dce8' } }],
    ['e234-none',0,kind,{ fill: { kind: 'none' } }],
    ['e235',1,'setTableStyle',{ styleId: preset }],
    ['e236',2,'clearTableDirectStyle',{}],
  ];
  for (const [name,page,edit,fields] of cases) {
    test('PPTX-' + name.toUpperCase() + ' edits native table paint and preserves document content', () => {
      const original = readFileSync(fixture('pptx', 30));
      const source = open('pptx', 30);
      const before = pptx28Table(source, page);
      const bytes = nativeChange('pptx', 30, {
        kind: 'presentation.' + edit, slideId: accessSlides(source)[page].id, shapeId: before.id,
        ...(edit === kind ? { cellId: cell(before,1,1).id } : {}), ...fields,
      }, session => {
        const result = pptx28Table(session, page);
        assert.deepEqual(result.bounds, before.bounds);
        assert.deepEqual(result.columns, before.columns);
        const tracks = table => table.rows.map(({ id, nativeId, height }) => [id, nativeId, height]);
        assert.deepEqual(tracks(result), tracks(before));
        assert.deepEqual(pptx28MergeSummary(result), [[0,1,1,2],[1,1,2,2]]);
        assert.equal(cell(result,1,1).text, 'Pressure isolated');
        if (name.startsWith('e233')) {
          for (const [r,c] of merge) {
            const lines = cell(result,r,c).borders;
            assert.deepEqual(Object.keys(lines).sort(), [c === 1 ? 'left' : 'right', r === 1 ? 'top' : 'bottom'].sort());
            for (const line of Object.values(lines)) {
              if (name.endsWith('-none')) assert.equal(line.kind, 'none');
              else assert.deepEqual([line.width, line.color, line.dash], [2.5,'#AA3056','dash']);
            }
          }
          assert.deepEqual(cell(result,4,4).borders, cell(before,4,4).borders);
        } else if (name.startsWith('e234')) {
          const expected = name.endsWith('-none') ? ['none',undefined,undefined]
            : ['solid','#A9DCE8',name === 'e234' ? 'accent4' : undefined];
          for (const [r,c] of merge) {
            const fill = cell(result,r,c).fill;
            assert.deepEqual([fill.kind,fill.color,fill.scheme], expected);
          }
        } else if (name === 'e235') {
          assert.equal(result.styleId, preset);
          assert.equal(session.ast().presentation.tableStyles.choices.find(choice => choice.id === preset).name, 'Outage review');
          assert.deepEqual(result.rows, before.rows);
        } else {
          assert.equal(result.styleId, before.styleId);
          for (const row of result.rows) for (const item of row.cells) {
            const { fill, borders, ...content } = cell(before,item.row,item.column);
            assert.deepEqual(item, content);
          }
          const otherTable = session => accessSlides(session)[page].elements.find(item => item.type === 'table' && item.id !== before.id);
          assert.deepEqual(otherTable(session), otherTable(source));
        }
      });
      accessArchiveChanged(original, bytes, page + 1);
      writeResult('pptx-30-native-' + name + '.pptx', bytes);
    });
  }
  test('PPTX-E233/E234 rejects covered merge cells and invalid paint without dirtying native state', () => {
    const source = open('pptx', 30), table = pptx28Table(source);
    const apply = (row,col,fields) => source.apply({ kind: 'presentation.' + kind, slideId: accessSlides(source)[0].id,
      shapeId: table.id, cellId: cell(table,row,col).id, ...fields });
    assert.equal(apply(1,1,{ fill: null }).changed, false);
    assert.equal(apply(1,1,{ border: { target: 'outside', line: null } }).changed, false);
    assert.throws(() => apply(1,2,{ fill: { color: '#a9dce8' } }), /visible cell/u);
    assert.throws(() => apply(1,1,{ fill: { scheme: 'accent7' } }), /theme color/u);
    assert.throws(() => apply(1,1,{ border: { target: 'outside', line: { width: 0, color: '#a9dce8' } } }), /border width/u);
    assert.equal(source.state().dirty, false);
  });
}

{
  const chartOn = (session, page) => accessSlides(session)[page].elements.find(shape => shape.type === 'chart');
  const chartCommand = (session, kind, fields = {}, page = 1) => ({
    kind: 'presentation.' + kind, slideId: accessSlides(session)[page].id, shapeId: chartOn(session, page).id, ...fields,
  });
  const main = session => chartOn(session, 1);
  const changedParts = (source, saved) => Object.keys(source).filter(part => !Buffer.from(source[part]).equals(Buffer.from(saved[part])));
  const checkChartOnly = (source, bytes, part) => {
    const saved = unzipSync(bytes);
    assert.deepEqual(Object.keys(saved).sort(), Object.keys(source).sort());
    assert.deepEqual(changedParts(source, saved), [part]);
  };
  test('PPTX-E237 inserts a native editable chart with an embedded workbook', () => {
    const source = unzipSync(readFileSync(fixture('pptx', 31)));
    const title = 'Post-maintenance duration';
    const inserted = nativeChange('pptx', 31, session => ({
      kind: 'presentation.addChart', slideId: accessSlides(session)[0].id, chartType: 'bar', title,
      bounds: { x: 1828800, y: 1234440, width: 7559040, height: 2606040 },
      series: [{ name: 'Minutes', categories: ['Bay A','Bay B','Bay C'], values: [32,27,41] }],
    }), session => {
      const chart = chartOn(session, 0);
      assert.equal(chart.title, title);
      assert.equal(chart.editableData, true);
      assert.equal(chart.sourceWorkbook.kind, 'embedded');
      assert.equal(chart.series[0].valueFormula, 'Sheet1!$B$2:$B$4');
      assert.deepEqual(chart.series[0].values, [32,27,41]);
    });
    writeResult('pptx-31-native-e237.pptx', inserted);
    const snapshot = unzipSync(inserted);
    assert.deepEqual(changedParts(source, snapshot).sort(), [
      '[Content_Types].xml','ppt/slides/_rels/slide1.xml.rels','ppt/slides/slide1.xml',
    ]);
    assert.equal(Object.keys(snapshot).filter(key => !(key in source)).length, 3);
    const reopen = engine.pptx('editable-chart.pptx', inserted);
    const chart = chartOn(reopen, 0);
    const command = chartCommand(reopen, 'setChartData', { series: [{ index: 0, values: [37,27,41] }] }, 0);
    assert.equal(reopen.apply(command).changed, true);
    const edited = reopen.serialize(), parts = unzipSync(edited);
    assert.deepEqual(changedParts(snapshot, parts).sort(), [chart.partPath,chart.sourceWorkbook.partPath].sort());
    assert.deepEqual(chartOn(engine.pptx('edited-chart.pptx',edited),0).series[0].values,[37,27,41]);
    const nested = createXlsxDocumentSession('chart.xlsx', parts[chart.sourceWorkbook.partPath]);
    assert.equal(cell(nested.ast().preview.workbook.sheets[0],'B2').rawValue,'37');
    writeResult('pptx-31-native-e237-edited.pptx',edited);
  });
  test('PPTX-E238 converts a native column plot to line while retaining its series and workbook', () => {
    const source = open('pptx', 31), original = main(source);
    assert.equal(original.canChangeChartType, true);
    assert.equal(source.apply(chartCommand(source,'setChartType',{ chartType: 'bar' })).changed, false);
    const bytes = nativeChange('pptx',31,chartCommand(source,'setChartType',{ chartType: 'line' }),session => {
      const chart = main(session);
      assert.equal(chart.chartType,'line');
      assert.equal(chart.canChangeChartType,true);
      assert.deepEqual(chart.series,original.series);
      assert.deepEqual(chart.sourceWorkbook,original.sourceWorkbook);
    });
    checkChartOnly(unzipSync(readFileSync(fixture('pptx',31))),bytes,original.partPath);
    assert.match(packagePart(bytes,original.partPath), /<c:lineChart\b/u);
    writeResult('pptx-31-native-e238.pptx',bytes);
  });
  test('PPTX-E239 retargets a selected numeric series and rebuilds its cache from the original workbook', () => {
    const source = open('pptx',31), original = main(source);
    const range = "'Review Data'!$D$2:$D$4";
    const change = sourceRange => chartCommand(source,'setChartSeriesSource',{ seriesIndex: 0, sourceRange });
    assert.equal(source.apply(change(original.series[0].valueFormula)).changed,false);
    assert.throws(() => source.apply(change("'Review Data'!$D$2:$D$3")),/existing category count/u);
    assert.throws(() => source.apply(change("'Review Data'!$E$2:$E$4")),/saved numeric value/u);
    assert.throws(() => source.apply(change("'[Other.xlsx]Review Data'!$D$2:$D$4")),/local cell range|Cannot find the chart worksheet/u);
    assert.equal(source.state().dirty,false);
    const bytes = nativeChange('pptx',31,change(range),session => {
      const chart = main(session);
      assert.deepEqual(chart.series[0].values,[46,47,58]);
      assert.equal(chart.series[0].valueFormula,range);
      assert.deepEqual(chart.series[1],original.series[1]);
    });
    checkChartOnly(unzipSync(readFileSync(fixture('pptx',31))),bytes,original.partPath);
    writeResult('pptx-31-native-e239.pptx',bytes);
  });
  test('PPTX-E238/E239 rejects edits when multiple drawings reference the same chart part', () => {
    const parts = unzipSync(readFileSync(fixture('pptx',31)));
    const rels = 'ppt/slides/_rels/slide3.xml.rels';
    parts[rels] = Buffer.from(Buffer.from(parts[rels]).toString().replace('../charts/chart2.xml','../charts/chart1.xml'));
    const session = engine.pptx('shared-chart.pptx',zipSync(parts));
    assert.equal(main(session).partPath,chartOn(session,2).partPath);
    assert.throws(() => session.apply(chartCommand(session,'setChartType',{ chartType: 'line' })),/shares its native part/u);
    assert.throws(() => session.apply(chartCommand(session,'setChartSeriesSource',{
      seriesIndex: 0, sourceRange: "'Review Data'!$D$2:$D$4",
    })),/shares its native part/u);
    assert.equal(session.state().dirty,false);
  });
}
{
  const chartOn = (session, page) => accessSlides(session)[page-1].elements.find(shape => shape.type === 'chart');
  const command = (session, page, name, options) => ({
    kind: 'presentation.' + name, slideId: accessSlides(session)[page-1].id, shapeId: chartOn(session, page).id, ...options,
  });
  const edit = (suffix, page, kind, options, verify) => {
    const bytes = readFileSync(fixture('pptx',32));
    const source = unzipSync(bytes);
    const authored = chartOn(open('pptx',32),page);
    const saved = nativeChange('pptx',32,session => command(session,page,kind,options),session => {
      const chart = chartOn(session,page);
      verify(chart.chartAppearance);
      assert.deepEqual(chart.series,authored.series);
      assert.deepEqual(chart.sourceWorkbook,authored.sourceWorkbook);
      assert.deepEqual(chart.bounds,authored.bounds);
    });
    const parts = unzipSync(saved);
    assert.deepEqual(Object.keys(parts).sort(),Object.keys(source).sort());
    assert.deepEqual(Object.keys(source).filter(path => !Buffer.from(source[path]).equals(Buffer.from(parts[path]))),[authored.partPath]);
    writeResult('pptx-32-native-' + suffix + '.pptx',saved);
  };
  test('PPTX-E240 adjusts the native default plot layout', () => {
    edit('e240',2,'setChartLayout',{ mode:'compact' },({ layout }) => {
      assert.deepEqual(layout,{
        target:'inner',xMode:'edge',yMode:'edge',wMode:'factor',hMode:'factor',x:.20,y:.25,width:.65,height:.48,
      });
    });
  });
  test('PPTX-E241 applies the original chart style preset identifier', () => {
    edit('e241',2,'setChartStyle',{ style:26 },appearance => assert.equal(appearance.style,26));
  });
  test('PPTX-E242 adds the category-axis title without changing the value-axis title', () => {
    edit('e242',2,'setChartAxisTitle',{ axis:'category',text:'Inspection batch' },appearance =>
      assert.deepEqual(appearance.axisTitles,{ category:'Inspection batch',value:'Pressure (kPa)' }));
  });
  test('PPTX-E243 adds and removes the native legend', () => {
    edit('e243-add',3,'setChartLegend',{ position:'r' },appearance => assert.deepEqual(appearance.legend,{ position:'r',overlay:false }));
    edit('e243-remove',2,'setChartLegend',{ position:null },appearance => assert.equal(appearance.legend,undefined));
  });
  test('PPTX-E244 edits plot-wide and individually overridden data labels', () => {
    edit('e244',2,'setChartDataLabels',{ position:'outEnd',showValue:true,showSeries:true,showCategory:false,separator:'\n' },({ labels }) => {
      assert.deepEqual([labels.position,labels.showValue,labels.showSeries,labels.showCategory,labels.separator],
        ['outEnd',true,true,false,'\n']);
    });
    edit('e244-point',2,'setChartPointLabel',{ seriesIndex:0,pointIndex:2,text:'Witness check' },({ series,labels }) => {
      assert.deepEqual(series[0].points.map(({ index,text,position }) => [index,text,position]),[[2,'Witness check','outEnd']]);
      assert.deepEqual(series[0].labels,{});
      assert.equal(labels.position,'ctr');
    });
  });
  test('PPTX-E240/E241/E244 reject invalid chart edits and allow resetting automatic layout', () => {
    const session = open('pptx',32);
    const apply = (name,options) => session.apply(command(session,2,name,options));
    assert.deepEqual(chartOn(session,2).chartAppearance.scale,{ min:0,max:70,step:10 });
    assert.equal(apply('setChartLayout',{ mode:'automatic' }).changed,false);
    for(const style of [0,1.5,49,54]) assert.throws(() => apply('setChartStyle',{style}),/integer from 1 to 48/u);
    assert.throws(() => apply('setChartPointLabel',{ seriesIndex:0,pointIndex:7,text:'Not in chart' }),/data point was not found/u);
    assert.equal(session.state().dirty,false);
    assert.equal(apply('setChartLayout',{ mode:'compact' }).changed,true);
    assert.equal(apply('setChartLayout',{ mode:'automatic' }).changed,true);
    assert.equal(chartOn(engine.pptx('chart-layout.pptx',session.serialize()),2).chartAppearance.layout,undefined);
  });
}
{
  const chartOn = (session, page) => accessSlides(session)[page-1].elements.find(shape => shape.type === 'chart');
  const command = (session, page, kind, options) => ({
    kind: 'presentation.' + kind, slideId: accessSlides(session)[page-1].id, shapeId: chartOn(session,page).id, ...options,
  });
  const add = { nameRange:"'Review Data'!$D$1", sourceRange:"'Review Data'!$D$2:$D$4" };
  const cases = [
    ['e264',2,'addChartSeries',add, c => {
      assert.equal(c.series.length,3);
      assert.equal(c.series[2].index,2);
      assert.equal(c.series[2].name,'Corrected');
      assert.deepEqual(c.series[2].values,[46,47,58]);
      assert.deepEqual(c.series[2].categories,c.series[0].categories);
    }],
    ['e265',3,'setChartMarker',{seriesIndex:0,symbol:'triangle',size:9}, c =>
      assert.deepEqual(c.chartAppearance.series[0].marker,{symbol:'triangle',size:9})],
    ['e266',3,'setChartLogScale',{base:10}, c => {
      const { min,max,logBase } = c.chartAppearance.scale;
      assert.deepEqual([min,max,logBase,c.chartAppearance.logScaleAllowed],[1,1000,10,true]);
    }],
    ['e267',2,'setChartMinorGridlines',{visible:true}, c => {
      assert.deepEqual(c.chartAppearance.minorGridlines,{color:'839B9F',dash:'sysDot',hidden:false});
      assert.equal(c.chartAppearance.scale.minorStep,5);
    }],
    ['e267-remove',3,'setChartMinorGridlines',{visible:false}, c => {
      assert.equal(c.chartAppearance.minorGridlines,undefined);
      assert.equal(c.chartAppearance.scale.minorStep,50);
    }],
    ['e268',2,'setChartDataTable',{visible:true}, c =>
      assert.deepEqual(c.chartAppearance.dataTable,{horizontal:true,vertical:true,outline:true,keys:true})],
  ];
  const edit = ([suffix,page,kind,options,verify]) => {
    const source = unzipSync(readFileSync(fixture('pptx',33)));
    const authored = chartOn(open('pptx',33),page);
    const saved = nativeChange('pptx',33,session => command(session,page,kind,options),session => {
      const chart = chartOn(session,page);
      verify(chart);
      assert.deepEqual(chart.series.slice(0,authored.series.length),authored.series);
      assert.deepEqual(chart.sourceWorkbook,authored.sourceWorkbook);
      assert.deepEqual(chart.bounds,authored.bounds);
    });
    const parts = unzipSync(saved);
    assert.deepEqual(Object.keys(parts).sort(),Object.keys(source).sort());
    assert.deepEqual(Object.keys(source).filter(part => !Buffer.from(source[part]).equals(Buffer.from(parts[part]))),[authored.partPath]);
    writeResult('pptx-33-native-' + suffix + '.pptx',saved);
  };
  const captions = [
    'adds an embedded-workbook series while retaining the workbook',
    'changes the native line-series marker',
    'switches the value axis to native logarithmic scaling',
    'adds minor value-axis gridlines',
    'removes minor value-axis gridlines',
    'adds a chart data table without changing the source data',
  ];
  for (const [index,entry] of cases.entries()) {
    test('PPTX-' + entry[0].slice(0,4).toUpperCase() + ' ' + captions[index], () => edit(entry));
  }
  test('PPTX-E264 rejects nonlocal, invalid name and mismatched numeric ranges atomically', () => {
    const session = open('pptx',33);
    for (const options of [{...add,nameRange:"'[external.xlsx]Review Data'!$D$1"}, {...add,nameRange:"'Review Data'!$D$2"},
      {...add,sourceRange:"'Review Data'!$D$2:$D$3"}]) {
      assert.throws(() => session.apply(command(session,2,'addChartSeries',options)));
    }
    assert.deepEqual(unzipSync(session.serialize()),unzipSync(readFileSync(fixture('pptx',33))));
  });
  test('PPTX-E265/E266/E268 validates inputs and supports reverting view flags', () => {
    const session = open('pptx',33);
    assert.throws(() => session.apply(command(session,3,'setChartMarker',{seriesIndex:0,symbol:'circle',size:73})),/invalid.*marker/iu);
    assert.throws(() => session.apply(command(session,2,'setChartLogScale',{base:10})),/positive/u);
    assert.throws(() => session.apply(command(session,3,'setChartLogScale',{base:1})),/base/u);
    assert.throws(() => session.apply(command(session,2,'setChartDataTable',{visible:true,keys:'true'})),/flags/u);
    assert.deepEqual(unzipSync(session.serialize()),unzipSync(readFileSync(fixture('pptx',33))));
    assert.equal(session.apply(command(session,3,'setChartLogScale',{base:10})).changed,true);
    assert.equal(session.apply(command(session,3,'setChartLogScale',{base:null})).changed,true);
    assert.equal(chartOn(session,3).chartAppearance.scale.logBase,undefined);
    assert.equal(session.apply(command(session,2,'setChartDataTable',{visible:true,keys:false})).changed,true);
    assert.equal(chartOn(session,2).chartAppearance.dataTable.keys,false);
    assert.equal(session.apply(command(session,2,'setChartDataTable',{visible:false})).changed,true);
    assert.equal(chartOn(engine.pptx('chart-series.pptx',session.serialize()),2).chartAppearance.dataTable,undefined);
  });
}
{
  const pictures = session => accessSlides(session)[0].elements.filter(shape => shape.type === 'image');
  const specimen = () => unzipSync(readFileSync(fixture('pptx',34)));
  const shapeEdit = (session,shape,kind,options) => ({
    kind:'presentation.'+kind,slideId:accessSlides(session)[0].id,shapeId:shape.id,...options,
  });
  const batch = commands => ({ kind:'document.batch',commands });
  const digest = data => createHash('sha256').update(data).digest('hex');
  const read = async (archive,shape) => loadImage(Buffer.from(archive[shape.resourceId]));
  const png = canvas => ({ mimeType:'image/png',dataBase64:canvas.toBuffer('image/png').toString('base64') });
  const transform = async (parts,shape,method) => {
    const asset = await read(parts,shape);
    const canvas = createCanvas(asset.width,asset.height);
    const ctx = canvas.getContext('2d');
    if (method === 'deskew') {
      ctx.translate(asset.width/2,asset.height/2);
      ctx.rotate(-7*Math.PI/180);
      ctx.scale(.9,.9);
      ctx.drawImage(asset,-asset.width/2,-asset.height/2);
    } else {
      ctx.drawImage(asset,0,0);
      ctx.fillStyle = '#14252d';
      ctx.fillRect(asset.width-120,asset.height-42,112,33);
      ctx.font = 'bold 20px sans-serif';
      ctx.fillStyle = '#ffffff';
      ctx.fillText('QA 17B',asset.width-109,asset.height-19);
    }
    return png(canvas);
  };
  const replacement = (session,archive,source,converted) => shapeEdit(session,source,'replaceImage',{
    sourceResource:source.resourceId,sourceHash:digest(archive[source.resourceId]),...converted,
  });
  const invariants = (before, saved, shared) => {
    const after = unzipSync(saved);
    for (const part of ['ppt/slides/slide2.xml','ppt/slides/_rels/slide2.xml.rels',shared]) {
      assert.deepEqual(after[part],before[part]);
    }
    return after;
  };
  test('PPTX-E248 rotates selected pictures around their native anchors in one undo step', () => {
    const session = open('pptx',34);
    const originals = pictures(session);
    const saved = nativeChange('pptx',34,batch(originals.slice(0,2).map(shape => shapeEdit(session,shape,'setShapeTransform',{
      bounds:shape.bounds,rotation:90,
    }))),edited => {
      const current = pictures(edited);
      assert.deepEqual(current.map(shape => shape.rotation ?? 0),[90,90,0]);
      assert.deepEqual(current.map(shape => shape.bounds),originals.map(shape => shape.bounds));
      assert.deepEqual(current.map(shape => shape.resourceId),originals.map(shape => shape.resourceId));
    });
    const before = specimen(), after = invariants(before,saved,originals[0].resourceId);
    assert.deepEqual(Object.keys(before).filter(part => !Buffer.from(before[part]).equals(Buffer.from(after[part]))),['ppt/slides/slide1.xml']);
    writeResult('pptx-34-native-e248.pptx',saved);
  });
  for (const [id,method] of [['E249','deskew'],['E250','watermark']]) {
    test('PPTX-' + id + ' saves only selected picture replacements and retains a shared source', async () => {
      const session = open('pptx',34);
      const originals = pictures(session);
      const parts = specimen();
      assert.equal(originals[0].resourceId,originals[2].resourceId);
      const expected = await Promise.all(originals.slice(0,2).map(shape => transform(parts,shape,method)));
      const commands = originals.slice(0,2).map((shape,index) => replacement(session,parts,shape,expected[index]));
      const saved = nativeChange('pptx',34,batch(commands),edited => {
        const current = pictures(edited);
        assert.deepEqual(current.map(shape => shape.bounds),originals.map(shape => shape.bounds));
        assert.deepEqual(current.map(shape => shape.id),originals.map(shape => shape.id));
        assert.deepEqual(current[2],originals[2]);
        assert.notEqual(current[0].resourceId,originals[0].resourceId);
        assert.notEqual(current[1].resourceId,originals[1].resourceId);
      });
      const stored = invariants(parts,saved,originals[0].resourceId);
      pictures(engine.pptx('updated.pptx',saved)).slice(0,2).forEach((shape,index) =>
        assert.equal(Buffer.from(stored[shape.resourceId]).toString('base64'),expected[index].dataBase64));
      writeResult('pptx-34-native-' + id.toLowerCase() + '.pptx',saved);
    });
  }
  test('PPTX-E251 saves a native panoramic image from multiple original rasters', async () => {
    const session = open('pptx',34);
    const originals = pictures(session);
    const parts = specimen();
    const [a,b] = await Promise.all(originals.slice(0,2).map(shape => read(parts,shape)));
    const canvas = createCanvas(a.width+b.width,a.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(a,0,0);
    ctx.drawImage(b,a.width,0);
    const expected = png(canvas);
    const saved = nativeChange('pptx',34,{
      kind:'presentation.addImage',slideId:accessSlides(session)[0].id,name:'Pump pair panorama',fitImage:true,
      bounds:{ x:1700000,y:4400000,width:6800000,height:750000 },...expected,
    },edited => {
      const current = pictures(edited);
      assert.deepEqual(current.slice(0,3),originals);
      assert.equal(current[3].name,'Pump pair panorama');
      assert.ok(Math.abs(current[3].bounds.width/current[3].bounds.height - 680/235)<.001);
    });
    const after = invariants(parts,saved,originals[0].resourceId);
    const panorama = pictures(engine.pptx('panorama.pptx',saved)).at(-1);
    assert.equal(Buffer.from(after[panorama.resourceId]).toString('base64'),expected.dataBase64);
    writeResult('pptx-34-native-e251.pptx',saved);
  });
  test('PPTX-E249/E250 rolls back every image when a batch source changes', async () => {
    const session = open('pptx',34);
    const [a,b] = pictures(session);
    const parts = specimen();
    const converted = await transform(parts,a,'deskew');
    assert.throws(() => session.apply(batch([
      replacement(session,parts,a,converted), { ...replacement(session,parts,b,converted),sourceHash:'0'.repeat(64) },
    ])),/source changed/u);
    assert.deepEqual(unzipSync(session.serialize()),parts);
    assert.equal(session.state().dirty,false);
  });
}
{
  const part = 'ppt/slides/slide1.xml';
  const input = () => readFileSync(fixture('pptx',35));
  const create = (data = input()) => engine.pptx('picture-effects.pptx',data);
  const slide = session => session.ast().presentation.slides[0];
  const pictures = session => slide(session).elements.filter(item => item.type === 'image');
  const command = (session,effect,settings) => ({
    kind:'presentation.setPictureEffect',slideId:slide(session).id,shapeId:pictures(session)[0].id,effect,settings,
  });
  const cases = [
    ['e256','outerShdw',{radius:8,distance:14,direction:45,color:'#192B58',opacity:85},
      {radius:8,distance:14,direction:45,color:'#192B58',transparency:15}],
    ['e257','softEdge',{radius:18},{radius:18}],
    ['e258','glow',{radius:18,color:'#e57135',opacity:95},{radius:18,color:'#E57135',transparency:5}],
    ['e259','reflection',{radius:2,distance:5,opacity:55,extent:65},
      {radius:2,distance:5,startOpacity:55,endOpacity:0,startPosition:0,endPosition:65,scaleX:100,scaleY:-100,direction:90,fadeDirection:90}],
  ];
  for (const [id,type,settings,expected] of cases) {
    test('PPTX-' + id.toUpperCase() + ' authors one native picture shape effect and preserves shared media', () => {
      const session = create();
      const archive = unzipSync(input());
      const [target,control] = pictures(session);
      assert.equal(target.resourceId,control.resourceId);
      assert.equal(target.canEditPictureEffects,true);
      assert.equal(target.effects[0].type,'innerShdw');
      assert.equal(target.effects[0].scheme,'accent1');
      const before = [target.effects[0]];
      assert.equal(session.apply(command(session,type,settings)).changed,true);
      assert.equal(session.apply(command(session,type,settings)).changed,false);
      const inspect = live => {
        const [image,retained] = pictures(live);
        assert.deepEqual(image.bounds,target.bounds);
        assert.equal(image.resourceId,target.resourceId);
        assert.deepEqual(retained,control);
        assert.deepEqual(image.effects.filter(effect => effect.type !== type),before);
        const recorded = image.effects.find(effect => effect.type === type);
        for (const [key,value] of Object.entries(expected)) assert.equal(recorded[key],value);
      };
      inspect(session);
      assert.ok(session.undo());
      assert.deepEqual(unzipSync(session.serialize()),archive);
      assert.ok(session.redo());
      const save = session.serialize();
      inspect(create(save));
      const updated = unzipSync(save);
      assert.deepEqual(Object.keys(updated).sort(),Object.keys(archive).sort());
      assert.deepEqual(Object.keys(archive).filter(name => !Buffer.from(archive[name]).equals(Buffer.from(updated[name]))),[part]);
      writeResult('pptx-35-native-' + id + '.pptx',save);
      assert.equal(session.apply(command(session,type,null)).changed,true);
      assert.deepEqual(pictures(create(session.serialize()))[0].effects,before);
      assert.equal(session.apply(command(session,type,null)).changed,false);
    });
  }
  test('PPTX-E256–E259 retains neighboring effects and schema order, and refuses invalid radius or effect graphs', () => {
    const presentation=create();
    const bad = () => command(presentation,'glow',{radius:-1,color:'#FF7813',opacity:100});
    assert.throws(() => presentation.apply(bad()),/blur radius/u);
    assert.equal(presentation.state().dirty,false);
    const initial=unzipSync(input());
    initial[part]=Buffer.from(Buffer.from(initial[part]).toString().replace(/<a:effectLst>.*?<\/a:effectLst>/su,'<a:effectDag/>'));
    const graph=create(zipSync(initial));
    assert.equal(pictures(graph)[0].canEditPictureEffects,false);
    assert.throws(() => graph.apply(command(graph,'softEdge',{radius:18})),/complex effect container/u);
    const commands=cases.map(([,type,settings]) => command(presentation,type,settings)).reverse();
    assert.equal(presentation.apply({kind:'document.batch',commands}).changed,true);
    assert.deepEqual(pictures(presentation)[0].effects.map(effect => effect.type),['glow','innerShdw','outerShdw','reflection','softEdge']);
  });

  test('PPTX-E256 removal prunes an effect list created for a previously plain picture', () => {
    const presentation=create();
    const action = (settings) => ({...command(presentation,'outerShdw',settings),shapeId:pictures(presentation)[1].id});
    assert.equal(presentation.apply(action(cases[0][2])).changed,true);
    assert.equal(pictures(presentation)[1].effects.length,1);
    assert.equal(presentation.apply(action(null)).changed,true);
    const current = unzipSync(presentation.serialize());
    const xml = Buffer.from(current[part]).toString();
    assert.equal([...xml.matchAll(/<a:effectLst[\s>]/gu)].length,1);
    assert.deepEqual(pictures(presentation)[1].effects,[]);
  });
}
test('PPTX-E303 changes the external object link, screen tip, and native owning relationship', () => {
  const target = 'https://example.org/qa?item=7&lang=en';
  const bytes = nativeChange('pptx', 6, session => shapeLinkCommand(session, { kind: 'external', target, tooltip: 'Checklist QA' }), session => {
    const action = linkShape(session).clickAction;
    assert.equal(action.target, target);
    assert.equal(action.tooltip, 'Checklist QA');
  });
  const rels = packagePart(bytes, 'ppt/slides/_rels/slide1.xml.rels');
  assert.ok(rels.includes('https://example.org/qa?item=7&amp;lang=en'));
  assert.ok(!rels.includes(sourcePptxLink));
  writeResult('slide-object-link.pptx', bytes);
});
test('PPTX-E303 adds a relationship to a previously unlinked shape and preserves the existing link', () => {
  const action = { kind: 'external', target: 'https://example.org/new?item=9&lang=en', tooltip: 'New checklist link' };
  const shape = session => session.ast().presentation.slides[0].elements.find(item => item.id === '2');
  const bytes = nativeChange('pptx', 6, session => {
    assert.equal(shape(session).clickAction, undefined);
    return { ...shapeLinkCommand(session, action), shapeId: shape(session).id };
  }, session => {
    assert.equal(shape(session).clickAction.target, action.target);
    assert.equal(shape(session).clickAction.tooltip, action.tooltip);
    assert.equal(linkShape(session).clickAction.target, sourcePptxLink);
  });
  const rels = packagePart(bytes, 'ppt/slides/_rels/slide1.xml.rels');
  assert.ok(rels.includes('https://example.org/new?item=9&amp;lang=en'));
  assert.ok(rels.includes(sourcePptxLink));
  writeResult('slide-object-new-link.pptx', bytes);
});
test('PPTX-E302 stores a jump to another native slide part', () => {
  const bytes = nativeChange('pptx', 6, session => shapeLinkCommand(session, { kind: 'slide', targetSlideId: idOfSlideTwo(session) }),
    session => {
      const action = linkShape(session).clickAction;
      assert.equal(action.kind, 'slide');
      assert.equal(action.target, 'ppt/slides/slide2.xml');
    });
  assert.match(packagePart(bytes, 'ppt/slides/slide1.xml'), /action="ppaction:\/\/hlinksldjump"/u);
  writeResult('slide-internal-link.pptx', bytes);
});
test('PPTX-P230 resolves a slide-part relationship to the precise internal navigation target', () => {
  const session = open('pptx', 6);
  session.apply(shapeLinkCommand(session, { kind: 'slide', targetSlideId: idOfSlideTwo(session) }));
  const saved = engine.pptx('internal.pptx', session.serialize());
  const deck = saved.ast().presentation;
  const target = deck.slides.find(item => item.partPath === linkShape(saved).clickAction.target);
  assert.equal(target.id, idOfSlideTwo(session));
});
test('PPTX-P229 reads distinct hover and click relationships and preserves both over save', () => {
  const bytes = nativeChange('pptx', 6, session => shapeLinkCommand(session, {
    kind: 'slide', targetSlideId: idOfSlideTwo(session),
  }, 'hover'), session => {
    const shape = linkShape(session);
    assert.equal(shape.clickAction.target, sourcePptxLink);
    assert.equal(shape.hoverAction.target, 'ppt/slides/slide2.xml');
  });
  const slide = packagePart(bytes, 'ppt/slides/slide1.xml');
  assert.match(slide, /<a:hlinkClick[^>]+\/>\s*<a:hlinkHover[^>]*action="ppaction:\/\/hlinksldjump"/u);
  writeResult('slide-hover-link.pptx', bytes);
});
test('PPTX-P199 decodes four distinct transitions', () => {
  assert.deepEqual(slides(8).slides.map(slide => slide.transition.type), ['fade', 'push', 'wipe', 'cut']);
});
test('PPTX-P204 preserves automatic page advance separately from click advances', () => {
  assert.deepEqual(slides(8).slides.map(slide => slide.transition.advanceAfterMs), [undefined, 3500, undefined, 3500]);
});

test('PDF-P038 locates the latest xref via the final startxref', () => {
  const model = pdf(8);
  const declared = [...Buffer.from(model.originalBytes).toString('latin1').matchAll(/startxref\s+(\d+)/gu)].at(-1);
  assert.equal(model.xref.sections[0].startOffset, Number(declared[1]));
});
test('PDF-P039 reads the legacy xref table', () => {
  const section = pdf(1).xref.sections[0];
  assert.equal(section.kind, 'table');
  assert.equal(section.startOffset, 21636);
});
test('PDF-P040 reads a cross-reference stream in a PDF 2.0 file', () => {
  const model = pdf(8);
  assert.equal(model.header.version, '2.0');
  assert.equal(model.xref.sections[0].kind, 'stream');
});
test('PDF-P044 follows Prev from the most recent stream to the older table', () => {
  assert.deepEqual(pdf(8).xref.sections.map(section => [section.kind, section.startOffset]), [['stream', 6910], ['table', 5978]]);
});
test('PDF-P082 parses the original media box of a cropped page', () => {
  assert.deepEqual(open('pdf', 2).ast().pages[2].mediaBox, [0, 0, 419.5276, 595.2756]);
});
test('PDF-P083 keeps the crop box distinct from the media box and projects the visible bounds', async () => {
  const { pages } = await (await reader('pdf', 2))({ page: 3 });
  const [page] = pages;
  assert.deepEqual(page.cropBox, [24, 24, 395.527559, 571.275591]);
  assert.ok(Math.abs(page.width - (page.cropBox[2] - page.cropBox[0])) < 0.00001);
});
test('PDF-P084 PDF-P085 PDF-P086 PDF-P088 reads authored bleed, trim, art and page units', async () => {
  const page = pdf(9).getPages()[3];
  assert.deepEqual(page.bleedBox, [38, 42, 740, 570]);
  assert.deepEqual(page.trimBox, [42, 48, 732, 558]);
  assert.deepEqual(page.artBox, [58, 62, 724, 548]);
  assert.equal(page.userUnit, 1.25);
  assert.equal(page.rotation, 90);
  const snapshot = await (await reader('pdf', 9))({ page: 4 });
  assert.deepEqual(snapshot.pageSizes[3].mediaBox, [4, 6, 796, 618]);
});
test('PDF-E103 PDF-E116 PDF-E117 PDF-E118 reorders selected pages with labels and navigation attached to original page objects', () => {
  const source = open('pdf', 9);
  const original = pdfStructure(source);
  const input = source.ast().model.getPages().map(page => page.pageRef);
  const order = [1, 5, 2, 3, 4, 6];
  const bytes = nativeChange('pdf', 9, { kind: 'pdf.keepPages', pageNumbers: order }, session => {
    assert.deepEqual(session.ast().model.getPages().map(page => page.pageRef), order.map(index => input[index - 1]));
    const data = pdfStructure(session);
    assert.deepEqual(data.pageLabels.map(item => item.label), ['i', 'CAL-9', 'ii', 'DIVIDER', 'CAL-8', 'CAL-10']);
    assert.equal(data.pageLabels[3].style, null);
    assert.equal(data.outline[0].pageRef, original.outline[0].pageRef);
    assert.equal(data.outline[0].pageNumber, 5);
    const [link] = data.pageAnnotations.get(3);
    const [oldLink] = original.pageAnnotations.get(2);
    assert.equal(link.ref, oldLink.ref);
    assert.equal(link.destination.pageRef, oldLink.destination.pageRef);
    assert.equal(link.destination.pageNumber, 5);
  });
  writeResult('pdf-reordered-with-page-identities.pdf', bytes);
  const moved = nativeChange('pdf', 9, { kind: 'pdf.movePage', pageNumber: 3, position: 1 }, session => {
    const data = pdfStructure(session);
    assert.deepEqual(data.pageLabels.map(item => item.label), ['DIVIDER', 'i', 'ii', 'CAL-8', 'CAL-9', 'CAL-10']);
    assert.equal(data.pageLabels[0].style, null);
  });
  writeResult('pdf-prefix-page-moved.pdf', moved);
});
test('PDF-E106 duplicates pages with their content streams and removes an unlinked page', () => {
  const initial = pdf(9).getPages().map(page => page.pageRef);
  const bytes = nativeChange('pdf', 9, { kind: 'document.batch', commands: [
    { kind: 'pdf.duplicatePage', pageNumber: 5, position: 7 }, { kind: 'pdf.duplicatePage', pageNumber: 6, position: 8 },
  ] }, session => {
    const pages = session.ast().model.getPages();
    assert.equal(pages.length, 8);
    assert.deepEqual(pages.slice(0, 6).map(page => page.pageRef), initial);
    assert.notDeepEqual(pages[6].pageRef, initial[4]);
    assert.notDeepEqual(pages[7].pageRef, initial[5]);
    assert.deepEqual(pages[6].contents[0].data, pages[4].contents[0].data);
    assert.deepEqual(pages[7].contents[0].data, pages[5].contents[0].data);
  });
  writeResult('pdf-pages-duplicated.pdf', bytes);
  nativeChange('pdf', 9, { kind: 'pdf.keepPages', pageNumbers: [1, 2, 3, 4, 6] }, session => {
    assert.deepEqual(session.ast().model.getPages().map(page => page.pageRef), initial.filter((_, index) => index !== 4));
    assert.deepEqual(pdfStructure(session).pageLabels.map(label => label.label), ['i', 'ii', 'DIVIDER', 'CAL-8', 'CAL-10']);
  });
  const linked = open('pdf', 9);
  assert.throws(() => linked.apply({ kind: 'pdf.deletePage', pageNumber: 4 }), /references outside its Page Tree parent/u);
  assert.equal(linked.state().dirty, false);
});
test('PDF-E108 PDF-E109 PDF-E110 writes Rotate, CropBox and MediaBox as separate native changes', () => {
  const bytes = nativeChange('pdf', 9, { kind: 'document.batch', commands: [
    { kind: 'pdf.setPageGeometry', pageNumber: 4, rotation: 180 },
    { kind: 'pdf.setPageGeometry', pageNumber: 4, cropBox: [34, 40, 744, 575] },
    { kind: 'pdf.setPageGeometry', pageNumber: 4, mediaBox: [4, 6, 804, 626] },
  ] }, session => {
    const page = session.ast().model.getPages()[3];
    assert.equal(page.dict.entries.Rotate, 180);
    assert.deepEqual(page.dict.entries.CropBox, [34, 40, 744, 575]);
    assert.deepEqual(page.dict.entries.MediaBox, [4, 6, 804, 626]);
    assert.deepEqual(page.artBox, [58, 62, 724, 548]);
    assert.equal(page.userUnit, 1.25);
  });
  writeResult('pdf-page-geometry.pdf', bytes);
});
test('PDF-P087 reads page rotation and swaps displayed width and height', async () => {
  const snapshot = await (await reader('pdf', 2))({ page: 2 });
  assert.equal(snapshot.pages[0].rotation, 90);
  assert.ok(snapshot.pages[0].width < snapshot.pages[0].height);
  assert.ok(snapshot.pages[0].mediaBox[2] > snapshot.pages[0].mediaBox[3]);
});
test('PDF-P093 computes the logical running labels for each page', async () => {
  const snapshot = await (await reader('pdf', 2))({ page: 1 });
  assert.deepEqual(snapshot.pageLabels.map(item => item.label), ['i', 'NB-7', 'NB-8', 'NB-9']);
});
test('PDF-P094 reads the authored catalog layout and direct and indirect viewer preference values', async () => {
  const snapshot = await (await reader('pdf', 10))({ page: 1 });
  assert.deepEqual(snapshot.viewerPreferences, {
    pageLayout: 'TwoPageLeft', pageLayoutSpecified: true, pageMode: 'UseThumbs', direction: 'R2L',
    hideToolbar: true, hideMenubar: false, hideWindowUI: true, fitWindow: true, centerWindow: false,
    displayDocTitle: true, nonFullScreenPageMode: 'UseOutlines', viewArea: 'CropBox', viewClip: 'CropBox',
    printArea: 'CropBox', printClip: 'CropBox', printScaling: 'None', duplex: 'DuplexFlipLongEdge',
    pickTrayByPDFSize: true, printPageRange: [2, 4, 7, 7], numCopies: 2, enforce: ['PrintScaling'],
  });
});
test('PDF facing layout and reading direction update the native catalog and indirect preferences with an incremental save', () => {
  const original = pdfStructure(open('pdf', 10)).viewerPreferences;
  const bytes = nativeChange('pdf', 10, { kind: 'pdf.setViewerPreferences', pageLayout: 'TwoColumnRight', direction: 'L2R' }, session => {
    assert.deepEqual(pdfStructure(session).viewerPreferences, { ...original, pageLayout: 'TwoColumnRight', direction: 'L2R' });
    assert.equal(session.ast().model.getPages().length, 7);
  });
  const before = readFileSync(fixture('pdf', 10));
  assert.deepEqual(Buffer.from(bytes.subarray(0, before.length)), before);
  writeResult('pdf-facing-preferences.pdf', bytes);
});

test('PDF-P095 PDF-P096 PDF-P097 projects authored dwell, transition axes and the doubly linked presentation steps', async () => {
  const snapshot = await (await reader('pdf', 11))({ page: 2 });
  const [first, second, third, fourth] = snapshot.pageSizes.map(page => page.presentation);
  assert.equal(first.duration, undefined);
  assert.equal(second.duration, 2.4);
  assert.equal(second.transition.style, 'Fade');
  assert.deepEqual(third.transition, { style: 'Wipe', duration: .72, axis: 'H', motion: 'I', direction: 180, scale: 1, opaque: false });
  assert.deepEqual(fourth.transition, { style: 'Fly', duration: 1.35, axis: 'H', motion: 'O', direction: 'None', scale: .75, opaque: true });
  const steps = third.steps;
  const [entry, middle, end] = steps.nodes;
  assert.equal(entry.id, steps.entry);
  assert.deepEqual([entry.next, middle.previous, middle.next, end.previous], [middle.id, entry.id, end.id, middle.id]);
  assert.equal(middle.duration, .5);
  assert.equal(entry.forward[0].type, 'Trans');
  assert.equal(middle.backward[0].ref, entry.forward[0].ref);
  assert.deepEqual(end.forward, [{ type: 'GoTo', page: 4 }]);
  assert.deepEqual([snapshot.openDestination.pageNumber, snapshot.openDestination.fit, snapshot.openDestination.parameters], [2,'XYZ',[null,null,1.25]]);
});

test('PDF-P240 resolves ordered SetOCGState parameters, indirect layer references and radio selection', async () => {
  const read = await reader('pdf', 12);
  const snapshot = await read({ page: 2 });
  const { groups } = snapshot.optionalContent;
  const red = groups.find(group => group.name === 'Red phase').id;
  const green = groups.find(group => group.name === 'Green phase').id;
  assert.deepEqual(snapshot.layerVisibility, { [red]: true, [green]: false });
  const [{ action, additionalActions }] = snapshot.pages[0].annotations;
  const both = { type: 'SetOCGState', states: [{ operation: 'Toggle', groupId: red }], preserveRadioButtons: false };
  const redOnly = { type: 'SetOCGState', states: [{ operation: 'OFF', groupId: green }, { operation: 'ON', groupId: red }],
    preserveRadioButtons: true };
  assert.deepEqual(action, both);
  assert.deepEqual(additionalActions, [{ event: 'E', action: redOnly }]);
  const [root, first, last, middle] = snapshot.pageSizes[1].presentation.steps.nodes;
  assert.deepEqual([root.next, root.previous, first.next, last.previous], [first.id, last.id, middle.id, middle.id]);
  assert.deepEqual(first.forward.map(action => action.type), ['SetOCGState', 'Trans']);
  assert.equal(first.forward[1].transition.style, 'Fade');
  assert.deepEqual(middle.forward[0].states, both.states);
  assert.equal(middle.forward[0].preserveRadioButtons, false);
  const before = pdf(12).getPages()[1].dict.entries.PresSteps;
  nativeChange('pdf', 12, { kind: 'pdf.setPagePresentation', pageNumber: 2, duration: 3 }, session => {
    const model = session.ast().model;
    const page = model.getPages()[1];
    assert.deepEqual(page.dict.entries.PresSteps, before);
    assert.deepEqual(extractPdfPagePresentation(model, page.dict).steps, snapshot.pageSizes[1].presentation.steps);
  });
});

test('PDF-P228 PDF-P231 PDF-P232 PDF-P233 PDF-P234 PDF-P235 PDF-P236 PDF-P237 PDF-P238 PDF-P239 PDF-P241 PDF-P242 PDF-P243 PDF-P244 native action parameters remain typed and linked', async () => {
  const read = await reader('pdf', 13);
  const snapshot = await read({ page: 1 });
  const actions = Object.fromEntries(snapshot.pages[0].annotations.map(item => [item.name ?? item.title, item]));
  const get = name => actions[name].action;
  const local = { ...get('local').destination, pageRef: undefined };
  assert.deepEqual(local, { valueType: 'array', pageNumber: 3, pageRef: undefined, fit: 'FitR', parameters: [15, 22, 320, 500] });
  assert.deepEqual(actions.local.destination, get('local').destination);
  assert.deepEqual([actions['direct-destination'].destination.pageNumber, actions['direct-destination'].destination.fit,
    actions['direct-destination'].destination.parameters], [3, 'FitH', [540]]);
  const remote = get('remote');
  assert.equal(remote.type, 'GoToR');
  assert.equal(remote.file.path, '技术附录.pdf');
  assert.equal(remote.file.alternateNames.DOS, 'APPENDIX.PDF');
  assert.equal(remote.newWindow, true);
  assert.deepEqual(remote.destination, { pageIndex: 3, fit: 'XYZ', parameters: [null, 430, 1.25] });
  const embedded = get('embedded');
  assert.equal(embedded.type, 'GoToE');
  assert.equal(embedded.newWindow, false);
  assert.deepEqual(embedded.destination, { name: 'Annex' });
  assert.deepEqual(embedded.targets.map(({ relation, name }) => [relation, name]), [['C', 'annex.pdf']]);
  assert.ok(snapshot.attachments.some(item => item.filename === 'annex.pdf'));
  assert.deepEqual(get('relative'), { type: 'URI', uri: 'section-3.html', baseUri: 'https://reports.example.invalid/guide/', isMap: false });
  assert.deepEqual(get('hide'), { type: 'Hide', targets: [{ ref: actions['switch-notice'].ref }, { name: 'sample.comment' }], hidden: false });
  const field = snapshot.formFields.find(item => item.name === 'Inspection');
  assert.deepEqual(get('reset'), { type: 'ResetForm', fieldsSpecified: true, fieldNames: ['Separator'], fieldRefs: [field.ref], exclude: true });
  assert.deepEqual(get('submit'), { type: 'SubmitForm', flags: 36, fieldsSpecified: true, fieldNames: ['History'], fieldRefs: [field.ref], exclude: false,
    file: { path: 'https://reports.example.invalid/forms/intake', fileSystem: 'URL' } });
  assert.equal(get('named').name, 'NextPage');
  assert.deepEqual(get('named').linkedActions[0].action, get('local'));
  assert.equal(get('script').script, '/* 校准备注 */');
  assert.match(get('script').scriptRef, /^\d+:\d+$/u);
  const launch = get('launch');
  assert.deepEqual(launch, { type: 'Launch', newWindow: false, file: { path: 'archive-notes.txt' },
    windows: { file: 'archive-notes.txt', directory: 'reports', operation: 'open', parameters: '' } });
  const media = get('Narrated reference');
  assert.equal(media.type, 'Rendition');
  assert.equal(media.annotationRef, actions['Narrated reference'].ref);
  assert.equal(media.operation, 1);
  assert.equal(media.rendition.name, 'Reading audio');
  assert.equal(media.rendition.subtype, 'MR');
  assert.equal(media.rendition.clip.subtype, 'MCD');
  assert.equal(media.rendition.clip.contentType, 'audio/wav');
  assert.deepEqual(media.rendition.clip.file, { path: 'reading.wav' });
  assert.deepEqual(snapshot.additionalActions, [{ event: 'WC', action: { type: 'JavaScript', script: '/* document closing marker */' } }]);
  const opening = snapshot.openAction;
  assert.equal(opening.type, 'GoTo');
  assert.deepEqual(opening.destination, snapshot.openDestination);
  assert.deepEqual([opening.destination.pageNumber, opening.destination.fit, opening.destination.parameters], [2, 'XYZ', [null, null, 1.3]]);
  const linked = new Map(opening.linkedActions.map(node => [node.id, node]));
  assert.deepEqual(opening.next.map(id => linked.get(id).action.type), ['GoToR', 'Named', 'URI', 'GoToR']);
  assert.equal(opening.next[0], opening.next[3]);
  assert.equal(linked.size, 4);
  assert.deepEqual(linked.get(linked.get(opening.next[1]).next[0]).action, get('local'));
  const original = pdf(13).catalog.entries.OpenAction;
  nativeChange('pdf', 13, { kind: 'pdf.setPagePresentation', pageNumber: 1, duration: 4 }, session => {
    assert.deepEqual(session.ast().model.catalog.entries.OpenAction, original);
    assert.deepEqual(pdfStructure(session).openAction, opening);
  });
});

test('PDF-P245 PDF-P246 PDF-P247 PDF-P248 PDF-P249 PDF-P250 PDF-P251 PDF-P252 PDF-P253 PDF-P254 PDF-P255 preserve native annotation geometry, flags, appearance and replies', async () => {
  const read = await reader('pdf', 13);
  const page = (await read({ page: 3 })).pages[0];
  const [mark, popup, reply] = page.annotations;
  assert.equal(mark.subtype, 'Highlight');
  assert.deepEqual(mark.rect, [90, 300, 250, 348]);
  assert.deepEqual(mark.quadPoints, [92,343,246,343,92,322,246,322,92,320,202,320,92,301,202,301]);
  assert.equal(mark.title, '林岚');
  assert.equal(mark.createdAt, "D:20261129151530+08'00'");
  assert.equal(mark.modifiedAt, 'D:20261130150512Z');
  assert.equal(mark.name, 'trace-a-001');
  assert.equal(mark.id, 'annot:' + mark.ref);
  assert.deepEqual(mark.flagNames, ['Print', 'NoZoom']);
  assert.equal(mark.flags, 12);
  assert.deepEqual(mark.color, [.12,.72,.2]);
  assert.equal(mark.opacity, .65);
  assert.deepEqual(mark.appearance.normal.map(({ state, subtype, bbox }) => [state, subtype, bbox]), [
    ['On','Form',[0,0,160,48]], ['Off','Form',[0,0,160,48]],
  ]);
  assert.equal(mark.appearanceState, 'On');
  assert.equal(mark.appearance.rollover[0].ref, mark.appearance.normal[1].ref);
  assert.equal(mark.appearance.down[0].ref, mark.appearance.normal[0].ref);
  assert.ok(page.renderOps.some(op => op.type === 'transform' && op.matrix.join() === '1,0,0,1,90,300'));
  assert.equal(popup.parentRef, mark.ref);
  assert.equal(mark.popupRef, popup.ref);
  assert.equal(reply.inReplyToRef, mark.ref);
  assert.equal(reply.replyType, 'R');
  const link = (await read({ page: 1 })).pages[0].annotations.find(item => item.name === 'local');
  assert.deepEqual(link.border, [0,0,1]);
  assert.deepEqual(link.borderDash, [4,1,2,1]);
});

test('PDF-E135 PDF-E136 round-trips an edited duration and transition while preserving the page’s presentation navigation', () => {
  const original = pdf(11);
  const originalPage = original.getPages()[2];
  const previous = extractPdfPagePresentation(original, originalPage.dict);
  const bytes = nativeChange('pdf', 11, { kind: 'pdf.setPagePresentation', pageNumber: 3, duration: 1.75,
    transition: { style: 'Split', duration: .55, axis: 'V', motion: 'O' } }, session => {
    const model = session.ast().model;
    const page = model.getPages()[2];
    assert.deepEqual(page.dict.entries.PresSteps, originalPage.dict.entries.PresSteps);
    assert.deepEqual(extractPdfPagePresentation(model, page.dict), { duration: 1.75, transition: {
      style: 'Split', duration: .55, axis: 'V', motion: 'O', direction: 0, scale: 1, opaque: false,
    }, steps: previous.steps });
  });
  const reopened = engine.pdf('cleared-show.pdf', bytes);
  reopened.apply({ kind: 'pdf.setPagePresentation', pageNumber: 3, duration: null, transition: null });
  assert.deepEqual(extractPdfPagePresentation(reopened.ast().model, reopened.ast().model.getPages()[2].dict), { steps: previous.steps });
  assert.throws(() => reopened.apply({ kind: 'pdf.setPagePresentation', pageNumber: 3, duration: -1 }), /duration/u);
  writeResult('pdf-edited-presentation.pdf', bytes);
});

test('PDF-E134 stores an XYZ document opening ratio for a stable physical page and retains its existing action chain', () => {
  const original = pdf(11);
  const chain = original.resolve(original.catalog.entries.OpenAction).entries.Next;
  const bytes = nativeChange('pdf', 11, { kind: 'pdf.setOpenView', pageNumber: 3, zoom: 1.6 }, session => {
    const model = session.ast().model;
    const opening = pdfStructure(session).openDestination;
    assert.deepEqual([opening.pageNumber, opening.fit, opening.parameters], [3, 'XYZ', [null, null, 1.6]]);
    assert.deepEqual(model.resolve(model.catalog.entries.OpenAction).entries.Next, chain);
    assert.deepEqual(model.resolve(chain), original.resolve(chain));
    assert.equal(opening.pageRef, original.getPages()[2].pageRef.objectNumber + ':0');
  });
  assert.deepEqual(Buffer.from(bytes.subarray(0, original.originalBytes.length)), original.originalBytes);
  writeResult('pdf-edited-opening-view.pdf', bytes);
});
test('PDF-P098 reads the native outline order', async () => {
  const snapshot = await (await reader('pdf', 1))({ page: 1 });
  assert.deepEqual(snapshot.outline.map(item => item.title), ['Operations report', 'Measured data', 'Calibration record', 'Final continuity marker']);
});
test('PDF-P099 resolves outline targets to the correct physical page and view', async () => {
  const snapshot = await (await reader('pdf', 1))({ page: 1 });
  assert.deepEqual(snapshot.outline.map(item => [item.pageNumber, item.fit]), [[1, 'Fit'], [4, 'Fit'], [7, 'Fit'], [10, 'Fit']]);
  assert.equal(snapshot.pages[0].annotations[0].destination.pageNumber, 10);
});
test('PDF-P113 ties the attachment to its native FileSpec and serves the correct embedded bytes', async () => {
  const [original] = collectPdfAttachmentContexts(pdf(4));
  assert.deepEqual([original.fileSpecRef.objectNumber, original.fileSpecRef.generationNumber, original.fileSpec.entries.Type.value], [17, 0, 'Filespec']);
  const get = await reader('pdf', 4);
  const [asset] = (await get({ page: 1 })).attachments;
  assert.equal(asset.filename, 'fixture-reading.csv');
  assert.equal(asset.id, original.resourceId);
  assert.ok(asset.resourceId && asset.resourceId!==asset.id);
  assert.equal((await get({page:1})).attachments[0].id,asset.id);
  const resource = await runtime.dispatch('document.resource', { id: readers.get(fixture('pdf', 4)), resource: asset.resourceId });
  assert.equal(Buffer.from(resource.base64, 'base64').toString(), 'station,readings\nNorth Pier,42\nOuter Bay,38\n');
});
test('PDF-P115 parses the EmbeddedFiles name tree without losing the source node', () => {
  const tree = pdfStructure(open('pdf', 4)).nameTrees.find(item => item.name === 'EmbeddedFiles');
  assert.deepEqual(tree.nodes.map(node => [node.ref, node.entryCount, node.kidCount]), [['19:0', 1, 0]]);
  assert.deepEqual(tree.entries.map(entry => [entry.key, entry.sourceNodeRef, entry.ref]), [['fixture-reading.csv', '19:0', '17:0']]);
});
test('PDF-P118 parses the native structure root and its document and paragraph elements', () => {
  const structure = pdfStructure(open('pdf', 8)).logicalStructure;
  assert.equal(structure.rootType, 'StructTreeRoot');
  assert.deepEqual(structure.topLevelTypes, ['Document']);
  assert.deepEqual(structure.elements.map(item => [item.type, item.ref, item.parentRef]), [
    ['Document', '14:0', '13:0'], ['P', '15:0', '14:0'], ['P', '17:0', '14:0'], ['P', '19:0', '14:0'],
  ]);
});
test('PDF-P120 parses the ParentTree reverse mapping to each StructElem', () => {
  const structure = pdfStructure(open('pdf', 8)).logicalStructure;
  assert.deepEqual(structure.parentTree.entries.map(entry => [entry.key, entry.elementRefs]), [
    [0, ['15:0']], [1, ['17:0']], [2, ['19:0']],
  ]);
});
test('PDF-P229 resolves a native named destination in the Name Tree', () => {
  const session = open('pdf', 1);
  session.apply({ kind: 'pdf.addNamedDestination', name: 'Measured output', pageNumber: 4, fit: 'XYZ', parameters: [36, 728, 1.25] });
  const saved = createPdf2DocumentSession('destinations.pdf', session.serialize());
  const result = pdfStructure(saved).namedDestinations.find(item => item.name === 'Measured output');
  assert.equal(result.pageNumber, 4);
  assert.equal(result.source, 'name-tree');
});
test('PDF-P230 preserves the XYZ target coordinates and zoom in AST and output', () => {
  const session = open('pdf', 1);
  session.apply({ kind: 'pdf.addNamedDestination', name: 'Measured output', pageNumber: 4, fit: 'XYZ', parameters: [36, 728, 1.25] });
  for (const snapshot of [pdfStructure(session), pdfStructure(createPdf2DocumentSession('destinations.pdf', session.serialize()))]) {
    const target = snapshot.namedDestinations.find(item => item.name === 'Measured output');
    assert.equal(target.fit, 'XYZ');
    assert.deepEqual(target.parameters, [36, 728, 1.25]);
  }
});
test('PDF-P264 maps two native widgets to a single radio field', () => {
  const shift = pdfStructure(open('pdf', 3)).formFields.find(field => field.name === 'shift');
  assert.deepEqual(shift.widgets.map(widget => [widget.parentRef, widget.appearanceState]), [[shift.ref, 'AM'], [shift.ref, 'Off']]);
  assert.deepEqual(shift.widgets.map(widget => widget.appearance.normal.find(value => value.state !== 'Off').state), ['AM', 'PM']);
});
const formSample = (session = open('pdf', 14)) => pdfStructure(session);
const namedField = (snapshot, name) => snapshot.formFields.find(field => field.name === name);
test('PDF-P258 reads root, parent and terminal AcroForm fields including a combined Widget field', () => {
  const snapshot = formSample();
  const parent = namedField(snapshot, 'inspection');
  const memo = namedField(snapshot, 'inspection.memo');
  assert.equal(parent.terminal, false);
  assert.equal(parent.widgets, undefined);
  assert.equal(memo.terminal, true);
  assert.ok(snapshot.acroForm.fieldRefs.includes(parent.id));
  assert.deepEqual(parent.childRefs, [memo.ref]);
  assert.equal(memo.parentRef, parent.ref);
  assert.equal(memo.widgets[0].pageNumber, 2);
});
test('PDF-P259 resolves qualified names and inherited indirect type, flags, alignment and default appearance', () => {
  const memo = namedField(formSample(), 'inspection.memo');
  assert.deepEqual([memo.partialName, memo.type, memo.flags, memo.quadding, memo.defaultAppearance],
    ['memo', 'Tx', 4098, 1, '/Helv 10 Tf 0 g']);
});
test('PDF-P260 decodes both a compressed initial text stream and its independent default value', () => {
  const memo = namedField(formSample(), 'inspection.memo');
  assert.equal(memo.value, 'Bay 07\nOK');
  assert.equal(memo.defaultValue, 'Bay 07 OK');
});
test('PDF-P261 reads the declared on and off appearance states of a checkbox and each radio widget', () => {
  const snapshot = formSample();
  const states = field => field.widgets.map(widget => widget.appearance.normal.map(value => value.state).sort());
  assert.deepEqual(states(namedField(snapshot, 'reviewed')), [['Off', 'Yes']]);
  assert.deepEqual(states(namedField(snapshot, 'shift')), [['AM', 'Off'], ['Off', 'PM']]);
});
test('PDF-P262 reads export and display strings from a choice list and its indirect option', () => {
  assert.deepEqual(namedField(formSample(), 'status').options, [
    { exportValue: 'P', displayValue: 'Pending review' }, { exportValue: 'R', displayValue: 'Review complete' },
    { exportValue: 'F', displayValue: 'Follow-up required' },
  ]);
});
test('PDF-P263 reads the lock action, names and permissions on an unsigned signature field', () => {
  assert.deepEqual(namedField(formSample(), 'supervisor').signatureLock,
    { action: 'Include', fieldNames: ['inspection.memo', 'station'], permissions: 2, signed: false });
});
test('A populated signature dictionary still blocks incremental editing', () => {
  const session = open('pdf', 14);
  const model = session.ast().model;
  const supervisor = namedField(formSample(session), 'supervisor');
  const [number, generation] = supervisor.ref.split(':').map(Number);
  const fieldRef = pdfRef(number, generation);
  const field = model.resolve(fieldRef);
  const signatureRef = pdfRef(maxPdfObjectNumber(model) + 1);
  const bytes = createPdfIncrementalUpdate(model, { objects: [
    { ref: fieldRef, value: pdfDict({ ...field.entries, V: signatureRef }) },
    { ref: signatureRef, value: pdfDict({ Type: pdfName('Sig'), ByteRange: [0, 1, 3, 2], Contents: 'test' }) },
  ] });
  assert.throws(() => engine.pdf('signature-guard.pdf', bytes), /Signed PDF editing is blocked/u);
});
test('PDF-P266 reads inherited multiline and MaxLen properties on the editable terminal field', () => {
  const memo = namedField(formSample(), 'inspection.memo');
  assert.deepEqual(memo.flagNames, ['Required', 'Multiline']);
  assert.equal(memo.maxLength, 12);
});
test('PDF-P268 retains the native /CO order independently of field-tree traversal', () => {
  const snapshot = formSample();
  assert.deepEqual(snapshot.acroForm.calculationOrder,
    ['status', 'inspection.memo'].map(name => namedField(snapshot, name).id));
});
function annotationOrderNames(session, pageNumber) {
  const structure = pdfStructure(session);
  const order = structure.annotationTabOrders.find(item => item.pageNumber === pageNumber);
  const names = new Map(structure.formFields.flatMap(field => (field.widgets ?? []).map(widget => [widget.id, field.name])));
  return order.entries.map(entry => entry.subtype === 'Link' ? 'link' : names.get(entry.id)?.at(-1));
}
test('PDF-P265 reads all five annotation tab orders from native page and structure objects', async () => {
  const session = open('pdf', 15);
  const structure = pdfStructure(session);
  assert.deepEqual(structure.annotationTabOrders.map(order => order.declaredMode), ['A', 'W', 'R', 'C', 'S']);
  assert.deepEqual([1, 2, 3, 4, 5].map(page => annotationOrderNames(session, page)), [
    ['d', 'link', 'b', 'c', 'a'], ['d', 'b', 'c', 'a', 'link'],
    ['a', 'b', 'c', 'd', 'link'], ['a', 'c', 'link', 'b', 'd'], ['b', 'd', 'a', 'link', 'c'],
  ]);
  const preview = await reader('pdf', 15);
  assert.deepEqual((await preview({ page: 2 })).annotationTabOrders.map(order => order.mode), ['A', 'W', 'R', 'C', 'S']);
});
test('PDF-P301 decodes native widget highlighting, borders, appearance streams and structural ancestry', () => {
  const structure = pdfStructure(open('pdf', 15));
  const widget = structure.formFields.find(field => field.name === 'p5_b').widgets[0];
  assert.equal(widget.subtype, 'Widget');
  assert.equal(widget.structParent, 0);
  assert.equal(widget.highlightingMode, 'N');
  assert.ok(widget.appearance.normal[0].ref);
  assert.ok(widget.appearanceCharacteristics.backgroundColor.length);
  assert.ok(widget.borderStyle.width >= 0);
});
test('PDF-E185 round-trips a manual Widget order while retaining other annotation positions', () => {
  nativeChange('pdf', 15, session => {
    const widgets = pdfStructure(session).formFields.filter(field => field.name.startsWith('p1_'));
    const widgetIds = ['c', 'a', 'd', 'b'].map(suffix => widgets.find(field => field.name.endsWith(suffix)).widgets[0].id);
    assert.throws(() => session.apply({ kind: 'pdf.setPageTabOrder', pageNumber: 1, mode: 'W', widgetIds: [widgetIds[0]] }), /each widget/u);
    return { kind: 'pdf.setPageTabOrder', pageNumber: 1, mode: 'W', widgetIds };
  }, session => {
    const raw = pdfStructure(session).pageAnnotations.get(1);
    assert.equal(raw[1].subtype, 'Link');
    assert.deepEqual(annotationOrderNames(session, 1), ['c', 'a', 'd', 'b', 'link']);
    assert.deepEqual(annotationOrderNames(session, 5), ['b', 'd', 'a', 'link', 'c']);
  });
  nativeChange('pdf', 3, { kind: 'pdf.setPageTabOrder', pageNumber: 1, mode: 'W' }, session => {
    assert.equal(session.ast().model.catalog.entries.Version?.value, '2.0');
  });
});

const pdfValue = (fieldName, value) => ({ kind: 'pdf.setFormFieldValue', fieldName, value });

const createdPdfFields = [
  ['E175', 'text', 'manifest', 55, 571, 210, 26, {}, 'Tx', 0, 1],
  ['E176', 'choice', 'destination', 295, 571, 214, 26, { options: ['North route', 'South route'] }, 'Ch', 1 << 17, 1],
  ['E177', 'checkbox', 'sealed', 55, 426, 24, 24, {}, 'Btn', 0, 1],
  ['E178', 'radio', 'receiving', 277, 438, 180, 23, { options: ['Day', 'Night'] }, 'Btn', 1 << 15, 2],
  ['E179', 'signature', 'approval', 55, 274, 224, 44, {}, 'Sig', 0, 1],
  ['E180', 'button', 'followup', 349, 274, 148, 28, { caption: 'Follow up' }, 'Btn', 1 << 16, 1],
];
const createPdfField = ([, fieldType, name, x, y, width, height, extras]) => ({
  kind: 'pdf.addFormField', pageNumber: 1, fieldType, name, x, y, width, height, ...extras,
});
for (const item of createdPdfFields) {
  const [id, fieldType, name, x, y, width, height, extras, nativeType, flags, count] = item;
  test(`PDF-${id} adds a ${fieldType} field to the AcroForm tree and links its page Widgets`, () => {
    const source = readFileSync(fixture('pdf', 16));
    const bytes = nativeChange('pdf', 16, createPdfField(item), session => {
      const { formFields, pageAnnotations } = pdfStructure(session);
      const field = formFields.find(item => item.name === name);
      assert.equal(field.type, nativeType);
      assert.equal(field.flags ?? 0, flags);
      assert.equal(field.widgets.length, count);
      assert.deepEqual(field.widgets[0].rect, [x, y - height, x + width, y]);
      for (const widget of field.widgets) {
        assert.ok(pageAnnotations.get(1).some(annotation => annotation.id === widget.id));
        assert.ok(widget.appearance.normal.every(state => state.ref));
      }
      assert.equal(formFields.find(field => field.name === 'intake.reference').value, 'RUN-418');
      if (fieldType === 'choice') assert.deepEqual(field.options.map(option => option.exportValue), extras.options);
      if (fieldType === 'checkbox' || fieldType === 'radio') {
        assert.equal(field.value, 'Off');
        assert.deepEqual(field.widgets.map(widget => widget.appearance.normal.find(state => state.state !== 'Off').state), extras.options ?? ['Yes']);
      }
      if (fieldType === 'signature' || fieldType === 'button') assert.equal(field.value, undefined);
      if (fieldType === 'button') assert.equal(field.widgets[0].appearanceCharacteristics.normalCaption, 'Follow up');
    });
    assert.deepEqual(bytes.subarray(0, source.length), source);
  });
}
const formDefinition = (session, name = 'intake.reference') => pdfStructure(session).formFields.find(field => field.name === name);
const updatePdfField = (session, changes) => ({ kind: 'pdf.updateFormField', fieldId: formDefinition(session).id, ...changes });
test('PDF-E181 renames only the partial name and updates explicit qualified-name action targets', () => {
  const source = open('pdf', 16);
  const { ref, parentRef, widgets } = formDefinition(source);
  assert.throws(() => source.apply(updatePdfField(source, { partialName: 'bad.name' })), /without periods/u);
  assert.throws(() => source.apply(updatePdfField(source, { partialName: 'route' })), /already exists/u);
  nativeChange('pdf', 16, source => updatePdfField(source, { partialName: 'manifest' }), session => {
    const renamed = formDefinition(session, 'intake.manifest');
    assert.deepEqual([renamed.ref, renamed.parentRef, renamed.widgets[0].ref], [ref, parentRef, widgets[0].ref]);
    assert.equal(formDefinition(session), undefined);
    const reset = pdfStructure(session).pageAnnotations.get(3)[0].action;
    assert.deepEqual(reset.fieldNames, ['intake.manifest']);
  });
});
test('PDF-E182 edits a reset default without changing current values until the reset action', () => {
  const bytes = nativeChange('pdf', 16, source => updatePdfField(source, { defaultValue: 'RUN-100' }), session => {
    const field = formDefinition(session);
    assert.deepEqual([field.value, field.defaultValue], ['RUN-418', 'RUN-100']);
  });
  const session = engine.pdf('dispatch-default.pdf', bytes);
  session.apply({ kind: 'pdf.resetForm', fieldNames: ['intake.reference'] });
  const saved = engine.pdf('reset-dispatch.pdf', session.serialize());
  assert.equal(formDefinition(saved).value, 'RUN-100');
  assert.equal(formDefinition(saved, 'intake.route').value, 'N-2');
});
test('PDF-E183 stores a Unicode alternate field name without changing the field identity or value', () => {
  nativeChange('pdf', 16, source => updatePdfField(source, { alternateName: '到站清单 / Incoming manifest' }), session => {
    const field = formDefinition(session);
    assert.deepEqual([field.alternateName, field.name, field.value], ['到站清单 / Incoming manifest', 'intake.reference', 'RUN-418']);
  });
});
test('PDF-E184 resizes the chosen Widget in PDF points while retaining its appearance and siblings', () => {
  const original = open('pdf', 16);
  const widget = formDefinition(original).widgets[0];
  const route = formDefinition(original, 'intake.route').widgets[0];
  nativeChange('pdf', 16, source => updatePdfField(source, { widgetId: widget.id, width: 302.5, height: 44.25 }), session => {
    const changed = formDefinition(session).widgets[0];
    assert.deepEqual(changed.rect, [55, 517.75, 357.5, 562]);
    assert.deepEqual(changed.appearance, widget.appearance);
    assert.deepEqual(formDefinition(session, 'intake.route').widgets[0].rect, route.rect);
  });
});
test('PDF form creation and definition edits remain atomic when they share a native batch', () => {
  const blank = open('pdf', 1);
  blank.apply(createPdfField(createdPdfFields[0]));
  blank.apply(pdfValue('manifest', 'M-11'));
  assert.equal(formDefinition(engine.pdf('new-form.pdf', blank.serialize()), 'manifest').value, 'M-11');
  const session = open('pdf', 16);
  session.apply({ kind: 'document.batch', commands: [
    ...createdPdfFields.map(createPdfField),
    updatePdfField(session, { partialName: 'manifestRef', defaultValue: 'RUN-200' }),
    { kind: 'pdf.resetForm', fieldNames: ['intake.manifestRef'] },
    pdfValue('destination', 'North route'), pdfValue('sealed', 'Yes'), pdfValue('receiving', 'Night'),
  ] });
  const saved = session.serialize();
  const reopened = engine.pdf('dispatch-form-edited.pdf', saved);
  assert.equal(formDefinition(reopened, 'intake.manifestRef').value, 'RUN-200');
  assert.equal(formDefinition(reopened, 'destination').value, 'North route');
  assert.equal(formDefinition(reopened, 'sealed').widgets[0].appearanceState, 'Yes');
  assert.deepEqual(formDefinition(reopened, 'receiving').widgets.map(widget => widget.appearanceState), ['Off', 'Night']);
  assert.equal(session.undo(), true);
  assert.equal(formDefinition(session).value, 'RUN-418');
  assert.equal(formDefinition(session, 'manifest'), undefined);
  assert.equal(session.redo(), true);
  assert.deepEqual(session.serialize(), saved);
  writeResult('dispatch-form-edited.pdf', saved);
});

const fieldDataFile = join(source, '__echoink_document_fixtures__', 'pdf', 'pdf-17-field-import.xfdf');
const importPdfFields = () => ({ kind: 'pdf.importFormData', dataBase64: readFileSync(fieldDataFile).toString('base64') });
const followupAction = session => {
  const field = formDefinition(session, 'followup');
  return { kind: 'pdf.setFormAction', fieldId: field.id, widgetId: field.widgets[0].id, action: 'reset', fieldNames: ['intake.manifestRef'] };
};
test('PDF-E186 configures a pushbutton reset action and preserves it through save, activation and clearing', () => {
  const bytes = nativeChange('pdf', 17, followupAction, session => {
    const action = formDefinition(session, 'followup').widgets[0].action;
    assert.equal(action.type, 'ResetForm');
    assert.equal(action.fieldsSpecified, true);
    assert.deepEqual(action.fieldRefs, [formDefinition(session, 'intake.manifestRef').ref]);
  });
  const session = engine.pdf('form-action.pdf', bytes);
  session.apply(importPdfFields());
  const button = formDefinition(session, 'followup');
  session.apply({ kind: 'pdf.executeFormAction', fieldName: button.name, widgetId: button.widgets[0].id });
  assert.equal(formDefinition(session, 'intake.manifestRef').value, 'RUN-200');
  assert.equal(formDefinition(session, 'destination').value, 'South route');
  session.apply({ ...followupAction(session), action: 'none' });
  assert.equal(formDefinition(engine.pdf('no-action.pdf', session.serialize()), 'followup').widgets[0].action, undefined);
});
test('PDF-E187 imports nested XFDF values by qualified name and writes matching values and appearance states', () => {
  const bytes = nativeChange('pdf', 17, importPdfFields(), session => {
    assert.equal(formDefinition(session, 'intake.manifestRef').value, 'RUN-787 & REVIEW');
    assert.equal(formDefinition(session, 'intake.route').value, 'N-2');
    assert.equal(formDefinition(session, 'manifest').value, '  M-19 & Arrival  ');
    assert.equal(formDefinition(session, 'destination').value, 'South route');
    assert.deepEqual(formDefinition(session, 'labels').value, ['Priority', 'Temperature']);
    assert.deepEqual(formDefinition(session, 'labels').selectedIndexes, [0, 1]);
    assert.equal(formDefinition(session, 'sealed').widgets[0].appearanceState, 'Off');
    assert.deepEqual(formDefinition(session, 'receiving').widgets.map(widget => widget.appearanceState), ['Day', 'Off']);
    assert.equal(formDefinition(session, 'other.unknown'), undefined);
  });
  const session = engine.pdf('interchange.pdf', bytes);
  const invalid = readFileSync(fieldDataFile, 'utf8').replace('South route', 'Unknown route').replace('RUN-787', 'RUN-001');
  assert.throws(() => session.apply({ kind: 'pdf.importFormData', dataBase64: Buffer.from(invalid).toString('base64') }), /not present in Opt/u);
  assert.equal(formDefinition(session, 'intake.manifestRef').value, 'RUN-787 & REVIEW');
  writeResult('dispatch-form-imported.pdf', bytes);
});
test('PDF-E188 exports typed form data from the document route as interoperable XFDF', async () => {
  const read = await reader('pdf', 17);
  const { xfdf } = await read({ view: 'form-data' });
  assert.match(xfdf, /<field name="intake">\s+<field name="manifestRef">/u);
  const values = parsePdfXfdfFields(Buffer.from(xfdf));
  assert.deepEqual(values.get('intake.manifestRef'), ['RUN-200']);
  assert.deepEqual(values.get('receiving'), ['Night']);
  assert.deepEqual(values.get('labels'), ['Priority']);
  assert.equal(values.has('intake.route'), false, 'NoExport sibling stays out of XFDF');
  assert.equal(values.has('followup'), false);
  assert.equal(values.has('approval'), false);
  const bytes = Buffer.from(xfdf);
  const utf16 = Buffer.concat([Buffer.from([255, 254]), Buffer.from(xfdf.replace('UTF-8', 'UTF-16'), 'utf16le')]);
  assert.deepEqual(parsePdfXfdfFields(utf16), parsePdfXfdfFields(bytes));
  writeResult('dispatch-form-exported.xfdf', bytes);
});
const fieldFlatten = (session, names) => ({ kind: 'pdf.flattenFields', fieldIds: names.map(name => formDefinition(session, name).id) });
const rotateStamp = session => pdfStructure(session).pageAnnotations.get(2).find(item => item.contents === 'Rotated result stamp');
const annotationFlatten = session => ({ kind: 'pdf.flattenAnnotations', pageNumber: 2, annotationIds: [rotateStamp(session).id] });
function taggedPdfObject(session, index) {
  const model = session.ast().model;
  const root = model.resolve(model.catalog.entries.StructTreeRoot);
  const tag = model.resolve(model.resolve(root.entries.K)[index]);
  const object = model.resolve(model.resolve(tag.entries.K).entries.Obj);
  const parents = model.resolve(root.entries.ParentTree);
  assert.equal(parents.entries.Nums[index * 2], index);
  assert.deepEqual(model.resolve(parents.entries.Nums[index * 2 + 1]), tag);
  assert.equal(object.dict.entries.StructParent, index);
  return object;
}
test('PDF-E189 flattens selected fields on multiple pages, retains appearance and prunes only the selected field tree nodes', () => {
  const names = ['manifest', 'intake.manifestRef', 'sealed'];
  const bytes = nativeChange('pdf', 17, session => fieldFlatten(session, names), session => {
    const model = session.ast().model;
    for (const name of names) assert.equal(formDefinition(session, name), undefined);
    assert.equal(formDefinition(session, 'intake.route').value, 'N-2');
    assert.equal(formDefinition(session, 'receiving').value, 'Night');
    assert.ok(rotateStamp(session));
    assert.equal(model.getPages()[0].dict.entries.Contents.length, 3);
    assert.ok(model.getPages()[1].dict.entries.Contents.length > 1);
    assert.equal(taggedPdfObject(session, 1).dict.entries.Subtype.value, 'Form');
  });
  writeResult('dispatch-form-flattened.pdf', bytes);
});
test('PDF-E190 preserves rotated appearance placement, working page resources and structure when flattening one annotation', () => {
  const bytes = nativeChange('pdf', 17, annotationFlatten, session => {
    const model = session.ast().model;
    const stamp = taggedPdfObject(session, 0);
    assert.deepEqual(stamp.dict.entries.Matrix, [0, 1, -1, 0, 20, -13]);
    const page = model.getPages()[1];
    const placement = pdfDrawingStream(session, page.dict.entries.Contents.at(-1));
    const draw = placement.nodes.findIndex(node => node.operator === 'Do');
    assert.deepEqual(placement.nodes[draw-1].operands, [5.25, 0, 0, 1.9, 406.75, 298]);
    assert.equal(placement.nodes[draw].operands[0].value, 'MokrewFlatten1');
    const annots = pdfStructure(session).pageAnnotations.get(2);
    assert.equal(annots.some(annotation => annotation.contents === 'Rotated result stamp'), false);
    assert.ok(annots.some(annotation => annotation.contents === 'Keep this review marker'));
    assert.equal(formDefinition(session, 'intake.manifestRef').value, 'RUN-200');
  });
  writeResult('dispatch-annotation-flattened.pdf', bytes);
});

const reviewPage = (session, page = 1) => pdfStructure(session).pageAnnotations.get(page) ?? [];
const reviewNote = (session, contents = 'Check gate clearance') => reviewPage(session).find(item => item.contents === contents);
const reviewAdd = (kind, fields) => ({ kind: 'pdf.' + kind, pageNumber: 1, ...fields });
const reviewGeometry = { x: 318, y: 450, width: 140, height: 30 };
const routingQuads = [52, 624, 240, 624, 52, 610, 240, 610, 52, 598, 231, 598, 52, 583, 231, 583];
const drawingArea = [74, 421, 160, 421, 74, 391, 160, 391];
const evidenceAttachment = Buffer.from('Gate 4 / Clearance verified\n');
const annotationCases = [
  ...['Highlight', 'Underline', 'StrikeOut', 'Squiggly'].map((type, index) => [140 + index, type,
    reviewAdd('addTextMarkupAnnotation', { markupType: type, quadPoints: routingQuads }),
    item => assert.deepEqual(item.quadPoints, routingQuads)]),
  ...['Square', 'Circle'].map(type => [144, type, reviewAdd('addShapeAnnotation', { shapeType: type, geometry: [70, 359, 123, 391] }),
    item => assert.deepEqual(item.rect, [70, 359, 123, 391])]),
  [145, 'FreeText', reviewAdd('addFreeTextAnnotation', { ...reviewGeometry, text: 'Align the vents' }), item => assert.equal(item.contents, 'Align the vents')],
  [146, 'Text', reviewAdd('addTextAnnotation', { ...reviewGeometry, width: 24, height: 24, text: '请核对出口', authorName: 'Review desk' }), item =>
    assert.deepEqual([item.contents, item.title], ['请核对出口', 'Review desk'])],
  [147, 'Stamp', reviewAdd('addStampAnnotation', { ...reviewGeometry, stampName: 'Approved', text: 'Release approved' }), item =>
    assert.deepEqual([item.iconName, item.contents], ['Approved', 'Release approved'])],
  [148, 'Ink', reviewAdd('addInkAnnotation', { inkList: [[120, 180, 129, 202, 151, 204], [175, 215, 194, 227]], width: 2.25 }), item =>
    assert.deepEqual(item.inkList, [[120, 180, 129, 202, 151, 204], [175, 215, 194, 227]])],
  [149, 'Line', reviewAdd('addShapeAnnotation', { shapeType: 'Line', geometry: [80, 210, 180, 225], lineEndings: ['None', 'OpenArrow'] }), item =>
    assert.deepEqual(item.lineEndings, ['None', 'OpenArrow'])],
  [150, 'Caret', reviewAdd('addCaretAnnotation', { ...reviewGeometry, width: 18, height: 18, symbol: 'P', text: 'Insert paragraph' }), item =>
    assert.deepEqual([item.caretSymbol, item.contents], ['P', 'Insert paragraph'])],
  [151, 'FileAttachment', reviewAdd('addFileAttachmentAnnotation', { ...reviewGeometry, width: 24, height: 24, iconName: 'Paperclip',
    filename: 'clearance.txt', contentType: 'text/plain', dataBase64: evidenceAttachment.toString('base64') }), (item, session) => {
      const asset = session.readPreviewResource(item.fileAttachment.resourceId);
      assert.equal(item.fileAttachment.filename, 'clearance.txt');
      assert.deepEqual(asset.bytes, evidenceAttachment);
    }],
  [152, 'Highlight', reviewAdd('addTextMarkupAnnotation', { markupType: 'Highlight', quadPoints: drawingArea }), item =>
    assert.deepEqual(item.rect, [74, 391, 160, 421])],
  [153, 'Line', reviewAdd('addShapeAnnotation', { shapeType: 'Line', geometry: [220, 185, 328, 185], lineEndings: ['OpenArrow', 'OpenArrow'],
    calibration: { unit: 'cm', unitPerPoint: .125 } }), item => assert.deepEqual(item.measurement,
      { kind: 'length', value: 13.5, unit: 'cm', axisUnit: 'cm', unitPerPoint: .125, factor: 1, ratio: '72 pt = 9 cm' })],
  [154, 'Polygon', reviewAdd('addShapeAnnotation', { shapeType: 'Polygon', geometry: [210, 238, 306, 238, 306, 318, 210, 318],
    calibration: { unit: 'cm', unitPerPoint: .125 } }), item => assert.deepEqual(item.measurement,
      { kind: 'area', value: 120, unit: 'cm^2', axisUnit: 'cm', unitPerPoint: .125, factor: 1, ratio: '72 pt = 9 cm' })],
];
for (const [id, type, command, verify] of annotationCases) {
  test(`PDF-E${id} ${type} creation writes an editable annotation with a native normal appearance`, () => {
    nativeChange('pdf', 18, command, (session, _bytes, reopened) => {
      const item = reviewPage(session).at(-1);
      assert.equal(item.subtype, type);
      assert.ok(item.id && item.ref && item.appearance.normal[0].ref);
      const appearance = pdfDrawingStream(session, item.appearance.normal[0].ref);
      assert.ok(appearance.nodes.length > 0);
      if (!reopened) assert.ok(session.ast().contentStreams.has(item.appearance.normal[0].ref.replace(':',' ')));
      assert.equal(reviewNote(session).title, 'Ada');
      verify(item, session);
    });
  });
}
const editOutline = (session, kind, properties) => reviewAdd(kind, { annotationId: reviewNote(session, 'Handoff outline').id, ...properties });
test('PDF-E155 changes the painted annotation color and native /C entry', () => {
  nativeChange('pdf', 18, session => editOutline(session, 'updateShapeAnnotation', { color: [0.1, 0.4, 0.7] }), session => {
    const item = reviewNote(session, 'Handoff outline');
    const source = pdfDrawingStream(session, item.appearance.normal[0].ref);
    assert.deepEqual(item.color, [0.1, 0.4, 0.7]);
    assert.deepEqual(source.nodes.find(node => node.operator === 'RG').operands, [0.1, 0.4, 0.7]);
  });
});
test('PDF-E156 writes opacity both to the annotation and its native appearance graphics state', () => {
  nativeChange('pdf', 18, session => editOutline(session, 'updateShapeAnnotation', { opacity: .45 }), session => {
    const item = reviewNote(session, 'Handoff outline');
    const model = session.ast().model;
    const source = model.resolve(pdfRef(Number(item.appearance.normal[0].ref.split(':')[0])));
    assert.equal(item.opacity, .45);
    assert.equal(source.dict.entries.Resources.entries.ExtGState.entries.GS0.entries.CA, .45);
  });
});
test('PDF-E157 moves an annotation and preserves the original authored appearance object', () => {
  const original = reviewNote(open('pdf', 18), 'Handoff outline');
  nativeChange('pdf', 18, session => editOutline(session, 'moveAnnotation', { x: 390, y: 345 }), session => {
    const item = reviewNote(session, 'Handoff outline');
    assert.deepEqual(item.rect, [390, 345, 484, 400]);
    assert.equal(item.appearance.normal[0].ref, original.appearance.normal[0].ref);
  });
});
test('PDF-E158 writes dashed border style and width into /BS and the visible Form XObject', () => {
  nativeChange('pdf', 18, session => editOutline(session, 'updateShapeAnnotation', { borderStyle: 'D', width: 3.5 }), session => {
    const item = reviewNote(session, 'Handoff outline');
    assert.deepEqual([item.borderStyle.style, item.borderStyle.width, item.borderStyle.dashPattern], ['D', 3.5, [4, 3]]);
    const source = pdfDrawingStream(session, item.appearance.normal[0].ref);
    assert.deepEqual(source.nodes.find(node => node.operator === 'w').operands, [3.5]);
    assert.deepEqual(source.nodes.find(node => node.operator === 'd').operands, [[4, 3], 0]);
  });
});
for (const [id, state] of [[159, undefined], [160, 'Completed'], [161, 'None']]) {
  test(`PDF-E${id} stores the ${state ?? 'reply'} as a native Text annotation linked to the selected review item`, () => {
    nativeChange('pdf', 18, session => reviewAdd('addReplyAnnotation', { parentAnnotationId: reviewNote(session).id,
      replyType: 'R', authorName: 'Ada', text: state ? '' : 'Lane verified', x: 522, y: 612, width: 22, height: 22,
      ...(state ? { stateModel: 'Review', state } : {}) }), session => {
      const reply = reviewPage(session).at(-1);
      assert.equal(reply.inReplyToRef, reviewNote(session).ref);
      assert.equal(reply.title, 'Ada');
      assert.equal(reply.state, state);
      if (state) assert.equal(reply.flags, 2);
      else assert.ok(reply.appearance.normal[0].ref);
    });
  });
}
test('PDF-E162 deletes the selected native annotation and preserves unrelated pages and authored annotations', () => {
  nativeChange('pdf', 18, session => editOutline(session, 'deleteAnnotation', {}), session => {
    assert.equal(reviewNote(session, 'Handoff outline'), undefined);
    assert.equal(reviewNote(session).title, 'Ada');
    assert.deepEqual(reviewPage(session, 2).map(item => item.contents), ['Review lift clearance', 'Check scale label']);
  });
});
test('PDF review projection spans pages; complete authored geometry renders and survives reopen', async () => {
  const read = await reader('pdf', 18);
  const { annotationIndex } = await read({ page: 1 });
  assert.deepEqual(annotationIndex.map(({ title, pageNumber }) => [title, pageNumber]), [['Ada', 1], ['Omar', 1], ['Ada', 2], ['Omar', 2]]);
  const session = open('pdf', 18);
  session.apply({ kind: 'document.batch', commands: annotationCases.filter(([id, type]) => id >= 147 && id <= 154 && id !== 152
    && type !== 'Caret').map(([, , command]) => command) });
  const saved = session.serialize();
  assert.ok(reviewPage(engine.pdf('dispatch-review-edited.pdf', saved)).some(item => item.measurement?.value === 120));
  writeResult('dispatch-review-edited.pdf', saved);
});

const exchangeName = '__echoink_document_fixtures__/pdf/pdf-19-review-exchange.xfdf';
const exchangeImport = (data = readFileSync(join(source, exchangeName))) => ({ kind: 'pdf.importAnnotations', dataBase64: Buffer.from(data).toString('base64') });
const exchangeItems = session => [...pdfStructure(session).pageAnnotations.values()].flat();
const objectGraph = session => createPdfPreviewDocumentSourceFromModel('Depot handoff.pdf', session.ast().model);
const withExchange = () => {
  const session = open('pdf', 19);
  session.apply(exchangeImport());
  return session;
};

test('PDF-E165 imports a two-page XFDF atomically as native annotations, with forward reply links and stable merging', () => {
  const original = open('pdf', 19);
  const anchor = exchangeItems(original).find(item => item.name === 'nd-anchor');
  const bytes = nativeChange('pdf', 19, exchangeImport(), session => {
    const items = exchangeItems(session);
    assert.equal(items.length, 20);
    const find = name => items.find(item => item.name === name);
    assert.equal(find('nd-anchor').ref, anchor.ref);
    assert.equal(find('nd-anchor').contents, 'Verify Route D before release');
    assert.equal(find('nd-popup').parentRef, anchor.ref);
    assert.equal(find('nd-anchor').popupRef, find('nd-popup').ref);
    assert.equal(find('nd-reply').inReplyToRef, anchor.ref);
    assert.equal(find('nd-reply').contents, '出口已核实 & logged');
    assert.equal(find('nd-state').state, 'Completed');
    assert.equal(find('nd-state').inReplyToRef, anchor.ref);
    assert.equal(find('nd-untouched').contents, 'Keep this native note');
    assert.equal(find('nd-checksheet').fileAttachment.contentType, 'text/plain');
    assert.equal(session.readPreviewResource(find('nd-checksheet').fileAttachment.resourceId).bytes.toString(), 'Depot ND-047\n');
  });
  const reopened = engine.pdf('Exchange.pdf', bytes);
  const count = reopened.ast().model.objects.size;
  const ids = exchangeItems(reopened).map(item => item.ref);
  reopened.apply(exchangeImport());
  assert.deepEqual(exchangeItems(reopened).map(item => item.ref), ids);
  assert.equal(reopened.ast().model.objects.size, count, 'A repeated import reuses annotation references and appearances');
  writeResult('handoff-review-xfdf-import.pdf', bytes);
});

test('PDF-E166 exports selected annotations and page ranges, including the reply parent rather than unrelated review items', async () => {
  const session = withExchange();
  const reply = exchangeItems(session).find(item => item.name === 'nd-reply');
  const read = objectGraph(session);
  const selected = read.readAnnotationData({ pageNumbers: [1], annotationIds: [reply.id] });
  assert.match(selected, /<f href="Depot handoff.pdf"/u);
  assert.match(selected, /inreplyto="nd-anchor"/u);
  assert.match(selected, /出口已核实 &amp; logged/u);
  assert.deepEqual(new Set(parsePdfXfdfAnnotations(Buffer.from(selected)).map(item => item.name)), new Set(['nd-reply', 'nd-anchor']));
  const range = read.readAnnotationData({ pageNumbers: [2] });
  const exported = parsePdfXfdfAnnotations(Buffer.from(range));
  assert.ok(exported.length > 5 && exported.every(item => item.pageNumber === 2));
  assert.match(range, /style="dash"/u);
  assert.match(range, /<gesture>90,200;124,233;163,215<\/gesture>/u);
  const file = exported.find(item => item.name === 'nd-checksheet').attachment;
  assert.equal(file.filename, 'depot-check.txt');
  assert.equal(Buffer.from(file.bytes).toString(), 'Depot ND-047\n');
  assert.throws(() => read.readAnnotationData({ pageNumbers: [2], annotationIds: [reply.id] }), /selection no longer exists/u);
  const cloned = open('pdf', 19);
  cloned.apply(exchangeImport(range));
  const expected = exchangeItems(session).filter(item => item.pageNumber === 2).map(item => [item.name, item.rect, item.contents]);
  assert.deepEqual(exchangeItems(engine.pdf('roundtrip.pdf', cloned.serialize())).filter(item => item.pageNumber === 2)
    .map(item => [item.name, item.rect, item.contents]), expected);
  writeResult('handoff-review-page-two.xfdf', range);
});

test('XFDF native import rolls back invalid pages, duplicated names, dangling replies, cycles and document declarations', () => {
  const document = '<xfdf xmlns="http://ns.adobe.com/xfdf/"><annots>';
  const note = (name, page, parent = '') => `<text name="${name}" page="${page}" rect="10,20,34,45" ${parent ? 'inreplyto="' + parent + '"' : ''}/>`;
  const body = value => document + value + '</annots></xfdf>';
  const session = open('pdf', 19);
  const original = session.serialize();
  for (const [xml, message] of [
    [body(note('safe', 0) + note('missing', 4)), /page does not exist/u],
    [body(note('safe', 0) + note('safe', 0)), /Ambiguous/u],
    [body(note('safe', 0) + note('missing', 0, 'unknown-parent')), /Unknown.*target/u],
    [body(note('a', 0, 'b') + note('b', 0, 'a')), /Circular/u],
    ['<!DOCTYPE xfdf [<!ENTITY example "test">]>' + body(note('safe', 0)), /type declarations/u],
  ]) {
    assert.throws(() => session.apply(exchangeImport(xml)), message);
    assert.deepEqual(session.serialize(), original);
    assert.equal(session.state().dirty, false);
  }
});

test('XFDF native import inside a transaction sees the newly created page and undo reverts the entire graph', () => {
  const session = open('pdf', 19);
  const xml = '<xfdf xmlns="http://ns.adobe.com/xfdf/"><annots><text page="2" rect="20,30,42,52" name="third"><contents>New third page</contents></text></annots></xfdf>';
  session.apply({ kind: 'document.batch', commands: [
    { kind: 'pdf.insertBlankPage', position: 3, width: 612, height: 792 },
    exchangeImport(xml),
  ] });
  assert.equal(reviewPage(session, 3)[0].contents, 'New third page');
  assert.ok(session.undo());
  assert.equal(session.ast().model.getPages().length, 2);
  assert.ok(session.redo());
  assert.equal(reviewPage(engine.pdf('review.pdf', session.serialize()), 3)[0].contents, 'New third page');
});

const nativeExchange = () => exchangeItems(engine.pdf('Exchange.pdf', withExchange().serialize()));
test('PDF-P283 reads native Link dictionaries with different destination and activation forms', () => {
  const links = reviewPage(open('pdf', 13)).filter(item => item.subtype === 'Link');
  const local = links.find(item => item.name === 'local');
  const remote = links.find(item => item.name === 'remote');
  assert.deepEqual(local.destination.parameters, [15, 22, 320, 500]);
  assert.equal(local.destination.fit, 'FitR');
  assert.equal(local.action.type, 'GoTo');
  assert.deepEqual(local.borderDash, [4, 1, 2, 1]);
  assert.equal(remote.action.type, 'GoToR');
  assert.equal(remote.action.file.path, '技术附录.pdf');
  assert.equal(remote.action.destination.pageIndex, 3);
});
const shapeEvidence = [
  [282, 'nd-anchor', 'Text', value => assert.deepEqual([value.iconName, value.flagNames, value.subject, value.createdAt],
    ['Note', ['Print', 'NoZoom', 'NoRotate'], 'Access & handoff', 'D:20261125130000Z'])],
  [284, 'nd-note-box', 'FreeText', value => {
    assert.deepEqual([value.justification, value.padding, value.intent], [0, [2, 4, 2, 4], 'FreeText']);
    assert.match(value.defaultAppearance, /11 Tf/u);
    assert.match(value.defaultStyle, /font-size:11pt/u);
    assert.match(value.richText, /<b>Gate D<\/b>/u);
  }],
  [285, 'nd-route', 'Line', value => assert.deepEqual([value.linePoints, value.lineEndings, value.borderStyle.dashPattern], [[90, 425, 240, 484], ['None', 'OpenArrow'], [6, 2]])],
  [286, 'nd-square', 'Square', value => assert.deepEqual([value.rect, value.borderStyle.width, value.interiorColor.length], [[76, 274, 215, 381], 1.75, 3])],
  [287, 'nd-circle', 'Circle', value => assert.deepEqual([value.rect, value.borderStyle.width, value.interiorColor.length], [[388, 415, 497, 503], 2, 3])],
  [288, 'nd-polygon', 'Polygon', value => assert.deepEqual(value.vertices, [275, 302, 307, 370, 373, 341, 355, 298])],
  [289, 'nd-polyline', 'PolyLine', value => assert.deepEqual(value.vertices, [430, 275, 466, 352, 520, 294])],
  [290, 'nd-highlight', 'Highlight', value => assert.deepEqual([value.quadPoints, value.opacity], [[48, 628, 260, 628, 48, 616, 260, 616], .38])],
  [291, 'nd-underline', 'Underline', value => assert.deepEqual(value.quadPoints, [48, 604, 291, 604, 48, 592, 291, 592])],
  [292, 'nd-squiggle', 'Squiggly', value => assert.deepEqual(value.quadPoints, [48, 580, 229, 580, 48, 568, 229, 568])],
  [293, 'nd-strike', 'StrikeOut', value => assert.deepEqual(value.quadPoints, [48, 556, 283, 556, 48, 544, 283, 544])],
  [294, 'nd-stamp', 'Stamp', value => assert.equal(value.iconName, 'Approved')],
  [295, 'nd-caret', 'Caret', value => assert.equal(value.caretSymbol, 'P')],
  [296, 'nd-ink', 'Ink', value => assert.deepEqual(value.inkList, [[90, 200, 124, 233, 163, 215], [174, 215, 192, 206, 224, 230]])],
  [297, 'nd-popup', 'Popup', (value, items) => assert.deepEqual([value.open, value.parentRef], [false, items.find(item => item.name === 'nd-anchor').ref])],
  [307, 'nd-redact', 'Redact', value => assert.deepEqual([value.overlayText, value.repeatOverlayText, value.justification], ['CONTROL VALUE', false, 1])],
];
for (const [id, name, subtype, verify] of shapeEvidence) {
  test(`PDF-P${id} reopens the native ${subtype} dictionary and reads its subtype-specific entries`, () => {
    const items = nativeExchange();
    const value = items.find(item => item.name === name);
    assert.equal(value.subtype, subtype);
    assert.ok(value.ref);
    if (subtype !== 'Popup') assert.ok(value.appearance.normal[0].ref);
    verify(value, items);
  });
}

for (const id of [298, 313]) {
  test(`PDF-P${id} opens an independent native FileAttachment dictionary with its decoded FS and MIME subtype`, () => {
    const [, , command] = annotationCases.find(([id]) => id === 151);
    nativeChange('pdf', 18, command, session => {
      const item = reviewPage(session).at(-1);
      assert.deepEqual([item.subtype, item.iconName, item.fileAttachment.filename, item.fileAttachment.contentType], ['FileAttachment', 'Paperclip', 'clearance.txt', 'text/plain']);
      assert.deepEqual(session.readPreviewResource(item.fileAttachment.resourceId).bytes, evidenceAttachment);
    });
  });
}

const scan21Hash = '485567bfcfe4cdc84766b28a2bd4070543b5b54d2de91e0bf4c507fd02aac7cf';
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const pngPrefix = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
const scanAssets = session => createPdfPreviewDocumentSourceFromModel('intake.pdf', session.ast().model);
async function scanPixels(bytes) {
  const image = await loadImage(bytes);
  const context = createCanvas(image.width, image.height).getContext('2d');
  context.drawImage(image, 0, 0);
  return context.getImageData(0, 0, image.width, image.height);
}
async function scanResource(source, page = 1) {
  const snapshot = await source.createPreviewSnapshot(String, { pageOffset: page - 1, pageLimit: 1 });
  assert.equal(snapshot.pages[0].images.length, 1);
  return snapshot.pages[0].images[0].resourceId;
}
async function prepareScan(read, filter, page = 1, other = {}) {
  return read({ view: 'scan-prepare', filter, page, ...other });
}
async function previewScan(read, filter, other = {}) {
  return read({ view: 'scan-preview', filter, page: 1, ...other });
}
function darkestLine(image, column) {
  let bestY = 190, bestLevel = 256;
  for (let y = 190; y < 295; y++) {
    const level = image.data[(y * image.width + column) * 4];
    if (level < bestLevel) { bestY = y; bestLevel = level; }
  }
  return bestY;
}
function checkFrameJpeg(bytes) {
  assert.deepEqual([...bytes.subarray(0, 2)], [255, 216]);
  assert.deepEqual([...bytes.subarray(-2)], [255, 217]);
}

test('PDF-E195 projects a quarter-turn before saving and leaves the live page rotation unchanged', async () => {
  const read = await reader('pdf', 21, true);
  const view = await previewScan(read, { turn: 90 });
  assert.ok(view.beforeSize[0] < view.beforeSize[1]);
  assert.deepEqual(view.afterSize, view.beforeSize.slice().reverse());
  assert.notEqual(view.after, view.before);
  assert.equal((await read({ page: 1 })).pages[0].rotation, 0);
  assert.deepEqual((await prepareScan(read, { turn: 90 })).commands,
    [{ kind: 'pdf.setPageGeometry', pageNumber: 1, rotation: 90 }]);
});

test('PDF-E196 previews fine deskew and rectifies the angle of the scan header rule', async () => {
  const read = await reader('pdf', 21, true);
  const view = await previewScan(read, { deskew: 4.5 });
  assert.deepEqual(view.beforeSize, view.afterSize);
  assert.notEqual(view.before, view.after);
  const source = scanAssets(open('pdf', 21));
  const id = await scanResource(source);
  const original = await scanPixels((await source.readImageResourceBuffer(id)).buffer);
  const draft = await prepareScan(read, { deskew: 4.5 });
  const adjusted = await scanPixels(Buffer.from(draft.commands[0].dataBase64, 'base64'));
  const slope = image => Math.abs(darkestLine(image, 770) - darkestLine(image, 180));
  assert.ok(slope(original) >= 40, 'The reference scan must have a measurable skew');
  assert.ok(slope(adjusted) <= 3, 'The corrected scan header rule must be close to horizontal');
});

test('PDF scan previews and edit plans reject unknown corrections before processing an image', async () => {
  const read = await reader('pdf', 21, true);
  for (const request of [previewScan,prepareScan]) {
    await assert.rejects(request(read, { turn:90, unsupportedEffect:1 }), /Unknown scan parameter/u);
  }
});

test('PDF-E198 previews blue pen removal within a PDF selection while preserving the red mark and the printed register', async () => {
  const read = await reader('pdf', 21, true);
  const region = [321, 244, 451, 306];
  const source = scanAssets(open('pdf', 21));
  const image = await scanResource(source);
  const view = await previewScan(read, { ink: 'blue' }, { region, image });
  assert.ok(view.removed > 1800);
  assert.notEqual(view.before, view.after);
  const original = await scanPixels((await source.readImageResourceBuffer(image)).buffer);
  const draft = await prepareScan(read, { ink: 'blue' }, 1, { region, image });
  const after = await scanPixels(Buffer.from(draft.commands[0].dataBase64, 'base64'));
  const pixel = (raster, x, y) => [...raster.data.subarray((raster.width * y + x) * 4, (raster.width * y + x) * 4 + 3)];
  const [r, g, b] = pixel(original, 571, 712);
  assert.ok(b > Math.max(r, g) + 60);
  assert.ok(pixel(after, 571, 712).every(value => value > 220));
  assert.deepEqual(pixel(after, 759, 717), pixel(original, 759, 717));
  assert.deepEqual(pixel(after, 460, darkestLine(original, 460)), pixel(original, 460, darkestLine(original, 460)));
  await assert.rejects(() => prepareScan(read, { ink: 'dark' }), /Select the handwritten area/u);
});

test('PDF-E199 commits common scan filters on selected pages as one native edit with undo and isolated shared resources', async () => {
  const read = await reader('pdf', 21, true);
  const original = open('pdf', 21);
  const before = original.ast().model;
  const images = (model, page) => model.resolve(model.getPages()[page - 1].resources.entries.XObject).entries;
  const shared = Object.values(images(before, 1))[0];
  assert.deepEqual(Object.values(images(before, 2))[0], shared);
  const filter = { turn: 90, deskew: 4.5, ink: 'blue', quality: 45 };
  const corrections = await Promise.all([1, 3].map(page => prepareScan(read, filter, page)));
  const commands = corrections.flatMap(result => result.commands);
  assert.deepEqual(commands.map(command => command.pageNumber), [1, 1, 3, 3]);
  const bytes = nativeChange('pdf', 21, { kind: 'document.batch', commands }, session => {
    const model = session.ast().model;
    assert.deepEqual(model.getPages().map(page => page.rotation), [90, 0, 90]);
    assert.deepEqual(Object.values(images(model, 2))[0], shared);
    assert.deepEqual(model.resolve(shared).data, before.resolve(shared).data);
    for (const page of [1, 3]) {
      const change = commands.find(command => command.pageNumber === page);
      const ref = images(model, page)[change.imageName];
      assert.notDeepEqual(ref, images(before, page)[change.imageName]);
      const stream = model.resolve(ref);
      assert.equal(stream.dict.entries.Filter.value, 'DCTDecode');
      assert.equal(stream.data.toString('base64'), change.dataBase64);
    }
    assert.deepEqual(model.getPages().map(page => page.dict.entries.Annots),
      before.getPages().map(page => page.dict.entries.Annots));
  });
  const after = scanAssets(engine.pdf('intake.pdf', bytes));
  assert.equal(after.readTextPages('Native manifest SCAN21').length, 3);
  const afterProjection = await after.createPreviewSnapshot(String, { pageLimit: 3 });
  assert.deepEqual(afterProjection.pages.map(page => page.annotations.map(annotation => annotation.contents)),
    [1, 2, 3].map(page => ['SCAN21 note ' + page + ' must survive scan correction']));
  assert.equal(digest((await after.readOriginalImageResourceBuffer(await scanResource(after, 2))).buffer), scan21Hash);
  writeResult('scan-adjustment-applied.pdf', bytes);
});

test('PDF-E209 extracts the original wrapped JPEG bytes from the requested PDF page', async () => {
  const read = await reader('pdf', 21);
  const exported = await read({ view: 'scan-export', pageNumbers: [1], mode: 'original', template: 'intake-{page}-{image}' });
  const bytes = Buffer.from(exported.base64, 'base64');
  assert.equal(exported.mimeType, 'image/jpeg');
  assert.deepEqual(exported.entries, ['intake-1-1.jpg']);
  checkFrameJpeg(bytes);
  assert.equal(digest(bytes), scan21Hash);
  writeResult('scan-original-extracted.jpg', bytes);
});

test('PDF-E210 renders selected complete pages as standalone PNG images and PDF-E220 expands range-safe output names', async () => {
  const read = await reader('pdf', 21);
  const exported = await read({ view: 'scan-export', pageNumbers: [3, 1, 3], mode: 'page', template: 'release:{page}-{index}' });
  assert.equal(exported.mimeType, 'application/zip');
  const zip = unzipSync(Buffer.from(exported.base64, 'base64'));
  assert.deepEqual(Object.keys(zip), ['release-1-1.png', 'release-3-2.png']);
  for (const bytes of Object.values(zip)) {
    assert.deepEqual(Buffer.from(bytes.subarray(0, 8)), pngPrefix);
    const page = await scanPixels(Buffer.from(bytes));
    assert.deepEqual([page.width, page.height], [1224, 1584]);
    assert.deepEqual([...page.data.subarray(0, 4)], [255, 255, 255, 255]);
  }
  assert.notEqual(digest(zip['release-1-1.png']), digest(zip['release-3-2.png']));
  const duplicate = await read({ view: 'scan-export', pageNumbers: [1, 3], mode: 'page', template: 'copy' });
  assert.deepEqual(duplicate.entries, ['copy.png', 'copy-2.png']);
  await assert.rejects(() => read({ view: 'scan-export', pageNumbers: [4], mode: 'page' }), /Select valid pages/u);
});

test('PDF-E217 previews requested JPEG quality, reports storage size, and produces the matching native image stream', async () => {
  const read = await reader('pdf', 21, true);
  const small = await previewScan(read, { quality: 35 });
  const large = await previewScan(read, { quality: 85 });
  assert.ok(small.originalBytes > large.outputBytes && large.outputBytes > small.outputBytes);
  assert.notEqual(small.after, large.after);
  const prepared = await prepareScan(read, { quality: 35 });
  assert.deepEqual([prepared.originalBytes, prepared.outputBytes], [small.originalBytes, small.outputBytes]);
  const command = prepared.commands[0];
  const jpeg = Buffer.from(command.dataBase64, 'base64');
  assert.equal(jpeg.length, small.outputBytes);
  checkFrameJpeg(jpeg);
  const saved = nativeChange('pdf', 21, command, session => {
    const model = session.ast().model;
    const table = model.resolve(model.getPages()[0].resources.entries.XObject);
    const stream = model.resolve(table.entries[command.imageName]);
    assert.equal(stream.dict.entries.Filter.value, 'DCTDecode');
    assert.deepEqual(stream.data, jpeg);
  });
  writeResult('scan-quality-preview-applied.pdf', saved);
});

let comparison22;
async function compareFixture22() {
  if (comparison22) return comparison22;
  const path = fixture('pdf', 22);
  await reader('pdf', 22);
  const id = readers.get(path);
  const companion = join(source, '__echoink_document_fixtures__', 'pdf', 'comparison-22-berth-intake-revision.pdf');
  const copy = join(work, basename(companion));
  copyFileSync(companion, copy);
  const reference = await runtime.dispatch('document.open', { workspace: workspace.id, path: copy });
  const read = async (leftPage, rightPage, referenceId = reference.id) =>
    (await runtime.dispatch('document.preview', { id, view: 'compare-pdf', referenceId, leftPage, rightPage })).content;
  return comparison22 = { id, reference, read, path, companion, copy };
}

test('PDF-E211 compares full-page screenshots, isolates graphic-only changes, and can show an appended page', async () => {
  const { id, reference, read, path, companion, copy } = await compareFixture22();
  const raster = await read(2, 2);
  assert.deepEqual([raster.original.total, raster.comparison.total], [3, 4]);
  assert.deepEqual([raster.original.width, raster.original.height], [612, 792]);
  assert.equal(raster.dimensionsChanged, false);
  assert.equal(raster.changes.length, 0);
  assert.ok(raster.changedPixels > 37_000 && raster.changedPixels < 40_000);
  const masks = await scanPixels(Buffer.from(raster.difference, 'base64'));
  const pixel = (x, y) => [...masks.data.subarray((y * masks.width + x) * 4, (y * masks.width + x) * 4 + 4)];
  assert.deepEqual(pixel(375, 885), [210, 56, 90, 255]);
  assert.deepEqual(pixel(5, 5), [255, 255, 255, 255]);
  const same = await read(2, 2, id);
  assert.equal(same.changedPixels, 0);
  assert.equal(same.changes.length, 0);
  const appended = await read(0, 4);
  assert.equal(appended.original.image, undefined);
  assert.equal(appended.comparison.page, 4);
  assert.equal(appended.dimensionsChanged, true);
  assert.ok(appended.changedPixels > 1000);
  assert.ok(appended.changes.some(change => change.after.some(token => token.text === 'addendum') && !change.before.length));
  assert.equal((await runtime.dispatch('document.status', { id })).dirty, false);
  assert.equal((await runtime.dispatch('document.status', { id: reference.id })).dirty, false);
  assert.deepEqual(readFileSync(join(work, basename(path))), readFileSync(path));
  assert.deepEqual(readFileSync(copy), readFileSync(companion));
  writeResult('pdf-22-graphic-comparison.png', Buffer.from(raster.difference, 'base64'));
});

test('PDF-E212 locates changed words on each canvas including a rotated page with CropBox and UserUnit', async () => {
  const { read } = await compareFixture22();
  const page = await read(1, 1);
  const tally = page.changes.find(change => change.before[0]?.text === '16');
  assert.ok(tally);
  assert.deepEqual(tally.before.map(token => token.text), ['16']);
  assert.deepEqual(tally.after.map(token => token.text), ['19']);
  for (const token of [...tally.before, ...tally.after]) {
    const [left, top, right, bottom] = token.box;
    assert.ok(left > .19 && right < .32 && right - left < .04);
    assert.ok(top > .25 && bottom < .32);
  }
  const rotated = await read(3, 3);
  assert.ok(rotated.original.width > rotated.original.height);
  const release = rotated.changes.find(change => change.before[0]?.text === 'CLOSED');
  assert.deepEqual(release?.after.map(token => token.text), ['OPEN']);
  for (const token of [...release.before, ...release.after]) {
    const [left, top, right, bottom] = token.box;
    assert.ok(left > .7 && right < .77 && top > .16 && bottom < .34, JSON.stringify(token.box));
    assert.ok(bottom - top > right - left);
  }
});

test('PDF-E212 retains unchanged repeated words in dense pages and locates painted glyphs with zero advance', () => {
  const word = text => ({ text, box: [0, 0, 1, 1] });
  const middle = Array.from({ length: 2_600 }, () => word('unchanged'));
  const changes = comparePdfText([word('old'), ...middle, word('removed'), word('tail')],
    [word('new'), ...middle, word('tail')]);
  assert.deepEqual(changes.map(change => [change.before.map(word => word.text), change.after.map(word => word.text)]),
    [[['old'], ['new']], [['removed'], []]]);
  const [upright] = tokenizePdfComparison([{ transform: [1, 0, 0, 1, 10, 30], fontSize: 12, advances: [['W', 0, 10]] }], 100, 100);
  assert.equal(upright.text, 'W');
  assert.deepEqual([upright.box[0], upright.box[2]], [.1, .2]);
  const [flipped] = tokenizePdfComparison([{ transform: [1, 0, 0, 1, 30, 60], fontSize: -12, advances: [['M', -10, -10]] }], 100, 100);
  assert.equal(flipped.text, 'M');
  assert.deepEqual([flipped.box[0], flipped.box[2]], [.2, .3]);
  assert.ok(flipped.box[3] > .49, 'The flipped outline descends below its nominal baseline');
});

test('PDF-E212 locates changed AcroForm appearance text inside the authored widget rectangle', async () => {
  const read = await reader('pdf', 3);
  const revision = open('pdf', 3);
  revision.apply({ kind: 'pdf.setFormFieldValue', fieldName: 'station', value: 'NB-013' });
  const path = join(work, 'compare-widget-revision.pdf');
  writeFileSync(path, revision.serialize());
  const other = await runtime.dispatch('document.open', { workspace: workspace.id, path });
  const result = await read({ view: 'compare-pdf', referenceId: other.id, leftPage: 1, rightPage: 1 });
  const change = result.changes.find(change => change.before[0]?.text === '012');
  assert.deepEqual(change?.after.map(token => token.text), ['013']);
  const coords = [change.before[0], change.after[0]].map(token => [
    token.box[0] * result.original.width, (1 - token.box[3]) * result.original.height,
    token.box[2] * result.original.width, (1 - token.box[1]) * result.original.height,
  ]);
  assert.ok(coords.every(([left, bottom, right, top]) => left > 168 && right < 394 && bottom > 602 && top < 628), JSON.stringify(coords));
});

test('PDF-E211 compares both documents with their authored layer visibility regardless of transient reader clicks', async () => {
  const read = await reader('pdf', 12);
  const path = fixture('pdf', 12);
  const id = readers.get(path);
  const page = await read({ page: 1 });
  const group = page.optionalContent.groups[0];
  const compared = await read({
    view: 'compare-pdf', leftPage: 1, rightPage: 1, referenceId: id,
    baseLayerConfig: true, layerVisibility: { [group.id]: false },
  });
  assert.ok(group.id);
  assert.equal(compared.changedPixels, 0);
  assert.equal(compared.changes.length, 0);
});

test('PDF-P205 parses the embedded symbolic TrueType subset and PDF-R044 paints the authored glyph paths on the page', async () => {
  const session = open('pdf', 22);
  const model = session.ast().model;
  const source = scanAssets(session);
  const fonts = model.resolve(model.getPages()[0].resources.entries.Font).entries;
  const [name, ref] = Object.entries(fonts).find(([, reference]) => model.resolve(reference).entries.Subtype.value === 'TrueType');
  const native = await source.readFontResourceBuffer(pdfFontResourceId(name, ref));
  assert.equal(native.mimeType, 'font/ttf');
  const font = parsePdfTrueTypeFont(native.buffer);
  assert.ok(font.unitsPerEm > 0);
  const one = font.glyphIndexForEncodedCode(49), six = font.glyphIndexForEncodedCode(54);
  assert.ok(one > 0 && six > 0 && one !== six);
  assert.ok(font.glyphPath(one).length > 0 && font.glyphPath(six).length > 0);
  for (const prefix of [0xf000, 0xf100, 0xf200]) {
    const simulated = Buffer.from(native.buffer);
    const records = Array.from({ length: simulated.readUInt16BE(4) }, (_, index) => 12 + 16 * index);
    const offset = simulated.readUInt32BE(records.find(index => simulated.toString('ascii', index, index + 4) === 'cmap') + 8);
    const subtable = offset + simulated.readUInt32BE(offset + 8);
    assert.equal(simulated.readUInt16BE(subtable), 6);
    simulated.writeUInt16BE(3, offset + 4);
    simulated.writeUInt16BE(0, offset + 6);
    simulated.writeUInt16BE(prefix, subtable + 6);
    assert.equal(parsePdfTrueTypeFont(simulated).glyphIndexForEncodedCode(49), one);
  }
  const view = source.comparisonSnapshot(1, String);
  const tally = view.runs.find(run => run.text.includes('Transfer tally'));
  const cafe = view.runs.find(run => run.text.includes('Café'));
  assert.deepEqual([tally, cafe].map(run => [run.fontSource, run.glyphOutlineStatus]), [['embedded', 'rendered'], ['embedded', 'rendered']]);
  const { read } = await compareFixture22();
  const result = await read(1, 1);
  const word = result.changes.find(change => change.before[0]?.text === '16').before[0];
  const raster = await scanPixels(Buffer.from(result.original.image, 'base64'));
  const [x0, y0, x1, y1] = word.box.map((coordinate, index) =>
    Math.round(coordinate * (index % 2 === 0 ? raster.width : raster.height)));
  let ink = 0;
  for (let y = y0; y < y1; y++) for (let x = x0; x < x1; x++) {
    if (raster.data[(y * raster.width + x) * 4] < 120) ink++;
  }
  assert.ok(ink > 25, 'Embedded tally digits must paint inside the positioned selection');
});

const scan23Names = ['01-intake-gray.jpg', '02-route-overlay.png', '03-release-turned.jpg', '04-final-review.webp'];
let scan23;
async function copyScan23() {
  if (scan23) return scan23;
  const originals = scan23Names.map(name => join(source, '__echoink_document_fixtures__', 'pdf', 'scan-23-images', name));
  const files = originals.map(path => join(work, basename(path)));
  for (const [index, path] of originals.entries()) copyFileSync(path, files[index]);
  const previews = await runtime.dispatch('document.scanSources', { workspace: workspace.id, paths: files });
  assert.deepEqual(previews.map(item => [item.name, item.width, item.height]), [
    [scan23Names[0], 720, 960], [scan23Names[1], 960, 620], [scan23Names[2], 680, 920], [scan23Names[3], 820, 660],
  ]);
  return scan23 = { originals, files, previews };
}

async function createScan23(previews, name, options) {
  const args = { workspace: workspace.id, sources: previews.map(({ path, version }) => ({ path, version })), name, options };
  const asset = await runtime.dispatch('document.scanCreate', args);
  assert.equal(asset.mime, 'application/pdf');
  const document = await runtime.dispatch('document.open', { workspace: workspace.id, resource: asset.id });
  const path = join(work, name);
  const saved = await runtime.dispatch('document.save', { id: document.id, workspace: workspace.id, path });
  assert.equal(saved.dirty, false);
  const bytes = readFileSync(path);
  return { document, bytes, session: createPdf2DocumentSession(name, bytes) };
}

test('PDF-E207 creates and reopens a four-page image-only PDF with page order, EXIF orientation, transparency, and lossless JPEG pass-through', async () => {
  const { originals, files, previews } = await copyScan23();
  for (const item of previews) {
    const image = await loadImage(Buffer.from(item.thumbnail, 'base64'));
    assert.equal(Math.max(image.width, image.height), 250);
    assert.ok(Math.abs(image.width / image.height - item.width / item.height) < .02);
  }
  const { bytes, session } = await createScan23([previews[2], previews[0], previews[3], previews[1]], 'native-image-scan.pdf',
    { paper: 'image', dpi: 144, margin: 12 });
  const model = session.ast().model;
  const pages = model.getPages();
  const baseline = open('pdf', 23).ast().model.getPages();
  assert.deepEqual(pages.map(page => page.mediaBox), [2, 0, 3, 1].map(index => baseline[index].mediaBox));
  const imageStreams = pages.map(page => {
    const resources = model.resolve(page.resources.entries.XObject).entries;
    assert.deepEqual(Object.keys(resources), ['ScanImage']);
    assert.match(page.contents[0].data.toString('ascii'), / 12 12 cm\n\/ScanImage Do/u);
    return model.resolve(resources.ScanImage);
  });
  assert.deepEqual(imageStreams.map(stream => [stream.dict.entries.Width, stream.dict.entries.Height, stream.dict.entries.Filter.value]),
    [[680, 920, 'FlateDecode'], [720, 960, 'DCTDecode'], [820, 660, 'FlateDecode'], [960, 620, 'FlateDecode']]);
  assert.equal(imageStreams[1].dict.entries.ColorSpace.value, 'DeviceGray');
  assert.deepEqual(imageStreams[1].data, readFileSync(originals[0]));
  assert.equal(model.resolve(imageStreams[3].dict.entries.SMask).dict.entries.Width, 960);
  assert.ok((await scanAssets(session).createPreviewSnapshot(String, { pageLimit: 4 })).pages.every(page => page.textItems.length === 0));
  assert.equal(model.xref.revisions.length, 1);
  for (const [index, path] of files.entries()) assert.deepEqual(readFileSync(path), readFileSync(originals[index]));
  writeResult('pdf-23-native-image-scan.pdf', bytes);
});

test('PDF-E207 fits mixed images to the chosen orientation and rejects stale image selections', async () => {
  const { previews, files } = await copyScan23();
  const { bytes, session } = await createScan23([previews[0], previews[2]], 'letter-landscape-scan.pdf',
    { paper: 'letter', orientation: 'landscape', margin: 32 });
  assert.deepEqual(session.ast().model.getPages().map(page => page.mediaBox), [[0, 0, 792, 612], [0, 0, 792, 612]]);
  const draft = session.ast().model.getPages()[0].contents[0].data.toString('ascii');
  assert.match(draft, /411 0 0 548 190\.5 32 cm/u);
  const data = readFileSync(files[0]);
  try {
    writeFileSync(files[0], Buffer.concat([data, Buffer.from([0])]));
    await assert.rejects(runtime.dispatch('document.scanCreate', { workspace: workspace.id, name: 'stale.pdf',
      sources: [previews[0]] }), /图像已发生变化/u);
  } finally {
    writeFileSync(files[0], data);
  }
  writeResult('pdf-23-letter-landscape-scan.pdf', bytes);
});

test('PDF-E207 preserves the preview appearance of a profiled and rotated PNG in the written PDF', async () => {
  const file = '05-profile-oriented.png';
  const path = join(work, file);
  copyFileSync(join(source, '__echoink_document_fixtures__', 'pdf', 'scan-23-images', file), path);
  const [preview] = await runtime.dispatch('document.scanSources', { workspace: workspace.id, paths: [path] });
  assert.deepEqual([preview.width, preview.height], [100, 180]);
  const { bytes, session } = await createScan23([preview], 'profiled-png-scan.pdf', { paper: 'image', dpi: 72, margin: 12 });
  const projected = scanAssets(session);
  const image = await projected.readImageResourceBuffer(await scanResource(projected));
  const before = await scanPixels(Buffer.from(preview.thumbnail, 'base64'));
  const after = await scanPixels(image.buffer);
  assert.deepEqual([after.width, after.height], [100, 180]);
  const pixel = (value, x, y) => [...value.data.subarray((y * value.width + x) * 4, (y * value.width + x) * 4 + 4)];
  assert.deepEqual(pixel(after, 51, 140), pixel(before, 51, 140));
  assert.ok(pixel(after, 51, 140)[0] > 190, 'Display P3 samples are normalized to the preview color space');
  assert.ok(pixel(after, 90, 14)[2] > 210, 'The top-left blue reference patch follows EXIF rotation');
  writeResult('pdf-23-profiled-png-scan.pdf', bytes);
});

function damageFirstPageContent(model) {
  const content = model.getPages()[0].dict.entries.Contents;
  assert.equal(content.kind, 'ref');
  return createPdfIncrementalUpdate(model, { objects: [
    { ref: content, value: pdfStream(Buffer.from('broken flate stream'), { Filter: pdfName('FlateDecode') }) },
  ] });
}

test('PDF-R031 opens the PDF workbench with metadata when the first page has a damaged content stream', async () => {
  const model = open('pdf', 23).ast().model;
  const path = join(work, 'partially-damaged-scan.pdf');
  writeFileSync(path, damageFirstPageContent(model));
  const document = await runtime.dispatch('document.open', { workspace: workspace.id, path });
  const project = async args => (await runtime.dispatch('document.preview', { id: document.id, ...args })).content;
  await assert.rejects(project({ page: 1 }), /flate|inflate|header check|invalid zlib/u);
  const metadata = await project({ page: 1, view: 'workbench' });
  assert.equal(metadata.pageCount, 4);
  assert.equal(metadata.pages.length, 0);
  assert.deepEqual(metadata.pageSizes.map(page => [page.width, page.height]), [[384, 504], [504, 334], [364, 484], [434, 354]]);
  for (const page of [2, 3, 4]) assert.equal((await project({ page })).pages[0].images.length, 1);
});

test('PDF-R031 reports an unreadable page and still searches the remaining native text pages', async () => {
  const textPages = open('pdf', 10);
  const text = scanAssets(textPages).readTextPages(undefined, [2])[0].text.split('\n').find(Boolean);
  assert.ok(text);
  const path = join(work, 'partially-damaged-text.pdf');
  writeFileSync(path, damageFirstPageContent(textPages.ast().model));
  const document = await runtime.dispatch('document.open', { workspace: workspace.id, path });
  const { content } = await runtime.dispatch('document.preview', { id: document.id, view: 'search', query: text });
  assert.deepEqual(content.unreadable, [1]);
  assert.ok(content.matches.some(match => match.page === 2 && match.text.includes(text)));
});

const pdfOperations = (model, stream) => readPdfDocumentContentStreamAst(model, stream).nodes
  .map(({ operator, operands }) => [operator, ...operands]);
function pdfOperatorSequence(operations, sequence) {
  return operations.findIndex((_operation, index) =>
    sequence.every((expected, offset) => isDeepStrictEqual(operations[index + offset], expected)));
}

const recognizedPdf = (pages) => ({ kind: 'pdf.writeOcrTextLayer', pages });
const syntheticOcr = [
  { pageNumber: 1, runs: [{ text: 'Calibration marker OCR-DELTA-20', rect: [41, 569, 331, 587], confidence: 1 },
    { text: 'Corrected pressure gauge ARRAY-COPPER', rect: [41, 494, 341, 512], confidence: .62 }] },
  { pageNumber: 2, runs: [{ text: '码头检验记录', rect: [51, 758, 227, 788], confidence: .5 },
    { text: '校准编号 ROTATED-PIER-20', rect: [49, 674, 327, 707], confidence: .5 }] },
];

test('PDF-E191 recognizes a complete scanned page through the local device and produces real positioned words', async t => {
  const read = await reader('pdf', 20);
  const capabilities = await read({ view: 'ocr-languages' });
  if (!capabilities.available) { t.skip('A local recognition provider is needed for this test'); return }
  assert.equal((await read({ view: 'search', query: 'OCR-DELTA-20' })).matches.length, 0);
  const result = await read({ view: 'ocr', page: 1, languages: ['en-US'] });
  assert.equal(result.pageNumber, 1);
  assert.equal(result.region, undefined);
  const line = result.runs.find(run => run.text.includes('OCR-DELTA-20'));
  assert.ok(line && line.confidence > .75 && Math.abs(line.rect[1] - 570) < 6);
  assert.ok(result.runs.some(item => item.text.includes('handoff')));
});

test('PDF-E193 recognizes only the selected image rectangle without including text from surrounding scan lines', async t => {
  const read = await reader('pdf', 20);
  if (!(await read({ view: 'ocr-languages' })).available) { t.skip('A local recognition provider is needed for this test'); return }
  const result = await read({ view: 'ocr', page: 1, languages: ['en-US'], region: [32, 555, 357, 604] });
  assert.ok(result.region && result.runs.length >= 1);
  assert.ok(result.runs.some(item => item.text.includes('OCR-DELTA-20')));
  assert.ok(result.runs.every(item => !item.text.includes('pressure gauge') && item.rect[1] >= 554 && item.rect[3] <= 605));
});

test('PDF-E194 offers installed device languages and uses Chinese on a rotated, cropped page with UserUnit', async t => {
  const read = await reader('pdf', 20);
  const capabilities = await read({ view: 'ocr-languages' });
  if (!capabilities.available) { t.skip('A local recognition provider is needed for this test'); return }
  assert.ok(capabilities.languages.includes('en-US') && capabilities.languages.includes('zh-Hans'));
  const result = await read({ view: 'ocr', page: 2, languages: ['zh-Hans'] });
  assert.ok(result.runs.some(item => item.text.includes('码头检验记录') && item.rect[1] > 745 && item.rect[1] < 770));
  await assert.rejects(() => read({ view: 'ocr', page: 2, languages: ['--invalid'] }), /recognition languages/u);
});

test('PDF-E203 PDF-E204 PDF-R058 writes a native invisible text layer with Unicode, source rectangles and undo/redo', async () => {
  const saved = nativeChange('pdf', 20, recognizedPdf(syntheticOcr), (session, _bytes, reopened) => {
    const model = session.ast().model;
    for (const source of syntheticOcr) {
      const page = model.getPages()[source.pageNumber - 1];
      const streams = page.contents.filter(stream => stream.dict.entries.MokrewOCR === true);
      assert.equal(streams.length, source.runs.length);
      for (const stream of streams) {
        const content = readPdfDocumentContentStreamAst(model, stream);
        assert.ok(content.nodes.some(({ operator, operands }) => operator === 'Tr' && operands[0] === 3));
        if (reopened) assert.match(stream.data.toString(), /\b3 Tr\b/u);
      }
      const fonts = model.resolve(page.resources.entries.Font)?.entries;
      const font = model.resolve(Object.values(fonts).find(ref => model.resolve(ref)?.entries.MokrewOCRFont));
      assert.equal(font.entries.Subtype.value, 'Type3');
      assert.match(model.resolve(font.entries.ToUnicode).data.toString(), /beginbfchar/u);
    }
  });
  const session = engine.pdf('ocr-register.pdf', saved);
  const source = createPdfPreviewDocumentSourceFromModel('ocr-register.pdf', session.ast().model);
  for (const part of syntheticOcr) {
    const projected = await source.createPreviewSnapshot(String, { pageLimit: 1, pageOffset: part.pageNumber-1 });
    const lines = projected.pages[0].textItems.filter(line => line.source === 'ocr');
    for (const original of part.runs) {
      const line = lines.find(candidate => candidate.text === original.text);
      assert.ok(line);
      const [x, y, right, top] = original.rect;
      assert.ok(Math.abs(line.x - x) < .01 && Math.abs(line.y - y) < .01
        && Math.abs(line.width - (right-x)) < .01 && Math.abs(line.height - (top-y)) < .01);
      assert.equal(line.confidence, original.confidence);
      assert.equal(line.glyphOutlineStatus, 'not-painted');
    }
  }
  assert.deepEqual(source.readTextPages('ROTATED-PIER-20').map(item => [item.page, item.source]), [[2,'ocr']]);
  assert.deepEqual(source.readTextPages('CARNATION').map(item => [item.page, item.source]), [[3,undefined]]);
  writeResult('north-pier-searchable-ocr.pdf', saved);
});

test('PDF-E205 writes visible editable OCR blocks, edits both scripts after reopening, and keeps the scanned originals', async t => {
  const original = fixture('pdf', 24);
  const input = readFileSync(original);
  const path = join(work, 'native-editable-ocr.pdf');
  copyFileSync(original, path);
  const document = await runtime.dispatch('document.open', { workspace: workspace.id, path });
  const id = document.id;
  await runtime.dispatch('document.mode', { id, edit: true });
  const read = async request => (await runtime.dispatch('document.preview', { id, ...request })).content;
  if (!(await read({ view: 'ocr-languages' })).available) { t.skip('A local recognition provider is required'); return }
  const markers = [/EDITABLE beam ABC-24/iu, /号归零/u];
  const editedTexts = ['Corrected beam TÜV-904', '归档箱号已复核'];
  const languages = ['en-US', 'zh-Hans'];
  const pages = [];
  for (const [index, marker] of markers.entries()) {
    const result = await read({ view: 'ocr', page: index + 1, languages: [languages[index]] });
    const line = result.runs.find(run => marker.test(run.text));
    assert.ok(line, 'Expected recognized line from the real scan: ' + result.runs.map(run => run.text).join(' | '));
    pages.push({ pageNumber: index + 1, runs: [index === 1 ? { ...line, text: '箱号归零' } : line] });
  }
  const first = await read({ view: 'ocr-block-prepare', pages });
  assert.equal(first.command.kind, 'pdf.writeOcrEditableBlocks');
  assert.ok(first.command.glyphs.E.path.length > 4 && first.command.glyphs['箱'].path.length > 30);
  const originalSession = engine.pdf('before.pdf', input);
  const native = engine.pdf('editable.pdf', input);
  native.apply(first.command);
  assert.ok(native.undo());
  assert.deepEqual(native.serialize(), input);
  assert.ok(native.redo());
  const written = native.serialize();
  assert.notDeepEqual(written, input);
  writeResult('pdf-24-visible-ocr.pdf', written);
  const editablePath = join(work, 'pdf-24-visible-ocr.pdf');
  writeFileSync(editablePath, written);
  const reopened = await runtime.dispatch('document.open', { workspace: workspace.id, path: editablePath });
  await runtime.dispatch('document.mode', { id: reopened.id, edit: true });
  const project = async request => (await runtime.dispatch('document.preview', { id: reopened.id, ...request })).content;
  const saved = engine.pdf('edited.pdf', written);
  for (const [index, page] of pages.entries()) {
    const projection = await project({ page: page.pageNumber });
    const line = projection.pages[0].textItems.find(run => run.ocrBlock?.text === page.runs[0].text);
    assert.equal(line?.glyphOutlineStatus, 'rendered');
    assert.equal(line.ocrBlock.ref.split(':').length, 2);
    const layers = saved.ast().model.getPages()[index].contents;
    const generated = layers.find(layer => layer.dict.entries.MokrewOCRText);
    assert.ok(generated);
    const operations = pdfOperations(saved.ast().model, generated);
    const rect = operations.findIndex(([operator]) => operator === 're');
    assert.ok(rect >= 0);
    assert.deepEqual(operations.slice(rect + 1, rect + 3), [['f'], ['Q']]);
    const rendering = pdfOperatorSequence(operations, [['Tr', 0]]);
    assert.ok(rendering > rect + 2);
    assert.ok(operations.slice(rendering + 1).some(([operator]) => operator === 'Tj'));
    assert.ok(generated.dict.entries.MokrewOCRBox.every((value, index) => Math.abs(value - page.runs[0].rect[index]) < .000001));
    assert.ok(originalSession.ast().model.getPages()[index].contents.every(original =>
      layers.some(layer => layer.data.equals(original.data))));
    const planned = await project({ view: 'ocr-block-prepare', page: page.pageNumber, blockRef: line.ocrBlock.ref, text: editedTexts[index] });
    assert.equal(planned.command.kind, 'pdf.editOcrBlock');
    assert.throws(() => saved.apply({ ...planned.command, pageNumber: 3 }), /editable OCR block/u);
    saved.apply(planned.command);
  }
  const documentSource = session => createPdfPreviewDocumentSourceFromModel('editable.pdf', session.ast().model);
  const query = (session, text) => documentSource(session).readTextPages(text).map(item => item.page);
  assert.ok(saved.undo());
  assert.deepEqual(query(saved, editedTexts[1]), []);
  assert.ok(saved.redo());
  const output = saved.serialize();
  const final = engine.pdf('final.pdf', output);
  const source = documentSource(final);
  for (const [index, text] of editedTexts.entries()) {
    const projection = await source.createPreviewSnapshot(String, { pageOffset: index, pageLimit: 1 });
    const line = projection.pages[0].textItems.find(run => run.ocrBlock?.text === text);
    assert.equal(line?.glyphOutlineStatus, 'rendered');
    assert.deepEqual(query(final, text), [index + 1]);
    assert.deepEqual(query(final, pages[index].runs[0].text), []);
  }
  assert.deepEqual(query(final, 'CARNATION'), [3]);
  assert.deepEqual(readFileSync(original), input);
  writeResult('pdf-24-visible-ocr-edited.pdf', output);
});

const redactionAnnotations = (session, page) => pdfStructure(session).pageAnnotations.get(page) ?? [];
const pdf25Mark = (session, page, name) => redactionAnnotations(session, page).find(item => item.name === name);
const pdf25Rects = [[55, 575, 182, 597], [55, 544, 234, 566]];
const pdf25Quad = ([l, b, r, t]) => [l, t, r, t, l, b, r, b];

test('PDF-E221 preserves two independent selected lines in a native Redact annotation and paints their pending outlines', () => {
  const command = { kind: 'pdf.addRedactAnnotation', pageNumber: 1, x: 55, y: 544, width: 179, height: 53, text: '待遮盖',
    quadPoints: pdf25Rects.flatMap(pdf25Quad) };
  const saved = nativeChange('pdf', 25, command, session => {
    const [mark] = redactionAnnotations(session, 1);
    assert.deepEqual([mark.subtype, mark.contents, mark.rect, mark.interiorColor], ['Redact', '待遮盖', [55,544,234,597], [0,0,0]]);
    assert.deepEqual(mark.quadPoints, pdf25Rects.flatMap(([l,b,r,t]) => [l,b,r,b,r,t,l,t]));
    const model = session.ast().model;
    const [ref] = model.resolve(model.getPages()[0].dict.entries.Annots);
    const annotation = model.resolve(ref).entries;
    const normal = pdfDrawingStream(session, annotation.AP.entries.N);
    assert.equal(normal.nodes.filter(node => node.operator === 'S').length, 2);
    assert.equal(normal.nodes.some(node => node.operator === 'f'), false);
    assert.ok(scanAssets(session).readTextPages('HARBOR PRIVATE ALPHA').length);
  });
  writeResult('pdf-25-two-text-redaction-marks.pdf', saved);
});

test('PDF-E222 persists an area mark as a native rectangle on the rotated cropped page', () => {
  const saved = nativeChange('pdf', 25, { kind: 'pdf.addRedactAnnotation', pageNumber: 3, x:165, y:415, width:127, height:39,
    fillColor:[.2,.3,.4] }, session => {
    const mark = redactionAnnotations(session, 3).at(-1);
    assert.deepEqual([mark.subtype, mark.rect, mark.quadPoints, mark.interiorColor], ['Redact', [165,415,292,454], undefined, [.2,.3,.4]]);
    const page = session.ast().model.getPages()[2];
    assert.deepEqual([page.rotation, page.cropBox, page.userUnit], [90,[22,28,590,761],1.25]);
  });
  writeResult('pdf-25-rotated-area-redaction.pdf', saved);
});

test('PDF-E223 independently paints separate mark polygons, the original RO form and repeated DA labels in a nonmutating preview', async () => {
  const original = fixture('pdf', 25);
  const bytes = readFileSync(original);
  const copy = join(work, 'pdf-25-preview-copy.pdf');
  copyFileSync(original, copy);
  const opened = await runtime.dispatch('document.open', { workspace:workspace.id, path:copy });
  const { id } = opened;
  await runtime.dispatch('document.mode', { id, edit:true });
  const status = () => runtime.dispatch('document.status', { id });
  const initial = await status();
  const text = () => runtime.dispatch('document.preview', { id, view:'search', query:'GAMMA-25' });
  const beforeText = await text();
  const session = engine.pdf('draft.pdf', bytes);
  const preview = async name => {
    const { content } = await runtime.dispatch('document.preview', { id, page:2, view:'redaction-preview',
      annotationId: pdf25Mark(session, 2, name).id });
    assert.equal(content.page, 2);
    const before = Buffer.from(content.before, 'base64'), output = Buffer.from(content.preview, 'base64');
    const images = await Promise.all([scanPixels(before), scanPixels(output)]);
    writeResult(name + '-preview.png', output);
    return { ...content, images };
  };
  function sample(image, x, y) {
    const offset = (Math.floor((792 - y) / 792 * image.height) * image.width + Math.floor(x / 612 * image.width)) * 4;
    return [...image.data.slice(offset, offset + 3)];
  }
  const fill = await preview('imported-multiline-gamma');
  assert.equal(fill.appearance, 'fill');
  const [before, after] = fill.images;
  assert.deepEqual(sample(after, 74, 590), [31,59,87]);
  assert.deepEqual(sample(after, 74, 550), [31,59,87]);
  assert.deepEqual(sample(after, 74, 573), sample(before, 74, 573), 'The gap between marked lines stays exposed');
  assert.deepEqual(sample(after, 414, 545), sample(before, 414, 545));
  const overlay = await preview('imported-overlay-gamma');
  assert.equal(overlay.appearance, 'overlay');
  assert.deepEqual(sample(overlay.images[1], 100, 440), [158,61,48]);
  const transparent = await preview('imported-transparent-label');
  assert.equal(transparent.appearance, 'transparent');
  const [, image] = transparent.images;
  let glyphPixels = 0;
  for (let y = 321; y < 365; y += 1) for (let x = 68; x < 335; x += 1) {
    const [r,g,b] = sample(image, x, y);
    if (r >= 200 && r <= 209 && g >= 27 && g <= 34 && b >= 56 && b <= 67) glyphPixels++;
  }
  assert.ok(glyphPixels > 50, 'The authored repeated red label is painted');
  assert.deepEqual(sample(image, 99, 388), sample(transparent.images[0], 99, 388));
  assert.equal((await status()).revision, initial.revision);
  assert.equal((await status()).dirty, false);
  assert.deepEqual((await text()).content, beforeText.content);
  assert.deepEqual(readFileSync(copy), bytes);
  await assert.rejects(() => runtime.dispatch('document.preview', { id, page:1, view:'redaction-preview',
    annotationId:pdf25Mark(session, 2, 'imported-multiline-gamma').id }), /not found on page/u);
});

test('PDF-E224 translates both native quads and Rect, retaining the authored appearances and other marks', () => {
  const original = open('pdf', 25);
  const first = pdf25Mark(original, 2, 'imported-multiline-gamma');
  const sibling = pdf25Mark(original, 2, 'imported-overlay-gamma');
  const dx = 34.5, dy = -21.25;
  const translate = values => values.map((value,index) => value + (index % 2 === 0 ? dx : dy));
  const saved = nativeChange('pdf', 25, { kind:'pdf.moveAnnotation', pageNumber:2, annotationId:first.id,
    x:first.rect[0] + dx, y:first.rect[1] + dy }, session => {
    const moved = pdf25Mark(session, 2, 'imported-multiline-gamma');
    assert.deepEqual([moved.id, moved.rect, moved.quadPoints, moved.appearance], [first.id, translate(first.rect), translate(first.quadPoints), first.appearance]);
    assert.deepEqual(pdf25Mark(session, 2, 'imported-overlay-gamma'), sibling);
  });
  writeResult('pdf-25-moved-redaction.pdf', saved);
});

test('PDF-E225 removes the chosen pending mark from its page without applying or removing the underlying content', () => {
  const original = open('pdf',25);
  const deleted = pdf25Mark(original,2,'imported-overlay-gamma');
  const before = scanAssets(original).readTextPages();
  const saved = nativeChange('pdf',25, { kind:'pdf.deleteAnnotation', pageNumber:2, annotationId:deleted.id }, session => {
    assert.deepEqual(redactionAnnotations(session,2).map(item => item.name), ['imported-multiline-gamma','imported-transparent-label']);
    assert.deepEqual(redactionAnnotations(session,3), redactionAnnotations(original,3));
    assert.deepEqual(scanAssets(session).readTextPages(), before);
  });
  assert.ok(saved.subarray(0, readFileSync(fixture('pdf',25)).length).equals(readFileSync(fixture('pdf',25))));
  writeResult('pdf-25-withdrawn-redaction.pdf', saved);
});

const pdf26Name = 'pdf-26-native-removal-and-revisions.pdf';
const pdf26Source = () => readFileSync(fixture('pdf',26));
const refAudit = (model, ref) => model.resolve(ref);
function pdf26Append(session) {
  session.apply({ kind:'pdf.appendText', pageNumber:3, x:53, y:285, text:'PUBLIC REVIEW COPY 26', fontSize:12, color:[.1,.2,.3] });
  return session.serialize();
}

test('PDF-E268 preserves unchanged effective objects and physically retains both earlier source revisions', () => {
  const input = pdf26Source();
  const source = engine.pdf(pdf26Name,input);
  const original = source.ast().model;
  const output = pdf26Append(source);
  assert.deepEqual(output.subarray(0,input.length), input);
  const reopened = engine.pdf(pdf26Name,output);
  const model = reopened.ast().model;
  const originalFirst = original.getPages()[0];
  assert.deepEqual(model.getPages()[0].dict.entries, originalFirst.dict.entries);
  assert.deepEqual(model.getPages()[0].contents[0].data, originalFirst.contents[0].data);
  assert.equal(model.getPages()[1].dict.entries.AF[0].objectNumber, original.getPages()[1].dict.entries.AF[0].objectNumber);
  assert.equal(scanAssets(reopened).readTextPages('PUBLIC REVIEW COPY 26')[0].page,3);
  writeResult('pdf-26-native-incremental.pdf',output);
});

test('PDF-E269 references newly written indirect streams and resources, skipping reserved free slots', () => {
  const bytes = pdf26Source();
  const base = engine.pdf(pdf26Name,bytes).ast().model;
  const { Root,Info } = base.trailer.entries;
  const refText = ref => ref.objectNumber + ' ' + ref.generationNumber + ' R';
  const reserved = Buffer.from('xref\n0 1\n0000000199 65535 f \n199 1\n0000000000 00001 f \ntrailer\n<< /Size 200 /Root '
    + refText(Root) + ' /Info ' + refText(Info) + ' /Prev ' + base.xref.revisions[0].startOffset + ' >>\nstartxref\n'
    + bytes.length + '\n%%EOF\n','ascii');
  const source = engine.pdf(pdf26Name,Buffer.concat([bytes,reserved]));
  const before = source.ast().model;
  assert.equal(before.xref.entries.get('199 1').kind,'free');
  const saved = engine.pdf(pdf26Name,pdf26Append(source)).ast().model;
  const page = saved.getPages()[2];
  const highest = maxPdfObjectNumber(before);
  const contents = resolvePdfArray(saved,page.dict.entries.Contents);
  assert.ok(contents.some(ref => ref.kind==='ref' && ref.objectNumber>highest && saved.resolve(ref)?.kind==='stream'));
  const resourceFont = saved.resolve(page.resources.entries.Font);
  const textOperator = page.contents.at(-1).data.toString('latin1');
  const font = textOperator.match(/\/([^ ]+) 12 Tf/u)?.[1];
  assert.ok(font && refAudit(saved,resourceFont.entries[font])?.entries?.Subtype);
});

test('PDF-E270 recomputes the exact byte Length of a rewritten content stream, including binary data', async () => {
  const input = pdf26Source();
  const source = engine.pdf(pdf26Name,input).ast().model;
  const ref = source.getPages()[0].dict.entries.Contents;
  const original = refAudit(source, ref);
  const { decodePdfStream } = await installed('growth.document.pdf/dist/engine/pdfRuntime/content/pdfStreamContexts.js');
  const extra = Buffer.from('\n% revised binary \xff\xfe\xfd\n','latin1');
  const body = Buffer.concat([decodePdfStream(original),extra]);
  const { Filter, DecodeParms, ...attributes } = original.dict.entries;
  const stream = pdfStream(body,{ ...attributes, Length:999_999, EchoTinyNumber:1e-8 });
  const saved = createPdfIncrementalUpdate(source,{ objects:[{ ref,value:stream }] });
  const effective = engine.pdf(pdf26Name,saved).ast().model.resolve(ref);
  assert.equal(effective.dict.entries.Length,body.length);
  assert.equal(effective.dict.entries.EchoTinyNumber,1e-8);
  assert.deepEqual(effective.data,body);
});

test('PDF-E271 writes exact offsets for each new or changed indirect object in a cross-reference section', () => {
  const source = engine.pdf(pdf26Name,pdf26Source());
  const output = pdf26Append(source);
  const model = engine.pdf(pdf26Name,output).ast().model;
  const xref = model.xref.sections[0];
  assert.equal(output.subarray(xref.startOffset,xref.startOffset+4).toString(),'xref');
  assert.ok(xref.entries.size>1);
  const [free,...entries] = xref.entries.values();
  assert.deepEqual([free.kind,free.objectNumber,free.generationNumber],['free',0,65535]);
  assert.deepEqual(entries.map(entry => entry.objectNumber),entries.map(entry => entry.objectNumber).sort((a,b)=>a-b));
  for (const entry of entries) {
    assert.equal(entry.kind,'in-use');
    const header = output.subarray(entry.offset,entry.offset+42).toString('latin1');
    assert.match(header,new RegExp('^'+entry.objectNumber+' '+entry.generationNumber+' obj\\b','u'));
  }
});

test('PDF-E272 links the appended cross-reference section to the immediately previous stream revision', () => {
  const source = engine.pdf(pdf26Name,pdf26Source());
  const before = source.ast().model.xref;
  assert.equal(before.revisions.length,2);
  const saved = engine.pdf(pdf26Name,pdf26Append(source)).ast().model.xref;
  assert.equal(saved.sections[0].trailer.entries.Prev,before.revisions[0].startOffset);
  assert.deepEqual(saved.revisions.slice(1).map(item => item.startOffset),before.revisions.map(item => item.startOffset));
});

test('PDF-E231 PDF-E232 PDF-E233 PDF-E273 exports a selective clean copy, drops old revisions, and recreates an inherited page tree', async () => {
  const filename = fixture('pdf',26);
  const bytes = readFileSync(filename);
  const copyPath = join(work,'editable-clean-copy-source.pdf');
  copyFileSync(filename,copyPath);
  const opened = await runtime.dispatch('document.open',{ workspace:workspace.id,path:copyPath });
  const { id } = opened;
  await runtime.dispatch('document.mode',{ id,edit:true });
  const clean = async request => (await runtime.dispatch('document.preview',{ id,...request })).content;
  const originalStatus = await runtime.dispatch('document.status',{ id });
  const source = engine.pdf(pdf26Name,bytes);
  const original = source.ast().model;
  assert.deepEqual(original.getPages().map(page => page.inheritance.ancestors.length),[1,2,2]);
  const options = await clean({ view:'clean-copy-options' });
  assert.equal(options.revisions,2);
  assert.ok(options.metadataKeys.includes('PrivateMemo') && options.xmp);
  const chosen = options.attachments.find(item => item.names.includes('inspection-private.txt'));
  assert.deepEqual([...chosen.names].sort(),['inspection-linked.txt','inspection-private.txt']);
  assert.ok(options.attachments.some(item => item.names.includes('release-checklist.txt')));
  const result = await clean({ view:'clean-copy',metadataKeys:['PrivateMemo'],xmp:true,attachmentIds:[chosen.id] });
  const output = Buffer.from(result.base64,'base64');
  assert.deepEqual([result.originalRevisions,result.removedMetadata,result.removedAttachments,result.pages,result.size],[2,2,1,3,output.length]);
  assert.equal(output.includes(Buffer.from('REVISION ONE ONLY DRAFT')),false);
  assert.equal(output.includes(Buffer.from('CURRENT PRIVATE METADATA')),false);
  assert.equal(output.includes(Buffer.from('XMP PRIVATE PRINT')),false);
  assert.equal(output.includes(Buffer.from('ATTACHMENT ONLY RECORD')),false);
  const reopened = engine.pdf(pdf26Name,output);
  const model = reopened.ast().model;
  assert.equal(model.xref.revisions.length,1);
  assert.equal(model.trailer.entries.Prev,undefined);
  const info = model.resolve(model.trailer.entries.Info);
  assert.ok(info.entries.Subject);
  assert.equal(info.entries.PrivateMemo,undefined);
  assert.equal(model.catalog.entries.Metadata,undefined);
  assert.ok(model.getPages().every(page => page.dict.entries.Metadata===undefined));
  assert.equal(model.getPages()[1].dict.entries.AF,undefined);
  const pageActions = model.resolve(model.getPages()[1].dict.entries.AA).entries;
  assert.equal(pageActions.O,undefined);
  assert.equal(model.resolve(pageActions.C).entries.S.value,'Named');
  assert.equal(model.getPages()[2].dict.entries.Annots,undefined);
  assert.equal(pdfStructure(reopened).attachments.length,1);
  assert.equal(pdfStructure(reopened).attachments[0].filename,'release-checklist.txt');
  assert.match(reopened.readPreviewResource(pdfStructure(reopened).attachments[0].resourceId).bytes.toString(),/PUBLIC ATTACHMENT REVIEW/u);
  assert.deepEqual(model.getPages().map(page => page.inheritance.ancestors.length),[1,1,1]);
  assert.deepEqual(model.getPages().map(page => page.cropBox),original.getPages().map(page => page.cropBox));
  assert.ok(model.getPages().every(page => page.dict.entries.Parent.objectNumber===model.catalog.entries.Pages.objectNumber));
  assert.deepEqual(scanAssets(reopened).readTextPages(),scanAssets(source).readTextPages());
  assert.equal((await runtime.dispatch('document.status',{id})).revision,originalStatus.revision);
  assert.deepEqual(readFileSync(copyPath),bytes);
  await assert.rejects(() => clean({view:'clean-copy',attachmentIds:['stale']}),/attachment selection is stale/u);
  await assert.rejects(() => clean({view:'clean-copy',metadataKeys:['stale']}),/metadata selection is stale/u);
  writeResult('pdf-26-clean-copy.pdf',output);
});

test('PDF-E273 rewrites the current unsaved AST, retains PDF 2.0, and remaps referenced structural objects', async () => {
  const original = pdf26Source();
  const upgraded = Buffer.concat([Buffer.from('%PDF-2.0','ascii'),original.subarray(8)]);
  const source = engine.pdf(pdf26Name,upgraded);
  source.apply({ kind:'pdf.appendText',pageNumber:3,x:53,y:285,text:'CURRENT AST RELEASE-260',fontSize:12 });
  const { createPdfCleanCopy } = await installed('growth.document.pdf/dist/engine/pdfRuntime/editing/pdfCleanCopy.js');
  const output = createPdfCleanCopy(source.ast().model,{}).bytes;
  assert.equal(output.subarray(0,8).toString('ascii'),'%PDF-2.0');
  const copy = engine.pdf(pdf26Name,output);
  assert.deepEqual(scanAssets(copy).readTextPages('CURRENT AST RELEASE-260').map(page => page.page),[3]);
  assert.equal(source.state().dirty,true);
  assert.equal(copy.ast().model.xref.revisions.length,1);
  const model = copy.ast().model;
  const root = model.resolve(model.catalog.entries.StructTreeRoot);
  const span = model.resolve(root.entries.K[0]);
  assert.deepEqual(span.entries.Pg,model.getPages()[0].pageRef);
  assert.deepEqual(span.entries.P,model.catalog.entries.StructTreeRoot);
  assert.deepEqual(model.getPages().map(page => page.inheritance.ancestors.length),[1,1,1]);
});

test('PDF-E226 PDF-E230 removes only selected glyph operands and their marked-content and structure text aliases', async () => {
  const path = fixture('pdf',26);
  const original = readFileSync(path);
  const read = await reader('pdf',26,true);
  const { marks } = await read({view:'text-redaction-options'});
  const ids = marks.slice(0,2).map(mark=>mark.id);
  assert.equal(marks.length,4);
  assert.equal(marks[0].annotationId,(await read({page:1})).pages[0].annotations[0].id);
  for (const mark of marks.slice(2)) await assert.rejects(read({view:'text-redacted-copy',markIds:[...ids,mark.id]}), /graphic or image/u);
  await assert.rejects(read({view:'text-redacted-copy',markIds:[ids[0],ids[0]]}), /choose one or more/iu);
  const result = await read({view:'text-redacted-copy',markIds:ids});
  assert.deepEqual([result.glyphs,result.ocrBlocks,result.marks],[31,0,2]);
  const saved = Buffer.from(result.base64,'base64');
  const session = engine.pdf(basename(path),saved);
  const model = session.ast().model;
  assert.equal(model.xref.revisions.length,1);
  const surviving = scanAssets(session).readTextPages().map(page=>page.text).join(' ');
  for (const value of ['LEFT SURVIVES','RIGHT SURVIVES','PUBLIC A','PUBLIC B','KEEP PUBLIC RECORD ON EVERY OUTPUT.']) assert.ok(surviving.includes(value));
  for (const value of ['SECRET MID-26','ARRAY SENSITIVE-26','TAGGED ALIAS SENSITIVE-26','STRUCTURE ONLY SENSITIVE-26','REVISION ONE ONLY DRAFT-260']) {
    assert.equal(surviving.includes(value),false);
    assert.equal(saved.includes(Buffer.from(value)),false,value);
  }
  const tree = model.resolve(model.catalog.entries.StructTreeRoot);
  const preserved = model.resolve(tree.entries.K[0]);
  assert.equal(preserved.entries.K,0);
  assert.equal(preserved.entries.ActualText,undefined);
  const page = model.getPages()[0];
  assert.equal(page.contents.length,3);
  assert.ok(pdfOperatorSequence(pdfOperations(model, page.contents[1]), [['BDC', pdfName('Span'), pdfDict({ MCID:0 })]]) >= 0);
  const pending = model.getPages().flatMap(item => model.resolve(item.dict.entries.Annots) ?? []);
  assert.equal(pending.filter(ref=>model.resolve(ref)?.entries.Subtype?.value === 'Redact').length,2);
  assert.deepEqual(readFileSync(path),original);
  writeResult('pdf-26-text-redacted-copy.pdf',saved);
});

test('PDF-E226 PDF-E229 rewrites both quote operators on a rotated page and removes visible and hidden native OCR payloads', async () => {
  const path = fixture('pdf',27);
  const original = readFileSync(path);
  const { authorOcrSample } = await import('./pdf-checks/support/ocr-sample.mjs');
  const source = authorOcrSample(original);
  const read = await reader('pdf',27,true,source);
  const { marks } = await read({view:'text-redaction-options'});
  const ids = marks.slice(0,4).map(mark=>mark.id);
  await assert.rejects(read({view:'text-redacted-copy',markIds:[marks[4].id]}), /complete OCR line/u);
  const result = await read({view:'text-redacted-copy',markIds:ids});
  assert.deepEqual([result.glyphs,result.ocrBlocks,result.marks],[31,2,4]);
  const saved = Buffer.from(result.base64,'base64');
  const session = engine.pdf(basename(path),saved);
  const model = session.ast().model;
  const pages = model.getPages();
  assert.deepEqual(pages[0].cropBox,[22,30,530,680]);
  assert.equal(pages[0].rotation,90);
  const quote = pdfOperations(model, pages[0].contents[1]);
  const spaced = pdfOperatorSequence(quote, [['Tw',2], ['Tc',0.4], ['T*']]);
  assert.ok(spaced >= 0);
  assert.equal(quote[spaced + 3][0], 'TJ');
  assert.ok(Array.isArray(quote[spaced + 3][1]));
  const ocr = pages[1].contents.filter(stream=>stream.dict.entries.MokrewOCR === true);
  assert.equal(ocr.length,1);
  assert.equal(ocr[0].dict.entries.MokrewOCRText,undefined);
  const old = engine.pdf(basename(path),source);
  const textBefore = scanAssets(old).readTextPages().map(page=>page.text).join(' ');
  const textAfter = scanAssets(session).readTextPages().map(page=>page.text).join(' ');
  for (const value of ['ROTATE SECRET-27','SECOND TOKEN-27','HIDDEN OCR TOKEN-27','EDITABLE OCR TOKEN-27']) {
    assert.ok(textBefore.includes(value),value);
    assert.equal(textAfter.includes(value),false,value);
    assert.equal(saved.includes(Buffer.from(value)),false,value);
  }
  for (const value of ['LEFT QUOTE','RIGHT QUOTE','LEFT SPACED','RIGHT SPACED','PUBLIC OCR LINE RETAINED-27']) assert.ok(textAfter.includes(value));
  assert.deepEqual(readFileSync(path),original);
  writeResult('pdf-27-text-redacted-copy.pdf',saved);
});

test('PDF-E226 PDF-E229 refuses split source operands and inconsistent OCR geometry without an output copy', async () => {
  const fs = await import('node:fs');
  const environment = { requireById:id=>id === 'mokrew.trait.environment.filesystem' ? fs : undefined };
  const { createPdfTextRedactedCopy, pdfTextRedactionOptions } = await installed('growth.document.pdf/dist/engine/pdfRuntime/editing/pdfRedactedCopy.js');
  function assertRefused(document, changes, pages, pattern) {
    const input = createPdfIncrementalUpdate(document,{ objects:changes });
    const reopened = engine.pdf('guard.pdf',input).ast().model;
    const { marks } = pdfTextRedactionOptions(reopened);
    assert.throws(() => createPdfTextRedactedCopy(reopened,{ markIds:marks.filter(mark=>pages.includes(mark.page)).slice(0,2).map(mark=>mark.id) },environment),pattern);
  }
  const source = pdf(26);
  const page = source.getPages()[0];
  const extra = pdfRef(maxPdfObjectNumber(source)+1);
  const continuation = pdfRef(extra.objectNumber+1);
  assertRefused(source, [
    { ref:page.pageRef,value:pdfDict({ ...page.dict.entries, Contents:[page.dict.entries.Contents,extra,continuation] }) },
    { ref:extra,value:pdfStream(Buffer.from('BT /F1 15 Tf 1 0 0 1 182 594 Tm (CROSS STREAM DATA)')) },
    { ref:continuation,value:pdfStream(Buffer.from('Tj ET')) },
  ], [1], /operands split across streams/u);

  const { textSample, ocrSampleName } = await import('./pdf-checks/support/ocr-sample.mjs');
  const sourceOcr = engine.pdf(ocrSampleName,textSample(ocrSampleName)).ast().model;
  const ocrPage = sourceOcr.getPages()[1];
  const refs = resolvePdfArray(sourceOcr,ocrPage.dict.entries.Contents);
  const ref = refs.find(item=>typeof sourceOcr.resolve(item)?.dict.entries.MokrewOCRText === 'string');
  const stream = sourceOcr.resolve(ref);
  assertRefused(sourceOcr, [{ ref,value:pdfStream(stream.data,{ ...stream.dict.entries, MokrewOCRBounds:[430,455,530,484] }) }],
    [2], /OCR source geometry could not be verified/u);
});

test('PDF-E227 physically subtracts overlapping and microscopic marks from native rectangles before the overlay is written', async () => {
  const read = await reader('pdf',28,true);
  const path = fixture('pdf',28);
  const original = readFileSync(path);
  const { marks } = await read({view:'text-redaction-options'});
  const ids = indexes => indexes.map(index=>marks[index].id);
  assert.deepEqual(marks.map(mark=>mark.page),[1,1,1,1,2,3,3,3,4,4,4]);
  const apply = markIds => read({view:'content-redacted-copy',markIds});
  const selected = [0,1,3,4];
  await assert.rejects(apply(ids([2])),/intersect text or a supported path/u);
  await assert.rejects(apply(ids([...selected,10])),/shares its PDF content stream/u);
  const { glyphs,paths,base64 } = await apply(ids(selected));
  assert.deepEqual([glyphs,paths],[10,4]);
  const output = Buffer.from(base64,'base64');
  const session = engine.pdf(basename(path),output);
  const model = session.ast().model;
  const pages = model.getPages();
  assert.equal(model.xref.revisions.length,1);
  assert.deepEqual(pages[1].cropBox,[24,40,588,756]);
  assert.equal(pages[1].rotation,90);
  const { decodePdfStream } = await installed('growth.document.pdf/dist/engine/pdfRuntime/content/pdfStreamContexts.js');
  const operations = pages[0].contents.flatMap(stream => pdfOperations(model, stream));
  assert.equal(pdfOperatorSequence(operations, [['re',80,300,420,180]]), -1);
  assert.equal(pdfOperatorSequence(operations, [['re',230,370,20,18]]), -1);
  const micro = pdfOperatorSequence(operations, [['rg',0.71,0.23,0.17]]);
  assert.ok(micro >= 0);
  const fill = operations.findIndex(([operator], index) => index > micro && operator === 'f');
  assert.ok(fill > micro);
  const bands = operations.slice(micro + 1, fill).filter(([operator]) => operator === 're')
    .map(([, ...values]) => values.map(value => Math.round(value * 1_000_000)));
  assert.equal(bands.length,4);
  assert.equal(bands.reduce((total,[,,w,h])=>total+w*h,0),76_000_000);
  assert.ok(bands.every(([x,y,w,h])=> x+w<=60_000_002 || x>=60_000_004 || y+h<=563_000_000 || y>=573_000_000));
  const rotated = pages[1].contents.flatMap(stream => pdfOperations(model, stream));
  assert.equal(pdfOperatorSequence(rotated, [['re',50.125,80.25,240,100.5]]), -1);
  assert.ok(pages[1].contents.every(stream => !decodePdfStream(stream).includes(Buffer.from('STATION-28'))));
  assert.ok(pdfOperatorSequence(operations, [['m',69,210], ['c',153,188,242,245,330,221], ['S']]) >= 0);
  assert.ok(scanAssets(session).readTextPages('Public: mounting side').length);
  assert.deepEqual(readFileSync(path),original);
  writeResult('pdf-28-rectangular-redacted-copy.pdf',output);
});

test('PDF-E227 saves curved stroke outlines, complex fill and oblique cuts, including a path continuing across streams and a clip combined with paint', async () => {
  const read = await reader('pdf',28,true);
  const { marks } = await read({view:'text-redaction-options'});
  const selections = [5,6,7,8,9];
  const { paths,glyphs,base64 } = await read({view:'content-redacted-copy',markIds:selections.map(index=>marks[index].id)});
  assert.deepEqual([glyphs,paths],[0,7]);
  const output = Buffer.from(base64,'base64');
  const model = engine.pdf('clipped.pdf',output).ast().model;
  const pages = model.getPages();
  const curved = pages[2].contents.flatMap(stream => pdfOperations(model, stream));
  assert.equal(pdfOperatorSequence(curved, [['m',64,420], ['c',140,490,230,380,320,455], ['S']]), -1);
  assert.equal(pdfOperatorSequence(curved, [['re',374,386,180,131]]), -1);
  assert.equal(pdfOperatorSequence(curved, [['re',76,240,199,79]]), -1);
  const painted = pdfOperatorSequence(curved, [['q'], ['rg',0.66,0.25,0.25]]);
  assert.ok(painted >= 0);
  assert.equal(curved[painted + 2][0], 'm');
  const outline = curved.slice(painted + 3);
  const fill = pdfOperatorSequence(outline, [['f*'], ['Q']]);
  assert.ok(fill >= 0 && outline.slice(0, fill).some(([operator]) => operator === 'c'));
  const [, splitBefore, splitAfter, shared] = pages[3].contents;
  assert.deepEqual(pdfOperations(model, splitBefore), [['rg',0.23,0.43,0.64]]);
  const clipped = pdfOperations(model, splitAfter);
  assert.equal(pdfOperatorSequence(clipped, [['re',90,300,180,100], ['W'], ['f']]), -1);
  assert.ok(pdfOperatorSequence(clipped, [['W'], ['n']]) >= 0);
  assert.deepEqual(shared.data, pages[4].contents[1].data);
  assert.ok(pdfOperatorSequence(pdfOperations(model, shared), [['re',360,225,180,87], ['f']]) >= 0);
  writeResult('pdf-28-curved-and-clipped-redacted-copy.pdf',output);
});

async function readImageRedactionFixture(name) {
  const path=join(work,name);
  copyFileSync(join(source,'__echoink_document_fixtures__','pdf',name),path);
  const record=await runtime.dispatch('document.open',{ workspace:workspace.id,path });
  await runtime.dispatch('document.mode',{ id:record.id,edit:true });
  return async (view,markIds) => (await runtime.dispatch('document.preview',{ id:record.id,view,markIds })).content;
}

test('PDF-E228 rewrites one shared native color and alpha stream, preserves clipped placements and blocks unselected visible aliases', async () => {
  const file='pdf-29-shared-image-and-soft-mask.pdf';
  const input=readFileSync(fixture('pdf',29));
  const read=await readImageRedactionFixture(file);
  const {marks}=await read('text-redaction-options');
  const paths=marks.map(mark=>mark.id);
  assert.deepEqual(marks.map(mark=>mark.page),[1,3,4]);
  await assert.rejects(read('content-redacted-copy',[paths[1]]),/outside the selected marks/u);
  const aliased=await readImageRedactionFixture('comparison-29-reused-image-opacity.pdf');
  const unverified=(await aliased('text-redaction-options')).marks[0].id;
  await assert.rejects(aliased('content-redacted-copy',[unverified]),/alias whose visibility could not be verified/u);
  const content=await read('content-redacted-copy',paths);
  assert.deepEqual([content.marks,content.images,content.imageMasks],[3,2,1]);
  const output=Buffer.from(content.base64,'base64');
  const before=engine.pdf(file,input).ast().model;
  const after=engine.pdf(file,output).ast().model;
  assert.equal(after.xref.revisions.length,1);
  const {decodePdfStream}=await installed('growth.document.pdf/dist/engine/pdfRuntime/content/pdfStreamContexts.js');
  const refs=(model,index)=>Object.values(model.resolve(model.getPages()[index].resources.entries.XObject).entries);
  const image=(model,index)=>model.resolve(refs(model,index)[0]);
  const alpha=model=>model.resolve(image(model,0).dict.entries.SMask);
  assert.deepEqual(refs(after,0),refs(after,1));
  assert.deepEqual(refs(after,2),refs(after,3));
  assert.equal(after.getPages()[1].rotation,90);
  const expectPixels=(primary,secondary,channels,[x0,y0,x1,y1])=>{
    const stride=420*channels;
    const expected=Buffer.from(decodePdfStream(primary));
    assert.notEqual(expected.subarray(y0*stride+x0*channels,y0*stride+x1*channels).every(value=>value===0),true);
    for(let y=y0;y<y1;y+=1) expected.fill(0,y*stride+x0*channels,y*stride+x1*channels);
    assert.deepEqual(decodePdfStream(secondary),expected);
  };
  expectPixels(image(before,0),image(after,0),3,[15,22,190,154]);
  expectPixels(alpha(before),alpha(after),1,[15,22,190,154]);
  expectPixels(image(before,2),image(after,2),3,[31,18,145,141]);
  assert.deepEqual(decodePdfStream(image(after,4)),decodePdfStream(image(before,4)));
  assert.deepEqual(readFileSync(fixture('pdf',29)),input);
  writeResult('pdf-29-retained-shared-samples.pdf',output);
});

test('PDF-E228 rewrites JPEG through a shared Form and decodes packed, inverted stencil and 16-bit raster samples correctly', async () => {
  const file='comparison-29-shared-form-jpeg-and-packed-samples.pdf';
  const read=await readImageRedactionFixture(file);
  const {marks}=await read('text-redaction-options');
  const result=await read('content-redacted-copy',marks.map(mark=>mark.id));
  assert.deepEqual([result.images,result.imageMasks,result.marks],[4,0,4]);
  const output=Buffer.from(result.base64,'base64');
  const model=engine.pdf(file,output).ast().model;
  const pages=model.getPages();
  const objectOnPage=index=>Object.values(model.resolve(pages[index].resources.entries.XObject).entries)[0];
  assert.deepEqual(objectOnPage(0),objectOnPage(1));
  const form=model.resolve(objectOnPage(0));
  const photo=model.resolve(form.dict.entries.Resources.entries.XObject.entries.InnerPhoto);
  assert.equal(photo.dict.entries.Filter.value,'FlateDecode');
  const {decodePdfStream}=await installed('growth.document.pdf/dist/engine/pdfRuntime/content/pdfStreamContexts.js');
  const {readPdfImageRawSamples}=await installed('growth.document.pdf/dist/engine/pdfRuntime/image/pdfImageSamples.js');
  const p=(index,depth,width,x,y)=>readPdfImageRawSamples(decodePdfStream(model.resolve(objectOnPage(index))),width,1,depth,x,y)[0];
  assert.deepEqual([...decodePdfStream(photo).subarray((35*320+30)*3,(35*320+31)*3)],[0,0,0]);
  assert.equal(p(2,4,321,17,27),0);
  assert.equal(p(2,4,321,16,27),(16+2*27)%15+1);
  assert.equal(p(2,4,321,153,27),(153+2*27)%15+1);
  assert.equal(p(3,1,128,17,20),0);
  assert.equal(p(3,1,128,16,20),1);
  assert.equal(p(4,16,112,17,13),0);
  assert.equal(p(4,16,112,16,13),(16*997+13*2119+175)%65536);
  assert.equal(p(4,16,112,73,13),(73*997+13*2119+175)%65536);
  writeResult('pdf-29-form-jpeg-and-packed-redacted.pdf',output);
});

test('PDF-E206 preserves every original content stream and identifies previous lines by their original image coordinates', async () => {
  const session = open('pdf',20);
  const before = session.ast().model.getPages();
  session.apply(recognizedPdf(syntheticOcr));
  const after = session.ast().model.getPages();
  for (const [index, original] of before.entries()) {
    assert.ok(original.contents.every(stream => after[index].contents.includes(stream)));
  }
  session.apply(recognizedPdf([{ pageNumber: 1, region: [38, 487, 347, 520],
    runs: [{ text: 'Replacement selection VIOLET', rect: [41, 494, 341, 512], confidence: .81 }] }]));
  const source = createPdfPreviewDocumentSourceFromModel('ocr-region.pdf', session.ast().model);
  assert.equal(source.readTextPages('ARRAY-COPPER').length, 0);
  assert.equal(source.readTextPages('OCR-DELTA-20').length, 1);
  assert.equal(source.readTextPages('VIOLET').length, 1);
  assert.equal(source.readTextPages('ROTATED-PIER-20').length, 1);
  assert.deepEqual(source.readTextPages(undefined, [2]).map(item => item.page), [2]);
  assert.match(source.readTextPages(undefined, [2])[0].text, /码头检验记录/u);
});

function allowEmpty(session, fieldName) {
  const field = namedField(formSample(session), fieldName);
  assert.ok(field.flags & 2);
  assert.throws(()=>session.apply(pdfValue(fieldName,field.type==='Btn'?'Off':'')),/必填/u);
  assert.equal(session.state().dirty,false);
  session.apply({kind:'pdf.updateFormField',fieldId:field.id,
    settings:{widgetId:field.widgets[0].id,required:false}});
  assert.equal(namedField(formSample(session),fieldName).flags,field.flags & ~2);
}
function nativeFormChange(fieldName, value, verify, prepare) {
  return nativeChange('pdf', 14, pdfValue(fieldName, value), (session, _bytes, reopened) => {
    const field = namedField(formSample(session), fieldName);
    if (prepare) assert.equal(field.flags & 2,0);
    assert.deepEqual(field.value, value === null ? undefined : value);
    verify?.(field, session, reopened);
  },prepare);
}
test('PDF-E167 writes a multiline field value, preserves its parent and reloads it through the native AST', () => {
  const bytes = nativeFormChange('inspection.memo', 'Bay 08\nOK', field => assert.ok(field.parentRef));
  const input = readFileSync(fixture('pdf', 14));
  assert.deepEqual(bytes.subarray(0, input.length), input);
  writeResult('form-tree-filled.pdf', bytes);
});
test('PDF-E168 writes only valid choice exports and generates the matching visible display label', () => {
  assert.throws(() => open('pdf', 14).apply(pdfValue('status', 'Review complete')), /not present in Opt/u);
  nativeFormChange('status', 'R', (field, session) => {
    const stream = pdfDrawingStream(session, field.widgets[0].appearance.normal[0].ref);
    assert.deepEqual(stream.nodes.find(node => node.operator === 'Tj').operands, ['Review complete']);
  });
});
test('PDF-E169 writes a checkbox value and selects the corresponding Off appearance', () => {
  nativeFormChange('reviewed', 'Off', field => assert.equal(field.widgets[0].appearanceState, 'Off'),
    session=>allowEmpty(session,'reviewed'));
});
test('PDF-E170 selects a single radio widget and rejects clearing a NoToggleToOff group', () => {
  const source=open('pdf',14);
  try {
    allowEmpty(source,'shift');
    const before=source.ast();
    assert.throws(() => source.apply(pdfValue('shift', 'Off')), /does not allow clearing/u);
    assert.strictEqual(source.ast(),before);
  } finally {source.close();}
  nativeFormChange('shift', 'PM', field => assert.deepEqual(field.widgets.map(widget => widget.appearanceState), ['Off', 'PM']));
});
test('PDF-E171 regenerates the text Widget appearance after the native value changes', () => {
  const original = namedField(formSample(), 'inspection.memo').widgets[0].appearance.normal[0].ref;
  nativeFormChange('inspection.memo', 'Bay 10\nOK', (field, session, reopened) => {
    const next = field.widgets[0].appearance.normal[0].ref;
    assert.notEqual(next, original);
    const content = pdfDrawingStream(session, next);
    const text=content.nodes.filter(node=>['Tj','Tm','TL'].includes(node.operator));
    assert.deepEqual(text.map(node=>node.operator),['TL','Tm','Tj','Tm','Tj']);
    const [leading,first,top,second,bottom]=text.map(node=>node.operands);
    assert.deepEqual([top,bottom],[['Bay 10'],['OK']]);
    assert.deepEqual(first.slice(0,4),[1,0,0,1]);
    assert.deepEqual(second.slice(0,4),[1,0,0,1]);
    assert.ok(leading[0]>0 && first[5]-second[5]===leading[0]);
    assert.ok(second[4]>first[4],'The shorter second line remains centred');
    if (!reopened) assert.ok(session.ast().contentStreams.has(next.replace(':',' ')));
  });
});
test('PDF-E173 enforces inherited MaxLen before writing any native object', () => {
  const session = open('pdf', 14);
  assert.throws(() => session.apply(pdfValue('inspection.memo', '1234567890123')), /exceeds MaxLen/u);
  assert.equal(session.state().dirty, false);
  nativeFormChange('inspection.memo', '123456789012');
});
test('PDF-E174 clears editable text, selection and boolean values without deleting their field structures', () => {
  nativeFormChange('inspection.memo', '', field => assert.ok(field.widgets.length),
    session=>allowEmpty(session,'inspection.memo'));
  nativeFormChange('status', null, field => assert.equal(field.options.length, 3));
  nativeFormChange('reviewed', 'Off', field => assert.equal(field.widgets[0].appearanceState, 'Off'),
    session=>allowEmpty(session,'reviewed'));
});
test('PDF-P267 reads the Required bit alongside the independent Radio flag', () => {
  const shift = pdfStructure(open('pdf', 3)).formFields.find(field => field.name === 'shift');
  assert.deepEqual(shift.flagNames, ['Required', 'NoToggleToOff', 'Radio']);
});
test('PDF search locates the unique phrase on the final page without navigating there first', async () => {
  const lookup = await reader('pdf', 7);
  const snapshot = await lookup({ view: 'search', query: 'PDF LONG UNIQUE END 48' });
  assert.deepEqual(snapshot.matches.map(hit => hit.page), [48]);
});
test('PDF native AST page-label edit survives undo, redo and reparsing as an incremental revision', () => {
  const original = readFileSync(fixture('pdf', 2));
  const bytes = nativeChange('pdf', 2, { kind: 'pdf.setPageLabelRange', pageNumber: 3, style: 'A', prefix: 'QA-', start: 3 }, session => {
    const snapshot = pdfStructure(session);
    assert.deepEqual(snapshot.pageLabels.map(item => item.label), ['i', 'NB-7', 'QA-C', 'QA-D']);
  });
  assert.deepEqual(Buffer.from(bytes).subarray(0, original.length), original);
  writeResult('page-labels.pdf', bytes);
});

let layeredBytes;
function layeredPdfSample() {
  if (layeredBytes) return layeredBytes;
  const model = pdf(1);
  let number = maxPdfObjectNumber(model);
  const objects = [];
  const allocate = (value) => {
    const ref = pdfRef(++number);
    objects.push({ ref, value });
    return ref;
  };
  const group = (name, screen, print) => allocate(pdfDict({
    Type: pdfName('OCG'), Name: name,
    ...(screen && { Usage: pdfDict({ View: pdfDict({ ViewState: pdfName(screen) }), Print: pdfDict({ PrintState: pdfName(print) }) }) }),
  }));
  const screen = group('Review overlay', 'ON', 'OFF');
  const press = group('Print overlay', 'OFF', 'ON');
  const locked = group('Required content');
  const single = allocate(pdfDict({ Type: pdfName('OCMD'), OCGs: press, P: pdfName('AllOn') }));
  const expression = allocate(pdfDict({ Type: pdfName('OCMD'), OCGs: [press], VE: [pdfName('Not'), press] }));
  const addition = allocate(pdfStream(Buffer.from([
    ['/Review', 672, 'SCREEN LAYER'], ['/Print', 654, 'PRINT LAYER'],
    ['/Single', 636, 'SINGLE GROUP'], ['/Expression', 618, 'NEGATED GROUP'],
  ].map(([property, y, value]) => `/OC ${property} BDC BT /LayerFont 14 Tf 60 ${y} Td (${value}) Tj ET EMC\n`).join(''))));
  const page = model.getPages()[0];
  const resources = page.resources.entries;
  const font = pdfDict({ Type: pdfName('Font'), Subtype: pdfName('Type1'), BaseFont: pdfName('Helvetica') });
  const area = [280, 620, 320, 640];
  const annotation = (tag, flags, color, oc, rect = area) => allocate(pdfDict({
    Type: pdfName('Annot'), Subtype: pdfName('Square'), Contents: tag, Rect: rect, F: flags, ...(oc && { OC: oc }),
    C: [0, 0, 0], IC: color,
  }));
  const noteScreen = annotation('Screen annotation', 0, [1, 0, 0], screen);
  const notePrint = annotation('Print annotation', 4 | 32, [0, 1, 0], press);
  const screenFlag = annotation('Screen flag only', 0, [0, 0, 1], undefined, [330, 620, 350, 640]);
  const printFlag = annotation('Print flag only', 4 | 32, [1, 0, 1], undefined, [330, 620, 350, 640]);
  const contents = resolvePdfArray(model, page.dict.entries.Contents);
  if (!contents.length && page.dict.entries.Contents) contents.push(page.dict.entries.Contents);
  objects.push({ ref: page.pageRef, value: pdfDict({
    ...page.dict.entries, Contents: [...contents, addition],
    Annots: [...resolvePdfArray(model, page.dict.entries.Annots), noteScreen, notePrint, screenFlag, printFlag],
    Resources: pdfDict({
      ...resources,
      Font: pdfDict({ ...model.resolve(resources.Font)?.entries, LayerFont: font }),
      Properties: pdfDict({ ...model.resolve(resources.Properties)?.entries, Review: screen, Print: press, Single: single, Expression: expression }),
    }),
  }) });
  objects.push({ ref: model.trailer.entries.Root, value: pdfDict({ ...model.catalog.entries, OCProperties: pdfDict({
    OCGs: [screen, press, locked],
    D: pdfDict({
      BaseState: pdfName('OFF'), ON: [screen, locked], OFF: [press], Locked: [locked],
      Order: [['Production layers', screen, press], locked],
      AS: ['View', 'Print'].map(event => pdfDict({ Event: pdfName(event), Category: [pdfName(event)], OCGs: [screen, press] })),
    }),
  }) }) });
  layeredBytes = createPdfIncrementalUpdate(model, { objects });
  writeResult('screen-and-print-layers.pdf', layeredBytes);
  return layeredBytes;
}
let layeredReader;
async function readLayeredPdf(args = {}) {
  if (!layeredReader) {
    const path = join(work, 'screen-and-print-layers.pdf');
    writeFileSync(path, layeredPdfSample());
    layeredReader = (await runtime.dispatch('document.open', { workspace: workspace.id, path })).id;
  }
  return (await runtime.dispatch('document.preview', { id: layeredReader, page: 1, ...args })).content;
}
const testPdfLayers = () => pdfStructure(engine.pdf('layers.pdf', layeredPdfSample())).optionalContent;
const marksIn = page => page.textItems.map(item => item.str ?? item.text).join(' ');
test('PDF-P199 parses the source base, explicit ON and OFF group lists', () => {
  const layers = testPdfLayers();
  const [screen, print, locked] = layers.groups.map(group => group.id);
  assert.equal(layers.defaultConfig.baseState, 'OFF');
  assert.deepEqual(layers.defaultConfig.on, [screen, locked]);
  assert.deepEqual(layers.defaultConfig.off, [print]);
});
test('PDF-P200 parses single-group membership and the native negated visibility expression', () => {
  const layers = testPdfLayers();
  const print = layers.groups[1].id;
  assert.deepEqual(layers.memberships[0].groups, [print]);
  assert.equal(layers.memberships[0].policy, 'AllOn');
  assert.equal(layers.memberships[1].visibilityExpression.operator, 'Not');
  assert.equal(JSON.stringify(layers.memberships[1].visibilityExpression).includes(print), true);
});
test('PDF-P201 parses distinct view and print usage states and automatic application rules', () => {
  const layers = testPdfLayers();
  assert.deepEqual(layers.groups.slice(0, 2).map(group => [group.usage.view.viewState, group.usage.print.printState]), [
    ['ON', 'OFF'], ['OFF', 'ON'],
  ]);
  assert.deepEqual(layers.defaultConfig.usageApplications.map(application => [application.event, application.categories]),
    [['View', ['View']], ['Print', ['Print']]]);
});
test('PDF-P202 parses the locked group without locking the neighbouring screen and print groups', () => {
  const layers = testPdfLayers();
  assert.deepEqual(layers.defaultConfig.locked, [layers.groups[2].id]);
});
test('PDF-R075 paints the screen groups and membership expressions and applies transient visibility to search', async () => {
  const original = await readLayeredPdf();
  assert.deepEqual(Object.values(original.layerVisibility), [true, false, true]);
  assert.match(marksIn(original.pages[0]), /SCREEN LAYER/u);
  assert.match(marksIn(original.pages[0]), /NEGATED GROUP/u);
  assert.doesNotMatch(marksIn(original.pages[0]), /PRINT LAYER|SINGLE GROUP/u);
  assert.ok(original.pages[0].annotations.some(item => item.contents === 'Screen annotation'));
  const group = original.optionalContent.groups[1].id;
  const layerVisibility = { [group]: true };
  const adjusted = await readLayeredPdf({ layerVisibility });
  assert.equal(adjusted.layerVisibility[group], true);
  assert.match(marksIn(adjusted.pages[0]), /PRINT LAYER/u);
  assert.match(marksIn(adjusted.pages[0]), /SINGLE GROUP/u);
  assert.doesNotMatch(marksIn(adjusted.pages[0]), /NEGATED GROUP/u);
  assert.equal((await readLayeredPdf({ layerVisibility, view: 'search', query: 'SINGLE GROUP' })).matches[0].page, 1);
  assert.equal((await readLayeredPdf({ view: 'search', query: 'SINGLE GROUP' })).matches.length, 0);
});
test('PDF-R083 uses print intent and print annotation flags without inheriting transient screen changes', async () => {
  const [screen, print] = testPdfLayers().groups.map(group => group.id);
  const layerVisibility = { [screen]: true, [print]: false };
  const snapshot = await readLayeredPdf({ print: true, layerVisibility });
  assert.deepEqual(Object.values(snapshot.layerVisibility), [false, true, true]);
  const page = snapshot.pages[0];
  assert.match(marksIn(page), /PRINT LAYER/u);
  assert.match(marksIn(page), /SINGLE GROUP/u);
  assert.doesNotMatch(marksIn(page), /SCREEN LAYER|NEGATED GROUP/u);
  assert.ok(page.annotations.some(item => item.contents === 'Print annotation'));
  assert.ok(!page.annotations.some(item => item.contents === 'Screen annotation'));
});
test('PDF-V134 switches between the same-position screen and print annotations with independent flags', async () => {
  const screen = (await readLayeredPdf()).pages[0].annotations.filter(item => item.contents?.endsWith('flag only'));
  const print = (await readLayeredPdf({ print: true })).pages[0].annotations.filter(item => item.contents?.endsWith('flag only'));
  assert.deepEqual(screen.map(item => [item.contents, item.flags]), [['Screen flag only', 0]]);
  assert.deepEqual(print.map(item => [item.contents, item.flags]), [['Print flag only', 36]]);
  assert.deepEqual(screen[0].rect, print[0].rect);
});
test('PDF-E246 changes an unlocked default layer in native AST and preserves print usage on reopen', () => {
  const input = layeredPdfSample();
  const session = engine.pdf('layers.pdf', input);
  const { groups } = pdfStructure(session).optionalContent;
  const [screen, print, locked] = groups.map(group => group.id);
  assert.throws(() => session.apply({ kind: 'pdf.setOptionalContentGroupVisibility', groupId: locked, visible: false }), /locked/u);
  session.apply({ kind: 'pdf.setOptionalContentGroupVisibility', groupId: screen, visible: false });
  assert.equal(session.state().dirty, true);
  assert.ok(pdfStructure(session).optionalContent.defaultConfig.off.includes(screen));
  assert.ok(session.undo());
  assert.ok(pdfStructure(session).optionalContent.defaultConfig.on.includes(screen));
  assert.ok(session.redo());
  const bytes = session.serialize();
  assert.deepEqual(bytes.subarray(0, input.length), input);
  const restored = pdfStructure(engine.pdf('layers.pdf', bytes)).optionalContent;
  assert.deepEqual(new Set(restored.defaultConfig.off), new Set([screen, print]));
  assert.equal(restored.groups[1].usage.print.printState, 'ON');
  assert.deepEqual(restored.defaultConfig.locked, [locked]);
  writeResult('edited-default-layer.pdf', bytes);
});

const pdf30Folder = join(source, '__echoink_document_fixtures__', 'pdf');
const pdf30Read = (name) => readFileSync(join(pdf30Folder, name));
const pdf30Inspect = (name, roots = []) => inspectPdfSignatures(parsePdfDocumentModel(pdf30Read(name)), { trustAnchors: roots });

test('PDF-P066 PDF-P067 PDF-P068 PDF-P069 PDF-P070 PDF-P071 PDF-P077 PDF-E238 verifies exact detached CMS and the originating revision', async () => {
  const root = pdf30Read('test-30-signature-root.pem').toString('utf8');
  const original = await pdf30Inspect('pdf-30-signature-fields-and-appearances.pdf');
  assert.deepEqual(original.entries.map(item => item.integrity), ['unsigned', 'unsigned']);
  const first = await pdf30Inspect('comparison-30-certified-first-revision.pdf', [root]);
  assert.equal(first.revisions, 2);
  assert.equal(first.entries[0].byteRange.length, 4);
  assert.strictEqual(first.entries[0].byteRange[0], 0);
  assert.deepEqual(first.entries.map(item => [item.kind, item.integrity, item.revision]), [
    ['certification', 'valid', 2], [undefined, 'unsigned', undefined],
  ]);
  const both = await pdf30Inspect('comparison-30-certified-and-approved.pdf');
  assert.equal(both.revisions, 3);
  assert.deepEqual(both.entries.map(item => [item.revision, item.laterRevisions, item.kind, item.integrity, item.trust]), [
    [2, 1, 'certification', 'valid', 'untrusted'], [3, 0, 'approval', 'valid', 'untrusted'],
  ]);
  assert.deepEqual(both.entries.map(item => item.scheme), ['cms-detached', 'cms-detached']);
  assert.deepEqual((await pdf30Inspect('comparison-30-modified-signed-bytes.pdf', [root])).entries.map(item => [item.rangeStatus, item.integrity]),
    [['covered', 'invalid'], ['covered', 'invalid']]);
  assert.deepEqual((await pdf30Inspect('comparison-30-extra-gap-with-valid-cms.pdf', [root])).entries[0].rangeStatus, 'invalid');
  for (const [name, current] of [['relisted', true], ['replaced', false]]) {
    const report = await pdf30Inspect('comparison-30-' + name + '-older-signature.pdf', [root]);
    const old = report.entries.find(item => item.kind === 'certification');
    assert.equal(report.revisions, 3);
    assert.deepEqual([old.integrity, old.revision, old.laterRevisions, old.attachedToCurrentField], ['valid', 2, 1, current]);
  }
  assert.deepEqual(['adbe.pkcs7.sha1', 'adbe.x509.rsa_sha1', 'ETSI.RFC3161', 'unknown'].map(pdfSignatureScheme),
    ['legacy', 'legacy', 'timestamp', 'unknown']);
});

test('PDF-P072 PDF-P073 PDF-P075 PDF-E239 PDF-E240 separates certificate trust and declared DocMDP and FieldMDP permissions', async () => {
  const root = pdf30Read('test-30-signature-root.pem').toString('utf8');
  const cases = [
    ['comparison-30-certified-no-changes.pdf', 1, 'cms-detached', 'All', []],
    ['comparison-30-certified-first-revision.pdf', 2, 'cms-detached', undefined, []],
    ['comparison-30-cades-and-field-lock.pdf', 3, 'cades', 'Include', ['OperationsApproval']],
  ];
  for (const [name, permission, scheme, action, fields] of cases) {
    const trusted = (await pdf30Inspect(name, [root])).entries[0];
    const untrusted = (await pdf30Inspect(name)).entries[0];
    assert.deepEqual([trusted.integrity, trusted.trust, trusted.permission, trusted.scheme], ['valid', 'trusted', permission, scheme]);
    assert.match(trusted.certificate.subject, /Echo Ink Fixture Signer/u);
    assert.match(trusted.certificate.fingerprint, /^(?:[0-9A-F]{2}:){31}[0-9A-F]{2}$/u);
    assert.equal(untrusted.trust, 'untrusted');
    assert.equal(trusted.fieldLocks[0]?.action, action);
    assert.deepEqual(trusted.fieldLocks[0]?.fields ?? [], fields);
  }
});

test('PDF-E234 inserts and replaces a native editable signature widget appearance without creating a signed value', () => {
  const input = pdf30Read('pdf-30-signature-fields-and-appearances.pdf');
  const source = parsePdfDocumentModel(input);
  const original = extractPdfDocumentStructure(source).formFields;
  const fieldValue = (model, field) => model.objects.get(field.ref.replace(':', ' ')).value;
  const appearance = (model, field) => model.resolve(fieldValue(model, field).entries.AP).entries.N;
  const originalFirst = appearance(source, original[0]);
  const second = appearance(source, original[1]);
  function assertPicture(session) {
    const model = session.ast().model;
    assert.equal(fieldValue(model, original[0]).entries.V, undefined);
    assert.deepEqual(appearance(model, original[1]), second);
    const first = appearance(model, original[0]);
    assert.notDeepEqual(first, originalFirst);
    const form = model.resolve(first);
    assert.equal(form.dict.entries.Subtype.value, 'Form');
    const draw = pdfDrawingStream(session, first).nodes.find(node => node.operator === 'Do');
    assert.equal(draw.operands[0].value, 'MokrewSignature');
    const image = model.resolve(form.dict.entries.Resources.entries.XObject.entries.MokrewSignature);
    assert.equal(image.dict.entries.Subtype.value, 'Image');
    assert.equal(image.dict.entries.Width, 180);
    assert.equal(image.dict.entries.Height, 56);
    assert.equal(model.resolve(image.dict.entries.SMask).dict.entries.ColorSpace.value, 'DeviceGray');
    return image.data;
  }
  const command = (filename) => ({
    kind: 'pdf.setSignatureAppearance', fieldId: original[0].id, widgetId: original[0].widgets[0].id,
    mimeType: 'image/png', dataBase64: pdf30Read(filename).toString('base64'),
  });
  const bytes = nativeChange('pdf', 30, command('signature-30-blue-review.png'), assertPicture);
  const session = createPdf2DocumentSession('editable signature.pdf', bytes);
  const blue = assertPicture(session);
  assert.throws(() => session.apply({ ...command('signature-30-green-review.png'), widgetId: original[1].widgets[0].id }), /within the selected signature field/u);
  session.apply(command('signature-30-green-review.png'));
  const newer = session.serialize();
  const green = assertPicture(createPdf2DocumentSession('replacement signature.pdf', newer));
  assert.notDeepEqual(blue, green);
  assert.ok(newer.subarray(0, bytes.length).equals(bytes));
  assert.throws(() => createPdf2DocumentSession('signed.pdf', pdf30Read('comparison-30-certified-and-approved.pdf')), /Signed PDF editing is blocked/u);
  writeResult('pdf-30-native-signature-appearance-first.pdf', bytes);
  writeResult('pdf-30-native-signature-appearance-replaced.pdf', newer);
});

const signing31Folder = join(source, '__echoink_document_fixtures__', 'pdf');
const signing31TestContext = { workspace: workspace.id };
const signing31TestAssets = {
  rsa: { path: join(signing31Folder, 'signing-31', 'rsa-test-identity.p12'), password: 'fixture-30-only', algorithm: 'RSA' },
  ec: { path: join(signing31Folder, 'signing-31', 'ec-test-identity.p12'), password: 'fixture-31-only', algorithm: 'EC' },
};
const signing31List = () => runtime.dispatch('document.pdfSigningCertificates', {});
const signing31Import = (which, options = {}) =>
  runtime.dispatch('document.pdfSigningImport', { ...signing31TestContext, ...signing31TestAssets[which], ...options });
const signing31Pair = async () => {
  await signing31Import('rsa');
  const list = await signing31Import('ec');
  return [list.find(item => item.algorithm === 'RSA'), list.find(item => item.algorithm === 'EC')];
};
const signing31Open = async path => runtime.dispatch('document.open', { ...signing31TestContext, path });
const signing31Targets = document => runtime.dispatch('document.pdfSigningTargets', { id: document.id, revision: document.revision });
const signing31Input = (name, target) => {
  const path = join(work, target ?? name);
  copyFileSync(join(signing31Folder, name), path);
  return path;
};
const signing31Sign = (document, certificate, password, field, target, extra = {}) => runtime.dispatch('document.pdfSign', {
  ...signing31TestContext, id: document.id, revision: document.revision, certificate: certificate.id,
  password, field, path: join(work, target), kind: 'approval', ...extra,
});
const signing31ReadSignatures = bytes => inspectPdfSignatures(parsePdfDocumentModel(bytes), {
  trustAnchors: [readFileSync(join(signing31Folder, 'test-30-signature-root.pem'), 'utf8')],
});

test('PDF-E235 PDF-E236 authenticates, lists, renames and removes selectable RSA and EC signing identities', async () => {
  assert.deepEqual(await signing31List(), []);
  await assert.rejects(signing31Import('rsa', { password: 'invalid test password' }));
  assert.deepEqual(await signing31List(), []);
  const [rsa] = await signing31Import('rsa');
  assert.equal(rsa.algorithm, 'RSA');
  assert.match(rsa.subject, /Echo Ink Fixture Signer/u);
  assert.deepEqual(await signing31Import('rsa'), [rsa], 're-import preserves the same identity and credential');
  const [same, ec] = await signing31Import('ec');
  assert.deepEqual(same, rsa);
  assert.equal(ec.algorithm, 'EC');
  assert.notEqual(ec.fingerprint, rsa.fingerprint);
  const [renamed] = await runtime.dispatch('document.pdfSigningRename', { certificate: rsa.id, label: 'Operations RSA test' });
  assert.equal(renamed.label, 'Operations RSA test');
  assert.equal(renamed.fingerprint, rsa.fingerprint);
  assert.equal(renamed.id, rsa.id);
  const { app, credentials } = runtime.store.paths;
  const stores = [app, app + '-wal'].filter(existsSync).map(path => readFileSync(path));
  assert.ok(stores.length && stores.every(database => !database.includes(signing31TestAssets.rsa.password)
    && !database.includes(signing31TestAssets.ec.password)));
  const stored = runtime.store.read().pdfSigningCertificates;
  const protectedPath = join(credentials, 'entries', stored.find(item => item.id === ec.id).credential);
  assert.ok(!readFileSync(protectedPath).equals(readFileSync(signing31TestAssets.ec.path)), 'the encrypted PKCS #12 has an additional vault envelope');
  assert.ok(!JSON.stringify(await signing31List()).includes(stored[0].credential), 'only opaque public IDs leave the credential owner');
  assert.deepEqual((await runtime.dispatch('document.pdfSigningRemove', { certificate: ec.id })).map(item => item.id), [rsa.id]);
  assert.throws(() => readFileSync(protectedPath), error => error.code === 'ENOENT');
  await runtime.dispatch('document.pdfSigningRemove', { certificate: rsa.id });
  assert.deepEqual(await signing31List(), []);
});

test('PDF-E236 restores local signing identity metadata and credential access after reopening the runtime', async () => {
  const directory = join(area, 'signing-persistence');
  let isolated = new RunningTree(directory);
  let stored;
  let workspaceId;
  try {
    const workspace = await isolated.dispatch('workspace.add', { path: work });
    workspaceId = workspace.id;
    const [certificate] = await isolated.dispatch('document.pdfSigningImport', { workspace: workspace.id, ...signing31TestAssets.rsa });
    [stored] = await isolated.dispatch('document.pdfSigningRename', { certificate: certificate.id, label: 'Retained test identity' });
  } finally { await isolated.close() }
  isolated = new RunningTree(directory);
  try {
    assert.deepEqual(await isolated.dispatch('document.pdfSigningCertificates', {}), [stored]);
    const workspace = (await isolated.dispatch('workspace.list', {})).find(item => item.id === workspaceId);
    assert.ok(workspace);
    const document = await isolated.dispatch('document.open', {
      workspace: workspace.id, path: signing31Input('pdf-31-control-room-signoff.pdf','pdf-31-persistence-input.pdf'),
    });
    const targets = await isolated.dispatch('document.pdfSigningTargets',{ id: document.id, revision: document.revision });
    const saved = await isolated.dispatch('document.pdfSign', {
      workspace: workspace.id, id: document.id, revision: document.revision,
      field: targets.fields[0].id, certificate: stored.id, password: signing31TestAssets.rsa.password,
      path: join(work, 'pdf-31-persistence-approval.pdf'), kind: 'approval',
    });
    const report = await signing31ReadSignatures(readFileSync(saved.path));
    assert.equal(report.entries[0].certificate.fingerprint, stored.fingerprint);
    await isolated.dispatch('document.pdfSigningRemove', { certificate: stored.id });
    assert.deepEqual(await isolated.dispatch('document.pdfSigningCertificates', {}), []);
  } finally { await isolated.close() }
});

test('PDF-E235 PDF-E237 signs approval, certification and later supported native revisions with the selected identity', async () => {
  const [rsa, ec] = await signing31Pair();
  const sourceFile = signing31Input('pdf-31-control-room-signoff.pdf', 'pdf-31-native-source.pdf');
  const original = readFileSync(sourceFile);
  const document = await signing31Open(sourceFile);
  const unsigned = await signing31Targets(document);
  assert.equal(unsigned.canCertify, true);
  assert.deepEqual(unsigned.fields.map(item => item.label), ['Operations certification', 'Electrical approval', 'Dispatch witness']);
  const [operations, electrical, dispatch] = unsigned.fields;
  const approval = await signing31Sign(document, ec, signing31TestAssets.ec.password, electrical.id, 'pdf-31-native-approval.pdf',
    { reason: 'Witnessed commissioning' });
  const approvedBytes = readFileSync(approval.path);
  assert.ok(approvedBytes.subarray(0, original.length).equals(original));
  const approved = (await signing31ReadSignatures(approvedBytes)).entries.find(item => item.integrity === 'valid');
  assert.deepEqual([approved.kind, approved.certificate.fingerprint, approved.reason],
    ['approval', ec.fingerprint, 'Witnessed commissioning']);

  const certified = await signing31Sign(document, rsa, signing31TestAssets.rsa.password, operations.id, 'pdf-31-native-certified.pdf',
    { kind: 'certification', permission: 2, reason: 'Operations release' });
  const certifiedBytes = readFileSync(certified.path);
  assert.ok(certifiedBytes.subarray(0, original.length).equals(original));
  const second = await signing31Open(certified.path);
  const allowed = await signing31Targets(second);
  assert.equal(allowed.canCertify, false);
  assert.deepEqual(allowed.fields.map(item => item.label), ['Electrical approval', 'Dispatch witness']);
  const jointly = await signing31Sign(second, ec, signing31TestAssets.ec.password, electrical.id, 'pdf-31-native-two-signatures.pdf', { reason: '' });
  const jointlyBytes = readFileSync(jointly.path);
  assert.ok(jointlyBytes.subarray(0, certifiedBytes.length).equals(certifiedBytes));
  const third = await signing31Open(jointly.path);
  const remaining = await signing31Targets(third);
  assert.deepEqual(remaining.fields.map(item => item.id), [dispatch.id], 'intervening signature-only revisions are validated');
  const final = await signing31Sign(third, rsa, signing31TestAssets.rsa.password, dispatch.id, 'pdf-31-native-three-signatures.pdf');
  const finished = readFileSync(final.path);
  assert.ok(finished.subarray(0, jointlyBytes.length).equals(jointlyBytes));
  const finalReport = await signing31ReadSignatures(finished);
  assert.deepEqual(finalReport.entries.map(item =>
    [item.kind, item.revision, item.laterRevisions, item.integrity, item.trust, item.certificate.fingerprint]), [
    ['certification', 2, 2, 'valid', 'trusted', rsa.fingerprint],
    ['approval', 3, 1, 'valid', 'trusted', ec.fingerprint],
    ['approval', 4, 0, 'valid', 'trusted', rsa.fingerprint],
  ]);
  assert.equal(finalReport.entries[0].permission, 2);
  assert.ok(readFileSync(sourceFile).equals(original), 'signed copies never edit the source');
  for (const [name, bytes] of [['approval',approvedBytes],['certified',certifiedBytes],['two-signatures',jointlyBytes],['three-signatures',finished]])
    writeResult('pdf-31-native-' + name + '.pdf', bytes);
});

test('PDF-E237 rejects wrong unlocks, stale revisions, overwritten targets, prohibited changes and native field locks', async () => {
  const [rsa, ec] = await signing31Pair();
  const sourceFile = signing31Input('comparison-31-locked-dispatch-field.pdf');
  const original = readFileSync(sourceFile);
  const initial = await signing31Open(sourceFile);
  const [first, middle, last] = (await signing31Targets(initial)).fields;
  const wrong = join(work, 'pdf-31-wrong-password.pdf');
  await assert.rejects(signing31Sign(initial, rsa, 'incorrect test password', first.id, basename(wrong)));
  assert.throws(() => readFileSync(wrong), error => error.code === 'ENOENT');
  const protectedName = 'pdf-31-existing-target.pdf';
  writeFileSync(join(work, protectedName), 'protected test bytes');
  await assert.rejects(signing31Sign(initial, rsa, signing31TestAssets.rsa.password, first.id, protectedName), /已存在/u);
  assert.equal(readFileSync(join(work, protectedName), 'utf8'), 'protected test bytes');

  const moved = await runtime.dispatch('document.mode', { id: initial.id, edit: true });
  await assert.rejects(signing31Sign(initial, rsa, signing31TestAssets.rsa.password, first.id, 'pdf-31-stale.pdf'), /已变更/u);
  const denied = await signing31Sign(moved, rsa, signing31TestAssets.rsa.password, first.id, 'pdf-31-cannot-cosign.pdf',
    { kind: 'certification', permission: 1 });
  const restricted = await signing31Open(denied.path);
  assert.equal((await signing31Targets(restricted)).fields.length, 0);
  await assert.rejects(signing31Sign(restricted, ec, signing31TestAssets.ec.password, middle.id, 'pdf-31-denied-cosign.pdf'));

  const firstOut = await signing31Sign(moved, rsa, signing31TestAssets.rsa.password, first.id, 'pdf-31-locked-certification.pdf',
    { kind: 'certification', permission: 3 });
  const firstSigned = await signing31Open(firstOut.path);
  const middleOut = await signing31Sign(firstSigned, ec, signing31TestAssets.ec.password, middle.id, 'pdf-31-locked-after-approval.pdf');
  const locked = await signing31Open(middleOut.path);
  assert.deepEqual((await signing31Targets(locked)).fields, []);
  await assert.rejects(signing31Sign(locked, rsa, signing31TestAssets.rsa.password, last.id, 'pdf-31-locked-invalid.pdf'));
  const bytes = readFileSync(middleOut.path);
  const report = await signing31ReadSignatures(bytes);
  assert.deepEqual(report.entries[1].fieldLocks, [{ action: 'Include', fields: ['DispatchWitness'] }]);
  assert.ok(readFileSync(sourceFile).equals(original));
  writeResult('pdf-31-native-locked-after-approval.pdf', bytes);
  for (const cert of await signing31List()) await runtime.dispatch('document.pdfSigningRemove', { certificate: cert.id });
});

const pdf32Read = name => readFileSync(join(signing31Folder, name));
const pdf32Root = pdf32Read('test-30-signature-root.pem').toString('utf8');
const pdf32Inspect = (bytes, roots = [pdf32Root]) => inspectPdfSignatures(parsePdfDocumentModel(bytes), { trustAnchors: roots });

test('PDF-P074 reads trusted, untrusted and unrelated signed-data timestamps and the independent document timestamp', async () => {
  const source = readFileSync(fixture('pdf',32));
  const report = await pdf32Inspect(source);
  const [signature] = report.entries;
  assert.equal(signature.integrity, 'valid');
  assert.equal(signature.timestamp.status, 'trusted');
  assert.equal(signature.timestamp.policy, '1.3.6.1.4.1.55555.32.1');
  assert.match(signature.timestamp.subject, /Echo Ink Synthetic Time Stamp Authority/u);
  assert.notEqual(signature.timestamp.fingerprint, signature.certificate.fingerprint);
  assert.equal((await pdf32Inspect(source,[])).entries[0].timestamp.status,'untrusted');
  const unrelated = await pdf32Inspect(pdf32Read('comparison-32-unrelated-signature-timestamp.pdf'));
  assert.equal(unrelated.entries[0].integrity, 'valid', 'the ordinary PDF signature remains valid');
  assert.deepEqual(unrelated.entries[0].timestamp, {status:'invalid'});
  const document = await pdf32Inspect(pdf32Read('comparison-32-document-timestamp.pdf'));
  const row = document.entries.find(entry=>entry.kind==='timestamp');
  assert.deepEqual([row.integrity,row.revision,row.laterRevisions,row.timestamp.status], ['valid',4,0,'trusted']);
  assert.ok(Date.parse(row.timestamp.date) > Date.parse(signature.timestamp.date));
});

test('PDF-P076 reads native DSS certificates, CRLs, compressed OCSP and signature validation indexes', async () => {
  const original = readFileSync(fixture('pdf',32));
  assert.equal((await pdf32Inspect(original)).validationStore,undefined);
  const bytes = pdf32Read('comparison-32-indexed-dss.pdf');
  assert.deepEqual(bytes.subarray(0,original.length),original);
  const ok = (await pdf32Inspect(bytes)).validationStore;
  assert.deepEqual(ok.counts,{certificates:3,crls:1,ocsp:1});
  assert.equal(ok.malformed,0);
  assert.equal(ok.limited,false);
  assert.equal(ok.global.ocsp[0].ocspStatus,0);
  assert.equal(ok.vri.length,1);
  assert.match(ok.vri[0].key,/^[A-F0-9]{40}$/u);
  assert.equal(ok.vri[0].updated,'D:20261201221700Z');
  assert.match(ok.vri[0].timestamp.sha256,/^[a-f0-9]{64}$/u);
  for (const name of ['certificates','crls','ocsp']) assert.deepEqual(ok.vri[0][name],ok.global[name]);
  const malformed = await pdf32Inspect(pdf32Read('comparison-32-malformed-dss.pdf'));
  assert.equal(malformed.entries[0].integrity,'valid');
  assert.equal(malformed.validationStore.malformed,1);
  assert.deepEqual(malformed.validationStore.counts,ok.counts);
});

test('PDF-E241 requests a verified HTTPS RFC 3161 timestamp before publishing a native signed copy', {
  skip: !process.env.MOKREW_TEST_TIMESTAMP_AUTHORITY,
}, async () => {
  const authority = process.env.MOKREW_TEST_TIMESTAMP_AUTHORITY;
  const path = signing31Input('pdf-31-control-room-signoff.pdf','pdf-32-native-stamp-source.pdf');
  const source = readFileSync(path);
  const opened = await signing31Open(path);
  const [rsa] = await signing31Import('rsa');
  const targets = await signing31Targets(opened);
  const field = targets.fields[0].id;
  try {
    for (const [route, message] of [['wrong-nonce',/不匹配/u],['wrong-mime',/回执/u],['too-large',/回执/u],['redirect',/无法连接/u]]) {
      const failed = `pdf-32-native-${route}.pdf`;
      await assert.rejects(signing31Sign(opened,rsa,'fixture-30-only',field,failed,{timestampAuthority:authority+'/'+route}),message);
      assert.throws(()=>readFileSync(join(work,failed)),{code:'ENOENT'});
    }
    const name = 'pdf-32-native-timestamped.pdf';
    const result = await signing31Sign(opened,rsa,'fixture-30-only',field,name,{
      kind:'certification',permission:2,timestampAuthority:authority+'/timestamp',
    });
    const output = readFileSync(result.path);
    assert.deepEqual(output.subarray(0,source.length),source);
    assert.deepEqual(readFileSync(path),source);
    const [stamp] = (await pdf32Inspect(output)).entries;
    assert.deepEqual([stamp.kind,stamp.integrity,stamp.revision,stamp.timestamp.status], ['certification','valid',2,'trusted']);
    writeResult(name,output);
  } finally { await runtime.dispatch('document.pdfSigningRemove',{certificate:rsa.id}) }
});

test('DOCX-P264/P265/P266/P267/P268/P269/P270/P271 DOCX-E195/E196/E199 reads OMML structures and saves scoped native operand edits', () => {
  const session = open('docx',33);
  const id = number => 'word:para:' + String(33000000 + number);
  const paragraph = (number, reader = session) => reader.ast().word.blocks.find(block => block.id === id(number));
  const equation = (number, reader = session) => paragraph(number, reader).runs.find(run => run.math)?.math;
  const elements = node => node.children.filter(child => child.kind === 'element');
  const node = (root, ...steps) => steps.reduce((current, match) => elements(current).find(child => child.name === match), root);
  const treeText = root => root.kind === 'text' ? root.text : root.children.map(treeText).join('');
  const value = root => root.attributes.find(attr => attr.name === 'val')?.value;
  const math = number => equation(number).ast;

  assert.equal(equation(1).ordinal,0);
  assert.equal(node(math(1),'f','num','rad','radPr','degHide').kind,'element');
  assert.equal(value(node(math(1),'f','num','rad','radPr','degHide')),undefined);
  assert.equal(treeText(node(math(1),'f','num','rad','deg')),'9');
  assert.equal(treeText(node(math(3),'rad','deg')),'3');
  assert.equal(treeText(node(math(3),'rad','e')),'flow');
  assert.deepEqual(elements(node(math(3),'sSubSup')).map(treeText),['v','in','2']);
  assert.deepEqual(elements(node(math(3),'sPre')).map(treeText),['6','14','C']);
  const matrix=elements(node(math(4),'d','e','m')).filter(row => row.name==='mr');
  assert.deepEqual(matrix.map(row=>elements(row).map(treeText)),[['a','2'],['3','d']]);
  assert.deepEqual(elements(node(math(4),'d','dPr')).map(value),['[',']',',',undefined]);
  assert.equal(value(node(math(4),'acc','accPr','chr')),'̂');
  assert.equal(value(node(math(4),'bar','barPr','pos')),'bot');
  const operators=elements(math(5)).filter(term=>term.name==='nary');
  assert.deepEqual(operators.map(operator=>value(node(operator,'naryPr','chr'))),['∫','∑']);
  assert.ok(node(operators[0],'naryPr','supHide'));
  assert.deepEqual(operators.map(operator=>value(node(operator,'naryPr','limLoc'))),['subSup','undOvr']);
  assert.deepEqual(elements(node(math(6),'eqArr')).slice(1).map(treeText),['Q&=R&&+L&=T','Total&=AB+CD&&+Loss&=T']);
  assert.equal(value(node(math(6),'eqArr','eqArrPr','rSp')),'100');
  assert.equal(value(node(session.ast().word.mathSettings,'mathFont')),'Cambria Math');
  assert.deepEqual(['preSp','postSp','interSp','intraSp'].map(name=>value(node(session.ast().word.mathSettings,name))),['160','120','100','60']);
  assert.equal(value(node(elements(math(7)).filter(term=>term.name==='sSup')[1],'sup','r','rPr','sz')),'36');
  assert.deepEqual(elements(math(7)).filter(term=>term.name==='sSup').map(term=>value(node(term,'sup','argPr','argSz'))),['-1','1']);
  assert.equal(equation(8),undefined);

  const witnessBefore = JSON.stringify(equation(2));
  const edit = {kind:'word.editMathSlot',paragraphId:id(1),ordinal:0,path:[0,1,0,0],expected:'coefficient+3',text:'coefficient+5'};
  assert.throws(()=>session.apply({...edit,path:[0,1],expected:'coefficient+3'}),/argument is no longer empty/);
  assert.throws(()=>session.apply({...edit,expected:'stale'}),/content changed/);
  assert.throws(()=>session.apply({...edit,ordinal:2}),/not available/);
  assert.throws(()=>session.apply({...edit,text:'wrong\nline'}),/single line/);
  assert.equal(session.state().revision,0);
  assert.deepEqual(session.apply(edit).changedParts,['word/document.xml']);
  assert.equal(treeText(node(math(1),'f','den')),'coefficient+5');
  assert.equal(JSON.stringify(equation(2)),witnessBefore);
  assert.equal(session.undo(),true);
  assert.equal(treeText(node(math(1),'f','den')),'coefficient+3');
  assert.equal(session.redo(),true);
  assert.equal(treeText(node(math(1),'f','den')),'coefficient+5');

  const prefix=paragraph(8).text;
  assert.equal(prefix,'New recorded ratio  ');
  assert.deepEqual(session.apply({kind:'word.insertMath',paragraphId:id(8),offset:prefix.length,
    expression:{kind:'fraction',numerator:'',denominator:''}}).changedParts,['word/document.xml']);
  assert.ok(equation(8),'an empty equation still projects from source');
  assert.deepEqual(elements(node(math(8),'f')).map(treeText),['','']);
  assert.deepEqual(session.apply({...edit,paragraphId:id(8),path:[0,0,0,0],expected:'',text:'sourceLevel'}).changedParts,['word/document.xml']);
  assert.equal(treeText(node(math(8),'f','num')),'sourceLevel');
  assert.equal(session.state().revision,5,'three commands, one undo and one redo publish five versions');
  assert.equal(session.state().cursor,3);
  const bytes=session.serialize();
  writeResult('docx-33-native-edited.docx',bytes);
  const reopened=createDocxDocumentSession('native-edited.docx',bytes);
  assert.equal(treeText(node(equation(1,reopened).ast,'f','den')),'coefficient+5');
  assert.equal(treeText(node(equation(2,reopened).ast,'f','den')),'coefficient+3');
  assert.deepEqual(elements(node(equation(8,reopened).ast,'f')).map(treeText),['sourceLevel','']);
});

// DOCX-34-LINEAR-MATH-NATIVE-BEGIN
test('DOCX-E197/E198 preserves native equations while switching between linear editing and professional layout', () => {
  const native = open('docx',34);
  const block = (index, session = native) =>
    session.ast().word.blocks.find(item=>item.id==='word:para:'+String(34000000 + index));
  const math = (index, session = native) => block(index,session).runs.find(run=>run.math).math;
  const start = '(v_(in)^2+a)/(√(3&H+1))';
  const changed = '(v_(in)^2+b)/(√(3&H+4))+z^3';
  const edit={kind:'word.writeMathLinear',paragraphId:block(1).id,ordinal:0,expected:start,text:changed};

  assert.equal(math(1).linear,start);
  assert.equal(math(2).linear,start);
  assert.equal(math(3).linear,'[\\matrix(a&2@3&d)]');
  assert.equal(math(4).linear,undefined);
  const baseline=native.serialize();
  const initial=JSON.stringify(math(1).ast);
  const witness=JSON.stringify(math(2).ast);
  const opaque=JSON.stringify(math(4).ast);
  assert.equal(native.apply({...edit,text:' '+start+' '}).changed,false);
  assert.deepEqual(native.serialize(),baseline);
  assert.throws(()=>native.apply({...edit,expected:changed}),/source formula changed/);
  assert.throws(()=>native.apply({...edit,text:'x/('}),/Expected|missing/);
  assert.throws(()=>native.apply({...edit,text:'x+\\unknown(y)'}),/Unsupported UnicodeMath keyword/);
  assert.throws(()=>native.apply({...edit,text:'x'}),/would discard/);
  assert.throws(()=>native.apply({...edit,paragraphId:block(4).id,expected:'X/Y',text:'X/2'}),/cannot be edited/);
  assert.equal(native.state().revision,0);
  assert.deepEqual(native.serialize(),baseline);

  assert.deepEqual(native.apply(edit).changedParts,['word/document.xml']);
  assert.equal(math(1).linear,changed);
  assert.equal(JSON.stringify(math(2).ast),witness);
  assert.equal(JSON.stringify(math(4).ast),opaque);
  assert.equal(native.state().revision,1);
  assert.ok(native.undo());
  assert.equal(JSON.stringify(math(1).ast),initial);
  assert.ok(native.redo());
  assert.equal(math(1).linear,changed);
  const serialized=native.serialize();

  const reopened=createDocxDocumentSession('native-edited.docx',serialized);
  assert.equal(math(1,reopened).linear,changed);
  assert.equal(JSON.stringify(math(4,reopened).ast),opaque);
  const expected = open('docx','__echoink_document_fixtures__/docx/comparison-34-corrected-calibration.docx');
  assert.equal(math(1,reopened).linear,math(1,expected).linear);
  assert.equal(JSON.stringify(math(2,reopened).ast),JSON.stringify(math(2,expected).ast));
  assert.equal(JSON.stringify(math(3,reopened).ast),JSON.stringify(math(3,expected).ast));
  writeResult('docx-34-native-edited.docx',serialized);
  assert.deepEqual(readUnicodeMath('x/y^2')[0].denominator[0].sup,[{kind:'text',value:'2'}]);
  assert.equal(readUnicodeMath('∑_(i=1)^n x^2')[0].body[0].kind,'script');
  assert.equal(readUnicodeMath('√(3&a)')[0].degree[0].value,'3');
  assert.equal(readUnicodeMath('\\matrix(a&2@3&d)')[0].rows[1][0][0].value,'3');
});
// DOCX-34-LINEAR-MATH-NATIVE-END

// PDF-33-LONG-TERM-VALIDATION-NATIVE-BEGIN
test('PDF-E242 reports authentic usable, revoked, stale, missing and forged native validation material at the proven time', async () => {
  const inspect = bytes => inspectPdfSignatures(parsePdfDocumentModel(bytes), {
    trustAnchors: [pdf32Root], evidenceNow: new Date('2026-12-01T23:10:00Z'),
  });
  const expected = [
    ['pdf-33-offline-signature-validation.pdf','applicable','signature','good','good','good'],
    ['comparison-33-marked-revocation-proof.pdf','revoked-at-proof','signature','revoked','good','revoked'],
    ['comparison-33-revoked-after-verified-time.pdf','applicable','signature','good','good','revoked'],
    ['comparison-33-nonmatching-validation-time.pdf','insufficient','signature','unavailable-date','unavailable-date','good'],
    ['comparison-33-no-verified-time.pdf','missing-trusted-time',undefined,undefined,undefined,undefined],
    ['comparison-33-forged-status-proof.pdf','insufficient','signature','unauthenticated','unauthenticated','unauthenticated'],
    ['comparison-33-document-timestamp-archived-proof.pdf','applicable','document','good','good','good'],
    ['comparison-33-authorized-delegated-ocsp.pdf','applicable','document','good','good','good'],
    ['comparison-33-unauthorized-ocsp-signer.pdf','insufficient','document','unauthenticated','unauthenticated','unauthenticated'],
  ];
  for (const [name,state,clock,signer,tsa,current] of expected) {
    const bytes = pdf32Read(name);
    const result = await inspect(bytes);
    const [row] = result.entries;
    assert.equal(row.integrity,'valid',name);
    const proof = row.validationEvidence;
    assert.deepEqual([proof.status,proof.timeSource,proof.signature?.status,proof.timestamp?.status,proof.current?.status],
      [state,clock,signer,tsa,current],name);
    if (clock === 'document') {
      const later = result.entries.find(field=>field.kind==='timestamp');
      assert.equal(later.integrity,'valid');
      assert.equal(proof.time,later.timestamp.date);
      assert.equal(later.validationEvidence.status,state);
    }
    if (clock === 'signature') assert.equal(proof.time,row.timestamp.date);
  }
  const noTrust = await pdf32Inspect(pdf32Read('pdf-33-offline-signature-validation.pdf'),[]);
  assert.equal(noTrust.entries[0].validationEvidence.status,'missing-trusted-time');
});
// PDF-33-LONG-TERM-VALIDATION-NATIVE-END

// PDF-34-PASSWORD-PROTECTION-NATIVE-BEGIN
const protectedPdf34 = {
  master: 'pdf-34-calibration-packet-protection.pdf',
  read: 'synthetic-reader-34', owner: 'synthetic-owner-34',
  nextRead: '河闸运行Ⅸ\u00ad', nextOwner: 'Synthetic-Owner-34-new',
};
const pdf34Context = { workspace: workspace.id };
const pdf34Open = (path, password) => runtime.dispatch('document.open', { ...pdf34Context, path, ...(password === undefined ? {} : { password }) });
const pdf34Access = id => runtime.dispatch('document.preview', { ...pdf34Context, id, view: 'security' }).then(result => result.content.access);

test('PDF-P056/P058/P059/P060/P064/P065 opens independently encrypted Standard documents with the appropriate password and effective permissions', async () => {
  for (const [filename, method, revision] of [
    [protectedPdf34.master, 'AESV3', 6],
    ['comparison-34-aes128-calibration-packet.pdf', 'AESV2', 4],
    ['comparison-34-rc4-calibration-packet.pdf', 'RC4', 3],
  ]) {
    const locked = pdf32Read(filename);
    const model = parsePdfDocumentModel(locked);
    assert.equal(model.security.encrypted, true);
    assert.equal(model.security.filter, 'Standard');
    assert.equal(model.security.revision, revision);
    const openedAs = {};
    for (const [role, credential] of [['user', protectedPdf34.read], ['owner', protectedPdf34.owner]]) {
      const path = join(work, `${role}-${filename}`);
      writeFileSync(path, locked);
      if (role === 'user') {
        await assert.rejects(pdf34Open(path), { code: 'pdf-password-required' });
        await assert.rejects(pdf34Open(path, 'incorrect-credential'), { code: 'pdf-password-required' });
      }
      const item = await pdf34Open(path, credential);
      assert.equal(item.password, undefined);
      const access = await pdf34Access(item.id);
      assert.equal(access.authenticatedAs, role);
      assert.equal(access.method, method);
      assert.equal(access.print, true);
      const page = await runtime.dispatch('document.preview', { ...pdf34Context, id: item.id, view: 'workbench', page: 1 });
      assert.equal(page.content.metadata.encrypted, true);
      assert.equal(page.content.pdfAccess.authenticatedAs, role);
      assert.ok(page.content.pages[0].renderOps.length > 0);
      assert.deepEqual(readFileSync(path), locked);
      openedAs[role] = access;
    }
    assert.deepEqual(openedAs.user.permissions, openedAs.owner.permissions);
    assert.deepEqual([openedAs.user.copy, openedAs.user.modify, openedAs.user.assemble], [false, false, false]);
    assert.deepEqual([openedAs.owner.copy, openedAs.owner.modify, openedAs.owner.assemble], [true, true, true]);
  }
});

test('PDF-P062 PDF-E243 PDF-E244 requires the current owner, rotates passwords and saves a permission-constrained native AES-256 copy', async () => {
  const locked = pdf32Read(protectedPdf34.master);
  const source = join(work, 'pdf-34-update-existing.pdf');
  writeFileSync(source, locked);
  const opened = await pdf34Open(source, protectedPdf34.read);
  assert.equal((await pdf34Access(opened.id)).encryptMetadata, true);
  const target = join(work, 'pdf-34-native-updated.pdf');
  const plan = { ...pdf34Context, id: opened.id, revision: opened.revision, path: target,
    currentPassword: protectedPdf34.read, userPassword: protectedPdf34.nextRead, ownerPassword: protectedPdf34.nextOwner,
    permissions: ['print','form'], encryptMetadata: false };
  await assert.rejects(runtime.dispatch('document.pdfProtect', plan), /owner password/u);
  assert.throws(() => readFileSync(target), /ENOENT/u);
  await assert.rejects(runtime.dispatch('document.pdfProtect', { ...plan, currentPassword: protectedPdf34.owner, ownerPassword: '河闸运行IX' }), /must differ/u);
  const saved = await runtime.dispatch('document.pdfProtect', { ...plan, currentPassword: protectedPdf34.owner });
  assert.equal(saved.path, realpathSync(target));
  const output = readFileSync(target);
  assert.deepEqual(readFileSync(source), locked);
  assert.equal(parsePdfDocumentModel(output).xref.revisions.length, 1);
  assert.equal(parsePdfDocumentModel(output).security.encryptMetadata, false);
  assert.ok(output.includes(Buffer.from('CALIBRATION PACKET XMP PDF34')));
  assert.equal(output.includes(Buffer.from('fixture-id,operator')), false);
  await assert.rejects(pdf34Open(target, protectedPdf34.owner), { code: 'pdf-password-required' });
  const updated = await pdf34Open(target, '河闸运行IX');
  const access = await pdf34Access(updated.id);
  assert.deepEqual([access.print, access.printHigh, access.copy, access.form], [true, false, false, true]);
  await assert.rejects(runtime.dispatch('document.preview', { ...pdf34Context, id: updated.id, view: 'text' }), /不允许复制/u);
  const page = await runtime.dispatch('document.preview', { ...pdf34Context, id: updated.id, page: 1 });
  assert.deepEqual(page.content.pages[0].textItems, []);
  await assert.rejects(runtime.dispatch('document.pdfProtect', { ...plan, currentPassword: protectedPdf34.owner }), /已存在/u);
  const signed = await signing31Open(signing31Input('comparison-30-certified-and-approved.pdf', 'pdf-34-signed-refused.pdf'));
  const signedPath = join(work, 'pdf-34-signed-must-remain.pdf');
  await assert.rejects(runtime.dispatch('document.pdfProtect', { ...plan, id: signed.id, revision: signed.revision, path: signedPath }), /invalidate a digital signature/u);
  assert.throws(() => readFileSync(signedPath), /ENOENT/u);
  writeResult('pdf-34-native-updated.pdf', output);
});

test('PDF-P061 respects separate defaults and explicit named crypt filters for page streams, strings and attachments', async () => {
  const cases = [
    ['comparison-34-r6-mixed-crypt-filters.pdf', ['AESV3 DEFAULT STREAM 34']],
    ['comparison-34-r6-explicit-crypt-filters.pdf', ['AESV3 DEFAULT STREAM 34', 'AESV3 EXPLICIT STDCF 34', 'IDENTITY EXPLICIT STREAM 34']],
  ];
  for (const [filename, labels] of cases) {
    const bytes = pdf32Read(filename);
    const model = parsePdfDocumentModel(bytes);
    assert.deepEqual([model.security.streamFilter, model.security.stringFilter, model.security.embeddedFileFilter], ['StdCF', 'Identity', 'Identity']);
    const item = await pdf34Open(signing31Input(filename), protectedPdf34.owner);
    const preview = (options) => runtime.dispatch('document.preview', { ...pdf34Context, id: item.id, ...options }).then(result => result.content);
    const text = await preview({ view: 'text' });
    assert.equal(text.pages.length, labels.length);
    for (const [index, label] of labels.entries()) {
      assert.ok(JSON.stringify(text.pages[index]).includes(label), `${filename} page ${index + 1}`);
      const { pages } = await preview({ page: index + 1 });
      assert.ok(pages[0].renderOps.length, `${filename} page ${index + 1} draw operations`);
    }
    const { documentInfo, attachments } = await preview({ page: 1 });
    assert.equal(documentInfo.Title, 'PDF34 mixed encryption string stays clear');
    const [attachment] = attachments;
    assert.equal(attachment.filename, 'calibration-identity.csv');
    const resource = await runtime.dispatch('document.resource', { ...pdf34Context, id: item.id, resource: attachment.resourceId });
    assert.equal(Buffer.from(resource.base64, 'base64').toString(), 'record,reading,disposition\nMIXED-34,37.4,checkpoint\n');
  }
});
// PDF-34-PASSWORD-PROTECTION-NATIVE-END

// DOCX-35-PAGE-SURFACES-NATIVE-BEGIN
test('DOCX-E130/E131/E133/E134 edits native sectional page borders, page color and line numbering with page and section restart', () => {
  const name='docx-35-intake-operation-ledger.docx';
  const source=readFileSync(fixture('docx',35));
  const model=createDocxDocumentSession(name,source);
  const original=JSON.stringify(model.ast().word.sections[1]);
  const section='word:section:0';
  const word=()=>model.ast().word;
  const page=()=>word().sections[0].pageLayout;
  const border=()=>page().pageBorders;
  const numbers=()=>page().lineNumbering;
  const surface={kind:'word.setSectionPageBorders',sectionId: section,borders:{display:'firstPage',offsetFrom:'page',zOrder:'front',
    edges:Object.fromEntries(['top','left','bottom','right'].map(edge=>[edge,{style:'dashed',color:'#1f5980',size:1.5,space:15}]))}};
  const pageNumbers={kind:'word.setSectionLineNumbers',sectionId:section,numbering:{start:4,countBy:1,distance:10,restart:'newPage'}};

  assert.equal(word().pageBackground,'FEF9F1');
  assert.equal(border().edges.top.style,'single');
  assert.equal(numbers(),undefined);
  assert.equal(word().sections[1].pageLayout.lineNumbering.start,8);
  assert.equal(word().blocks.find(block=>block.id==='word:para:35000102').paragraphFormat.suppressLineNumbers,true);
  assert.throws(()=>model.apply({...pageNumbers,sectionId:'word:section:2'}),/not found/);
  assert.throws(()=>model.apply({...pageNumbers,numbering:{...pageNumbers.numbering,start:0}}),/first line number/);
  assert.throws(()=>model.apply({...surface,borders:{...surface.borders,edges:{top:{style:'single',size:1,color:'#ffffff',space:45}}}}),/border offset/);
  assert.equal(model.state().revision,0);
  assert.equal(model.apply({kind:'word.setPageBackground',color:'#fef9f1'}).changed,false);
  assert.deepEqual(model.apply({kind:'word.setPageBackground',color:'#eef5fa'}).changedParts,['word/document.xml']);
  assert.equal(word().pageBackground,'EEF5FA');
  assert.deepEqual(model.apply(surface).changedParts,['word/document.xml']);
  assert.deepEqual(Object.keys(border().edges),['top','left','bottom','right']);
  assert.equal(border().edges.top.size,1.5);
  assert.equal(border().edges.left.space,15);
  assert.deepEqual(model.apply(pageNumbers).changedParts,['word/document.xml']);
  assert.deepEqual(numbers(),{start:3,countBy:1,distance:10,restart:'newPage'});
  const record=(file)=>writeResult('docx-35-'+file,model.serialize());
  record('native-per-page.docx');
  assert.deepEqual(model.apply({...pageNumbers,numbering:{...pageNumbers.numbering,restart:'newSection'}}).changedParts,['word/document.xml']);
  assert.deepEqual(numbers(),{start:3,countBy:1,distance:10,restart:'newSection'});
  assert.equal(JSON.stringify(word().sections[1]),original);
  assert.equal(model.undo(),true);
  assert.equal(numbers().restart,'newPage');
  assert.equal(model.redo(),true);
  assert.equal(numbers().restart,'newSection');
  record('native-per-section.docx');
  assert.equal(createDocxDocumentSession(name,model.serialize()).ast().word.sections[0].pageLayout.lineNumbering.restart,'newSection');
  assert.deepEqual(model.apply({...surface,borders:null}).changedParts,['word/document.xml']);
  assert.equal(border(),undefined);
  assert.equal(JSON.stringify(word().sections[1]),original);
  assert.deepEqual(model.apply({...pageNumbers,numbering:null}).changedParts,['word/document.xml']);
  assert.equal(numbers(),undefined);
  assert.deepEqual(model.apply({kind:'word.setPageBackground',color:null}).changedParts,['word/document.xml']);
  assert.ok(!word().pageBackground);
});
// DOCX-35-PAGE-SURFACES-NATIVE-END

// XLSX-NATIVE-PIVOT-CHECKLIST-BEGIN
test('XLSX-P218/P219 reads a genuine Calc pivot cache and the inline or shared values in a saved native cache', () => {
  const expected=open('xlsx','__echoink_document_fixtures__/xlsx/comparison-35-native-range-pivot.xlsx');
  const data=expected.ast().workbook.advancedData;
  const [cache]=data.pivotCacheDefinitions;
  assert.equal(data.pivotTables[0].cacheId,cache.cacheId);
  assert.deepEqual(cache.source,{kind:'worksheet',sheetName:'Harbor readings',reference:'B4:E12',definedName:undefined});
  assert.deepEqual(cache.fields.map(({name})=>name),['Station','Shift','Travel minutes','Priority']);
  assert.deepEqual(cache.fields[0].sharedItems,['Alder','Birch','Cove']);
  assert.deepEqual(cache.records.rows[4].slice(0,3),['Birch','Morning',15]);
  assert.equal(cache.recordCount,8);
  assert.equal(cache.records.count,8);
});
test('XLSX-E209 creates a native pivot definition, cache, typed records and worksheet output from a selected range', async () => {
  const book=open('xlsx',35);
  const [source,target]=[...book.ast().worksheets.values()];
  const read=await reader('xlsx',35,true);
  const where={sourceSheetId:source.id,range:'B4:E12',sheetId:target.id,destination:'B5'};
  const params={...where,rowField:0,columnField:1,valueField:2,name:'HarborShiftPivot',subtotal:'sum'};
  const fields=await read({view:'pivotSource',...where});
  assert.deepEqual(fields.fields.map(item=>[item.label,item.numeric]),[
    ['Station',false],['Shift',false],['Travel minutes',true],['Priority',false],
  ]);
  const projected=await read({view:'pivotPlan',...params});
  assert.equal(projected.destination,'B5:E10');
  assert.deepEqual(projected.rows.at(-1).map(field=>field.value),['Grand Total',59,43,102]);
  assert.equal(projected.rows.find(row=>row.some(cell=>cell.cell==='D8'))[2].value,null);
  const blocked=open('xlsx','__echoink_document_fixtures__/xlsx/blocked-35-native-range-pivot.xlsx');
  assert.deepEqual(blocked.readWorkbookView({view:'pivotPlan',...params}).collisions,['D8']);
  assert.throws(()=>blocked.apply({kind:'sheet.createPivotTable',...params}),/occupied: D8/u);
  assert.equal(blocked.state().revision,0);
  const command={kind:'sheet.createPivotTable',...params};
  assert.throws(()=>book.apply({...command,sheetId:source.id,destination:'B4'}),/overlaps its source/u);
  const sourceBytes=book.readPart(source.partPath);
  const result=book.apply(command);
  assert.ok(result.changedParts.some(part=>part.includes('pivotTables')));
  assert.ok(result.changedParts.some(part=>part.includes('pivotCache')));
  assert.equal(book.ast().workbook.advancedData.pivotTables[0].location.reference,'B5:E10');
  assert.throws(()=>book.apply({...command,destination:'I5'}),/available pivot table name/u);
  assert.ok(book.undo());
  assert.equal(book.ast().workbook.advancedData.pivotTables.length,0);
  assert.ok(book.redo());
  const bytes=book.serialize();
  const reopened=createXlsxDocumentSession('native-pivot.xlsx',bytes);
  const {pivotTables,pivotCacheDefinitions}=reopened.ast().workbook.advancedData;
  assert.equal(pivotTables[0].name,'HarborShiftPivot');
  assert.equal(pivotTables[0].cacheId,pivotCacheDefinitions[0].cacheId);
  assert.deepEqual(pivotTables[0].fields.map(item=>item.axis),['axisRow','axisCol',undefined,undefined]);
  assert.deepEqual(pivotTables[0].dataFields,[{
    name:'Sum of Travel minutes',field:2,subtotal:'sum',showDataAs:'normal',baseField:-1,baseItem:1048832,numberFormatId:0,
  }]);
  assert.deepEqual(pivotCacheDefinitions[0].records.rows[0],['Alder','Morning',12,true]);
  assert.deepEqual(pivotCacheDefinitions[0].records.rows[6],['Cove','Night',14,null]);
  assert.deepEqual(pivotCacheDefinitions[0].records.rows[7],['Birch','Morning',0,false]);
  assert.deepEqual(reopened.readPart(source.partPath),sourceBytes);
  assert.equal(reopened.ast().worksheets.get(target.id).cells.find(cell=>cell.reference==='E10').content.value,102);
  writeResult('xlsx-35-native-pivot.xlsx',bytes);
});
// XLSX-NATIVE-PIVOT-CHECKLIST-END

// PDF-35-PAGE-TREE-NATIVE-BEGIN
const pdf35Master = 'pdf-35-canal-survey-page-tree.pdf';
const pdf35Pages = ['FIELD CALIBRATION', 'CONTROL CHECK', 'FINAL HANDOFF'];
const pdf35AppendedText = 'Canal handoff verified';
const pdf35Invalid = [
  ['comparison-35-pages-inner-count-mismatch.pdf', /Pages Count at object 7 0 .+\(1 declared, 2 found\)/u],
  ['comparison-35-pages-root-count-mismatch.pdf', /Pages Count at object 21 0 .+\(5 declared, 3 found\)/u],
  ['comparison-35-pages-self-parent.pdf', /a cycle in Parent references at object 7 0/u],
  ['comparison-35-pages-parent-cycle.pdf', /a cycle in Parent references at object 7 0/u],
];

test('PDF-P078/P079/P089/P090/P102 follows physical leaves, inherited boxes and resolved resources and preserves ordering of separate Contents streams', async () => {
  const bytes = pdf32Read(pdf35Master);
  const model = parsePdfDocumentModel(bytes);
  const native = model.getPages();
  assert.deepEqual(native.map(page => page.pageRef.objectNumber), [19, 11, 9]);
  for (const [index, [resourceSource, fontRef, box, rotation]] of [
    [7, 4, [12,8,342,238], 90], [11, 5, [12,8,342,238], 0], [21, 3, [0,0,360,240], 0],
  ].entries()) {
    const page = native[index];
    assert.deepEqual(page.mediaBox, [0,0,360,240]);
    assert.deepEqual(page.cropBox, box);
    assert.equal(page.rotation, rotation);
    assert.equal(page.inheritance.attributes.Resources.objectRef.objectNumber, resourceSource);
    assert.equal(page.resources.entries.Font.entries.F1.objectNumber, fontRef);
  }
  assert.deepEqual(native.map(page=>page.contents.length), [2,1,1]);
  const path = signing31Input(pdf35Master);
  const item = await signing31Open(path);
  await inspect(item.id);
  assert.deepEqual(readFileSync(path), bytes);
  await runtime.dispatch('document.mode', { id: item.id, edit: true });
  await runtime.dispatch('document.command', { id: item.id, command: {
    kind: 'pdf.appendText', pageNumber: 1, x: 40, y: 194, fontSize: 12, text: pdf35AppendedText,
  } });
  assert.equal((await runtime.dispatch('document.save', { id: item.id })).dirty, false);
  const saved = readFileSync(path);
  assert.deepEqual(saved.subarray(0, bytes.length), bytes);
  const roundTrip = parsePdfDocumentModel(saved).getPages();
  assert.deepEqual(roundTrip.map(page => page.pageRef.objectNumber), [19, 11, 9]);
  assert.deepEqual(roundTrip.map(page => page.contents.length), [3, 1, 1]);
  assert.deepEqual(roundTrip[0].contents.slice(0, 2), native[0].contents);
  assert.deepEqual(roundTrip[0].resources.entries.Font.entries.F1, native[0].resources.entries.Font.entries.F1);
  assert.deepEqual(roundTrip.slice(1), native.slice(1));
  await runtime.dispatch('document.discard', { id: item.id });
  const reopened = await signing31Open(path);
  assert.notEqual(reopened.id, item.id);
  await inspect(reopened.id, pdf35AppendedText);
  writeResult('pdf-35-native-round-trip.pdf', saved);

  async function inspect(id, appendedText) {
    for (const [index, caption] of pdf35Pages.entries()) {
      const { content } = await runtime.dispatch('document.preview', { id, page: index + 1 });
      assert.equal(content.pageCount, 3);
      assert.equal(content.documentInfo.Title, 'Canal survey 35 - three independent physical pages');
      assert.equal(content.documentInfo.Author, 'Survey desk');
      assert.ok(content.pages[0].textItems.some(run => run.text === caption));
      if (index) continue;
      if (appendedText) assert.ok(content.pages[0].textItems.some(run => run.text === appendedText));
      const { renderOps } = content.pages[0];
      assert.deepEqual(renderOps.filter(item => item.type === 'rectangle').map(({x,y,width,height})=>[x,y,width,height]),
        [[35,86,146,57],[104,86,145,57]]);
      assert.deepEqual(renderOps.filter(item=>['save','restore'].includes(item.type)).map(item=>item.type),
        appendedText ? ['save','restore','save','restore'] : ['save','restore']);
    }
  }
});

test('PDF-P089 appending an image keeps all existing streams referenced through an indirect Contents array', () => {
  const book = open('pdf', 35);
  const before = book.ast().model.getPages()[0].contents;
  const image = createCanvas(2, 2);
  const paint = image.getContext('2d');
  paint.fillStyle = 'red';
  paint.fillRect(0, 0, 2, 2);
  book.apply({ kind: 'pdf.addImage', pageNumber: 1, x: 30, y: 25, width: 8, height: 8,
    mimeType: 'image/png', dataBase64: image.toBuffer('image/png').toString('base64') });
  const page = parsePdfDocumentModel(book.serialize()).getPages()[0];
  assert.equal(page.contents.length, 3);
  assert.deepEqual(page.contents.slice(0, 2), before);
  assert.match(page.contents[2].data.toString('latin1'), / Do/u);
});

test('PDF-P080/P081 detects cyclic Parent links and declared count mismatches at both levels', async () => {
  for (const [name, error] of pdf35Invalid) {
    const bytes = pdf32Read(name);
    assert.throws(() => parsePdfDocumentModel(bytes).getPages(), error, name);
    const path = signing31Input(name);
    const openAndPreview = async () => {
      const item = await signing31Open(path);
      return runtime.dispatch('document.preview', { id: item.id, page: 1 });
    };
    await assert.rejects(openAndPreview(), error, name);
    assert.deepEqual(readFileSync(path),bytes);
  }
});
// PDF-35-PAGE-TREE-NATIVE-END
