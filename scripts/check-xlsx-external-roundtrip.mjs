import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve, basename } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

// Usage: node scripts/check-xlsx-external-roundtrip.mjs <original External fixture folder>
//   <design2/xlsx_list/assets/04/文件观测.json> <output.json>
// Match original bytes, not folder order. No file is sent to External or modified.
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createXlsxDocumentSession: open } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
const [input, inventory, output] = process.argv.slice(2);
const expected = JSON.parse(readFileSync(inventory, 'utf8')).W;
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const files = new Map();
const names = new Set(Object.values(expected).map(record => record.file));
for (const path of readdirSync(input, { recursive: true })) {
  if (!names.has(basename(path))) continue;
  const fullPath = join(input, path);
  files.set(sha(readFileSync(fullPath)), fullPath);
}
const report = {};
const query = (s, selector) => s.readWorkbookView({ view: 'xlsx-agent-ast', selector }).xlsx;
const cell = (s, sheetId, ref) => query(s, { scope: 'cell', sheetId, cell: ref }).cell;
const marker = 'Z42';
function facts(book) {
  const ast = book.ast();
  const sheets = [...ast.worksheets.values()].map((s, i) => {
    assert.ok(!s.opaqueSource, s.partPath + ' is opaque');
    assert.ok(cell(book, s.id, s.cells[0]?.reference ?? 'A1'));
    const cells = s.cells.filter(c => i !== 0 || c.reference !== marker)
      .map(c => [c.reference, c.storageType, c.styleIndex, c.content, c.formula, c.cellMetadataIndex, c.valueMetadataIndex]);
    return [s.name, s.partPath, cells];
  });
  return { sheets, strings: ast.sharedStrings };
}
function summary(book, facts) {
  return facts.sheets.map(([name, part, cells]) => {
    const id = book.ast().workbook.sheets.find(s => s.partPath === part).id;
    const codes = query(book, { scope: 'diagnostics', sheetId: id, limit: 100 }).items
      .filter(i => ['XLSX_SELECTION_ABSOLUTE', 'XLSX_DATA_TABLE_IGNORED_DTR'].includes(i.code))
      .map(i => [i.code, i.partPath, i.cell ?? i.raw]);
    return { name, part, cells: cells.length, formulas: cells.filter(c => c[4]).length, codes };
  });
}
function check(id, entry, result) {
  const file = files.get(entry.sha256);
  assert.ok(file, 'Expected External input missing: ' + id);
  const original = readFileSync(file);
  const opts = { preview: false, formulaEnvironment: { locale: 'zh-CN', documentPath: entry.file } };
  const book = open(entry.file, original, opts);
  try {
    assert.equal(sha(book.serialize()), entry.sha256);
    result.noChange = true;
    const sheet = book.ast().workbook.sheets[0].id;
    const before = facts(book);
    result.sheets = summary(book, before);
    const expectedDigest = sha(JSON.stringify(before));
    result.cellsAndStrings = expectedDigest;
    const checkOutput = (mode, expectedValue) => {
      const { bytes, report } = book.compile({ mode });
      if (mode === 'incremental') {
        assert.deepEqual(report.unplanned, []);
        const inputParts = unzipSync(original);
        const outputParts = unzipSync(bytes);
        for (const name in inputParts) {
          if (name.endsWith('/')) continue;
          if (!name.startsWith('xl/media/') && !(name === '[Content_Types].xml' &&
            ['W002', 'W003', 'W004', 'W010'].includes(id))) continue;
          assert.equal(sha(outputParts[name]), sha(inputParts[name]), name);
        }
      }
      const after = open(entry.file, bytes, opts);
      try {
        assert.equal(cell(after, sheet, marker).value, expectedValue);
        const reopened = facts(after);
        if (sha(JSON.stringify(reopened)) !== expectedDigest) assert.deepEqual(reopened, before);
      } finally { after.close(); }
    };
    assert.equal(cell(book, sheet, marker).value, null);
    checkOutput('full', null);
    result.full = true;
    const value = 'MW04_' + id;
    book.apply({ kind: 'sheet.setCell', sheet, cell: marker, value });
    assert.equal(cell(book, sheet, marker).value, value);
    book.undo();
    assert.equal(cell(book, sheet, marker).value, null);
    book.redo();
    assert.equal(cell(book, sheet, marker).value, value);
    result.history = true;
    checkOutput('incremental', value);
    result.incremental = true;
    checkOutput('full', value);
    result.editedFull = true;
  } finally { book.close(); }
}
for (const [id, entry] of Object.entries(expected)) {
  const row = report[id] = { sha256: entry.sha256 };
  try { check(id, entry, row); }
  catch (e) { row.error = e.message.slice(0, 320); console.error(id, row.error); }
}
writeFileSync(output, JSON.stringify(report, null, 2) + '\n');
const rows = Object.values(report);
const failed = rows.filter(r => r.error);
console.log(rows.length, 'workbooks,', rows.flatMap(r => r.sheets ?? []).length, 'sheets,', failed.length, 'failures');
assert.equal(rows.length, 157);
assert.equal(failed.length, 0);
