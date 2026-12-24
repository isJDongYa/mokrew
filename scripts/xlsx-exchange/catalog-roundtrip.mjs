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
// Replay an independently archived set. The caller supplies its inventory and files.
import assert from 'node:assert/strict';
import {readdirSync, readFileSync, writeFileSync, mkdirSync} from 'node:fs';
import {join, basename} from 'node:path';
import {unzipSync} from 'fflate';
import {open, read, sha} from '../xlsx-function-roundtrip.mjs';
import {buildId} from '../document-check.mjs';

const marker='Z42';

function facts(book) {
  const ast = book.ast();
  const sheets = [...ast.worksheets.values()].map((s, i) => {
    assert.ok(!s.opaqueSource, s.partPath + ' is opaque');
    assert.ok(read(book, s.cells[0]?.reference ?? 'A1', s.id));
    const cells = s.cells.filter(c => i !== 0 || c.reference !== marker)
      .map(c => [c.reference, c.storageType, c.styleIndex, c.content, c.formula, c.cellMetadataIndex, c.valueMetadataIndex]);
    return [s.name, s.partPath, cells];
  });
  return { sheets, strings: ast.sharedStrings };
}
function summary(book, facts) {
  return facts.sheets.map(([name, part, cells]) => {
    const id = book.ast().workbook.sheets.find(s => s.partPath === part).id;
    const codes = book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics',sheetId:id,limit:100}}).xlsx.items
      .filter(i => ['XLSX_SELECTION_ABSOLUTE', 'XLSX_DATA_TABLE_IGNORED_DTR'].includes(i.code))
      .map(i => [i.code, i.partPath, i.cell ?? i.raw]);
    return { name, part, cells: cells.length, formulas: cells.filter(c => c[4]).length, codes };
  });
}
function check(id, entry, file, output, result) {
  const original = readFileSync(file);
  assert.equal(sha(original),entry.sha256);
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
      const target = join(output,id+'-'+(expectedValue === null ? 'unchanged' : 'edited')+'-'+mode+'.xlsx');
      writeFileSync(target,bytes,{flag:'wx'});
      const saved=readFileSync(target);
      assert.equal(sha(saved),sha(bytes));
      const after = open(entry.file, saved, opts);
      try {
        assert.equal(read(after, marker, sheet).value, expectedValue);
        const reopened = facts(after);
        if (sha(JSON.stringify(reopened)) !== expectedDigest) assert.deepEqual(reopened, before);
      } finally { after.close(); }
    };
    assert.equal(read(book, marker, sheet).value, null);
    checkOutput('full', null);
    result.full = true;
    const value = 'MW04_' + id;
    book.apply({ kind: 'sheet.setCell', sheet, cell: marker, value });
    assert.equal(read(book, marker, sheet).value, value);
    book.undo();
    assert.equal(read(book, marker, sheet).value, null);
    book.redo();
    assert.equal(read(book, marker, sheet).value, value);
    result.history = true;
    checkOutput('incremental', value);
    result.incremental = true;
    checkOutput('full', value);
    result.editedFull = true;
  } finally {
    book.close();
    assert.equal(sha(readFileSync(file)),entry.sha256);
  }
}

export function inspectCatalog(input, expected, output) {
  const entries = Object.entries(expected);
  assert.ok(entries.length, 'Empty workbook inventory');
  const hashes = new Set();
  for (const [id, entry] of entries) {
    assert.match(id,/^[A-Za-z][A-Za-z0-9_-]*$/u);
    assert.equal(entry.file,basename(entry.file));
    assert.match(entry.sha256,/^[0-9a-f]{64}$/u);
    hashes.add(entry.sha256);
  }
  // A renamed original is usable. Two catalog entries can share bytes and have
  // different document names, so each still gets its own formula environment.
  const files = new Map();
  for (const path of readdirSync(input,{recursive:true,withFileTypes:true})) {
    if (!path.isFile() || !/\.xlsx$/iu.test(path.name)) continue;
    const file = join(path.parentPath,path.name);
    const digest = sha(readFileSync(file));
    if (hashes.has(digest)) files.set(digest,file);
  }
  const missing = entries.filter(([,e])=>!files.has(e.sha256)).map(([id])=>id);
  assert.deepEqual(missing,[], 'Missing original workbooks: '+missing.join(', '));
  mkdirSync(output,{recursive:true});
  const report = {};
  for (const [id, entry] of entries) {
    const row = report[id] = {sha256:entry.sha256, name:entry.file};
    try { check(id,entry,files.get(entry.sha256),output,row); }
    catch (error) { row.error = error.message.slice(0,320); }
  }
  writeFileSync(join(output,'workbooks.json'),JSON.stringify({build:buildId(),report},null,2)+'\n',{flag:'wx'});
  const failures = Object.entries(report).filter(([,r])=>r.error);
  assert.deepEqual(failures,[], 'Workbook failures: '+failures.map(([k,r])=>k+' '+r.error).join(', '));
  return report;
}

if (import.meta.main) {
  const [input,inventory,output] = process.argv.slice(2);
  const {W}=JSON.parse(readFileSync(inventory,'utf8'));
  assert.deepEqual(Object.keys(W).sort(),Array.from({length:157},(_,i)=>'W'+String(i+1).padStart(3,'0')));
  const result=inspectCatalog(input,W,output);
  console.log(Object.keys(result).length,'workbooks,',Object.values(result).flatMap(r=>r.sheets).length,'sheets');
}
