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
import { installed, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'corpus');
import assert from 'node:assert/strict';
import { channel } from 'node:diagnostics_channel';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { performance } from 'node:perf_hooks';
const { createDocxDocumentSession: open, inspectDocxContainer } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readDocxAgentView: query } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');

const input = checkFiles.fixtures;
const output = checkFiles.output;
const events = channel('mokrew.docx.engine');
const results = [], failures = [];
for (const name of readdirSync(input).filter(name => /\.(?:docx|docm|dotx|dotm)$/iu.test(name) && !name.startsWith('~$')).sort()) {
  if (process.env.MOKREW_DOCX_TRACE_FIXTURES) console.log('opening', name);
  const bytes = readFileSync(join(input,name));
  const row = { name, bytes:bytes.length };
  results.push(row);
  const stages = {};
  const observe = ({stage}) => { stages[stage] = (stages[stage] || 0) + 1 };
  let session;
  try {
    const { kind } = inspectDocxContainer(bytes);
    if (kind !== 'ooxml') {
      assert.ok(['encrypted','legacy-word'].includes(kind));
      row.result = kind;
      continue;
    }
    const start = performance.now();
    if (name === 'docx-103-truncated-package-directory.docx') {
      assert.throws(() => open(name, bytes), /ZIP central directory/);
      row.result = 'invalid-directory-rejected';
      continue;
    }
    if (name === 'docx-41-invalid-document-crc.docx') {
      assert.throws(() => open(name, bytes), /ZIP checksum/);
      row.result = 'invalid-crc-rejected';
      continue;
    }
    session = open(name, bytes);
    const ast = session.ast();
    row.openMs = performance.now()-start;
    row.sourceHash = session.state().sourceHash;
    row.blocks = ast.word.blocks.length;
    row.parts = ast.source.parts.length;
    row.resources = ast.resourcePaths.length;
    row.family = ast.word.documentFamily;
    events.subscribe(observe);
    const t = performance.now();
    const read = scope => {
      if (process.env.MOKREW_DOCX_TRACE_FIXTURES) console.log('reading', scope);
      return query(ast, {scope,limit:2},session.state().id).word;
    };
    assert.equal(read('overview').blockCount, row.blocks);
    assert.equal(read('body').total, row.blocks);
    row.stories = read('stories').total;
    assert.ok(row.stories >= 1);
    const summary = read('digest');
    row.paragraphs = summary.paragraphCount;
    row.semantic = summary.semantic;
    for (const scope of ['outline','resources','bookmarks','fields','comments','controls','fonts','revisions','drawings','equations',
      'charts','diagrams','styles','package']) assert.ok(read(scope));
    row.queryMs = performance.now()-t;
    assert.strictEqual(session.ast(), ast);
    assert.equal(session.state().revision,0);
    assert.ok(!session.state().dirty);
    const outputBytes = session.serialize();
    assert.ok(bytes.equals(outputBytes),'Unexpected byte differences on pass-through');
    for (const stage of ['parse-input','read-xml','compile-parts','compile-archive','encode-xml','publish']) assert.ok(!stages[stage],stage);
    row.queries = stages['read-query'];
    row.result = 'unchanged';
  } catch(error) {
    row.result = 'failed';
    row.error = error.message.slice(0,240);
    failures.push([name, row.error]);
  } finally {
    events.unsubscribe(observe);
    session?.close();
  }
}
const counts = {};
for (const row of results) counts[row.result] = (counts[row.result] ?? 0) + 1;
if (output) {
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'docx-corpus.json'),JSON.stringify({counts,results},null,2));
}
console.log('DOCX fixture corpus', results.length, counts);
if (failures.length) console.error(failures);
assert.ok(results.length && !failures.length, 'Every DOCX fixture must have a known outcome');
