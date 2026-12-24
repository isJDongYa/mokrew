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
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import { changedParts, sha256 } from '../../pptx-external-agent-roundtrip.mjs';
import { decks, session } from './deck.mjs';
import { archiveModes, writeCopy } from './native-edits.mjs';

const { createPptxDocumentSession: open } = await session();
export const slide = (doc, page = 1) => doc.ast().presentation.slides[page - 1];
export const select = (doc, scope, target) =>
  doc.preview({view:'pptx-agent-ast',selector:{scope,page:1,detail:true,...target}}).pptx;
export const shape = (doc, shapeId, page = 1) => select(doc,'shape',{shapeId,page}).shape;
export const cmd = (kind, shapeId, fields) => ({kind:'presentation.'+kind,slideId:'256',shapeId,...fields});

// Verify the live projections at both ends of history, including the first
// application of a command that allocates fresh drawing or relationship IDs.
export function apply(doc, command, before, after) {
  const initial = doc.ast();
  before();
  assert.ok(doc.preflight(command).changed);
  assert.equal(doc.ast(), initial);
  assert.ok(doc.apply(command).changed);
  const updated = doc.ast();
  after();
  assert.ok(doc.undo());
  assert.equal(doc.ast(), initial);
  before();
  assert.ok(doc.redo());
  assert.equal(doc.ast(), updated);
  after();
}

export function drawingCopies(suite) {
  const { read, output, build } = decks(suite);
  const evidence = {build, files:[]};
  function exercise({file, name, code, input, amend, prepare, verify, check, onlySlide = false}) {
    const original = read(file);
    if (amend) {
      const parts = unzipSync(original);
      amend(parts);
      input = zipSync(parts,{mtime:new Date(2001,0,1)});
    }
    const source = input ?? original;
    if (input) writeFileSync(join(output, name+'-input.pptx'), source);
    const archive = unzipSync(source);
    const doc = open(name+'.pptx', source);
    try {
      const data = prepare(doc,archive);
      verify(doc,data);
      const record = {file,name,code,derived:!!input,source:sha256(source),data,outputs:[]};
      for (const archiveMode of archiveModes) {
        const filename = name+'-'+archiveMode+'.pptx';
        const onlyPart = onlySlide ? slide(doc).partPath : undefined;
        const saved = writeCopy(doc,join(output,filename),archiveMode,onlyPart);
        const changes = changedParts(source,saved);
        if (onlyPart) assert.deepEqual(changes,[onlyPart]);
        const cold = open(filename,saved);
        try {
          verify(cold,data);
          check(unzipSync(saved),archive,data,cold);
        } finally { cold.close(); }
        record.outputs.push({file:filename,archiveMode,sha256:sha256(saved),changedParts:changes});
      }
      assert.deepEqual(read(file),original);
      evidence.files.push(record);
      console.log(code,name);
    } finally { doc.close(); }
  }
  function finish() {
    writeFileSync(join(output,suite+'.json'),JSON.stringify(evidence,null,2)+'\n');
    console.log(evidence.files.length, 'drawing cases with full and incremental reopen');
  }
  return { bytes:read, output, evidence, exercise, finish };
}
