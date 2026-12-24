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
import { createHash } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { documentSamples, installed } from '../document-check.mjs';

const { sample, output } = documentSamples('docx', 'save-integrity');
const { createDocxDocumentSession:open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const trace = channel('mokrew.docx.engine');
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const read = (doc, id) => doc.read({scope:'paragraph', id}).word.text;
const insert = paragraphId => ({kind:'word.editTextSelection', paragraphId, startOffset:1, endOffset:1, text:'测'});
const expected = text => text.slice(0, 1) + '测' + text.slice(1);
function stages(run) {
  const calls = [];
  const record = event => calls.push(event.stage);
  trace.subscribe(record);
  try { run() } finally { trace.unsubscribe(record) }
  return calls;
}

function* paragraphs(blocks) {
  for (const p of blocks) {
    if (p.type === 'paragraph' && p.text.length > 4 && p.outlineLevel === undefined &&
        p.runs.every(r => !r.image && !r.noteReference && !r.fieldId && !r.href && !r.revision)) yield p;
    for (const row of p.rows ?? []) for (const cell of row.cells) yield* paragraphs(cell.blocks);
  }
}
for (const file of ['docx-08-long-document-breaks.docx', 'docx-03-repeated-table-headers.docx',
  'docx-23-valve-marker-pictures.docx', 'docx-32-river-gate-asset-register.docx']) {
  test('repeated edits across the document preserve untouched blocks and cold text in ' + file, () => {
    const input = sample(file);
    const doc = open(file, input);
    let cold;
    try {
      const choices = [...paragraphs(doc.ast().word.blocks)];
      const targets = [choices[0], choices[Math.floor(choices.length / 2)], choices.at(-1)];
      const texts = new Map(targets.map(p => [p.id, p.text]));
      assert.equal(sha(doc.serialize()), sha(input));
      for (let revision = 0; revision < 63; revision++) {
        const {id} = targets[revision % 3];
        assert.equal(read(doc, id), texts.get(id));
        const prior = doc.ast().word.blocks;
        const calls = stages(() => doc.apply(insert(id), {expectedRevision:revision}));
        assert.deepEqual(calls.filter(stage => ['parse-input','read-xml','encode-xml','compile-parts','compile-archive'].includes(stage)), []);
        if (calls.includes('project-paragraph')) {
          const next = doc.ast().word.blocks;
          assert.equal(next.length, prior.length);
          assert.equal(next.filter((p, index) => p !== prior[index]).length, 1);
        }
        texts.set(id, expected(texts.get(id)));
      }
      for (const [id, text] of texts) assert.equal(read(doc, id), text);
      const saved = doc.save();
      assert.equal(doc.state().dirty, false);
      assert.equal(sha(saved), sha(doc.serialize()));
      cold = open(file, saved);
      for (const [id, text] of texts) assert.equal(read(cold, id), text);
      for (const part of doc.ast().resourcePaths.filter(path => path.includes('/media/')))
        assert.equal(sha(cold.readPart(part)), sha(doc.readPart(part)));
      writeFileSync(join(output, file), saved);
      sample(file);
    } finally { cold?.close(); doc.close() }
  });
}

const drawings = 'docx-24-gantry-clearance-anchors.docx';
const paragraph = doc => doc.ast().word.blocks.find(b => b.type === 'paragraph' && b.text.length > 2 && b.runs.every(r => !r.image));
for (const action of ['unchanged', 'text', 'picture']) {
  test('cold save preserves unedited media after ' + action, () => {
    const input = sample(drawings);
    const original = unzipSync(input);
    const image = sample('docx-72-berth-route.png');
    const doc = open(drawings, input);
    let cold, saved;
    try {
      const p = paragraph(doc);
      if (action === 'text') doc.apply(insert(p.id));
      if (action === 'picture') {
        const edit = stages(() => doc.apply({kind:'word.replaceImage', drawingId:'1',
          fileName:'replacement.png', mimeType:'image/png', base64:image.toString('base64')}));
        assert.ok(!edit.includes('inflate-media'));
      }
      const calls = stages(() => { saved = doc.save() });
      assert.equal(doc.state().dirty, false);
      assert.equal(sha(saved) === sha(input), action === 'unchanged');
      const reused = calls.filter(stage => stage === 'reuse-media').length;
      if (action === 'text') assert.equal(reused, 5);
      if (action === 'picture') assert.equal(reused, 4);
      assert.ok(!stages(() => assert.equal(sha(doc.serialize()), sha(saved))).includes('inflate-media'));
      cold = open(drawings, saved);
      assert.equal(read(cold, p.id), action === 'text' ? expected(p.text) : p.text);
      const pictures = cold.read({scope:'drawings', limit:100}).word.items.filter(i => i.resourceId);
      assert.deepEqual(pictures.map(p => p.id).sort(), ['1','2','3','4','5']);
      for (const {id, resourceId} of pictures) {
        const bytes = action === 'picture' && id === '1' ? image : original['word/media/image' + id + '.png'];
        assert.equal(sha(cold.readPart(resourceId)), sha(bytes));
      }
      writeFileSync(join(output, action + '.docx'), saved);
    } finally { cold?.close(); doc.close() }
  });
}

test('reuse checks actual contents and leaves unrelated equal-length pictures deferred', () => {
  const source = sample(drawings);
  const original = unzipSync(source);
  const ids = [2, 3, 4, 5].map(i => 'word/media/image' + i + '.png');
  assert.equal(new Set(ids.map(name => original[name].byteLength)).size, 1);
  assert.equal(new Set(ids.map(name => sha(original[name]))).size, 4);
  const target = ids.at(-1);
  const doc = open(drawings, source);
  let cold;
  try {
    const before = doc.ast();
    const edit = stages(() => doc.apply({kind:'word.replaceImage', drawingId:'1',
      fileName:'copy.png', mimeType:'image/png', base64:Buffer.from(original[target]).toString('base64')}));
    assert.equal(edit.filter(stage => stage === 'inflate-media').length, 1);
    const after = doc.ast();
    assert.ok(doc.undo());
    assert.strictEqual(doc.ast(), before);
    assert.ok(doc.redo());
    assert.strictEqual(doc.ast(), after);
    const saved = doc.save();
    const parts = unzipSync(saved);
    assert.deepEqual(Object.keys(parts).filter(p => p.startsWith('word/media/')).sort(), ids);
    for (const name of ids) assert.equal(sha(parts[name]), sha(original[name]));
    cold = open(drawings, saved);
    const pictures = cold.read({scope:'drawings', limit:100}).word.items;
    assert.deepEqual(pictures.filter(item => item.resourceId === target).map(item => item.id).sort(), ['1','5']);
    writeFileSync(join(output, 'shared.docx'), saved);
  } finally { cold?.close(); doc.close() }
});

for (const action of ['text', 'picture']) test('damaged deferred media rejects two saves after ' + action + ' and preserves the snapshot', () => {
  const part = 'word/media/image5.png';
  const broken = Buffer.from(sample(drawings));
  const local = broken.indexOf(part) - 30;
  assert.equal(broken.readUInt32LE(local), 0x04034b50);
  assert.equal(broken.readUInt16LE(local + 8), 8);
  const data = local + 30 + broken.readUInt16LE(local + 26) + broken.readUInt16LE(local + 28);
  assert.ok(broken.readUInt32LE(local + 18) > 10);
  broken[data + 10] ^= 0x80;
  const doc = open(drawings, broken);
  try {
    const original = doc.ast();
    if (action === 'text') doc.apply(insert(paragraph(doc).id));
    else doc.apply({kind:'word.replaceImage', drawingId:'1', fileName:'replacement.png',
      mimeType:'image/png', base64:sample('docx-72-berth-route.png').toString('base64')});
    const current = doc.ast(), state = doc.state();
    assert.equal(state.dirty, true);
    for (let attempt = 0; attempt < 2; attempt++) {
      assert.throws(() => doc.save(), {code:'docx-invalid-resource', part});
      assert.deepEqual(doc.state(), state);
      assert.strictEqual(doc.ast(), current);
      assert.throws(() => doc.outputReceipt(broken), /原件与当前修订不符/u);
    }
    assert.ok(doc.undo());
    assert.strictEqual(doc.ast(), original);
    sample(drawings);
  } finally { doc.close() }
});
