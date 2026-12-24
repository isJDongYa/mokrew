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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-paper-fields');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const { createPptxDocumentSession } = await import(pathToFileURL(join(runtime, 'session.js')).href);
const { parsePptxDocument } = await import(pathToFileURL(join(runtime, 'parser/document.js')).href);
const { applyPptxTransaction } = await import(pathToFileURL(join(runtime, 'editor/transaction.js')).href);
const { compilePptxArchive } = await import(pathToFileURL(join(runtime, 'compiler/package.js')).href);
const fixture = join(fixtures, 'pptx-57-handout-paper-slide-fields-and-notes.pptx');
const raw = readFileSync(fixture);
const text = (archive, name) => Buffer.from(archive[name]).toString('utf8');
const footer = 'Field office A & B';
const notes = ['Intake notes revised for the afternoon shift.', 'Log the final sample count.'];
const numbered = slide => slide.elements.find(value => value.placeholder?.type === 'sldNum');
const footed = slide => slide.elements.find(value => value.placeholder?.type === 'ftr');

test('PPTX-E342/E343 creates, updates and removes slide fields in the current AST before compilation', async () => {
  const { ast, entries } = parsePptxDocument(raw);
  const original = [...entries].map(([part, bytes]) => [part, Buffer.from(bytes)]);
  const [first, second] = ast.presentation.slides;
  const command = { kind: 'presentation.setSlideFooter', slideId: second.id };
  const snapshot = { ast, sourceEntries: entries, revision: 0 };
  const staged = applyPptxTransaction(snapshot, { ...command, showNumber: true, footer });
  assert.equal(staged.result.structuralChanges.filter(change => change.kind === 'insert').length, 2);
  assert.equal(staged.sourceEntries, entries);
  assert.equal(staged.ast.source, ast.source);
  assert.equal(staged.ast.presentation.slides[0], first);
  const sheet = staged.ast.presentation.slides[1];
  const number = numbered(sheet);
  const initialFooter = footed(sheet);
  assert.equal(number.textBody.paragraphs[0].runs[0].fieldType, 'slidenum');
  assert.equal(number.text, '8');
  assert.equal(initialFooter.text, footer);
  const updated = applyPptxTransaction({ ...snapshot, ast: staged.ast }, { ...command, footer: 'Second site review' });
  const current = updated.ast.presentation.slides[1];
  assert.equal(footed(current).id, initialFooter.id);
  assert.equal(footed(current).text, 'Second site review');
  assert.equal(numbered(current), number);
  for (const [part, bytes] of original) assert.deepEqual(Buffer.from(entries.get(part)), bytes);
  const compiled = compilePptxArchive(updated.ast, entries);
  assert.deepEqual(compiled.changedParts, [second.partPath]);
  assert.deepEqual(compilePptxArchive(updated.ast, entries).bytes, compiled.bytes);
  const cold = createPptxDocumentSession(fixture, compiled.bytes);
  try {
    const prior = cold.ast();
    assert.equal(footed(prior.presentation.slides[1]).text, 'Second site review');
    assert.equal(numbered(prior.presentation.slides[1]).textBody.paragraphs[0].runs[0].fieldId, number.textBody.paragraphs[0].runs[0].fieldId);
    assert.equal((await cold.validateSchema({})).invalidParts, 0);
    assert.throws(() => cold.apply({ ...command, showNumber: false, footer: '' }), /printable/u);
    assert.equal(cold.ast(), prior);
    assert.equal(cold.apply({ ...command, showNumber: false, footer: null }).changed, true);
    assert.equal(cold.ast().source, prior.source);
    const withoutFields = createPptxDocumentSession(fixture, cold.serialize());
    try {
      assert.equal(footed(withoutFields.ast().presentation.slides[1]), undefined);
      assert.equal(numbered(withoutFields.ast().presentation.slides[1]), undefined);
      assert.equal((await withoutFields.validateSchema({})).invalidParts, 0);
    } finally { withoutFields.close(); }
  } finally { cold.close(); }
});

test('PPTX-E075/E076/E341 keeps ordered notes and handout edits in the native AST until compilation', async () => {
  const { ast, entries } = parsePptxDocument(raw);
  const initial = ast.presentation;
  const notesMaster = initial.notesMasters[0];
  const handout = initial.handoutMasters[0];
  const role = (part, kind) => part.elements.find(shape => shape.placeholder?.type === kind);
  const header = role(notesMaster, 'hdr');
  const handoutHeader = role(handout, 'hdr');
  const source = unzipSync(raw);
  const allowed = new Set([initial.partPath, notesMaster.partPath, handout.partPath,
    ...initial.slides.map(slide => slide.notes.partPath)]);
  const resized = { width: 9_144_000, height: 6_858_000 };
  const bounds = { ...header.bounds, x: header.bounds.x + 381_000 };
  const move = { kind: 'presentation.setAuxiliaryMasterPlaceholder', masterPartPath: notesMaster.partPath, shapeId: header.id, bounds };
  const resize = { kind: 'presentation.setHandoutPaper', masterPartPath: handout.partPath, ...resized };
  const box = (rect, factorX, factorY) => ({
    x: Math.round(rect.x * factorX), y: Math.round(rect.y * factorY),
    width: Math.round(rect.width * factorX), height: Math.round(rect.height * factorY),
  });
  const originalBodies = initial.slides.map(slide => slide.notes.text);
  const snapshot = { ast, sourceEntries: entries, revision: 0 };
  const moveOnly = applyPptxTransaction(snapshot, move);
  assert.strictEqual(moveOnly.sourceEntries, entries);
  assert.strictEqual(moveOnly.ast.source, ast.source);
  assert.deepEqual(moveOnly.result.changedParts, [notesMaster.partPath]);
  assert.deepEqual(moveOnly.ast.presentation.notesSize, initial.notesSize);
  const localSlide = initial.slides[1];
  const authored = role({ elements: localSlide.notes.directElements }, 'body');
  assert.ok(authored);
  for (const [index, commands] of [[move, resize], [resize, move]].entries()) {
    const noteBounds = index === 0 ? box(bounds, 4 / 3, 3 / 4) : bounds;
    const handoutBounds = box(handoutHeader.bounds, 4 / 3, 3 / 4);
    const batch = { kind: 'document.batch', commands };
    const result = applyPptxTransaction(snapshot, batch);
    assert.strictEqual(result.sourceEntries, entries);
    assert.strictEqual(result.ast.source, ast.source);
    assert.deepEqual(result.ast.auxiliaryPaperEdits.map(edit => edit.kind),
      index === 0 ? ['placeholder', 'resize'] : ['resize', 'placeholder']);
    assert.deepEqual(role(result.ast.presentation.notesMasters[0], 'hdr').bounds, noteBounds);
    assert.deepEqual(role(result.ast.presentation.handoutMasters[0], 'hdr').bounds, handoutBounds);
    for (const [slideIndex, slide] of initial.slides.entries()) {
      const updated = result.ast.presentation.slides[slideIndex];
      const byId = new Map(updated.notes.directElements.map(shape => [shape.id, shape]));
      for (const shape of slide.notes.directElements) {
        const current = byId.get(shape.id);
        assert.deepEqual(current.bounds, shape.transformExplicit ? box(shape.bounds, 4 / 3, 3 / 4) : shape.bounds);
      }
    }
    const current = createPptxDocumentSession(fixture, raw);
    try {
      const before = current.ast();
      assert.throws(() => current.apply({ kind: 'document.batch', commands: [...commands, { ...resize, width: 0 }] }),
        /paper dimensions/u);
      assert.strictEqual(current.ast(), before);
      current.apply(batch);
      const ready = current.ast();
      assert.deepEqual(ready.presentation.notesSize, resized);
      const live = current.preview().presentation;
      assert.deepEqual(live.notesSize, resized);
      assert.deepEqual(role(live.notesMasters[0], 'hdr').bounds, noteBounds);
      assert.deepEqual(role(live.handoutMasters[0], 'hdr').bounds, handoutBounds);
      const read = selector => current.preview({ view: 'pptx-agent-ast', selector: { scope: 'auxiliary-master', ...selector } });
      const roster = read({ limit: 1 });
      assert.equal(roster.revision, current.state().revision);
      assert.deepEqual(roster.pptx.paperSize, resized);
      assert.deepEqual([roster.pptx.masters.total, roster.pptx.masters.nextOffset], [2, 1]);
      assert.equal(roster.pptx.masters.items[0].kind, 'notes');
      assert.equal(read({ snapshot: current.preview({ view: 'pptx-agent-ast' }).snapshot, offset: 1, limit: 1 }).pptx.masters.items[0].kind, 'handout');
      const notes = read({ masterPartPath: notesMaster.partPath, shapeId: header.id }).pptx;
      assert.equal(notes.shape.nodeId, `pptx:auxiliary-master:${notesMaster.partPath}:shape:${header.id}`);
      assert.deepEqual(notes.shape.bounds, noteBounds);
      const agentHandout = read({ masterPartPath: handout.partPath, limit: 1 }).pptx;
      assert.equal(agentHandout.shapes.items.length, 1);
      assert.ok(agentHandout.shapes.nextOffset);
      assert.deepEqual(read({ masterPartPath: handout.partPath, shapeId: handoutHeader.id }).pptx.shape.bounds, handoutBounds);
      assert.throws(() => read({ masterPartPath: initial.partPath }), /母版不存在/u);
      assert.strictEqual(current.ast(), ready);
      assert.strictEqual(current.ast().source, before.source);
      assert.equal(current.undo(), true);
      assert.strictEqual(current.ast(), before);
      assert.equal(current.redo(), true);
      assert.strictEqual(current.ast(), ready);
      const saved = current.save();
      const zip = unzipSync(saved);
      assert.deepEqual(Object.keys(zip).sort(), Object.keys(source).sort());
      const touched = Object.keys(zip).filter(part => Buffer.compare(zip[part], source[part]) !== 0);
      assert.ok(touched.includes(initial.partPath) && touched.includes(notesMaster.partPath) && touched.includes(handout.partPath));
      assert.ok(touched.every(part => allowed.has(part)), JSON.stringify(touched));
      const cold = createPptxDocumentSession(fixture, saved);
      try {
        const deck = cold.ast().presentation;
        assert.deepEqual(deck.notesSize, resized);
        assert.deepEqual(role(deck.notesMasters[0], 'hdr').bounds, noteBounds);
        assert.deepEqual(role(deck.handoutMasters[0], 'hdr').bounds, handoutBounds);
        assert.deepEqual(deck.slides.map(slide => slide.notes.text), originalBodies);
        for (const [slideIndex, slide] of deck.slides.entries()) {
          const working = live.slides[slideIndex];
          assert.deepEqual(slide.notes.elements.map(shape => shape.bounds), working.notes.elements.map(shape => shape.bounds));
        }
        const schema = await cold.validateSchema({});
        assert.deepEqual([schema.checkedParts, schema.invalidParts], [38, 0], JSON.stringify(schema.issues));
      } finally { cold.close() }
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output, `pptx-57-${index === 0 ? 'move-then-resize' : 'resize-then-move'}-native-reopened.pptx`), saved);
    } finally { current.close() }
  }
  assert.deepEqual(readFileSync(fixture), raw);
});

test('PPTX-E340–E343 round trip notes, native handout paper and per-slide footer fields', () => {
  const native = createPptxDocumentSession(fixture, raw);
  let bytes;
  const starting = native.ast().presentation;
  const master = starting.handoutMasters[0];
  const header = master.elements.find(shape => shape.placeholder?.type === 'hdr');
  const first = starting.slides[0], second = starting.slides[1];
  assert.deepEqual(starting.notesSize, { width: 6858000, height: 9144000 });
  assert.equal(starting.properties.firstSlideNumber, 7);
  assert.equal(numbered(first), undefined);
  assert.equal(numbered(second), undefined);
  try {
    assert.equal(native.apply({ kind: 'presentation.setNotesText', slideId: second.id,
      paragraphs: notes.map(text => ({ runs: [{ text }] })) }).changed, true);
    assert.equal(native.apply({ kind: 'presentation.setHandoutPaper', masterPartPath: master.partPath,
      width: 9144000, height: 6858000 }).changed, true);
    assert.equal(native.apply({ kind: 'presentation.setSlideFooter', slideId: second.id,
      showNumber: true, footer }).changed, true);
    assert.equal(native.apply({ kind: 'presentation.setSlideFooter', slideId: second.id,
      showNumber: true, footer }).changed, false);
    bytes = native.serialize();
  } finally { native.close(); }
  const saved = unzipSync(bytes);
  const original = unzipSync(raw);
  assert.deepEqual(saved[first.partPath], original[first.partPath]);
  assert.match(text(saved, 'ppt/presentation.xml'), /<p:notesSz cx="9144000" cy="6858000"\s*\/>/u);
  assert.match(text(saved, second.partPath), /<p:ph type="sldNum"[^>]*\/?>/u);
  assert.match(text(saved, second.partPath), /<a:fld id="\{[0-9A-F-]{36}\}" type="slidenum"><a:t>8<\/a:t><\/a:fld>/u);
  assert.match(text(saved, second.partPath), /<p:ph type="ftr"[^>]*\/?>/u);
  assert.match(text(saved, second.partPath), /<a:t>Field office A &amp; B<\/a:t>/u);
  assert.match(text(saved, second.notes.partPath), /Log the final sample count/u);
  const reopened = createPptxDocumentSession(fixture, bytes);
  try {
    const deck = reopened.ast().presentation;
    assert.deepEqual(deck.notesSize, { width: 9144000, height: 6858000 });
    const currentHeader = deck.handoutMasters[0].elements.find(shape => shape.placeholder?.type === 'hdr');
    assert.equal(currentHeader.bounds.x, Math.round(header.bounds.x * 4 / 3));
    assert.equal(currentHeader.bounds.height, Math.round(header.bounds.height * 3 / 4));
    assert.equal(deck.slides[1].notes.text, notes.join('\n'));
    assert.equal(numbered(deck.slides[0]), undefined);
    assert.equal(footed(deck.slides[0]), undefined);
    assert.equal(numbered(deck.slides[1]).text, '8');
    assert.equal(footed(deck.slides[1]).text, footer);
    assert.equal(reopened.apply({ kind: 'presentation.setSlideFooter', slideId: second.id, showNumber: false, footer: null }).changed, true);
    assert.equal(numbered(reopened.ast().presentation.slides[1]), undefined);
    assert.equal(footed(reopened.ast().presentation.slides[1]), undefined);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-57-paper-fields-native-reopened.pptx'), bytes);
});
