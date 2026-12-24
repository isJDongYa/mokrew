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
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed, packageFile } from '../document-check.mjs';
import { compareFileEdit, comparePage } from './support/compare-render.mjs';
import { dockside } from './support/dockside-fixtures.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas, environmentBonds } from './support/raster.mjs';
import { engine, out, parse, sample, save, sha } from './support/runtime.mjs';

const { readPdfDocumentBuffer: inspect, createPdfPreviewDocumentSourceFromAst: reader } = await engine('pdfEngine');
const { renderPdfPageToCanvas: paint } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const { createCanvas, Image, DOMMatrix } = canvas;
const browserRuntime = { window: { Image, DOMMatrix, DOMException }, document: { createElement: () => createCanvas(1, 1) } };
const folder = 'arlington-review-actions/';
const { records } = JSON.parse(sample(folder + 'review-actions-source.json'));
const id = number => 'annot:' + number + ':0';
const raw = (model, key) => model.objects.get(key + ' 0').value.entries;
const annotation = (preview, key) => preview.pages[0].annotations.find(row => row.id === id(key));
const syntax = path => execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });

function sequence(root) {
  const actions = new Map(root.linkedActions.map(item => [item.id, item]));
  function walk(ids) {
    return ids.flatMap(id => {
      const entry = actions.get(id);
      return [entry.action, ...walk(entry.next)];
    });
  }
  return [root, ...walk(root.next)];
}

function inspectForm({ refs, formStorage }, model, preview, changed) {
  const { AcroForm } = model.catalog.entries;
  assert.equal(AcroForm.kind, formStorage);
  assert.equal(model.resolve(AcroForm).entries.NeedAppearances, changed ? false : undefined);
  assert.equal(raw(model, refs.group).TM, 'inspectionReport');
  assert.equal(raw(model, refs.callSign).TM, 'vesselCallSign');
  const field = suffix => preview.formFields.find(item => item.name === 'Inspection.' + suffix);
  assert.equal(field('CallSign').value, changed ? 'ECHO-52' : 'UNSET-17');
  assert.equal(field('CallSign').widgets.length, 2);
  for (const [key, value] of [['Departure', 'north'], ['Verified', 'Yes'], ['Shift', 'Day']]) assert.equal(field(key).value, value);
  const { action, additionalActions } = annotation(preview, refs.reset);
  assert.deepEqual(action.fieldRefs, [refs.callSign + ':0']);
  assert.deepEqual(sequence(action).map(item => item.type), ['ResetForm', 'Hide', 'Hide', 'Hide']);
  assert.deepEqual(additionalActions.map(item => item.event), ['E', 'X', 'D', 'U', 'PO', 'PC', 'PV']);
  assert.deepEqual(additionalActions.map(item => item.action.hidden), [false, true, false, true, true, true, false]);
  assert.equal(preview.additionalActions.find(item => item.event === 'DC').action.type, 'JavaScript');
  if (changed) for (const widget of raw(model, refs.callSign).Kids) {
    const normal = model.resolve(model.resolve(widget).entries.AP.entries.N);
    assert.match(normal.data.toString(), /ECHO-52|4543484[fF]2[dD]3532/u);
  }
}

function compareFields({ refs, formStorage }, before, after) {
  assert.deepEqual(raw(after, refs.reset), raw(before, refs.reset));
  const original = before.catalog.entries, updated = after.catalog.entries;
  assert.deepEqual(after.resolve(updated.AcroForm).entries, { ...before.resolve(original.AcroForm).entries, NeedAppearances: false });
  if (formStorage === 'dict') assert.deepEqual(updated, { ...original, Lang: 'en-CA', AcroForm: updated.AcroForm });
  for (const child of raw(before, refs.group).Kids) {
    if (child.objectNumber === refs.callSign) continue;
    const field = before.resolve(child);
    assert.deepEqual(after.resolve(child), field);
    for (const widget of field.entries.Kids ?? []) assert.deepEqual(after.resolve(widget), before.resolve(widget));
  }
}

function inspectLinks({ refs, companion }, model, preview) {
  const first = annotation(preview, refs.inFile).action;
  assert.deepEqual([first.destination.pageRef, first.destination.pageNumber], [refs.destination + ':0', 2]);
  const chain = sequence(first);
  assert.deepEqual(chain.map(a => a.type), ['GoTo', 'Trans', 'SetOCGState', 'Hide', 'Hide']);
  assert.equal(chain[1].transition.style, 'Dissolve');
  assert.equal(chain[1].transition.duration, .3);
  assert.deepEqual(chain[2].states, [{ operation: 'Toggle', groupId: 'ocg:' + refs.group + ':0' }]);
  assert.deepEqual(chain.slice(3).map(item => item.hidden), [true, false]);
  for (const [key, type] of [[refs.localFile, 'GoToR'], [refs.outerFile, 'GoToE']]) {
    const { action } = annotation(preview, key);
    assert.equal(action.type, type);
    assert.equal(action.file.path, companion.filename);
    assert.equal(action.destination.pageIndex, 0);
    assert.equal(action.linkedActions[0].action.type, 'Hide');
  }
  const screen = annotation(preview, refs.screen);
  assert.equal(screen.subtype, 'Screen');
  assert.deepEqual(screen.additionalActions.map(a => a.event), ['E', 'X', 'D', 'U', 'PO', 'PC', 'PI']);
  assert.equal(raw(model, refs.screen).AS.value, 'Idle');
}

function check(surface, x, y, expected) {
  const pixel = surface.getContext('2d').getImageData(x, surface.height - y, 1, 1).data;
  assert.ok(expected.every((c, i) => Math.abs(c - pixel[i]) <= 7), JSON.stringify({ x, y, pixel, expected }));
}

function pageColors(record, number, surface, edited) {
  if (record.formStorage) {
    check(surface, 230, number === 1 ? 225 : 215, edited ? [235, 240, 247] : [89, 82, 122]);
    if (number === 1) {
      check(surface, 464, 87, [26, 97, 176]);
      check(surface, 65, 93, [26, 138, 105]);
    }
  } else if (!record.companion) check(surface, 371, 143, [46, 143, 110]);
  else if (number === 2) check(surface, 340, 125, [212, 74, 41]);
  else {
    check(surface, 220, 210, [41, 112, 163]);
    check(surface, 220, 159, [59, 122, 107]);
  }
}

async function states(record, path, ast, label) {
  const { refs, formStorage } = record;
  const rendered = {};
  const draw = async (tag, pageOffset, layers) => {
    const source = reader(path, ast, { environmentBonds, layers });
    const snap = await source.createPreviewSnapshot(() => '', { pageOffset, pageLimit: 1 });
    const surface = createCanvas(1, 1);
    await paint({ canvas: surface, page: snap.pages[0], renderResources: snap.renderResources, scale: 1, browserRuntime });
    const png = surface.toBuffer('image/png');
    rendered[tag] = sha(png);
    writeFileSync(join(out, label + '-' + tag + '.png'), png);
    return surface;
  };
  const appearance = phase => draw(phase, 0, { annotationAppearance: { id: id(formStorage ? refs.reset : refs.screen), phase } });
  if (formStorage) {
    check(await appearance('D'), 464, 87, [153, 69, 41]);
    check(await appearance('R'), 464, 87, [43, 140, 184]);
  } else if (record.companion) {
    check(await appearance('D'), 220, 159, [150, 77, 46]);
    const hidden = await draw('hidden', 1, { visibility: { ['ocg:' + refs.group + ':0']: false } });
    check(hidden, 340, 125, [232, 242, 247]);
  }
  return rendered;
}

async function run(record, label, bytes, annex) {
  const { filename, formStorage, refs, companion } = record;
  const dir = join(out, label);
  mkdirSync(dir);
  const path = join(dir, filename);
  writeFileSync(path, bytes);
  syntax(path);
  let peer;
  if (companion) {
    peer = join(dir, companion.filename);
    writeFileSync(peer, annex);
    syntax(peer);
    assert.equal(parse(annex).pages.length, 1);
    assert.match((await inspect(peer, annex, { environmentBonds })).pages[0].text, /Pier annex local destination/u);
  }
  const title = 'Review reopened - ' + record.title;
  const change = formStorage
    ? { operation: 'executeFormAction', fieldName: 'Inspection.Reset', widgetId: id(refs.reset) }
    : { operation: 'setMetadata', values: { Title: title } };
  const { before, after, output } = await compareFileEdit({
    file: filename, label, input: bytes, path,
    edit(doc) {
      if (formStorage === 'dict') checkedEdit(doc, { operation: 'setCatalogMetadata', language: 'en-CA' });
      const prior = doc.ast();
      assert.equal(doc.apply(change).changed, true);
      const edited = doc.ast();
      doc.undo();
      assert.strictEqual(doc.ast(), prior);
      if (formStorage) {
        const undone = parse(doc.serialize()).model;
        assert.equal(raw(undone, refs.callSign).V, 'UNSET-17');
        assert.equal(undone.catalog.entries.AcroForm.kind, formStorage);
        if (formStorage === 'dict') assert.equal(undone.catalog.entries.Lang, 'en-CA');
      }
      doc.redo();
      assert.strictEqual(doc.ast(), edited);
    },
  });
  syntax(output);
  const moved = companion ? join(dir, 'saved.pdf') : output;
  const saved = readFileSync(output);
  if (companion) writeFileSync(moved, saved);
  for (const [frame, location, data, changed] of [[before, path, bytes, false], [after, moved, saved, true]]) {
    const { model } = frame;
    assert.equal(model.header.version, record.version);
    assert.equal(model.getPages().length, record.pages);
    const preview = await inspect(location, data, { environmentBonds });
    if (formStorage) inspectForm(record, model, preview, changed);
    else if (changed) assert.equal(preview.documentInfo.Title, title);
    if (companion) {
      inspectLinks(record, model, preview);
      assert.deepEqual(readFileSync(peer), annex);
    }
  }
  if (formStorage) compareFields(record, before.model, after.model);
  else {
    const { Info } = before.model.trailer.entries;
    for (const [key, original] of before.model.objects) {
      if (key !== Info.objectNumber + ' ' + Info.generationNumber) assert.deepEqual(after.model.objects.get(key).value, original.value);
    }
  }
  const ast = parse(saved);
  const results = [];
  for (let number = 1; number <= record.pages; number++) {
    const first = number === 1 ? before : await comparePage(path, parse(bytes), label + '-page-' + number, undefined, number);
    const last = number === 1 ? after : await comparePage(moved, ast, label + '-saved-page-' + number, undefined, number);
    for (const key of ['native', 'reference']) {
      pageColors(record, number, first[key], false);
      pageColors(record, number, last[key], true);
      assert.equal(first.rendered[key] !== last.rendered[key], !!formStorage);
    }
    results.push([first.rendered, last.rendered]);
  }
  const variants = await states(record, moved, ast, label);
  save(label, { source: sha(bytes), saved: sha(saved), companion: annex && sha(annex), operation: change.operation,
    witnesses: record.witnesses, results, variants });
  return { results, variants };
}

for (const record of records) test('Dockside review of ' + record.filename, async () => {
  const original = sample(folder + record.filename), generated = dockside(record);
  const body = data => data.toString('latin1').split('\nxref\n')[0];
  assert.equal(sha(original), record.sha256);
  assert.equal(sha(body(original).replace('Echo Ink synthetic', 'mokrew synthetic')), sha(body(generated)));
  const { companion } = record;
  const peer = companion && records.find(item => item.filename === companion.filename);
  const annex = peer && sample(folder + companion.filename);
  if (companion) assert.equal(sha(annex), companion.sha256);
  const label = record.filename.slice(0, -4);
  const known = await run(record, label + '-archive', original, annex);
  const current = await run(record, label + '-new', generated, peer && dockside(peer));
  assert.deepEqual(current, known);
  assert.deepEqual(sample(folder + record.filename), original);
});
