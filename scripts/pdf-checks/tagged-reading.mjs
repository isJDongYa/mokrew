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
import * as processes from 'node:child_process';
import * as files from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed } from '../document-check.mjs';
import * as access from '../pdf-accessible-reading-fixture.mjs';
import * as order from '../pdf-reading-order-fixture.mjs';
import { compareEdit, comparePage } from './support/compare-render.mjs';
import { canvas, environmentBonds, raster } from './support/raster.mjs';
import { engine, fixtures, out, parse, sample, save, sha, verifier } from './support/runtime.mjs';

const { createPdfPreviewDocumentSourceFromAst: reader, readPdfDocumentBuffer: inspect } = await engine('pdfEngine');
const { pdfRef: ref } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const pageMove = (pageNumber, position) => ({ operation: 'movePage', pageNumber, position });
const text = row => row.text;
const line = row => row.readingLine;
const url = (_, id) => 'echo-resource:' + id;

function checkAccess(view, expected) {
  const [page, blank] = view.pages;
  const nodes = new Map(view.logicalStructure.elements.map(item => [item.id, item]));
  assert.deepEqual(page.readingOrder, { source: 'structure', confidence: 'partial' });
  const linked = page.textItems.filter(item => item.structureElementId);
  assert.deepEqual(linked.map(item => [item.text, nodes.get(item.structureElementId).effectiveRole.role]), [
    ['Harbor shipment', 'H1'], ['1.', 'Lbl'], ['Inspect arrival manifest', 'LBody'], ['2.', 'Lbl'],
    ['Weigh verified cargo', 'LBody'], ['Batch', 'TH'], ['Recorded mass', 'TH'], ['Berth 12', 'TD'], ['940 kg', 'TD'],
  ]);
  assert.deepEqual(blank.readingOrder, { source: 'geometry', confidence: 'high' });
  assert.deepEqual(blank.textItems, []);
  assert.equal(nodes.get('struct:22:0').attributes[0].values.Headers[0], nodes.get('struct:19:0').structureId);
  const field = view.formFields.find(item => item.alternateName === expected);
  assert.equal(field.value, 'RUN-67');
  assert.equal(field.widgets[0].pageNumber, 1);
  return field.id;
}

test('A field label change preserves reading roles, table headers and visible content', async () => {
  const file = access.accessibleFixture, bytes = sample(file);
  assert.deepEqual(bytes, access.buildAccessibleFixture());
  const project = data => reader(file, parse(data), { environmentBonds }).createPreviewSnapshot(url);
  const initial = await project(bytes), fieldId = checkAccess(initial, access.fieldName);
  const { before, after, output } = await compareEdit(file, 'field-label', () => ({
    operation: 'updateFormField', fieldId, alternateName: access.savedFieldName,
  }));
  const saved = await project(files.readFileSync(output));
  assert.equal(checkAccess(saved, access.savedFieldName), fieldId);
  assert.deepEqual(saved.logicalStructure, initial.logicalStructure);
  for (const i of [4, 6, 7, 16, 19, 22, 25, 26, 27, 29]) {
    assert.deepEqual(after.model.resolve(ref(i)), before.model.resolve(ref(i)));
  }
  for (const surface of [before.native, before.reference, after.native, after.reference]) {
    assert.deepEqual([surface.width, surface.height], [access.width, access.height]);
    for (const [x, y, expected] of access.probes) {
      const pixel = [...surface.getContext('2d').getImageData(x, surface.height - y, 1, 1).data];
      assert.ok(pixel[3] === 255 && expected.every((value, i) => Math.abs(value - pixel[i]) <= 9),
        JSON.stringify({ x, y, expected, pixel }));
    }
  }
  assert.deepEqual(before.rendered, after.rendered);
});

test('Authored ActualText and inferred reading order remain searchable across a rotated-page edit', async () => {
  const file = order.readingFixture, bytes = sample(file), witness = 'Saved reading order';
  assert.deepEqual(bytes, order.buildReadingFixture(parse(bytes).model.resolve(ref(10)).data));
  const { before, after, output } = await compareEdit(file, 'reading', () => ({
    operation: 'appendText', pageNumber: 3, x: 99, y: 40, fontSize: 7, text: witness,
  }));
  for (let i = 6; i <= 21; ++i) assert.deepEqual(after.model.resolve(ref(i)), before.model.resolve(ref(i)));
  for (const [stage, first, path] of [['source', before, join(fixtures, file)], ['saved', after, output]]) {
    const input = files.readFileSync(path), ast = parse(input);
    const source = reader(path, ast, { environmentBonds });
    const { pages } = await source.createPreviewSnapshot(url);
    assert.deepEqual(pages.map(page => page.readingOrder), [
      { source: 'structure', confidence: 'authored' }, { source: 'geometry', confidence: 'high' },
      { source: 'geometry', confidence: 'high' }, { source: 'geometry', confidence: 'low' },
    ]);
    const [tagged, inferred, rotated] = pages;
    assert.deepEqual(tagged.textItems.map(text), order.taggedText);
    assert.deepEqual(inferred.textItems.map(text), order.inferredText);
    assert.deepEqual(rotated.textItems.map(text).filter(value => !value.includes(witness)), order.rotatedText);
    assert.deepEqual(tagged.textItems.map(item => item.nativeText), ['A', 'B', undefined, 'BA']);
    assert.deepEqual(tagged.textItems.map(line), [0, 1, 2, 3]);
    assert.deepEqual(inferred.textItems.map(line), [0, 0, 1, 2]);
    const { markedContent } = (await inspect(path, input)).pages[0];
    assert.deepEqual(markedContent.map(item => [item.mcid, item.actualText]), [
      [1, order.taggedText[1]], [undefined, undefined], [0, order.taggedText[0]], [2, order.taggedText[2]], [3, undefined],
    ]);
    const copied = source.readTextPages();
    assert.equal(copied[0].text, order.taggedText.join('\n'));
    assert.equal(copied[1].text, 'AB\nAA\nBA');
    assert.ok(copied[2].text.includes(order.rotatedText.join('\n')));
    assert.equal(copied[2].text.includes(witness), stage === 'saved');
    assert.deepEqual(source.readTextPages('Vector witness').map(item => item.page), [1]);
    for (let n = 1; n <= pages.length; ++n) {
      const frame = n === 1 ? first : await comparePage(path, ast, 'reading-' + stage + '-p' + n, undefined, n);
      for (const key of ['native', 'reference']) {
        const ctx = frame[key].getContext('2d');
        order.assertReadingPixels((x, y) => [...ctx.getImageData(x, y, 1, 1).data], n, key + ' ' + stage);
      }
    }
    save('copied-' + stage, copied);
  }
});

async function pageImages(path, ast, page, stage) {
  const native = await raster(path, ast, page, .5);
  const reference = processes.execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '36', '-f', String(page), '-l', String(page), '-singlefile', '-png', path], { timeout: 30000 });
  files.writeFileSync(join(out, stage + '-native.png'), native);
  files.writeFileSync(join(out, stage + '-poppler.png'), reference);
  return [sha(native), sha(reference)];
}

test('Moving a tagged page preserves authored marked-content sequence, text and both rendered views', async () => {
  const file = 'pdf-53-harbor-tagged-page-duplication.pdf', path = join(fixtures, file), bytes = sample(file);
  const initial = await inspect(path, bytes);
  assert.deepEqual(initial.pages[0].markedContent.map(item => [item.tag, item.mcid]), [['H1', 0], ['P', 2]]);
  const { output } = await compareEdit(file, 'tagged-order', () => pageMove(1, 2));
  const saved = files.readFileSync(output), reopened = await inspect(output, saved);
  const before = parse(bytes), after = parse(saved);
  assert.deepEqual(after.pages.map(page => page.pageRef), before.pages.map(page => page.pageRef).reverse());
  assert.deepEqual(reopened.logicalStructure, initial.logicalStructure);
  for (const [i, j] of [[0, 1], [1, 0]]) {
    const old = initial.pages[i], current = reopened.pages[j];
    assert.deepEqual(current.markedContent, old.markedContent);
    assert.deepEqual(current.readingOrder, old.readingOrder);
    assert.deepEqual(current.textItems.map(text), old.textItems.map(text));
    assert.deepEqual(await pageImages(output, after, j + 1, 'moved-' + j),
      await pageImages(path, before, i + 1, 'original-' + i));
  }
});

function readDestinations(path, stage) {
  const check = [
    'import hashlib, json, sys',
    'from pypdf import PdfReader',
    'reader = PdfReader(sys.argv[1], strict=True)',
    'pages = {page.indirect_reference.idnum: i for i, page in enumerate(reader.pages, 1)}',
    'front = next(page for page in reader.pages if "/Annots" in page)',
    'mark, link, dual, remote = [ref.get_object() for ref in front["/Annots"]]',
    'normal = mark["/AP"]["/N"]',
    'catalog = reader.root_object',
    'key, target = catalog["/StructTreeRoot"]["/IDTree"]["/Names"]',
    'heading = link["/Dest"][0].get_object()',
    'named = catalog["/Names"]["/Dests"]["/Names"]',
    'assert heading["/ID"] == key and heading is target.get_object()',
    'assert heading is dual["/A"]["/SD"][0].get_object()',
    'assert heading is catalog["/Outlines"]["/First"]["/Dest"][0].get_object()',
    'assert heading is named[1][0].get_object() and str(named[3]["/SD"][0]) == str(key)',
    'print(json.dumps(dict(front=pages[front.indirect_reference.idnum], target=pages[heading["/K"].raw_get("/Pg").idnum],',
    '    fallback=pages[dual["/A"]["/D"][0].idnum], trim=list(front["/TrimBox"]), bleed=list(front["/BleedBox"]),',
    '    rectangle=list(mark["/Rect"]), style=str(normal["/MarkStyle"]), name=str(mark["/MN"]),',
    '    appearance=hashlib.sha256(normal.get_data()).hexdigest(), role=str(heading["/S"]),',
    '    ref=str(link["/Dest"][0].idnum) + ":0", remote=list(remote["/A"]["/SD"]))))',
  ].join('\n');
  const data = JSON.parse(processes.execFileSync(verifier, ['-c', check, path], { encoding: 'utf8', timeout: 15000 }));
  save('destinations-' + stage, data);
  return data;
}

function checkDestinations(view, expected) {
  const [mark, direct, dual, remote] = view.pages[0].annotations;
  const state = mark.specialized;
  assert.equal('/' + state.markName, expected.name);
  assert.equal(state.markStyle, expected.style);
  assert.deepEqual(state.rectangle, expected.rectangle);
  assert.deepEqual(state.colorants, ['Black']);
  for (const [name, rectangle, alignedEdges] of [
    ['TrimBox', expected.trim, ['left', 'top']], ['BleedBox', expected.bleed, ['top']],
  ]) {
    assert.deepEqual(state.linkedBoxes.find(box => box.name === name),
      { name, rectangle, declaredHere: true, position: 'intersects', alignedEdges });
  }
  const tag = direct.destination.structureDestination;
  assert.equal(tag.elementRef, expected.ref);
  assert.equal(tag.elementId, 'harbor-target');
  assert.equal('/' + tag.role, expected.role);
  assert.equal(tag.pageNumber, expected.target);
  assert.equal(direct.destination.pageNumber, expected.target);
  assert.equal(dual.destination.pageNumber, expected.fallback);
  assert.deepEqual(dual.action.destination.structureDestination, { ...tag, fit: 'XYZ', parameters: [null, 303, 1] });
  assert.deepEqual(remote.action.structureDestination, { elementId: expected.remote[0], fit: 'FitH', parameters: [294] });
  assert.equal(remote.action.destination.pageIndex, 2);
  assert.equal(view.outline[0].relatedStructureRef, tag.elementRef);
  assert.deepEqual(view.outline[0].structureDestination, tag);
  const named = name => view.namedDestinations.find(item => item.name === name);
  assert.deepEqual(named('Harbor direct').structureDestination, tag);
  assert.equal(named('Harbor dual').pageNumber, expected.fallback);
  assert.deepEqual(named('Harbor dual').structureDestination, { ...tag, fit: 'FitH', parameters: [303] });
  return state;
}

test('Printed marks and structured and physical destinations follow the moved page', async t => {
  const { create } = await installed('growth.document.pdf/dist/format.js');
  const driver = create({ context: async () => canvas }, files, processes);
  t.after(() => driver.release());
  const file = 'pdf-76-print-marks-and-tagged-destinations.pdf', source = join(fixtures, file), bytes = sample(file);
  async function paint(id, number, front) {
    const { bytes } = await driver.render(id, number, AbortSignal.timeout(8000));
    files.writeFileSync(join(out, id + (front ? '-front.png' : '-target.png')), bytes);
    const image = await canvas.loadImage(Buffer.from(bytes));
    const ctx = canvas.createCanvas(image.width, image.height).getContext('2d');
    ctx.drawImage(image, 0, 0);
    const [left, bottom, right, top] = [8, 8, 472, 372], [x, y] = front ? [31, 347] : [265, 122];
    const pixel = ctx.getImageData(Math.round((x - left) * image.width / (right - left)),
      Math.round((top - y) * image.height / (top - bottom)), 1, 1).data;
    if (front) assert.ok(pixel.every((value, i) => i === 3 ? value === 255 : value < 12));
    else assert.ok(pixel.slice(0, 3).every((value, i) => Math.abs(value - [64, 140, 94][i]) < 4));
    return sha(bytes);
  }
  async function inspectStage(id, path, data, expected) {
    await driver.open({ id, name: file, path, bytes: data, history: [], cursor: 0, cleanCursor: 0 });
    const view = await driver.project(id, { page: expected.front });
    return { mark: checkDestinations(view, expected),
      front: await paint(id, expected.front, true), target: await paint(id, expected.target, false) };
  }
  const initial = readDestinations(source, 'source');
  assert.deepEqual([initial.front, initial.fallback, initial.target], [1, 2, 3]);
  const before = await inspectStage('source', source, bytes, initial);
  driver.apply('source', pageMove(3, 1));
  const output = join(out, 'destinations.pdf');
  files.writeFileSync(output, await driver.serialize('source', false));
  const moved = readDestinations(output, 'moved');
  assert.deepEqual(moved, { ...initial, front: 2, fallback: 3, target: 1 });
  assert.deepEqual(await inspectStage('moved', output, files.readFileSync(output), moved), before);
  assert.deepEqual(files.readFileSync(source), bytes);
});
