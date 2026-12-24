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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed } from '../document-check.mjs';
import { compareEdit, comparePage } from './support/compare-render.mjs';
import { canvas } from './support/raster.mjs';
import { engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { inspectPdfAnnotationAppearances: appearances } = await engine('document/pdfAnnotationAppearanceRegistry');
const { extractPdfActionRegistry: actions } = await engine('document/pdfActionRegistry');
const { readPdfDocumentBuffer: inspect } = await engine('pdfEngine');
const { renderPdfPageToCanvas: paint } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const { createCanvas, Image, DOMMatrix } = canvas;
const browserRuntime = { window: { Image, DOMMatrix, DOMException }, document: { createElement: () => createCanvas(1, 1) } };
const stamp = (text, x, y, fontSize) => ({ operation: 'appendText', pageNumber: 1, x, y, fontSize, text });

function table(model) {
  const box = model.getPages()[0].dict.entries.BoxColorInfo;
  const property = model.objects.get('16 0').value.entries.A.entries.P[0];
  const border = model.objects.get('11 0').value.entries.BE;
  assert.deepEqual(Object.keys(box.entries), ['CropBox', 'TrimBox', 'BleedBox', 'ArtBox']);
  assert.deepEqual(box.entries.CropBox.entries.D, [3, 2]);
  assert.equal(property.entries.N, 'Inspection interval');
  assert.equal(property.entries.V, 12);
  assert.equal(border.entries.S.value, 'C');
  assert.equal(border.entries.I, 1.35);
  return { box, property, border };
}

function crop(path, stage) {
  const png = execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-cropbox', '-r', '96', '-f', '1', '-l', '1', '-singlefile', '-png', path], { timeout: 30000 });
  writeFileSync(join(out, 'dictionary-crop-' + stage + '.png'), png);
  return sha(png);
}

test('A title edit preserves drawing properties, layer usage, links and printed crop pixels', async () => {
  const file = 'pdf-97-standard-drawing-usage-and-user-properties.pdf', bytes = sample(file);
  const initial = await inspect(file, bytes), printed = await inspect(file, bytes, { layers: { usage: 'Print' } });
  assert.equal(initial.pages.length, 2);
  const { usage } = initial.optionalContent.groups[0];
  // The immutable test archive carries the author name from its creation date.
  const archived = sha(bytes) === 'ddbc15f9474cd7dfa046b116abef8e3ccc7a2c7c23a15526db4289dd1a76de2c';
  const creator = archived ? 'Echo Ink synthetic fixture' : 'mokrew synthetic fixture';
  assert.deepEqual(usage.creatorInfo, { creator, subtype: 'Technical' });
  assert.deepEqual(usage.language, { lang: 'en-US', preferred: true });
  assert.deepEqual(usage.print, { subtype: 'Technical', printState: 'OFF' });
  assert.deepEqual(usage.export, { exportState: 'ON' });
  assert.deepEqual(usage.zoom, { min: .85, max: 2.5 });
  const plate = view => view.pages[0].textItems.some(row => row.text === 'Technical viewing plate');
  assert.equal(plate(initial), true);
  assert.equal(plate(printed), false);
  const { annotations } = initial.pages[0];
  assert.ok(annotations.some(row => row.subtype === 'Link' && row.destination?.pageNumber === 2));
  assert.ok(annotations.some(row => row.subtype === 'Square'));
  assert.ok(initial.pages[1].textItems.some(row => row.text === 'Inspection sheet 2'));
  const title = 'Verified standards reference atlas';
  const { before, after, output } = await compareEdit(file, 'dictionary', () => ({
    operation: 'setMetadata', values: { Title: title },
  }));
  assert.deepEqual(table(after.model), table(before.model));
  const reopened = await inspect(output, readFileSync(output));
  assert.equal(reopened.documentInfo.Title, title);
  assert.deepEqual(reopened.optionalContent, initial.optionalContent);
  assert.deepEqual(reopened.pages.map(page => page.renderOps), initial.pages.map(page => page.renderOps));
  assert.deepEqual(before.rendered, after.rendered);
  assert.equal(crop(join(fixtures, file), 'source'), crop(output, 'saved'));
});

const events = {
  GoTo: 'document-open', GoToR: 'activate', GoToE: 'activate', GoToDp: 'activate', Launch: 'activate',
  Thread: 'activate', URI: 'activate', Sound: 'activate', Movie: 'activate', Hide: 'activate', Named: 'step-backward',
  SubmitForm: 'activate', ResetForm: 'activate', ImportData: 'activate', JavaScript: 'before-close',
  SetOCGState: 'activate', Rendition: 'activate', Trans: 'step-forward', GoTo3DView: 'activate',
  RichMediaExecute: 'activate', NOP: 'activate', SetState: 'after-action',
};

function checkTriggers(rows) {
  const actual = new Set(rows.map(row => row.trigger.event));
  for (const event of ['before-close', 'before-save', 'after-save', 'before-print', 'after-print', 'page-open', 'page-close',
    'pointer-enter', 'pointer-exit', 'pointer-down', 'pointer-up', 'focus', 'blur', 'page-visible', 'page-invisible',
    'keystroke', 'format-value', 'validate-value', 'calculate-value', 'step-forward', 'step-backward']) {
    assert.ok(actual.has(event), event);
  }
  for (const scope of ['document', 'page', 'annotation', 'field', 'outline', 'name-tree', 'presentation']) {
    assert.ok(rows.some(row => row.trigger.scope === scope), scope);
  }
  assert.ok(rows.some(row => row.trigger.scope === 'name-tree' && row.trigger.name === 'Inspection open'));
  const opening = rows.find(row => row.trigger.key === 'OpenAction');
  assert.deepEqual(opening.continuations.map(({ event, after, order }) => [event, after, order]),
    [['after-action', opening.action.id, 1], ['after-action', opening.action.id, 2]]);
}

test('Passive action inventory retains trigger sites and continuation order across both PDF versions', async () => {
  const matches = new Map();
  for (const [version, file, count] of [
    ['2.0', 'pdf-64-passive-action-trigger-atlas.pdf', 2], ['1.2', 'comparison-64-historical-pdf12-actions.pdf', 1],
  ]) {
    const bytes = sample(file), ast = parse(bytes), report = actions(ast.model);
    assert.equal(ast.source.headerVersion, version);
    assert.equal(report.limited, false);
    assert.deepEqual(report.definitions.map(row => row.type).sort(), Object.keys(events).sort());
    const definition = type => report.definitions.find(row => row.type === type);
    assert.equal(definition('RichMediaExecute').extension, 'ADBE ExtensionLevel 3');
    assert.equal(definition('Sound').deprecated, '2.0');
    assert.equal(definition('NOP').onlyVersion, '1.2');
    for (const row of report.actions) {
      if (events[row.action.type] === row.trigger.event) matches.set(row.action.type, row.action);
      for (const continuation of row.continuations ?? []) {
        const action = row.action.linkedActions.find(candidate => candidate.id === continuation.action).action;
        if (events[action.type] === continuation.event) matches.set(action.type, action);
      }
    }
    if (version === '2.0') checkTriggers(report.actions);
    const { pages } = await inspect(file, bytes);
    assert.equal(pages.length, count);
    assert.ok(pages.every(page => page.renderOps.length > 10));
    const text = 'NATIVE AST ACTION REGISTRY WITNESS', label = 'actions-' + version;
    const { before, after, output } = await compareEdit(file, label, () => stamp(text, 52, 70, 11));
    assert.deepEqual(actions(after.model), report);
    assert.notEqual(before.rendered.reference, after.rendered.reference);
    assert.notEqual(before.rendered.native, after.rendered.native);
    const saved = readFileSync(output);
    assert.ok((await inspect(output, saved)).pages[0].text.includes(text));
    if (count === 2) {
      const old = await comparePage(join(fixtures, file), ast, label + '-source-p2', undefined, 2);
      const current = await comparePage(output, parse(saved), label + '-saved-p2', undefined, 2);
      assert.deepEqual(current.rendered, old.rendered);
    }
    save(label, report);
  }
  assert.deepEqual([...matches.keys()].sort(), Object.keys(events).sort());
  const action = type => matches.get(type);
  assert.equal(action('GoToR').destination.pageIndex, 0);
  assert.equal(action('GoToE').targets[0].name, 'folio-child.pdf');
  assert.match(action('GoToDp').partRef, /^\d+:0$/u);
  assert.equal(action('Launch').file.path, 'nonexistent-fixture-file.pdf');
  assert.match(action('Thread').thread.ref, /^\d+:0$/u);
  assert.match(action('Thread').bead.ref, /^\d+:0$/u);
  const sound = action('Sound');
  assert.deepEqual([sound.sound.sampleRate, sound.volume, sound.synchronous], [8000, .5, true]);
  assert.equal(action('Movie').operation, 'Pause');
  assert.equal(action('ImportData').file.path, 'nonexistent-local-fixture.fdf');
  assert.equal(action('SubmitForm').file.fileSystem, 'URL');
  assert.deepEqual(action('Trans').transition,
    { style: 'Wipe', duration: .5, axis: 'H', motion: 'I', direction: 90, scale: 1, opaque: false });
  assert.equal(action('GoTo3DView').view.name, 'Measured front');
  assert.deepEqual(action('RichMediaExecute').command, { name: 'fixtureMeasure', argument: [true, .5, 'sample'] });
  assert.equal(action('SetState').appearanceState, 'Shown');
});

const colors = { N: [46, 110, 184], R: [48, 171, 94], D: [168, 59, 140], base: [240, 242, 247] };

function point(surface, row, expected) {
  const [left, bottom] = row.rect;
  const pixel = [...surface.getContext('2d').getImageData(left + 73, surface.height - bottom - 17, 1, 1).data];
  assert.equal(pixel[3], 255, row.name);
  assert.ok(expected.every((channel, i) => Math.abs(pixel[i] - channel) <= 2),
    JSON.stringify({ name: row.name, expected, pixel }));
}

async function phases(file, bytes, suite, stage) {
  async function render(number, label, layers) {
    const view = await inspect(file, bytes, { pageOffset: number - 1, pageLimit: 1, layers });
    const page = view.pages[0], surface = createCanvas(1, 1);
    await paint({ canvas: surface, page, renderResources: page.renderResources ?? view.renderResources, scale: 1, browserRuntime });
    assert.deepEqual([surface.width, surface.height], [612, 792]);
    writeFileSync(join(out, stage + '-' + label + '.png'), surface.toBuffer('image/png'));
    return surface;
  }
  const rows = number => suite.entries.filter(item => item.page === number);
  for (const n of [1, 2]) {
    const surface = await render(n, 'normal-' + n);
    for (const row of rows(n)) point(surface, row, row.subtype === 'Popup' ? colors.base : colors.N);
  }
  const widget = suite.entries.find(row => row.name === 'Widget');
  for (const phase of ['R', 'D']) {
    const annotationAppearance = { id: widget.id, phase };
    point(await render(2, 'view-' + phase, { annotationAppearance }), widget, colors[phase]);
    point(await render(2, 'print-' + phase, { usage: 'Print', annotationAppearance }), widget, colors.N);
  }
  const screen = await render(3, 'visibility'), print = await render(3, 'visibility-print', { usage: 'Print' });
  for (const row of rows(3)) {
    point(screen, row, row.view && row.use === 'authored' ? colors.N : colors.base);
    point(print, row, row.print && row.use === 'authored' ? colors.N : colors.base);
  }
}

test('All 28 annotation types and the widget appearance phases remain registered after a separate text edit', async () => {
  const file = 'pdf-74-standard-annotation-appearance-atlas.pdf', bytes = sample(file), ast = parse(bytes);
  const suite = appearances(ast.model);
  const media = appearances(parse(sample('pdf-68-passive-media-and-print-annotations.pdf')).model);
  const standard = suite.standard.toSorted();
  const types = new Set([...suite.entries, ...media.entries].filter(row => row.standard).map(row => row.subtype));
  assert.equal(standard.length, 28);
  assert.deepEqual([...types].sort(), standard);
  assert.deepEqual(media.entries.filter(row => row.use === 'embedded-poster').map(row => row.subtype), ['Movie', 'RichMedia']);
  assert.equal(media.entries.find(row => row.subtype === 'TrapNet').appearances.N.state, 'Active');
  assert.equal(suite.entries.find(row => row.subtype === 'Popup').use, 'interactive-popup');
  const find = name => suite.entries.find(row => row.name === name);
  const widget = find('Widget'), unresolved = find('Unresolved appearance state');
  assert.equal(unresolved.use, 'none');
  assert.deepEqual(unresolved.appearances, {});
  assert.equal(widget.state, 'Yes');
  assert.deepEqual(Object.keys(widget.appearances), ['N', 'R', 'D']);
  assert.equal(new Set(Object.values(widget.appearances).map(item => item.reference)).size, 3);
  assert.equal(find('Known Invisible flag').view, true);
  assert.equal(find('Unknown Invisible flag').view, false);
  await phases(file, bytes, suite, 'original');
  const { output } = await compareEdit(file, 'phase-edit', () => stamp('ANNOTATION STATES AST REOPEN WITNESS', 48, 50, 12));
  const saved = readFileSync(output), reopened = parse(saved), retained = appearances(reopened.model);
  assert.deepEqual(retained, suite);
  await phases(output, saved, retained, 'reopened');
  for (const n of [2, 3]) {
    const initial = await comparePage(join(fixtures, file), ast, 'phases-before-' + n, undefined, n);
    const final = await comparePage(output, reopened, 'phases-after-' + n, undefined, n);
    assert.deepEqual(final.rendered, initial.rendered);
  }
  save('subtype-census', { standard, base: suite.entries, specialized: media.entries });
});
