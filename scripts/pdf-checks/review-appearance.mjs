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
import { test } from 'node:test';
import { installed, packageFile } from '../document-check.mjs';
import { compareFileEdit, comparePage } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas, environmentBonds, paintPage } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';
import { appendixName, appendixText, createButtons, createPopup, createProjection, createReview, evidenceDate, visible }
  from './support/review-fixtures.mjs';

const { createPdfPreviewDocumentSourceFromAst: preview } = await engine('pdfEngine');
const { inspectPdfAnnotationAppearances: appearances } = await engine('document/pdfAnnotationAppearanceRegistry');
const { applyPdfDocumentAstMutation: apply, readPdfAstContentStream: content } = await engine('document/pdfDocumentAst');
const { pdfRef: ref, pdfDict: dict, pdfName: name, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { setPdfNormalAppearance } = await engine('editing/pdfSessionMutationValues');
const { renderPdfPageToCanvas: paint } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const { createCanvas, Image, DOMMatrix } = canvas;
const browserRuntime = { window: { DOMException, Image, DOMMatrix }, document: { createElement: () => createCanvas(1, 1) } };
const id = n => 'annot:' + n + ':0';
const annotation = (page, number) => page.annotations.find(item => item.id === id(number));
const checkSyntax = path => execFileSync(process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf'),
  ['--check', path], { timeout: 30000, stdio: 'pipe' });
const pixel = (surface, x, y) => [...surface.getContext('2d').getImageData(x, surface.height - y, 1, 1).data].slice(0, 3);
const surfaces = frame => [frame.native, frame.reference];
const archive = (folder, name = 'manifest.json') => JSON.parse(sample(folder + '/' + name));

async function variant(stage, page, layers, label) {
  const view = preview(stage.path, stage.ast, { environmentBonds });
  const snapshot = await view.createPreviewSnapshot(value => value, { pageOffset: page - 1, pageLimit: 1, layers });
  const surface = createCanvas(1, 1);
  await paint({ canvas: surface, page: snapshot.pages[0], renderResources: snapshot.renderResources, browserRuntime, scale: 1 });
  const bytes = surface.toBuffer('image/png');
  writeFileSync(join(out, stage.label + '-' + label + '.png'), bytes);
  return { surface, snapshot, hash: sha(bytes) };
}

async function review(file, digest, label, changes, authored) {
  const input = authored ?? sample(file);
  const path = authored ? join(out, label + '-authored.pdf') : join(fixtures, file);
  if (authored) writeFileSync(path, input);
  else assert.equal(sha(input), digest);
  checkSyntax(path);
  const { before, after, output } = await compareFileEdit({ file, path, input, label, edit(doc) {
    for (const command of changes) checkedEdit(doc, command);
  } });
  checkSyntax(output);
  const stages = [];
  for (const [filePath, first, suffix] of [[path, before, '-input'], [output, after, '-saved']]) {
    const ast = parse(readFileSync(filePath)), frames = [first];
    const view = preview(filePath, ast, { environmentBonds });
    const snapshot = await view.createPreviewSnapshot(value => value, { pageOffset: 0, pageLimit: ast.pages.length });
    for (let number = 2; number <= ast.pages.length; number++) {
      frames.push(await comparePage(filePath, ast, label + suffix + '-' + number, undefined, number));
    }
    stages.push({ ast, path: filePath, label: label + suffix, frames, snapshot });
  }
  assert.equal(stages[1].frames.length, stages[0].frames.length);
  for (const stage of stages) assert.equal(stage.ast.source.effectiveVersion, stages[0].ast.source.effectiveVersion);
  save(label + '-pages', stages.map(({ ast, frames }) => ({
    hash: ast.source.digest, version: ast.source.effectiveVersion, pages: frames.map(frame => frame.rendered),
  })));
  return stages;
}

function coloredPixels(surface, rect, color) {
  const [x, y, right, top] = rect.map(Math.round);
  const pixels = surface.getContext('2d').getImageData(x, surface.height - top, right - x, top - y).data;
  let total = 0;
  for (let i = 0; i < pixels.length; i += 4) if (color(pixels[i], pixels[i + 1], pixels[i + 2])) total++;
  return total;
}

const colored = (r, g, b) => (b > r + 20 && g > r + 12) || (r > b + 30 && r > g + 30);
const red = (r, g, b) => r > b + 40 && r > g + 50;
const shift = points => points.map((value, i) => value + (i % 2 ? 0 : 174));
const reviewFolder = 'arlington-annotation-review';
const reviews = archive(reviewFolder);
assert.deepEqual(reviews.map(item => [item.version, item.annotations.length]), [['2.0', 18], ['1.7', 12]]);
test('normal appearance updates isolate shared state maps and keep rollover and pressed states', async () => {
  const { resolvePdfValue } = await installed('document/dist/pdf/syntax/pdfValueAccessors.js');
  const objects = new Map();
  const bind = (n, value) => { objects.set(n + ' 0', { value }); return ref(n) };
  const model = { objects, resolve: value => resolvePdfValue(objects, value) };
  const first = bind(1, pdfStream(Buffer.from('q Q')));
  const second = bind(2, pdfStream(Buffer.from('q q Q Q')));
  const replacement = bind(3, pdfStream(Buffer.from('q 1 w Q')));
  const states = bind(4, dict({ Off: first, On: second }));
  const shared = bind(5, dict({ N: states, R: first, D: states }));
  const other = { AP: shared, AS: name('On') };
  const copy = { ...other };
  setPdfNormalAppearance(model, copy, replacement);
  assert.deepEqual(copy, { AS: name('On'), AP: dict({ N: dict({ Off: first, On: replacement }), R: first, D: states }) });
  assert.deepEqual(model.resolve(other.AP), dict({ N: states, R: first, D: states }));
  assert.deepEqual(model.resolve(states), dict({ Off: first, On: second }));
  const implicit = { AP: shared };
  setPdfNormalAppearance(model, implicit, replacement);
  assert.deepEqual(implicit.AS, name('Off'));
  assert.deepEqual(implicit.AP.entries.N, dict({ Off: replacement, On: second }));
  const ambiguous = { AP: dict({ N: dict({ Default: first, Highlight: second }) }) };
  setPdfNormalAppearance(model, ambiguous, replacement);
  assert.deepEqual(ambiguous.AS, name('Default1'));
  assert.deepEqual(ambiguous.AP.entries.N, dict({ Default: first, Highlight: second, Default1: replacement }));
  const stale = { AP: dict({ N: first }), AS: name('Selected') };
  setPdfNormalAppearance(model, stale, replacement);
  assert.deepEqual(stale, { AP: dict({ N: replacement }) });
  const onDown = { AP: dict({ N: first, D: states }), AS: name('On') };
  setPdfNormalAppearance(model, onDown, replacement);
  assert.deepEqual(onDown, { AP: dict({ N: replacement, D: states }), AS: name('On') });
});

for (const fixture of reviews) for (const origin of ['archive', 'authored']) {
  test(origin + ' PDF ' + fixture.version + ' preserves review links when moving ink and recoloring paths', async () => {
    const modern = fixture.version === '2.0', color = [.82, .11, .15];
    const [ink, polygon, line] = ['Ink', 'Polygon', 'PolyLine'].map(subtype => fixture.annotations.find(item => item.subtype === subtype));
    const moved = shift(ink.rect), shapes = [polygon, line];
    const edits = [{ operation: 'moveAnnotation', pageNumber: 1, annotationId: id(ink.object), x: moved[0], y: moved[1] }];
    if (modern) for (const item of [ink, ...shapes]) edits.push({
      operation: item === ink ? 'updateInkAnnotation' : 'updateShapeAnnotation', pageNumber: 1,
      annotationId: id(item.object), color, width: 4,
    });
    const fresh = origin === 'authored' ? createReview(fixture.version) : undefined;
    if (fresh) assert.deepEqual(fresh.annotations, fixture.annotations);
    const [a, b] = await review(reviewFolder + '/' + fixture.name, fixture.sha256, origin + '-review-' + fixture.version, edits, fresh?.bytes);
    assert.equal(a.ast.source.effectiveVersion, fixture.version);
    assert.equal(a.frames.length, modern ? 3 : 2);
    for (const key of ['OCProperties', 'StructTreeRoot']) {
      assert.deepEqual(b.ast.model.catalog.entries[key], a.ast.model.catalog.entries[key]);
    }
    const states = [];
    for (const item of fixture.annotations) {
      const mark = annotation(a.frames[item.page - 1].page, item.object);
      assert.deepEqual([mark.subtype, mark.contents, mark.modifiedAt], [item.subtype, item.label, 'D:20261203081200Z']);
      assert.equal(mark.appearanceState, item.subtype === 'Widget' ? 'Yes' : 'Selected');
      assert.equal(typeof mark.structParent, 'number');
      assert.equal(typeof mark.optionalContentRef, 'string');
      if (item.path) assert.deepEqual(mark.path, item.path);
      const [old, updated] = [a, b].map(stage => stage.ast.model.resolve(ref(item.object)).entries);
      for (const key of ['AF','Contents','NM','Lang','OC','StructParent','Popup','IRT','RT','RC','CreationDate','Subj','AS']) {
        if (key === 'AS' && modern && item.path) {
          assert.deepEqual(updated.AS, old.AS);
          const previous = old.AP.entries.N.entries;
          const current = updated.AP.entries.N.entries;
          assert.deepEqual(Object.keys(current).sort(), ['Idle', 'Selected']);
          assert.deepEqual(current.Idle, previous.Idle);
          assert.deepEqual(b.ast.model.resolve(current.Idle), a.ast.model.resolve(previous.Idle));
          const normal = current[updated.AS.value];
          assert.notDeepEqual(normal, previous.Selected);
          assert.equal(normal.kind, 'ref');
          assert.equal(b.ast.model.resolve(normal).kind, 'stream');
          const selected = appearances(b.ast.model).entries.find(row => row.id === id(item.object));
          const reference = normal.objectNumber + ':' + normal.generationNumber;
          assert.deepEqual(selected.appearances.N, { source: 'authored', reference, state: 'Selected' });
          const program = content(b.ast, normal);
          assert.equal(program.opaque, false);
          const args = op => program.nodes.find(node => node.operator === op).operands;
          assert.deepEqual(args('RG'), color);
          assert.deepEqual(args('w'), [4]);
          assert.equal(args('c').length, 6);
          assert.ok(program.nodes.some(node => node.operator === (item.subtype === 'Polygon' ? 'b' : 'S')));
          states.push({ subtype: item.subtype, object: item.object, before: old.AS.value,
            after: updated.AS?.value ?? null, selected: selected.appearances.N, operators: program.nodes.map(node => node.operator) });
        } else assert.deepEqual(updated[key], old[key], item.subtype + ' ' + key);
      }
    }
    if (modern) {
      assert.equal(states.length, 3);
      save(origin + '-appearance-states', { file: fixture.name, states });
    }
    const revised = annotation(b.frames[0].page, ink.object);
    if (modern) {
      assert.deepEqual(revised.path, ink.path.map(shift));
      assert.deepEqual(revised.color, color);
      for (const item of shapes) {
        const shape = annotation(b.frames[0].page, item.object);
        assert.deepEqual(shape.path, item.path);
        assert.deepEqual(shape.color, color);
      }
    } else {
      assert.deepEqual(revised.rect, moved);
      assert.equal(revised.path, undefined);
      assert.deepEqual(revised.inkList, annotation(a.frames[0].page, ink.object).inkList.map(shift));
    }
    for (const surface of surfaces(a.frames[0])) {
      for (const mark of [ink, ...shapes]) assert.ok(coloredPixels(surface, mark.rect, colored) > 130);
    }
    for (const surface of surfaces(b.frames[0])) {
      assert.ok(coloredPixels(surface, ink.rect, colored) < 20);
      assert.ok(coloredPixels(surface, moved, modern ? red : colored) > 140);
      if (modern) for (const item of shapes) assert.ok(coloredPixels(surface, item.rect, red) > 140);
    }
    for (let i = 1; i < b.frames.length; i++) assert.deepEqual(a.frames[i].rendered, b.frames[i].rendered);
  });
}

test('moving a projection preserves its reply, rich text, attachment and layer visibility', async () => {
  const folder = 'arlington-projection-review', info = archive(folder), file = folder + '/' + info.file;
  const { bytes, ...links } = createProjection();
  for (const [key, value] of Object.entries(links)) assert.equal(info[key], value);
  assert.deepEqual(bytes, sample(file));
  const [a, b] = await review(file, info.sha256, 'projection', [
    { operation: 'moveAnnotation', annotationId: id(info.annotation), pageNumber: 2, x: 346, y: 197 },
  ]);
  assert.equal(a.ast.source.headerVersion, '2.0');
  assert.equal(a.frames.length, 3);
  const green = ([r, g, b]) => g > r + 38 && g > b + 16;
  for (const stage of [a, b]) {
    const overlay = annotation(stage.frames[1].page, info.annotation);
    assert.equal(overlay.appearanceState, 'Green');
    assert.match(overlay.richText, /90 degrees/u);
    assert.equal(overlay.inReplyToRef, info.note + ':0');
    const y = stage === a ? 260 : 218;
    for (const surface of surfaces(stage.frames[1])) {
      assert.ok(green(pixel(surface, 350, y)));
      if (stage === b) assert.equal(green(pixel(surface, 350, 260)), false);
    }
    const hidden = await variant(stage, 2, { visibility: { ['ocg:' + info.layer + ':0']: false } }, 'hidden');
    assert.equal(green(pixel(hidden.surface, 350, y)), false);
  }
  const raw = stage => stage.ast.model.resolve(ref(info.annotation)).entries;
  assert.deepEqual(raw(b), { ...raw(a), Rect: [346, 197, 500, 227] });
  for (const index of [0, 2]) assert.deepEqual(a.frames[index].rendered, b.frames[index].rendered);
});

test('popup windows inherit parent content and ignore injected actions or appearance streams', async () => {
  const folder = 'arlington-popup', metadata = archive(folder, 'popup-source.json');
  const file = folder + '/' + metadata.filename;
  const source = sample(file), { model } = parse(source);
  const producer = model.resolve(model.trailer.entries.Info).entries.Producer;
  const fixture = createPopup(false, producer);
  assert.deepEqual(fixture.bytes, source);
  const popup = fixture.popup.objectNumber, second = fixture.secondPopup.objectNumber;
  const [a, b] = await review(file, metadata.sha256, 'popup', [
    { operation: 'updatePopupAnnotation', annotationId: id(popup), pageNumber: 1, x: 78, y: 92, width: 202, height: 84, open: false },
  ]);
  assert.equal(a.ast.source.headerVersion, '2.0');
  const raw = stage => stage.ast.model.resolve(fixture.popup).entries;
  for (const stage of [a, b]) {
    const { ast, snapshot } = stage, [primary, other] = [popup, second].map(n => annotation(snapshot.pages[0], n));
    for (const [i, item] of [primary, other].entries()) {
      const { text, title, color, language } = visible[i];
      assert.deepEqual(item.popupPresentation, { contents: text, title, color, language, modifiedAt: i ? undefined : evidenceDate });
    }
    assert.notEqual(raw(stage).Contents, primary.popupPresentation.contents);
    assert.notDeepEqual(raw(stage).C, primary.popupPresentation.color);
    assert.deepEqual(primary.rect, stage === a ? visible[0].rect : [78, 92, 280, 176]);
    assert.equal(primary.open, stage === a);
    assert.equal(primary.structParent, 11);
    assert.equal(primary.optionalContentRef, metadata.activeLayer);
    assert.equal(raw(stage).AP, undefined);
    assert.equal(raw(stage).AS, undefined);
    const attachment = snapshot.attachments.find(item => item.filename === appendixName);
    assert.equal(attachment.association, 'Supplement');
    assert.deepEqual(attachment.associations, [{ scope: 'object', ownerRef: metadata.popup, ownerType: 'Annot', ownerSubtype: 'Popup' }]);
    assert.equal(ast.model.resolve(ast.model.resolve(fixture.spec).entries.EF.entries.F).data.toString('utf8'), appendixText);
    const { elements, parentTree } = snapshot.logicalStructure;
    const note = elements.find(item => item.ref === fixture.noteElement.objectNumber + ':0');
    assert.deepEqual(note.kids, [{ kind: 'object', ref: metadata.popup, pageRef: '3:0' }]);
    assert.ok(parentTree.entries.some(item => item.key === 11 && item.elementRefs.includes(note.ref)));
    assert.equal(appearances(ast.model).entries.find(item => item.id === id(popup)).use, 'interactive-popup');
    const hidden = await variant(stage, 1, { visibility: { ['ocg:' + metadata.activeLayer]: false } }, 'hidden');
    assert.ok(annotation(hidden.snapshot.pages[0], second));
    assert.equal(annotation(hidden.snapshot.pages[0], popup), undefined);
    assert.deepEqual(pixel(stage.frames[0].native, 36, 158), visible[0].color.map(c => Math.round(c * 255)));
  }
  for (const key of ['Contents','C','OC','AF','StructParent','Lang','Border','ca','CA','BM']) assert.deepEqual(raw(b)[key], raw(a)[key]);
  assert.deepEqual(a.frames[0].rendered, b.frames[0].rendered);
  const path = join(out, 'invalid-popup.pdf');
  writeFileSync(path, createPopup(true).bytes);
  const invalid = parse(readFileSync(path)), entry = appearances(invalid.model).entries.find(item => item.id === id(popup));
  assert.deepEqual(entry.appearances, {});
  assert.equal(entry.state, undefined);
  const rejected = await paintPage(path, invalid, 1, 1);
  const ignored = annotation(rejected.page, popup);
  for (const key of ['appearance', 'appearanceState', 'action']) assert.equal(ignored[key], undefined);
  assert.equal(sha(rejected.canvas.toBuffer('image/png')), a.frames[0].rendered.native);
});

function checkColor(surface, x, y, expected) {
  const actual = pixel(surface, x, y);
  assert.ok(actual.every((value, i) => Math.abs(value - expected[i]) <= 5), JSON.stringify({ x, y, actual, expected }));
}

const normal = [41, 140, 191], background = [227, 235, 242], accent = [43, 77, 140], explicit = [224, 138, 46];
const probes = [
  [108,174,normal], [108,158,background], [31,176,[33,54,77]],
  [257,205,normal], [211,205,background], [260,173,background],
  [368,183,accent], [372,184,normal], [417,152,normal],
  [65,66,normal], [65,80,background], [263,71,normal], [263,59,background], [418,82,explicit],
];

for (const origin of ['archive', 'authored']) test(origin + ' button icon fitting, rollover, press and manual appearance priority', async () => {
  const folder = 'arlington-icon-fit';
  const { filename, widgets, sha256, version } = archive(folder, 'icon-fit-source.json');
  const fixture = origin === 'authored' ? createButtons() : undefined;
  if (fixture) assert.deepEqual(fixture.widgets, widgets);
  const label = origin + '-buttons', Title = 'Pushbutton fit verified';
  const [a, b] = await review(folder + '/' + filename, sha256, label, [
    { operation: 'setMetadata', values: { Title } },
  ], fixture?.bytes);
  assert.equal(b.snapshot.documentInfo.Title, Title);
  for (const stage of [a, b]) {
    const { ast, frames } = stage;
    assert.equal(ast.source.headerVersion, version);
    assert.equal(frames.length, 2);
    for (const [key, number] of Object.entries(widgets)) {
      const widget = ast.model.resolve(ref(number));
      assert.deepEqual(widget, a.ast.model.resolve(ref(number)));
      const { MK, AP } = widget.entries, { SW, S, A, FB } = MK.entries.IF.entries;
      assert.deepEqual(annotation(frames[0].page, number).appearanceCharacteristics.iconFit, {
        scaleWhen: SW.value, scaleType: S.value, alignment: A, fitBounds: FB,
      });
      assert.equal(!!AP, key === 'UseAuthoredAppearance');
      for (const state of ['I', 'RI', 'IX']) assert.equal(ast.model.resolve(MK.entries[state]).dict.entries.Subtype.value, 'Form');
    }
    // Page two is the independently positioned artwork for the six widgets on page one.
    for (const [x, y, expected] of probes) {
      for (const surface of [frames[0].native, frames[1].native]) {
        checkColor(surface, x, y, expected);
        checkColor(frames[1].reference, x, y, pixel(surface, x, y));
      }
    }
    for (const [phase, rgb] of [['R', [20,158,97]], ['D', [158,61,122]]]) {
      const state = await variant(stage, 1, { annotationAppearance: { id: id(widgets.ScaleAlways), phase } }, phase);
      checkColor(state.surface, 108, 174, rgb);
      checkColor(state.surface, 257, 205, normal);
    }
    const manual = await variant(stage, 1, { annotationAppearance: { id: id(widgets.UseAuthoredAppearance), phase: 'R' } }, 'explicit');
    checkColor(manual.surface, 418, 82, explicit);
  }
  assert.deepEqual(a.frames.map(frame => frame.rendered), b.frames.map(frame => frame.rendered));
  const modify = (number, patch) => {
    const pointer = ref(number), widget = b.ast.model.resolve(pointer).entries, mk = widget.MK.entries;
    return { ref: pointer, value: dict({ ...widget, MK: dict({ ...mk, ...patch(mk) }) }) };
  };
  const changed = apply(b.ast, { objects: [
    modify(widgets.NeverScale, mk => ({ IF: dict({ ...mk.IF.entries, A: [0,0] }) })),
    modify(widgets.FillBounds, () => ({ R: 90 })),
  ] });
  const path = join(out, label + '-aligned.pdf');
  writeFileSync(path, compile(changed));
  checkSyntax(path);
  const moved = parse(readFileSync(path));
  const { canvas: surface, page } = await paintPage(path, moved, 1, 1);
  assert.deepEqual(annotation(page, widgets.NeverScale).appearanceCharacteristics.iconFit.alignment, [0,0]);
  assert.equal(moved.model.resolve(ref(widgets.FillBounds)).entries.MK.entries.R, 90);
  checkColor(surface, 211, 163, normal);
  checkColor(surface, 257, 205, background);
  checkColor(surface, 417, 151, accent);
  checkColor(surface, 417, 174, normal);
  writeFileSync(join(out, label + '-aligned.png'), surface.toBuffer('image/png'));
});
