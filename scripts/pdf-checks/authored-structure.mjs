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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { compareEdit, comparePage } from './support/compare-render.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { applyPdfDocumentAstMutation: apply, createAuthoredPdfAst } = await engine('document/pdfDocumentAst');
const { parsePdfType1 } = await engine('font/pdfType1');
const { extractPdfLogicalStructure } = await engine('document/pdfLogicalStructure');
const { pdfStream, pdfName: named, pdfDict: dict } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');

function pixel(canvas, x, bottom) {
    return [...canvas.getContext('2d').getImageData(x, canvas.height - bottom, 1, 1).data].slice(0, 3);
}
function near(actual, expected, tolerance = 3) {
    assert.ok(actual.every((channel, index) => Math.abs(channel - expected[index]) <= tolerance),
        actual.join(',') + ' differs from ' + expected.join(','));
}
function validatePanels(canvas, expanded = false, reference = false) {
    const white = [255,255,255], green = [31,168,59];
    near(pixel(canvas, 40, 5), green);
    near(pixel(canvas, 10, 62), white);
    near(pixel(canvas, 150, 62), white);
    near(pixel(canvas, 400, 5), white);
    const cool = pixel(canvas, 40, 62);
    const warm = pixel(canvas, 120, 62);
    assert.ok(cool[2] > cool[0] + 75 && warm[0] > warm[2] + 80, JSON.stringify({ cool, warm }));
    if (reference) return;
    near(pixel(canvas, 220, 5), green);
    near(pixel(canvas, 190, 62), expanded ? pixel(canvas, 30, 62) : white, expanded ? 35 : 3);
    near(pixel(canvas, 330, 62), white);
    near(pixel(canvas, 220, 62), cool);
    near(pixel(canvas, 300, 62), warm);
}

test('mesh types 4–7 retain inline, embedded and missing data boundaries after changing a BBox', async () => {
  const file = 'arlington-authored-mesh-streams/pdf17-mesh-stream-boundaries.pdf';
  const input = sample(file), ast = parse(input), { model } = ast;
  const types = [4, 5, 6, 7];
  const updates = model.getPageTree().pages.map(page => {
    const resources = model.resolve(page.dict.entries.Resources);
    const patterns = model.resolve(resources.entries.Pattern);
    const ref = model.resolve(patterns.entries.Embedded).entries.Shading;
    const prior = model.resolve(ref);
    assert.equal(prior.data.length, 0);
    assert.equal(model.resolve(prior.dict.entries.F).entries.Type.value, 'Filespec');
    return { ref, value: pdfStream(prior.data, { ...prior.dict.entries, BBox: [8, 0, 140, 120] }) };
  });
  assert.equal(updates.length, types.length);
  const changed = apply(ast, { objects: updates });
  const saved = compile(changed);
  assert.deepEqual(saved.subarray(0, input.length), input);
  assert.deepEqual(compile(ast), input);
  const path = join(out, 'mesh.pdf');
  writeFileSync(path, saved);
  const reopened = parse(readFileSync(path));
  assert.equal(reopened.model.getPageTree().pages.length, types.length);
  for (const { ref } of updates) assert.deepEqual(reopened.model.resolve(ref).dict.entries.BBox, [8, 0, 140, 120]);
  const proof = [];
  for (const [phase, filePath, tree] of [['input', join(fixtures, file), ast], ['saved', path, reopened]]) {
    for (const [index, type] of types.entries()) {
      const frame = await comparePage(filePath, tree, phase + '-mesh-' + type, undefined, index + 1);
      assert.equal(frame.native.height, 120);
      assert.equal(frame.reference.height, 120);
      validatePanels(frame.native, phase === 'saved');
      validatePanels(frame.reference, false, true);
      proof.push({ phase, type, ...frame.rendered });
    }
  }
  save('mesh', proof);
});

const points=[[47,120,0],[52,120,255],[67,132,0],[60,145,255],
  [47,38,0],[52,38,0],[60,38,255],[69,49,0]];
function checkPixels(canvas) {
  const context=canvas.getContext('2d');
  context.globalCompositeOperation='destination-over';
  context.fillStyle='white';
  context.fillRect(0,0,canvas.width,canvas.height);
  const sampled=[];
  for(const [x,y,wanted] of points) {
    const actual=[...context.getImageData(x,canvas.height-y,1,1).data];
    const painted=Math.max(...actual.slice(0,3))<128;
    assert.equal(painted,wanted===0,JSON.stringify({x,y,wanted,actual}));
    sampled.push(actual);
  }
  return sampled;
}
test('the two embedded Multiple Master instances retain distinct glyph outlines and stems', async () => {
  const root = 'arlington-multiple-master-font/';
  const info = JSON.parse(sample(root + 'multiple-master-source.json'));
  assert.equal(info.filename, 'pdf17-multiple-master-type1-snapshots.pdf');
  assert.equal(info.version, '1.7');
  assert.equal(info.sha256, '7715377fc633a2c37d2839ab95ec6850e0b9e2080ecb4440ffd2d3ac8047b6fb');
  assert.equal(sha(sample(root + info.filename)), info.sha256);
  assert.deepEqual(info.instances.map(face => face.weight), [300, 700]);
  assert.deepEqual(info.masters, [
    { weight: 100, advance: 580, stem: 64, inkRight: 500 },
    { weight: 900, advance: 780, stem: 168, inkRight: 690 },
  ]);
  const Title = 'Verified Echo Harbor weight instances';
  const { before, after } = await compareEdit(root + info.filename, 'instances',
    () => ({ operation: 'setMetadata', values: { Title } }));
  assert.equal(after.model.resolve(after.model.trailer.entries.Info).entries.Title, Title);
  const proof = [];
  for (const [index, frame] of [before, after].entries()) {
    const path = index ? join(out, 'instances-saved.pdf') : join(fixtures, root, info.filename);
    execFileSync(process.env.MOKREW_QPDF ?? 'qpdf', ['--check', path]);
    assert.deepEqual(frame.page.textItems.map(item => [item.text, item.fontSource, item.glyphOutlineStatus]),
      [['HH', 'embedded', 'rendered'], ['HH', 'embedded', 'rendered']]);
    const model = frame.model;
    const resources = model.resolve(model.getPageTree().pages[0].dict.entries.Resources);
    const fonts = model.resolve(resources.entries.Font);
    for (const [i, key] of ['Light', 'Heavy'].entries()) {
      const face = info.instances[i], font = model.resolve(fonts.entries[key]);
      assert.equal(face.fontName, 'EchoHarborMM_' + face.weight + '_');
      assert.equal(font.entries.BaseFont.value, face.fontName);
      const metadata = model.resolve(font.entries.FontDescriptor);
      const stream = model.resolve(metadata.entries.FontFile);
      const { Length1, Length2 } = stream.dict.entries;
      assert.equal(sha(stream.data), face.sha256);
      assert.deepEqual(stream.data, sample(root + face.fontName + '.pfa'));
      const parsed = parsePdfType1(stream.data, Length1, Length2);
      assert.equal(parsed.glyphPath(parsed.glyphIndexForGlyphName('H')).filter(op => op.type === 'lineTo').length, 11);
      assert.deepEqual(font.entries.Widths, [face.advance]);
      assert.equal(metadata.entries.StemV, face.stem);
      assert.equal(metadata.entries.FontBBox[2], face.inkRight);
    }
    proof.push([checkPixels(frame.native), checkPixels(frame.reference)]);
  }
  assert.deepEqual(proof[1], proof[0]);
  save('instances', proof);
});

function inspectTags(model,modern,edited) {
  const {elements}=extractPdfLogicalStructure(model);
  const form=elements.find(row=>row.type==='Form');
  assert.equal(form.attributes[0].values.Desc,'Inspection complete');
  assert.equal(form.attributes[0].values[modern?'Checked':'checked'],'on');
  const heading=elements.find(row=>row.type==='H1');
  assert.equal(heading.alternateDescription,edited?'Verified observatory shift register':undefined);
  if (modern) {
    const table=elements.find(row=>row.type==='Table');
    assert.equal(table.attributes[0].values.Summary,'Calibrations recorded this evening.');
    assert.deepEqual(elements.find(row=>row.type==='Sect').attributes[0].values.ColumnWidths,[150,150]);
    assert.equal(elements.find(row=>row.type==='Span').attributes[0].values.TextPosition,'Sup');
    assert.equal(elements.find(row=>row.type==='Ruby').attributes[0].values.RubyPosition,'Before');
    const cell=elements.find(row=>row.type==='TD');
    assert.deepEqual(cell.attributes[0].values.Headers,edited?['interval','equipment']:['equipment']);
  }
  return elements;
}

test('the first revision of an authored PDF uses the initial trailer identifier', () => {
  const root = { kind: 'ref', objectNumber: 1, generationNumber: 0 };
  const pages = { ...root, objectNumber: 2 }, page = { ...root, objectNumber: 3 };
  const catalog = { ref: root, value: dict({ Type: named('Catalog'), Version: named('2.0'), Pages: pages }) };
  assert.throws(() => createAuthoredPdfAst([catalog], root), /页树/);
  const ast = createAuthoredPdfAst([
    catalog,
    { ref: pages, value: dict({ Type: named('Pages'), Kids: [page], Count: 1 }) },
    { ref: page, value: dict({ Type: named('Page'), Parent: pages, MediaBox: [0, 0, 432, 408], Resources: dict({}) }) },
  ], root);
  const path = join(out, 'initial.pdf');
  writeFileSync(path, compile(ast));
  const reopened = parse(readFileSync(path));
  assert.equal(reopened.model.getPageTree().pages.length, 1);
  const [first, revision] = reopened.model.trailer.entries.ID;
  assert.equal(first.length, 16);
  assert.equal(revision, first);
});

for (const [name, modern] of [['pdf20-observatory-layout-attributes.pdf', true], ['pdf17-observatory-print-checkbox.pdf', false]]) {
  test('tagged content survives alternate text and table header edits in ' + name, async () => {
    const file = 'arlington-authored-layout-attributes/' + name;
    const { before, after } = await compareEdit(file, modern ? 'headers' : 'checkbox', ({ model }) => {
      const elements = inspectTags(model, modern, false);
      const edits = [{ operation: 'setStructureElement', elementId: elements.find(row => row.type === 'H1').id,
        alternateDescription: 'Verified observatory shift register' }];
      if (modern) edits.push({ operation: 'setStructureTableHeaders', elementId: elements.find(row => row.type === 'TD').id,
        headerIds: elements.filter(row => row.type === 'TH').map(row => row.id).reverse() });
      return edits;
    });
    inspectTags(after.model, modern, true);
    if (modern) {
      const original = parse(sample(file));
      const full = compile(original, { mode: 'full' });
      writeFileSync(join(out, 'headers-full.pdf'), full);
      const prior = original.model.trailer.entries.ID;
      for (const model of [after.model, parse(full).model]) {
        const ids = model.trailer.entries.ID;
        assert.equal(ids[0], prior[0]);
        assert.notEqual(ids[1], prior[1]);
      }
    }
    for (const frame of [before, after]) {
      assert.match(frame.page.textItems.map(item => item.text).join(' '), /Inspection complete/);
      for (const bitmap of [frame.native, frame.reference]) {
        assert.equal(bitmap.height, 408);
        assert.equal(bitmap.width, 432);
        assert.ok(pixel(bitmap, 29, 332)[1] < 160);
        if (modern) {
          const [r, g, b] = pixel(bitmap, 112, 176);
          assert.ok(r > 195 && b > g && g > r, [r, g, b].join(','));
        }
      }
    }
    assert.deepEqual(after.rendered, before.rendered);
  });
}
