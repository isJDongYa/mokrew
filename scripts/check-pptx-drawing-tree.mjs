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
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const source = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-drawing-tree');
const module = pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js'));
const { createPptxDocumentSession } = await import(module.href);
const page1 = 'ppt/slides/slide1.xml';
const drawings = 'pptx-02-shapes-groups-and-layering.pptx';
const pictures = 'pptx-06-identity-and-authored-alt-text.pptx';
const frames = 'pptx-07-qualified-graphic-frame-payloads.pptx';
const pictureInput = 'pptx-06-embedded-pictures-and-links.pptx';
const frameInput = 'pptx-07-tables-and-charts.pptx';
const inParser = name => 'regressions/parser-source/' + name;
const read = name => readFileSync(join(source, name));
const open = (name, bytes = read(name)) => createPptxDocumentSession(name, bytes);
const shape = (slide, id) => slide.elements.find(item => item.id === id);
const slides = doc => doc.ast().presentation.slides;
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const drawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const lockedCanvasNs = 'http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas';
const vendorNs = 'urn:mokrew:test:pptx:vendor-frame';
const alternateTitle = 'Inspection equipment';
const alternateDescription = 'Photograph of the valve inspection station';
const vendorCaption = 'Vendor drawing descriptor retained';
const label = 'Native drawing graph review';

if (process.env.MOKREW_WRITE_PPTX_PARSER_FIXTURES === '1') {
  function fixture(sourceFile, target, mutate) {
    const archive = unzipSync(read(sourceFile));
    const original = Buffer.from(archive[page1]).toString();
    const changed = mutate(original);
    assert.notEqual(changed, original);
    archive[page1] = Buffer.from(changed);
    const path = join(source, inParser(target));
    const bytes = Buffer.from(zipSync(archive, { level: 6, mtime: new Date(2026, 11, 5, 15) }));
    mkdirSync(dirname(path), { recursive: true });
    if (existsSync(path)) assert.deepEqual(readFileSync(path), bytes);
    else writeFileSync(path, bytes);
  }
  fixture(pictureInput, pictures, xml => xml.replace('<p:cNvPr id="5" name="">',
    `<p:cNvPr id="5" name="" title="${alternateTitle}" descr="${alternateDescription}">`));
  fixture(frameInput, frames, xml => xml.replace('</p:spTree>', `<p:graphicFrame>
    <p:nvGraphicFramePr><p:cNvPr id="88" name="Vendor descriptor"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm><a:off xmlns:a="${drawingNs}" x="750000" y="5000000"/><a:ext xmlns:a="${drawingNs}" cx="2500000" cy="440000"/></p:xfrm>
    <a:graphic xmlns:a="${drawingNs}"><a:graphicData uri="${lockedCanvasNs}">
      <lc:lockedCanvas xmlns:lc="${lockedCanvasNs}">
        <a:nvGrpSpPr><a:cNvPr id="1" name=""/><a:cNvGrpSpPr/></a:nvGrpSpPr><a:grpSpPr/>
        <a:extLst><a:ext uri="${vendorNs}"><fx:payload xmlns:fx="${vendorNs}"><fx:tbl/><fx:chart/><fx:label>${vendorCaption}</fx:label></fx:payload></a:ext></a:extLst>
      </lc:lockedCanvas>
    </a:graphicData></a:graphic>
  </p:graphicFrame></p:spTree>`));
}

function textRoundTrip(fixture, check, name) {
  const before = read(fixture);
  const original = open(fixture, before);
  check(original);
  const first = slides(original)[0];
  const title = shape(first, '2');
  assert.equal(original.apply({ kind: 'presentation.replaceText', slideId: first.id, search: title.text, replacement: label }).changed, true);
  check(original);
  const saved = original.save();
  original.close();
  const newDoc = open(fixture, saved);
  check(newDoc);
  assert.equal(shape(slides(newDoc)[0], '2').text, label);
  assert.equal(newDoc.preview().presentation.slides[0].elements.find(entry => entry.id === '2').text, label);
  const oldParts = unzipSync(before), updated = unzipSync(saved);
  assert.deepEqual(Object.keys(oldParts).sort(), Object.keys(updated).sort());
  assert.deepEqual(Object.entries(oldParts).filter(([path, bytes]) => !Buffer.from(updated[path]).equals(bytes)).map(([path]) => path), [page1]);
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), saved);
  return newDoc;
}

test('PPTX-P121 PPTX-P124 PPTX-P128 PPTX-P129 PPTX-P130 retains real grouped, layered and rotated objects across a native source edit', () => {
  const verify = doc => {
    const [layered, rotated, grouped] = slides(doc);
    assert.deepEqual(layered.elements.map(item => item.id), ['9','2','3','4','5','6','7','8']);
    assert.equal(shape(layered, '5').name, 'Lower rectangle');
    assert.equal(shape(layered, '6').name, 'Upper rectangle');
    const rotation = shape(rotated, '6');
    assert.deepEqual(rotation.bounds, { x: 6_019_800, y: 2_781_300, width: 3_371_850, height: 990_600 });
    assert.equal(rotation.rotation, 22);
    const group = shape(grouped, '8');
    assert.equal(group.type, 'group');
    assert.equal(shape(grouped, '5'), undefined);
    assert.equal(group.children.find(child => child.id === '5').meta.nodeId, 'pptx:shape:258:5');
  };
  const reopened = textRoundTrip(drawings, verify, 'pptx-02-drawing-order-and-rotation-native-reopened.pptx');
  reopened.close();
});

test('PPTX-P119 PPTX-P125 PPTX-P126 reads image node, authored name, alternative text, and original asset', async () => {
  const verify = doc => {
    const [page] = slides(doc);
    const picture = shape(page, '5');
    assert.equal(picture.type, 'image');
    assert.equal(picture.meta.sourceAnchor.locator, page1 + '#shape=5');
    assert.equal(picture.title, alternateTitle);
    assert.equal(picture.description, alternateDescription);
    assert.equal(picture.resourceId, 'ppt/media/image.png');
    assert.equal(picture.geometry.kind, 'preset');
    assert.equal(hash(doc.readPreviewResource(picture.resourceId).bytes), hash(doc.readPart(picture.resourceId)));
    const sourceShape = shape(page, '6');
    assert.equal(sourceShape.name, 'Public inert help link');
    assert.notEqual(sourceShape.name, sourceShape.text);
    assert.equal(sourceShape.clickAction.target, 'https://example.com/');
  };
  const reopened = textRoundTrip(inParser(pictures), verify, 'pptx-06-picture-and-alternatives-native-reopened.pptx');
  const schema = await reopened.validateSchema({ part: page1 });
  assert.equal(schema.checkedParts, 1);
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  reopened.close();
});

test('PPTX-P120 dispatches native table/chart by the qualified payload and retains opaque same-name data', async () => {
  const verify = doc => {
    const [first, second, third] = slides(doc);
    const table = shape(first, '5');
    assert.equal(table.type, 'table');
    assert.ok(table.rows.length >= 3 && table.columns.length >= 3);
    for (const page of [second, third]) {
      const chart = shape(page, '5');
      assert.equal(chart.type, 'chart');
      assert.match(chart.partPath, /^ppt\/slides\/charts\/chart\d+\.xml$/u);
      assert.equal(chart.title, 'Readings by station');
      assert.ok(chart.series.length);
    }
    const vendor = shape(first, '88');
    assert.equal(vendor.type, 'graphic');
    assert.equal(vendor.graphicUri, lockedCanvasNs);
    assert.equal(vendor.text, vendorCaption);
    assert.match(doc.readPart(page1).toString(), /<fx:tbl\s*\/>\s*<fx:chart\s*\/>/u);
  };
  const reopened = textRoundTrip(inParser(frames), verify, 'pptx-07-qualified-frames-native-reopened.pptx');
  const schema = await reopened.validateSchema({ part: page1 });
  assert.equal(schema.checkedParts, 1);
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  reopened.close();
});
