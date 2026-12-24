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
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-native-picture-effects');
const engine = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const { createPptxDocumentSession } = await import(pathToFileURL(join(engine, 'session.js')));
const { compilePptxArchive } = await import(pathToFileURL(join(engine, 'compiler/package.js')));
const { readOoxmlArchive } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/document/dist/opc/opc/package.js')));
const primary = 'pptx-24-picture-colour-and-luminance.pptx';
const slide = (document, slideId) => document.ast().presentation.slides.find(item => item.id === slideId);
const picture = (document, slideId, name) => slide(document, slideId).elements.find(item => item.name === name);

function open(name, bytes = readFileSync(join(fixtures, name))) {
  return createPptxDocumentSession(name, bytes);
}

function saveWitness(name, bytes) {
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
}

test('PPTX-E192/E193/E194/E198 share one live picture effect AST and compile only the affected slide', async () => {
  const input = readFileSync(join(fixtures, primary));
  const before = readOoxmlArchive(input);
  const document = open(primary, input);
  try {
    const initial = document.ast();
    const [target, untouchedSlide] = initial.presentation.slides;
    const name = 'Working plate';
    const original = picture(document, target.id, name);
    const untouched = picture(document, target.id, 'Local control');
    const command = (kind, values) => ({ kind: 'presentation.' + kind, slideId: target.id, shapeId: original.id, ...values });
    const key = command('setImageTransparentColor', { color: '#ff00ff', sourceOpacity: 50.196 });
    const opacity = command('setImageTransparency', { transparency: 37.125 });
    const brightness = command('setImageLuminance', { brightness: 20 });
    const contrast = command('setImageLuminance', { contrast: 30 });
    const invalid = command('setImageTransparency', { transparency: 101 });
    assert.throws(() => document.apply({ kind: 'document.batch', commands: [brightness, invalid] }), /between 0 and 100/u);
    assert.strictEqual(document.ast(), initial);
    assert.equal(document.apply({ kind: 'document.batch', commands: [key, opacity, brightness, contrast] }).changed, true);
    const edited = picture(document, target.id, name);
    assert.strictEqual(document.ast().source, initial.source);
    assert.strictEqual(document.ast().presentation.slides[1], untouchedSlide);
    assert.strictEqual(picture(document, target.id, untouched.name), untouched);
    assert.deepEqual(edited.pictureEffects.map(node => node.kind), ['clrChange', 'alphaModFix', 'lum']);
    assert.equal(edited.transparency, 37.125);
    assert.equal(edited.pictureEffects[0].from.transparency, 49.804);
    assert.deepEqual(edited.pictureEffects[2], { kind: 'lum', brightness: 20, contrast: 30 });
    assert.equal(edited.resourceId, untouched.resourceId);
    const read = document.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', slideId: target.id, shapeId: original.id } }).pptx.shape;
    assert.deepEqual(read.pictureEffects.items, edited.pictureEffects);
    const rendered = document.preview().presentation.slides[0].elements.find(item => item.id === original.id);
    assert.deepEqual(rendered.pictureEffects, edited.pictureEffects);
    assert.equal(Object.hasOwn(rendered, 'pictureEffectMarkup'), false);
    assert.equal(document.apply(opacity).changed, false);
    assert.equal(document.undo(), true);
    assert.strictEqual(document.ast(), initial);
    assert.equal(document.redo(), true);
    const bytes = document.save();
    assert.deepEqual(compilePptxArchive(document.ast(), before).bytes, bytes);
    const after = readOoxmlArchive(bytes);
    assert.deepEqual([...after.keys()], [...before.keys()]);
    assert.deepEqual([...after.keys()].filter(part => !Buffer.from(after.get(part)).equals(Buffer.from(before.get(part)))), [target.partPath]);
    const cold = open(primary, bytes);
    try {
      assert.deepEqual(picture(cold, target.id, name).pictureEffects, edited.pictureEffects);
      assert.equal(picture(cold, target.id, name).transparency, 37.125);
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
    } finally { cold.close(); }
    saveWitness('pptx-24-native-picture-effects-cold.pptx', bytes);
  } finally { document.close(); }
});

async function verifyAlternatePictureEffects(alternate, number) {
  const document = open(alternate);
  try {
    const baseline = await document.validateSchema({});
    assert.equal(baseline.invalidParts, 0, JSON.stringify(baseline.issues));
    const name = 'Imported luminance plate';
    const initial = document.ast();
    const authoredId = initial.presentation.slides[1].id;
    const change = (id, values) => document.apply({ kind: 'presentation.setImageLuminance',
      slideId: id, shapeId: picture(document, id, name).id, ...values });
    const luminance = (id, source = document) => picture(source, id, name).pictureEffects.find(node => node.kind === 'lum');
    assert.deepEqual(luminance(authoredId), { kind: 'lum', brightness: 14, contrast: -20 });
    assert.ok(change(authoredId, { brightness: 27.5 }).changed);
    assert.ok(document.apply({ kind: 'presentation.duplicateSlide', slideId: authoredId, name: 'Copied alternate picture' }).changed);
    const copiedId = document.ast().presentation.slides.at(-1).id;
    assert.ok(change(copiedId, { contrast: -31 }).changed);
    assert.deepEqual(luminance(authoredId), { kind: 'lum', brightness: 27.5, contrast: -20 });
    assert.deepEqual(luminance(copiedId), { kind: 'lum', brightness: 27.5, contrast: -31 });
    assert.strictEqual(document.ast().source, initial.source);
    const bytes = document.save();
    const cold = open(alternate, bytes);
    try {
      const archive = unzipSync(bytes);
      for (const [id, contrast] of [[authoredId, -20], [copiedId, -31]]) {
        assert.deepEqual(luminance(id, cold), { kind: 'lum', brightness: 27.5, contrast });
        const markup = Buffer.from(archive[slide(cold, id).partPath]).toString();
        const fallback = /<mc:Fallback>(.*?)<\/mc:Fallback>/su.exec(markup)?.[1];
        assert.match(fallback, /<a:lum bright="43000" contrast="11000"\s*\/>/u);
      }
      const schema = await cold.validateSchema({});
      assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
    } finally { cold.close(); }
    saveWitness(`pptx-${number}-native-alternate-picture-effects-cold.pptx`, bytes);
  } finally { document.close(); }
}

test('PPTX-E193/E194 compiles an edited compatibility-wrapped effect and retains its fallback through a copied slide', () =>
  verifyAlternatePictureEffects('regressions/pptx-89-picture-effect-compatibility.pptx', 89));

test('PPTX-E193/E194 writes effects within the active compatibility-wrapped blip and preserves the alternate image', () =>
  verifyAlternatePictureEffects('regressions/pptx-91-picture-blip-compatibility.pptx', 91));

test('PPTX-P176 authored HSL, signed tint and overlay preserve order and native source on cold reopen', async () => {
  const name = 'regressions/pptx-93-picture-colour-effects.pptx';
  const input = readFileSync(join(fixtures, name));
  const before = readOoxmlArchive(input);
  const document = open(name, input);
  const authored = '257';
  const effects = session => slide(session, authored).elements.filter(item => item.type === 'image').map(item => item.pictureEffects);
  try {
    const baseline = await document.validateSchema({});
    assert.equal(baseline.invalidParts, 0, JSON.stringify(baseline.issues));
    const initial = effects(document);
    assert.equal(initial.length, 16);
    assert.deepEqual(initial[1], [{ kind: 'hsl', hue: 120, saturation: -25, luminance: 25 }]);
    assert.deepEqual(initial[2], [{ kind: 'tint', hue: 0, amount: 50 }]);
    assert.deepEqual(initial[3], [{ kind: 'tint', hue: 0, amount: -50 }]);
    assert.deepEqual(initial.slice(4,9).map(([effect]) => effect.blend), ['over','mult','screen','darken','lighten']);
    assert.deepEqual(initial.slice(9,12).map(([effect]) => effect.fill.kind), ['none','gradient','pattern']);
    assert.deepEqual(initial[12].map(effect => effect.kind), ['alphaModFix','fillOverlay']);
    assert.deepEqual(initial[13].map(effect => effect.kind), ['fillOverlay','alphaModFix']);
    assert.deepEqual(initial[14].map(effect => effect.kind), ['hsl','tint']);
    assert.deepEqual(initial[15].map(effect => effect.kind), ['tint','hsl']);
    const agent = document.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', slideId: authored, shapeId: '129' } }).pptx.shape;
    assert.deepEqual(agent.pictureEffects.items, initial[14]);
    const original = document.ast();
    const from = 'Authored color effect witnesses', to = 'Reviewed authored color effect witnesses';
    assert.equal(document.apply({ kind: 'presentation.replaceText', slideId: authored, search: from, replacement: to }).changed, true);
    assert.strictEqual(document.ast().source, original.source);
    assert.deepEqual(effects(document), initial);
    const bytes = document.save();
    assert.deepEqual(compilePptxArchive(document.ast(), before).bytes, bytes);
    const after = readOoxmlArchive(bytes);
    assert.deepEqual([...after.keys()], [...before.keys()]);
    const changes = [...after.keys()].filter(part => !Buffer.from(after.get(part)).equals(before.get(part)));
    assert.deepEqual(changes, [slide(document, authored).partPath]);
    const cold = open(name, bytes);
    try {
      assert.equal(slide(cold, authored).elements.find(item => item.id === '13').text, to);
      assert.deepEqual(effects(cold), initial);
      const schema = await cold.validateSchema({});
      assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
    } finally { cold.close(); }
    saveWitness('pptx-93-native-picture-colour-effects-cold.pptx', bytes);
  } finally { document.close(); }
});

test('P070/P071 | HD Photo source and recorded corrections stay separate from the rendered picture', () => {
  const source = 'ppt/media/original.wdp', xml = 'ppt/slides/slide1.xml', rels = 'ppt/slides/_rels/slide1.xml.rels';
  const type = 'http://schemas.microsoft.com/office/2007/relationships/hdphoto', mime = 'image/vnd.ms-photo';
  // Test OPC ownership of opaque bytes. Rendering must use the existing PNG.
  const original = Buffer.from('opaque photo-layer payload');
  const input = unzipSync(readFileSync(join(fixtures, primary)));
  const add = (part, from, to) => {
    const before = Buffer.from(input[part]).toString();
    assert.ok(before.includes(from));
    input[part] = Buffer.from(before.replace(from, to));
  };
  const ext = '<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}">'
    + '<a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a14:imgLayer r:embed="rPhoto">'
    + '<a14:imgEffect><a14:saturation sat="75000"/></a14:imgEffect>'
    + '<a14:imgEffect><a14:brightnessContrast bright="20000" contrast="-12500"/></a14:imgEffect>'
    + '</a14:imgLayer></a14:imgProps></a:ext></a:extLst>';
  add(xml, '<a:blip r:embed="Rbf4469329fd5467b" />', '<a:blip r:embed="Rbf4469329fd5467b">' + ext + '</a:blip>');
  add(rels, '</Relationships>', '<Relationship Id="rPhoto" Type="' + type + '" Target="../media/original.wdp"/></Relationships>');
  add('[Content_Types].xml', '</Types>', '<Default Extension="wdp" ContentType="' + mime + '"/></Types>');
  input[source] = original;
  const get = doc => picture(doc, '256', 'Working plate');
  const check = doc => {
    const item = get(doc);
    const layer = item.pictureSources.original;
    assert.equal(layer.resourceId, source);
    assert.equal(layer.mimeType, mime);
    assert.deepEqual(layer.corrections, [{ index: 1, kind: 'brightnessContrast', brightness: 20, contrast: -12.5 }]);
    assert.equal(item.resourceId, item.pictureSources.embedded.resourceId);
    assert.equal(item.mimeType, 'image/png');
    assert.deepEqual(item.pictureEffects ?? [], []);
    const selector = { scope: 'shape', slideId: '256', shapeId: item.id };
    assert.deepEqual(doc.preview({view:'pptx-agent-ast', selector}).pptx.shape.pictureSources.original, layer);
    assert.deepEqual(Buffer.from(doc.preview({view:'pptx-agent-resource', resource:source}).bytes), original);
    assert.deepEqual(Buffer.from(doc.readPreviewResource(item.resourceId).bytes), Buffer.from(input[item.resourceId]));
    const row = doc.inspectPackage({section:'relationship-rules', limit:100}).rows.find(r=>r.key==='rPhoto');
    assert.equal(row.detail.ruleResult, 'role-matched');
  };
  const doc = open(primary, zipSync(input));
  try {
    check(doc);
    const base = doc.ast();
    assert.throws(()=>doc.apply({kind:'presentation.replaceImage', slideId:'256',shapeId:get(doc).id,imageResourceId:source}));
    assert.strictEqual(doc.ast(), base);
    doc.apply({kind:'presentation.setImageCrop', slideId:'256', shapeId:get(doc).id, crop:{left:13,top:6,right:4,bottom:0}});
    check(doc);
    assert.equal(doc.undo(), true);
    assert.strictEqual(doc.ast(), base);
    assert.equal(doc.redo(), true);
    doc.apply({ kind:'presentation.duplicateShapes', slideId:'256', shapeIds:[get(doc).id], dx:180000, dy:100000 });
    const bytes = doc.save(), after = unzipSync(bytes);
    assert.deepEqual(Buffer.from(after[source]), original);
    assert.match(Buffer.from(after[xml]).toString(), /<a14:saturation sat="75000"\s*\/>/u);
    const cold = open(primary, bytes);
    try {
      check(cold);
      assert.equal(get(cold).crop.left,13);
      const [copy] = slide(cold, '256').elements.filter(s=>s.id!==get(cold).id && s.pictureSources?.original);
      const layer = copy.pictureSources.original;
      assert.notEqual(layer.resourceId, source);
      assert.deepEqual(layer.corrections, get(cold).pictureSources.original.corrections);
      assert.deepEqual(Buffer.from(cold.readPreviewResource(layer.resourceId).bytes), original);
      const copies = cold.inspectPackage({section:'relationship-rules', limit:100}).rows.filter(r=>r.detail.type===type);
      assert.equal(copies.length,2);
      assert.ok(copies.every(r=>r.detail.ruleResult==='role-matched'));
    } finally { cold.close(); }
  } finally { doc.close(); }
  for (const [part, before, bad] of [[rels,type,'urn:other/hdphoto'], ['[Content_Types].xml',mime,'image/png'],
    [xml,'<a14:imgLayer r:embed="rPhoto"','<a14:imgLayer xmlns:q="urn:unknown/relationships" q:embed="rPhoto"'],
    [xml,'</a14:imgProps>','<a14:imgLayer r:embed="rPhoto"/></a14:imgProps>'],
    [rels,'Target="../media/original.wdp"','TargetMode="External" Target="https://example.invalid/original.wdp"']]) {
    const archive = {...input, [part]:Buffer.from(Buffer.from(input[part]).toString().replace(before,bad))};
    const other = open(primary, zipSync(archive));
    try {
      assert.equal(get(other).pictureSources.original?.resourceId, undefined);
      assert.equal(get(other).mimeType, 'image/png');
      assert.throws(()=>other.readPreviewResource(source));
    } finally { other.close(); }
  }
});
