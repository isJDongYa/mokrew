import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-ink');
const name = 'pptx-68-editable-ink-and-show-annotations.pptx';
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const { parseInkTraceSamples } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/document/dist/opc/ooxml/inkMl.js')));
const load = () => createPptxDocumentSession(name, readFileSync(join(fixtures, name)));
const annotations = session => session.ast().presentation.slides[0].elements.filter(shape => shape.type === 'ink');

test('PPTX-P193 renders decodable native traces and preserves original InkML, relationship and picture fallback after unrelated AST edits', async () => {
  const session = load();
  try {
    const [legacy] = annotations(session);
    assert.deepEqual(legacy.bounds, { x: 5900000, y: 4400000, width: 3900000, height: 1420000 });
    assert.equal(legacy.id, '70');
    assert.deepEqual(legacy.ink.brushes.map(item => item.color), ['#256383', '#a34732']);
    assert.deepEqual(legacy.ink.traces.map(item => item.points.length), [4, 3, 2]);
    assert.equal(legacy.ink.traces[2].type, 'penUp');
    const points = parseInkTraceSamples(`1125 18432,'23'43,"7"-8,3-5,7 -3,6 2,6 8,3 6 T,2 4*T,3 6,3-6 F F`);
    assert.deepEqual(points.map(item => item.values.slice(0, 2)), [[1125, 18432], [1148, 18475], [1178, 18510],
      [1211, 18540], [1251, 18567], [1297, 18596], [1349, 18633], [1404, 18676], [1461, 18723], [1521, 18776], [1584, 18823]]);
    const before = session.entries(), slide = session.ast().presentation.slides[1];
    session.apply({ kind: 'presentation.addTextShape', slideId: slide.id, bounds: { x: 200000, y: 300000, width: 1000000, height: 500000 } });
    const reopened = createPptxDocumentSession(name, session.serialize());
    try {
      for (const part of ['ppt/ink/oldInk.xml', 'ppt/media/oldInk.png', 'ppt/slides/slide1.xml', 'ppt/slides/_rels/slide1.xml.rels']) {
        assert.deepEqual(reopened.entries().get(part), before.get(part), part);
      }
      assert.deepEqual(annotations(reopened)[0].ink, legacy.ink);
      assert.equal(session.state().legacyFallbackCount, 0);
    } finally { reopened.close() }
  } finally { session.close() }
});

test('PPTX-E210 PPTX-E211 insert and erase one native InkML stroke transactionally, preserving other inks and native fallback bytes', async () => {
  const session = load();
  try {
    const slide = session.ast().presentation.slides[0];
    const command = { kind: 'presentation.addInk', slideId: slide.id,
      bounds: { x: 3000000, y: 1350000, width: 2100000, height: 800000 }, color: '#315B70', width: 2.5,
      points: [{x: .1,y: .3}, {x: .35,y: .8}, {x: .9,y: .15}],
      previewBase64: Buffer.from(session.entries().get('ppt/media/oldInk.png')).toString('base64') };
    assert.throws(() => session.apply({ ...command, points: [{x: NaN,y: 1}, {x: 0,y: 1}] }), /pen points/u);
    assert.equal(session.state().dirty, false);
    session.apply(command);
    const native = annotations(session).find(shape => shape.id !== '70');
    assert.equal(native.ink.traces.length, 1);
    assert.equal(native.ink.brushes[0].color, '#315B70');
    const original = session.entries();
    const raw = Buffer.from(original.get(slide.partPath)).toString();
    assert.equal([...raw.matchAll(/<p:contentPart\b/gu)].length, 2);
    assert.equal([...raw.matchAll(/<mc:Fallback>/gu)].length, 2);
    assert.match(Buffer.from(original.get(native.partPath)).toString(), /<inkSource><traceFormat>/u);
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    mkdirSync(output, { recursive: true });
    const saved = join(output, 'pptx-68-ink-native-reopened.pptx');
    writeFileSync(saved, session.serialize());
    const reopened = createPptxDocumentSession(saved, readFileSync(saved));
    try {
      assert.deepEqual(annotations(reopened).map(shape => shape.id), ['70', native.id]);
      reopened.apply({ kind: 'presentation.eraseInk', slideId: slide.id, shapeId: native.id });
      assert.equal(reopened.state().legacyFallbackCount, 0);
      assert.deepEqual(annotations(reopened).map(shape => shape.id), ['70']);
      assert.ok(!reopened.entries().has(native.partPath));
      assert.deepEqual(reopened.entries().get('ppt/ink/oldInk.xml'), original.get('ppt/ink/oldInk.xml'));
      const verified = createPptxDocumentSession(saved, reopened.serialize());
      try { assert.deepEqual(annotations(verified).map(shape => shape.id), ['70']) } finally { verified.close() }
    } finally { reopened.close() }
  } finally { session.close() }
});
