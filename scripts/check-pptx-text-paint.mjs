import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-text-paint');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packages = join(tree, 'node_modules/@mokrew');
const { createPptxDocumentSession } = await import(pathToFileURL(join(packages,
  'growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const { validateOoxmlSchema } = await import(pathToFileURL(join(packages,
  'document/dist/opc/ooxml/schemaValidation.js')).href);
const fixture = join(fixtures, 'pptx-76-native-character-paint.pptx');
const original = readFileSync(fixture), entries = unzipSync(original);
const shape = (session, page) => session.ast().presentation.slides[page - 1].elements[0];
const runs = (session, page) => shape(session, page).textBody.paragraphs[0].runs;
const open = bytes => createPptxDocumentSession(fixture, bytes);
const theme = '#293B57';
const images = 'ppt/media/textureWitness.png';
const media = Buffer.from(entries[images]);

function change(session, page, style, range) {
  const target = session.ast().presentation.slides[page - 1];
  const result = session.apply({ kind: 'presentation.formatTextRange', slideId: target.id, shapeId: target.elements[0].id,
    style, ...(range ? { range } : {}) });
  assert.equal(result.changed, true);
  assert.equal(session.state().legacyFallbackCount, 0);
  return result;
}

function checkSchema(bytes, pages) {
  const files = unzipSync(bytes);
  const parts = pages.map(number => ({ path: 'ppt/slides/slide' + number + '.xml', contentType: 'application/xml' }));
  const schema = validateOoxmlSchema(new Map(Object.entries(files)), parts, 'transitional');
  assert.equal(schema.checkedParts, pages.length);
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  return files;
}

test('PPTX-E147/E148/E149/E150 amend only native DrawingML character styling with durable embedded resources', () => {
  const session = open(original);
  let bytes, part;
  try {
    change(session, 1, { textPaint: { kind: 'gradient', angle: 0, stops: [
      { color: '#9F1D49', position: 0 }, { color: '#9F1D49', position: 32 },
      { color: '#174F9E', position: 68 }, { color: '#174F9E', position: 100 },
    ] } }, { start: 0, end: 10 });
    change(session, 2, { textPaint: { kind: 'pattern', preset: 'cross', foreground: { color: '#286354' }, background: { color: '#F8CB65' } } });
    const image = change(session, 3, { textPaint: { kind: 'image', mimeType: 'image/png', dataBase64: media.toString('base64') } });
    part = runs(session, 3)[0].textPaint.partPath;
    assert.ok(part !== images && image.changedParts.includes(part));
    assert.ok(image.changedParts.includes('ppt/slides/_rels/slide3.xml.rels'));
    change(session, 4, { textOutline: { kind: 'solid', color: '#7D1928', width: 3.5 } });
    bytes = session.serialize();
  } finally { session.close(); }
  const files = checkSchema(bytes, [1,2,3,4]);
  assert.deepEqual(Buffer.from(files[part]), media);
  assert.match(Buffer.from(files['ppt/slides/slide3.xml']).toString(), /<a:blip[^>]+r:embed="rId\d+"/u);
  const reopened = open(bytes);
  try {
    const painted = runs(reopened, 1);
    assert.deepEqual(painted.map(run => run.text), ['TERMINAL 7', ' / OUTBOUND']);
    assert.deepEqual(painted.map(run => run.textPaint.kind), ['gradient', 'solid']);
    assert.equal(painted[1].color, theme);
    assert.deepEqual(painted[0].textPaint.stops.map(({ color }) => color), ['#9F1D49','#9F1D49','#174F9E','#174F9E']);
    assert.equal(runs(reopened, 2)[0].textPaint.preset, 'cross');
    assert.equal(runs(reopened, 3)[0].textPaint.resourceId, part);
    assert.deepEqual(runs(reopened, 4).map(run => [run.color, run.textOutline.color, run.textOutline.width]), [[theme,'#7D1928',3.5]]);
    const imgShape = shape(reopened, 3);
    assert.equal(reopened.apply({ kind: 'presentation.setShapeText', slideId: reopened.ast().presentation.slides[2].id, shapeId: imgShape.id,
      paragraphs: imgShape.textBody.paragraphs.map(paragraph => ({ ...paragraph, runs: paragraph.runs.map(run => ({ ...run, text: 'TRANSFER 86' })) }))
    }).changed, true);
    assert.equal(runs(reopened, 3)[0].textPaint.resourceId, part);
    const removed = change(reopened, 3, { color: '#293B57' });
    assert.ok(removed.changedParts.includes(part));
    const newFiles = checkSchema(reopened.serialize(), [3]);
    assert.equal(newFiles[part], undefined);
    assert.deepEqual(Buffer.from(newFiles[images]), media);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-76-native-character-paint-reopened.pptx'), bytes);
});
