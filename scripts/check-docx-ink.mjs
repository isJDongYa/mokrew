import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { createDocxDocumentSession } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { compileDocxArchive } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import { readOoxmlArchive } from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';

const fixtureRoot = join(resolve(process.argv[2] ?? '../../test_echo_code/test1'), '__echoink_document_fixtures__', 'docx');
const name = 'docx-93-survey-presentation-and-ink.docx';

test('DOCX-E184 stores pressure and pen properties in native InkML and reopens through the Word AST', async () => {
  const bytes = readFileSync(join(fixtureRoot, name));
  const session = createDocxDocumentSession(name, bytes);
  const ids = session.ast().word.blocks.map(item => item.id);
  const points = [{ x: 1, y: 4, pressure: 0.25 }, { x: 65, y: 12, pressure: 0.72 }];
  session.apply({ kind: 'word.insertInk', afterParagraphId: ids[2], name: 'Field route', width: 80, height: 34,
    brush: { color: '#285686', width: 3, height: 3, tip: 'ellipse' }, traces: [{ points }] });
  assert.equal(session.state().legacyFallbackCount, 0);
  const inserted = session.ast();
  const first = inserted.word.blocks.find(block => block.drawingKind === 'ink');
  const partPath = first.ink.partPath;
  for (const path of [partPath, '[Content_Types].xml', 'word/_rels/document.xml.rels']) {
    assert.equal(inserted.xmlParts.find(part => part.path === path)?.modified, true, path);
  }
  const newPoints = [{ x: 1, y: 4, pressure: 0.35 }, { x: 65, y: 12, pressure: 0.72 }];
  const changed = session.apply({ kind: 'word.updateInk', drawingId: first.drawingId,
    brush: { color: '#813534', width: 5, height: 4, tip: 'rectangle' }, traces: [{ points: newPoints }] });
  assert.deepEqual(changed.changedParts, [partPath]);
  assert.equal(session.ast().mainPart, inserted.mainPart);
  assert.deepEqual(session.ast().word.blocks.find(block => block.drawingKind === 'ink').ink.traces[0].points, newPoints);
  const snapshot = session.ast();
  const saved = session.save();
  assert.deepEqual(unzipSync(compileDocxArchive(snapshot, readOoxmlArchive(bytes))), unzipSync(saved));
  const reopened = createDocxDocumentSession(name, saved);
  const drawing = reopened.ast().word.blocks.find(block => block.drawingKind === 'ink');
  assert.equal(drawing.name, 'Field route');
  assert.ok(Math.abs(drawing.width - 80) < .01);
  assert.ok(Math.abs(drawing.height - 34) < .01);
  assert.deepEqual(drawing.ink.traces[0].points, newPoints);
  assert.equal(drawing.ink.brushes[0].color.toLowerCase(), '#813534');
  assert.match(reopened.readPart(drawing.ink.partPath).toString(), /<channel name="F" type="decimal" min="0" max="1"\/>/u);
  assert.match(reopened.readPart('word/_rels/document.xml.rels').toString(), /customXml.*itemInk1\.xml/u);
  assert.equal((await reopened.validateSchema()).issueCount, 0);
  assert.ok(reopened.apply({ kind: 'word.deleteDrawing', drawingId: drawing.drawingId }).changed);
  const withoutInk = createDocxDocumentSession(name, reopened.save());
  assert.ok(!withoutInk.ast().word.blocks.some(block => block.drawingKind === 'ink'));
  assert.ok(!withoutInk.ast().container.parts.some(part => part.path === partPath));
  if (process.argv[3]) {
    mkdirSync(process.argv[3], { recursive: true });
    writeFileSync(join(process.argv[3], 'docx-93-updated-native-ink.docx'), saved);
  }
});
