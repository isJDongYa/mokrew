import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { createDocxDocumentSession } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const fixtureRoot = join(resolve(process.argv[2] ?? '../../test_echo_code/test1'), '__echoink_document_fixtures__', 'docx');
const name = 'docx-93-survey-presentation-and-ink.docx';

test('DOCX-E184 stores pressure and pen properties in native InkML and reopens through the Word AST', async () => {
  const session = createDocxDocumentSession(name, readFileSync(join(fixtureRoot, name)));
  const ids = session.ast().word.blocks.map(item => item.id);
  const points = [{ x: 1, y: 4, pressure: 0.25 }, { x: 65, y: 12, pressure: 0.72 }];
  session.apply({ kind: 'word.insertInk', afterParagraphId: ids[2], name: 'Field route', width: 80, height: 34,
    brush: { color: '#285686', width: 3, height: 3, tip: 'ellipse' }, traces: [{ points }] });
  assert.equal(session.state().legacyFallbackCount, 0);
  const reopened = createDocxDocumentSession(name, session.save());
  const drawing = reopened.ast().word.blocks.find(block => block.drawingKind === 'ink');
  assert.equal(drawing.name, 'Field route');
  assert.ok(Math.abs(drawing.width - 80) < .01);
  assert.ok(Math.abs(drawing.height - 34) < .01);
  assert.deepEqual(drawing.ink.traces[0].points, points);
  assert.equal(drawing.ink.brushes[0].color.toLowerCase(), '#285686');
  assert.match(reopened.readPart(drawing.ink.partPath).toString(), /<channel name="F" type="decimal" min="0" max="1"\/>/u);
  assert.match(reopened.readPart('word/_rels/document.xml.rels').toString(), /customXml.*itemInk1\.xml/u);
  assert.equal((await reopened.validateSchema()).issueCount, 0);
});
