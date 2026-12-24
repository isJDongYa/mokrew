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

const name = 'pptx-43-native-contours-and-fills.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-connector-anchors');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const file = join(fixtures,name);
const original = readFileSync(file);
const archive = readOoxmlArchive(original);
const open = (bytes = original) => createPptxDocumentSession(file,bytes);
const slide = session => session.ast().presentation.slides[0];
const shape = (session,id) => slide(session).elements.find(item => item.id === id);
const expectedPoint = (target,index) => {
  const site = target.geometry.connections[index];
  return [target.bounds.x + site.x,target.bounds.y + site.y];
};
function checkFinalConnections(session) {
  const connector = shape(session,'8'), before = shape(session,'6'), after = shape(session,'5');
  assert.deepEqual(connector.startConnection,{ shapeId:'6',index:1 });
  assert.deepEqual(connector.endConnection,{ shapeId:'5',index:1 });
  const { x,y,width,height } = connector.bounds;
  const start = [x + (connector.flipHorizontal ? width : 0),y + (connector.flipVertical ? height : 0)];
  const end = [x + (connector.flipHorizontal ? 0 : width),y + (connector.flipVertical ? 0 : height)];
  for (const [actual,expected] of [[start,expectedPoint(before,1)],[end,expectedPoint(after,1)]]) {
    assert.ok(actual.every((value,index) => Math.abs(value-expected[index]) <= 1),JSON.stringify({actual,expected}));
  }
}

test('PPTX-A023 and E175 keep the native connector associated with its selected shape sites while a target moves', async () => {
  const session = open();
  try {
    const originalConnector = shape(session,'8');
    const connect = { kind:'presentation.setConnectorConnections',slideId:slide(session).id,shapeId:'8',
      startConnection:{ shapeId:'6',index:1 },endConnection:originalConnector.endConnection };
    assert.throws(() => session.apply({ ...connect,startConnection:{shapeId:'6',index:999} }),/valid connection site/u);
    assert.ok(session.serialize().equals(original));
    assert.equal(session.apply(connect).changed,true);
    checkFinalConnections(session);
    const locate = id => session.preview({ view: 'pptx-agent-ast', selector: {
      scope: 'shape', slideId: slide(session).id, shapeId: id,
    }}).pptx.shape;
    const association = locate('8');
    assert.deepEqual(association.startConnection,{ shapeId:'6',index:1 });
    assert.deepEqual(association.endConnection,{ shapeId:'5',index:1 });
    const targetId = locate(association.startConnection.shapeId).nodeId;
    assert.equal(session.apply(connect).changed,false);
    const newBounds = { ...shape(session,'6').bounds, x: shape(session,'6').bounds.x + 380000 };
    const move = session.apply({ kind:'presentation.setShapeTransform',slideId:slide(session).id,shapeId:'6',bounds:newBounds });
    assert.equal(move.changed,true);
    assert.ok(move.changedNodeIds.some(id => id.endsWith(':8')));
    checkFinalConnections(session);
    assert.equal(locate(locate('8').startConnection.shapeId).nodeId,targetId);
    const written = session.serialize();
    const updated = readOoxmlArchive(written);
    for (const [part,data] of archive) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(updated.get(part),data,part);
    assert.match(new TextDecoder().decode(updated.get('ppt/slides/slide1.xml')),/<a:stCxn[^>]+id="6" idx="1"/u);
    const reopened = open(written);
    try {
      checkFinalConnections(reopened);
      assert.deepEqual(shape(reopened,'8').line,originalConnector.line);
      assert.equal(shape(reopened,'8').geometry.preset,originalConnector.geometry.preset);
      assert.equal((await reopened.validateSchema({})).invalidParts,0);
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-43-connector-anchors-native-reopened.pptx'),written);
  } finally { session.close() }
});
