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

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-interactive-sequence');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { parseOoxmlXml } = await load('document/dist/opc/ooxml/xmlAst.js');
const originalName = 'pptx-58-native-animation-cues-and-paragraphs.pptx';
const referenceName = 'pptx-19-object-clipboard-and-trigger.pptx';
const open = (name,bytes) => createPptxDocumentSession(join(fixtures,name),bytes ?? readFileSync(join(fixtures,name)));
const slide = session => session.ast().presentation.slides[0];
const children = node => node?.children?.filter(child=>child.kind==='element') ?? [];
const child = (node,name) => children(node).find(item=>item.name.localName===name);
const desc = node => children(node).flatMap(item=>[item,...desc(item)]);
const attr = (node,name) => node?.attributes?.find(value=>value.name.localName===name)?.value;
const timing = session => {
  const source = readOoxmlArchive(session.serialize()).get(slide(session).partPath);
  const document = parseOoxmlXml(Buffer.from(source).toString('utf8'),slide(session).partPath);
  return child(child(document,'sld'),'timing');
};
const gates = root => desc(root).filter(node=>node.name.localName==='cTn' && attr(node,'nodeType')==='interactiveSeq');
const effects = root => desc(root).filter(node=>node.name.localName==='cTn' && attr(node,'presetID')!==undefined);

function nativeGate(session,id,shapeId,delay,hasCompatibilityControls=true) {
  const root = timing(session);
  const rootTime = child(child(child(root,'tnLst'),'par'),'cTn');
  const sequences = children(child(rootTime,'childTnLst')).filter(node=>node.name.localName==='seq');
  const sequence = sequences.find(node=>effects(node).some(effect=>attr(effect,'id')===id));
  assert.ok(sequence,'the effect must be under an interactive sequence at the timing root');
  const gate = child(sequence,'cTn');
  assert.equal(attr(sequence,'concurrent'),'1');
  assert.equal(attr(sequence,'nextAc'),'seek');
  assert.equal(attr(gate,'nodeType'),'interactiveSeq');
  assert.equal(attr(gate,'restart'),'whenNotActive');
  assert.equal(attr(gate,'fill'),'hold');
  const trigger = child(child(gate,'stCondLst'),'cond');
  assert.equal(attr(trigger,'evt'),'onClick');
  assert.equal(attr(trigger,'delay'),'0');
  assert.equal(attr(child(child(trigger,'tgtEl'),'spTgt'),'spid'),shapeId);
  if (hasCompatibilityControls) {
    assert.equal(attr(gate,'evtFilter'),'cancelBubble');
    const end=child(gate,'endSync');
    assert.deepEqual([attr(end,'evt'),attr(end,'delay'),attr(child(end,'rtn'),'val')],['end','0','all']);
    const next=child(child(sequence,'nextCondLst'),'cond');
    assert.deepEqual([attr(next,'evt'),attr(next,'delay'),attr(child(child(next,'tgtEl'),'spTgt'),'spid')],['onClick','0',shapeId]);
    const group=time=>child(child(child(time,'childTnLst'),'par'),'cTn');
    const outer=group(gate), inner=group(outer);
    for (const item of [outer,inner]) {
      assert.equal(attr(item,'fill'),'hold');
      assert.equal(attr(child(child(item,'stCondLst'),'cond'),'delay'),'0');
    }
    assert.equal(attr(group(inner),'id'),id);
  }
  const effect = effects(gate).find(item=>attr(item,'id')===id);
  const local = child(child(effect,'stCondLst'),'cond');
  assert.equal(attr(local,'delay'),String(delay));
  assert.equal(attr(local,'evt'),undefined);
  assert.equal(child(local,'tgtEl'),undefined);
  if (hasCompatibilityControls) {
    const behavior=child(effect,'childTnLst');
    assert.deepEqual(children(behavior).map(item=>item.name.localName),['set','animEffect']);
    const reveal=child(behavior,'set');
    assert.equal(attr(child(child(reveal,'cBhvr'),'cTn'),'dur'),'1');
    assert.equal(attr(child(child(reveal,'to'),'strVal'),'val'),'visible');
    assert.equal(attr(child(child(child(behavior,'animEffect'),'cBhvr'),'cTn'),'dur'),attr(effect,'dur'));
  }
  return attr(gate,'id');
}

test('V016 compatibility native shape triggers conform to interactiveSeq on create, move, detach, and reopen',()=>{
  const session = open(originalName);
  try {
    const slideId=slide(session).id;
    const apply=(kind,options)=>session.apply({kind:'presentation.'+kind,slideId,...options});
    const add=(shapeId,trigger,settings={})=>apply('addAnimation',{shapeId,preset:'fade',trigger,durationMs:320,...settings});
    add('5','onClick',{delayMs:25});
    add('6','shapeClick',{triggerShapeId:'4',delayMs:85});
    add('7','withPrevious');
    const [first,shapeTriggered,last] = slide(session).animations;
    const selected = shapeTriggered.id;
    const originalGate = nativeGate(session,selected,'4',85);
    assert.equal(apply('moveAnimation',{animationId:selected,position:2}).changed,true);
    assert.deepEqual(slide(session).animations.map(item=>item.id),[first.id,last.id,selected]);
    assert.equal(nativeGate(session,selected,'4',85),originalGate);
    assert.equal(apply('updateAnimation',{animationId:selected,trigger:'shapeClick',triggerShapeId:'7',delayMs:145,durationMs:460}).changed,true);
    nativeGate(session,selected,'7',145);
    assert.equal(apply('updateAnimation',{animationId:selected,trigger:'withPrevious',delayMs:80}).changed,true);
    assert.equal(gates(timing(session)).length,0);
    assert.equal(slide(session).animations.at(-1).trigger,'withPrevious');
    assert.equal(apply('updateAnimation',{animationId:selected,trigger:'shapeClick',triggerShapeId:'4',delayMs:225}).changed,true);
    nativeGate(session,selected,'4',225);
    const saved=session.serialize();
    const reopened=open(originalName,saved);
    try {
      assert.deepEqual(slide(reopened).animations,slide(session).animations);
      nativeGate(reopened,selected,'4',225);
      assert.equal(reopened.apply({kind:'presentation.removeAnimation',slideId,animationId:selected}).changed,true);
      assert.equal(gates(timing(reopened)).length,0);
      assert.deepEqual(slide(reopened).animations.map(item=>item.id),[first.id,last.id]);
    } finally { reopened.close() }
    const ids=desc(timing(session)).filter(item=>item.name.localName==='cTn').map(item=>attr(item,'id'));
    assert.equal(new Set(ids).size,ids.length);
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-58-interactive-sequence-native-reopened.pptx'),saved);
  } finally { session.close() }
});

test('V016 compatibility an authored #19 gate and both source shape identities survive local timing edits',()=>{
  const session=open(referenceName);
  try {
    const slideId=slide(session).id;
    const edit=(settings)=>session.apply({kind:'presentation.updateAnimation',slideId,animationId:'2',...settings});
    assert.equal(nativeGate(session,'2','4',150,false),'50');
    assert.equal(edit({delayMs:210}).changed,true);
    assert.equal(nativeGate(session,'2','4',210),'50');
    const after=open(referenceName,session.serialize());
    try {
      assert.equal(slide(after).animations.find(item=>item.id==='2').targetShapeId,'5');
      assert.equal(nativeGate(after,'2','4',210),'50');
    } finally { after.close() }
  } finally { session.close() }
});
