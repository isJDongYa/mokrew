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
import { documentCheck, installed } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'gvml');
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {baseName,fixture,main,inputName,intact,id,canvasUri} from '../docx-gvml-fixture.mjs';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const bytes=readFileSync(join(checkFiles.fixtures,baseName));
const build=(change,links)=>open(inputName,fixture(bytes,change,links));
const detail=(s,id='109')=>s.read({scope:'drawings',id,storyId:'word:story:body'}).word.item;
const command=(removeDrawingExtension,drawingId='109')=>({kind:'word.setImageProperties',drawingId,removeDrawingExtension});
const flag={kind:'isCanvas',value:true},reference={kind:'contentPart',relationshipId:id,bwMode:'clr',name:'Ink record'},shadow={kind:'shadowObscured',value:true};
const reject=(s,cmd)=>{
  const before=detail(s,cmd.drawingId);
  assert.throws(()=>s.apply(cmd));
  assert.deepEqual(detail(s,cmd.drawingId),before);
};
test('remove individual GVML and picture properties, preserve the other members and resources',()=>{
  const input=fixture(bytes),s=open(inputName,input);
  const group=detail(s),picture=detail(s,'1'),ink=detail(s,'70');
  assert.deepEqual(group.drawingExtensions,[flag,reference]);
  assert.deepEqual(picture.drawingExtensions,[shadow]);
  assert.deepEqual(group.operations,['word.setImageProperties']);
  const members=group.group.items[0].items;
  assert.deepEqual(members.map(m=>m.kind),['shape','picture','ink']);
  assert.equal(members[2].partPath,ink.objectPartPath);assert.deepEqual(members[2].model,ink.ink);
  assert.equal(members[2].modelId,'113');
  assert.deepEqual([members[2].x,members[2].y,members[2].width,members[2].height],[1120000,152400,2540000,812800]);
  for(const removal of [flag,reference,shadow]){
    const target=removal===shadow?'1':'109',before=detail(s,target);
    s.apply(command(removal,target));
    const after=detail(s,target);assert.ok(!after.drawingExtensions?.some(e=>e.kind===removal.kind));
    assert.ok(s.undo());assert.deepEqual(detail(s,target),before);
    assert.ok(s.redo());assert.deepEqual(detail(s,target),after);
    const saved=s.save(),cold=open(inputName,saved);
    intact(input,saved);
    assert.deepEqual(detail(cold,target),after);assert.deepEqual(detail(cold,'70'),ink);
    assert.deepEqual(detail(cold).group.items[0].items,members.slice(0,removal===flag?3:2));
  }
  assert.equal(detail(s).access,'read-only');
  const xml=strFromU8(unzipSync(s.save())[main]);
  assert.doesNotMatch(xml,/a14:(isCanvas|contentPart|shadowObscured)\b/u);
});
test('a marker belongs to exactly one correctly named extension and container',()=>{
  for(const alter of [
    s=>s.replace(canvasUri,'urn:wrong'),s=>s.replace('a14:isCanvas','a:isCanvas'),
    s=>s.replace('isCanvas val="1"','isCanvas'),s=>s.replace('isCanvas val="1"','isCanvas val="on"'),
    s=>s.replace('<a14:isCanvas val="1"/>','<a14:isCanvas val="true"><a:extLst/></a14:isCanvas>'),
    s=>s.replace('<a14:isCanvas val="1"/>','<a14:isCanvas val="true"/><a14:isCanvas val="1"/>'),
    s=>s.replace('<a14:isCanvas val="1"/>','<a14:isCanvas val="1" unexpected="opaque"/>'),
    s=>s.replace(/<a:ext uri="\{42C33886[^]*?<\/a:ext>/u,'$&$&'),
  ]){
    const s=build(alter);
    assert.deepEqual(detail(s).drawingExtensions,[reference]);
    reject(s,command(flag));
  }
  const s=build(t=>t.replace('a14:shadowObscured val="true"','a14:shadowObscured'));
  assert.deepEqual(detail(s,'1').drawingExtensions,[{...shadow,value:false}]);
  reject(s,command(shadow,'1'));reject(s,command(flag,'1'));reject(s,command(shadow));reject(s,command(flag,'70'));
  reject(s,{...command(flag),width:200});
  s.apply(command({...shadow,value:false},'1'));
  assert.equal(detail(s,'1').drawingExtensions,undefined);
});
test('reject malformed content or ambiguous identifiers, foreign and external relationships',()=>{
  const bad=[
    [s=>s.replace('bwMode="clr"','bwMode="invalid"')],
    [s=>s.replace('<a:off x="1120000"','<a:off x="bad"')],
    [s=>s.replace('<a14:cNvContentPartPr/>','<a14:cNvContentPartPr><a14:cpLocks noSelect="1"/></a14:cNvContentPartPr>')],
    [s=>s.replace('a14:cNvPr id="113"','a14:cNvPr id="x"')],
    [s=>s.replace('a14:contentPart r:id=','a14:contentPart id=')],
    [s=>s.replace('</a14:contentPart>','<a14:nvContentPartPr/></a14:contentPart>')],
    [s=>s.replace(/<a14:contentPart [^]*?<\/a14:contentPart>/u,'$&$&')],
    [undefined,t=>t.replace('/2006/customXml','/2006/relationships/image')],
    [undefined,t=>t.replace('Internal','External').replace('../customXml/tidal-ink.xml','https://invalid.example/tide.xml')],
    [undefined,t=>t.replace('tidal-ink.xml','absent.xml')],
  ];
  for(const args of bad){
    const s=build(...args);assert.deepEqual(detail(s).drawingExtensions,[flag]);
    reject(s,command(reference));
  }
  const s=build();
  reject(s,command({...reference,relationshipId:'rTidalInk'}));
  s.apply(command(reference));reject(s,command(reference));
});
