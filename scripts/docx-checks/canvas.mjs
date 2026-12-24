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
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const file='canvas.docx',path='word/document.xml';
const main={path,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
const read=s=>s.read({scope:'drawings',id:'1'}).word.item;
const items=s=>read(s).group.items[0].items;
const change=fields=>({kind:'word.setImageProperties',drawingId:'1',...fields});
const add=(geometry,x,y)=>({kind:'word.insertShape',geometry,width:72,height:45,canvasId:'1',horizontalOffset:x,verticalOffset:y});
const canvas=()=>{
  const s=open(file,Buffer.from(createBlankDocx()));
  s.apply({kind:'word.insertCanvas',placement:'floating',width:300,height:180,horizontalOffset:80,verticalOffset:90});
  return s;
};
const alter=(s,run)=>{
  const files=unzipSync(s.save());
  const xml=strFromU8(files[path]);
  const next=run(xml);
  assert.notEqual(next,xml);
  files[path]=strToU8(next);
  return open(file,Buffer.from(zipSync(files)));
};
test('empty DOCX canvas accepts native member geometry without creating extra body anchors',()=>{
  const s=canvas(),base=read(s);
  assert.equal(base.drawingKind,'word-canvas');assert.equal(base.access,'editable');
  assert.equal(items(s).length,0);
  s.apply(add('rect',10,14));s.apply(add('ellipse',130,90));
  const pair=items(s);
  assert.deepEqual(pair.map(i=>[i.modelId,i.geometry,i.x,i.y,i.width,i.height]),[
    ['2','rect',127000,177800,914400,571500],['3','ellipse',1651000,1143000,914400,571500]]);
  s.apply(change({width:320,height:205,horizontalOffset:112,verticalOffset:105}));
  assert.deepEqual(items(s),pair);
  const moved=read(s);assert.deepEqual([moved.width,moved.height,moved.horizontalOffset,moved.verticalOffset],[320,205,112,105]);
  s.apply({kind:'word.transformGroupMembers',drawingId:'1',drawingIds:['2'],operation:'move',deltaX:4200,deltaY:-1200});
  const edited=items(s);
  assert.deepEqual(edited[1],pair[1]);assert.deepEqual([edited[0].x,edited[0].y],[131200,176600]);
  assert.ok(s.undo());assert.deepEqual(read(s),moved);
  assert.ok(s.redo());assert.deepEqual(items(s),edited);
  const bytes=s.save(),files=unzipSync(bytes);
  const xml=strFromU8(files[path]);
  assert.equal(xml.match(/<wp:anchor\b/gu)?.length,1);
  assert.equal(xml.match(/<wsh:wsp\b/gu)?.length,2);
  assert.ok(!xml.includes('isCanvas'));
  const check=validateOoxmlSchema(new Map(Object.entries(files)),[main],'transitional');
  assert.equal(check.checkedParts,1);assert.deepEqual(check.issues,[]);
  assert.deepEqual(read(open(file,bytes)),read(s));
});
test('canvas rejects invalid local dimensions, stale addresses and container rotation atomically',()=>{
  const s=canvas();s.apply(add('rect',10,12));const before=read(s);
  for(const request of [add('rect',260,2),add('ellipse',1,-1),add('rect',0,NaN),{...add('rect',0,1),canvasId:'99'},
      change({rotation:90}),{kind:'word.ungroupShapes',drawingId:'1'}]){
    assert.throws(()=>s.apply(request));
    assert.deepEqual(read(s),before);
  }
  const locked=alter(s,xml=>xml.replace('locked="0"','locked="1"'));
  assert.throws(()=>locked.apply(add('ellipse',10,14)));
  assert.throws(()=>locked.apply(change({width:440})));
  assert.equal(items(locked).length,1);
});
test('new members precede the extension list and keep authored sibling identities',()=>{
  const s=canvas();s.apply(add('rect',9,2));
  const held=alter(s,xml=>xml.replace('</wpc:wpc>','<wpc:extLst><a:ext uri="urn:test:canvas"><v:data xmlns:v="urn:test" key="2"/></a:ext></wpc:extLst></wpc:wpc>'));
  held.apply(add('diamond',82,10));
  const saved=strFromU8(unzipSync(held.save())[path]);
  assert.ok(saved.indexOf('prst="diamond"')<saved.indexOf('<wpc:extLst>'));
  assert.match(saved,/urn:test:canvas/u);assert.match(saved,/key="2"/u);
  assert.deepEqual(items(held).map(o=>o.modelId),['2','3']);
});
