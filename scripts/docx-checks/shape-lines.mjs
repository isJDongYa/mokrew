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
import {strFromU8,unzipSync} from 'fflate';
const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { isDrawingLinePreset,fitDrawingLine } = await installed('document/dist/drawing/drawing-line.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
const file='drawing.docx';
const path='word/document.xml';
const main={path,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
const read=s=>s.read({scope:'drawings',id:'1'}).word.item;
const shapes=['line','lineInv','straightConnector1','bentConnector2','bentConnector3','bentConnector4','bentConnector5',
  'curvedConnector2','curvedConnector3','curvedConnector4','curvedConnector5'];
test('endpoint tools admit only DrawingML lines and unbound connector presets',()=>{
  for(const name of shapes)assert.ok(isDrawingLinePreset(name),name);
  for(const other of [null,'arc','rect','lineArrow','straightConnector2','bentConnector1','curvedConnector6','lineInv2'])
    assert.ok(!isDrawingLinePreset(other));
  for(const x of [-1,1])for(const y of [-1,1])for(const inverse of [true,false]){
    const result=fitDrawingLine({x:0,y:0},{x:x*70,y:y*90},inverse);
    assert.deepEqual(result.bounds,{x:Math.min(x*70,0),y:Math.min(y*90,0),width:70,height:90});
    assert.equal(result.flipHorizontal,x<0);assert.equal(result.flipVertical,inverse?y>0:y<0);
  }
});
for(const geometry of shapes)test('DOCX '+geometry+' direction and line end survive resize, history and reopen',()=>{
  const s=open(file,Buffer.from(createBlankDocx()));
  s.apply({kind:'word.insertShape',geometry,width:100,height:.1,flipH:true,tailEnd:'triangle',
    placement:'floating',horizontalOffset:50,verticalOffset:20});
  const before=read(s);
  assert.equal(before.drawingKind,'shape');
  assert.equal(before.tailEnd.type,'triangle');
  assert.equal(before.height,.1);assert.equal(before.flipH,true);
  assert.equal(before.canEditShapeText,undefined);
  assert.throws(()=>s.apply({kind:'word.setImageProperties',drawingId:'1',shapeText:'不可附加'}));
  s.apply({kind:'word.setImageProperties',drawingId:'1',width:56,height:89,flipH:false,flipV:true});
  const after=read(s);
  assert.equal(after.geometry,geometry);
  assert.equal(after.flipH,undefined);assert.equal(after.flipV,true);
  assert.notDeepEqual(after.geometryDetail.paths,before.geometryDetail.paths);
  assert.ok(s.undo());assert.deepEqual(read(s),before);
  assert.ok(s.redo());assert.deepEqual(read(s),after);
  const bytes=s.save(),files=unzipSync(bytes),xml=strFromU8(files[path]);
  assert.equal(xml.match(/<a:tailEnd type="triangle"/gu)?.length,1);
  assert.match(xml,/<a:xfrm flipV="1">/u);
  const check=validateOoxmlSchema(new Map(Object.entries(files)),[main],'transitional');
  assert.equal(check.checkedParts,1);assert.deepEqual(check.issues,[]);
  const cold=open(file,bytes);assert.deepEqual(read(cold),after);
  cold.close();s.close();
});
test('line-only edits leave closed shapes and invalid marker types untouched',()=>{
  const s=open(file,Buffer.from(createBlankDocx()));
  const before=s.serialize();
  for(const fields of [{geometry:'line',tailEnd:'unknown'},{geometry:'ellipse',flipV:true},{geometry:'rect',tailEnd:'triangle'}]){
    assert.throws(()=>s.apply({kind:'word.insertShape',...fields}));
    assert.deepEqual(s.serialize(),before);
  }
  s.close();
});
