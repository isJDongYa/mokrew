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
const checkFiles = documentCheck('docx', 'control-pictures');
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const input=checkFiles.fixtures;
const bytes=file=>readFileSync(join(input,file));
const book='docx-01-operations-handbook.docx',release='docx-39-west-reach-calibration-release.docx';
const picture=unzipSync(bytes('docx-23-valve-marker-pictures.docx'))['word/media/image1.png'];
const icon=unzipSync(bytes(release))['word/media/calibration-seal.png'];
const control=s=>s.read({scope:'controls',limit:90}).word.items.find(c=>c.type==='picture');
const images=s=>s.read({scope:'drawings',limit:100}).word.items;
const main='word/document.xml',body={path:main,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
const replace={kind:'word.replaceImage',mimeType:'image/png',fileName:'marker.png',base64:Buffer.from(picture).toString('base64')};
for(const file of [book,release])test('Picture control keeps its frame and identity through fill and locking '+file,()=>{
  const s=open(file,bytes(file));
  const ids=images(s).map(d=>d.id);
  if(file===book)s.apply({kind:'word.insertContentControl',title:'Insert',value:'',controlType:'picture',showingPlaceholder:true,
    width:80,height:48,mimeType:'image/png',fileName:'sample.png',base64:Buffer.from(icon).toString('base64'),afterParagraphId:'word:para:E0000004'});
  const drawing=file===book?images(s).find(d=>!ids.includes(d.id)):images(s)[0];
  const initial=control(s);assert.equal(!!initial.showingPlaceholder,file===book);
  const options={kind:'word.updateContentControlOptions',contentControlId:initial.id};
  s.apply({...options,tag:'Gate control'});
  const fill={...replace,drawingId:drawing.id,crop:{left:0,top:2,right:0,bottom:2}};
  const base=control(s),original=s.ast();
  assert.throws(()=>s.apply({...fill,crop:{...fill.crop,top:99}}));assert.strictEqual(s.ast(),original);
  s.apply(fill);assert.equal(control(s).showingPlaceholder,undefined);
  assert.ok(s.undo());assert.deepEqual(control(s),base);assert.ok(s.redo());
  const output=s.save(),parts=unzipSync(output),cold=open(file,output);
  const active=control(cold),image=images(cold).find(p=>p.id===drawing.id);
  assert.equal(active.id,initial.id);assert.equal(active.tag,'Gate control');assert.equal(active.title,initial.title);
  assert.equal(active.showingPlaceholder,undefined);assert.deepEqual(parts[image.resourceId],picture);
  assert.notEqual(image.resourceId,drawing.resourceId);assert.ok(!parts[drawing.resourceId]);
  assert.match(strFromU8(parts[main]),/<a:srcRect[^>]* t="2000"[^>]* b="2000"/u);
  const validate=parts=>validateOoxmlSchema(new Map(Object.entries(parts)),[body],'transitional').issues;
  assert.deepEqual(validate(parts),validate(unzipSync(bytes(file))));
  cold.apply({...options,contentLocked:true});
  const locked=cold.ast();
  for(const command of [{...fill,fileName:'retry.png',base64:Buffer.from(icon).toString('base64')},
    {kind:'word.setImageProperties',drawingId:drawing.id,width:200}]){
    assert.throws(()=>cold.apply(command));assert.strictEqual(cold.ast(),locked);
  }
  const after=open(file,cold.save());assert.equal(control(after).lock,'content');
  assert.equal(images(after).find(d=>d.id===drawing.id).resourceId,image.resourceId);
  after.close();cold.close();s.close();
});
