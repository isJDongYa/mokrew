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
import assert from 'node:assert/strict';
import { canvas } from './support/raster.mjs';
const { createCanvas } = canvas;
import {commands,fixture} from './support/commands.mjs';
import {sample,save} from './support/runtime.mjs';

const capture=async query=>({fields:(await query('fields')).items});
const field=(s,name)=>s.fields.find(f=>f.name===name);
const widget=(s,name)=>field(s,name).widgets[0];
const appearance=(s,name)=>widget(s,name).appearance.normal[0].ref;
const add=(name,y=165)=>({operation:'addFormField',fieldType:'text',name,pageNumber:1,x:40,y,width:120,height:25});
const fill=(fieldName,value)=>({operation:'setFormFieldValue',fieldName,value});
const action=(b,fieldName)=>({operation:'executeFormAction',fieldName,widgetId:widget(b,fieldName).id});
const imported=(...fieldNames)=>({operation:'importFormData',fieldNames,
  dataBase64:Buffer.from(sample('pdf-17-field-import.xfdf').toString().replace('South route','No such choice')).toString('base64')});
const scribble=createCanvas(76,30);
const ink=scribble.getContext('2d');
ink.lineWidth=3;
ink.strokeStyle='#216aa1';
ink.beginPath();ink.moveTo(5,25);ink.lineTo(21,4);ink.lineTo(28,19);ink.lineTo(65,5);ink.stroke();

const cases=[
  {id:'031',file:16,edit:add('station'),verify(a,b){
    const f=field(a,'station');
    assert.equal(f.type,'Tx');
    assert.equal(f.flags & 4096,0);
    assert.equal(f.widgets.length,1);
    const w=f.widgets[0];
    assert.deepEqual(w.rect,[40,140,160,165]);
    assert.ok(a.pages[0].notes.some(n=>n.id===w.id && n.subtype==='Widget'));
    assert.equal(a.fields.length,b.fields.length+1);
    for(const name of ['intake.reference','intake.route'])assert.deepEqual(field(a,name),field(b,name));
  }},
  {id:'032',file:16,async prepare({apply}) {
    await apply({...add('Step'),fieldType:'radio',options:['Night','Noon']});
    await apply(add('StepOther',110));
  },edit:b=>({operation:'deleteFormFields',fieldIds:[field(b,'Step').id]}),verify(a,b) {
    const removed=field(b,'Step').widgets;
    assert.equal(removed.length,2);
    assert.equal(field(a,'Step'),undefined);
    for(const w of removed)assert.ok(!a.pages.flatMap(p=>p.notes).some(n=>n.id===w.id));
    for(const name of ['StepOther','intake.reference','intake.route'])assert.deepEqual(field(a,name),field(b,name));
  }},
  {id:'034',file:73,prepare:({apply})=>apply({operation:'importPages',pageNumbers:[1],dataBase64:sample(fixture(89)).toString('base64')}),
   reject:b=>[[action(b,'cachedTotal'),/pushbutton/iu]],edit:b=>action(b,'ClearCode'),async verify(a,b,{query}) {
     for (const name of ['ClearCode','Intake.Code','Intake (2).Code']) {
       const [objectNumber,generationNumber]=field(a,name).ref.split(':').map(Number);
       const {value}=await query('object',{objectNumber,generationNumber});
       assert.equal(value.entries.Q,name==='ClearCode'?undefined:0);
     }
     assert.equal(field(b,'Intake.Code').value,'ORIGINAL-CODE');
     assert.equal(field(a,'Intake.Code').value,'ORIGINAL-DEFAULT');
     assert.equal(field(a,'Intake (2).Code').value,'RESERVED-CODE');
     assert.equal(field(a,'cachedTotal').value,'18.30');
     for(const n of ['quantity','rate','cachedTotal'])assert.deepEqual(field(a,n),field(b,n));
   }},
  {id:'035',file:17,edit:b=>({operation:'flattenFields',fieldIds:[field(b,'intake.manifestRef').id]}),verify(a,b) {
    assert.equal(field(a,'intake.manifestRef'),undefined);
    assert.ok(!a.pages[1].notes.some(n=>n.id===widget(b,'intake.manifestRef').id));
    assert.ok(a.pages[1].words.includes('RUN-200'));
    assert.deepEqual(field(a,'intake.route'),field(b,'intake.route'));
  }},
  {id:'036',file:17,async prepare({env,status}){
    const {id}=await status();
    const {content}=await env.send('document.preview',{id,view:'form-data-import-preview',dataBase64:imported().dataBase64});
    save('KM2-036-preview',content);
    assert.equal(content.ready,false);
    assert.equal(content.rows.find(f=>f.name==='destination').result,'invalid');
  },reject:()=>[[imported('intake.manifestRef','destination'),/choice|option|匹配|选项/iu]],
   edit:imported('intake.manifestRef'),verify(a,b){
     assert.equal(field(a,'intake.manifestRef').value,'RUN-787 & REVIEW');
     for(const f of b.fields)if(f.name!=='intake.manifestRef')assert.deepEqual(field(a,f.name),f);
   }},
  {id:'037',file:14,async prepare({apply}){
    await apply(fill('station','NB-499'));
    await apply(fill('inspection.memo','Dock 2'));
  },edit:{operation:'resetForm',fieldNames:['station']},verify(a,b,{ast}) {
    assert.equal(field(b,'station').value,'NB-499');
    assert.equal(field(a,'station').value,'NB-032');
    assert.equal(field(a,'inspection.memo').value,'Dock 2');
    assert.notEqual(appearance(a,'station'),appearance(b,'station'));
    if(ast){
      const object=ast.model.objects.get(appearance(a,'station').replace(':',' '));
      assert.match(Buffer.from(object.value.data).toString('latin1'),/NB-032|4e422d303332/iu);
    }
  }},
  {id:'039',file:14,edit:fill('shift','PM'),reject:()=>[[fill('shift','Unlisted'),/button|state|choice|option/iu]],verify(a,b) {
    assert.equal(field(b,'shift').value,'AM');
    assert.equal(field(a,'shift').value,'PM');
    assert.deepEqual(field(a,'shift').widgets.map(w=>w.appearanceState),['Off','PM']);
    for(const w of field(a,'shift').widgets)assert.ok(w.appearance.normal.some(p=>p.state===w.appearanceState));
  }},
  {id:'040',file:30,edit:b=>({operation:'setSignatureAppearance',fieldId:field(b,'OperationsApproval').id,
     widgetId:widget(b,'OperationsApproval').id,mimeType:'image/png',dataBase64:scribble.toBuffer('image/png').toString('base64')}),
   async verify(a,b,{bytes,query}) {
     assert.notEqual(appearance(a,'OperationsApproval'),appearance(b,'OperationsApproval'));
     assert.ok(!field(a,'OperationsApproval').value);
     assert.deepEqual(field(a,'InstrumentCertification'),field(b,'InstrumentCertification'));
     const report=await query('signatures');
     assert.ok(!report.items.some(s=>s.signed));
     if(bytes)assert.doesNotMatch(bytes.toString('latin1'),/\/ByteRange|\/adbe\.pkcs7/);
   }},
  {id:'041',file:'H',edit:{operation:'updateFormField',pageNumber:2,fieldId:'field:10:0',settings:{widgetId:'annot:10:0',
     style:{ink:[0,.5,.12],size:14,background:[1,.9,.7],border:[.1,.2,.9],width:2,line:'D'}}},
   verify(a,b) {
     const w=widget(a,'next');
     assert.match(field(a,'next').defaultAppearance,/14 Tf 0 0\.5 0\.12 rg/u);
     assert.equal(w.borderStyle.style,'D');
     assert.equal(w.borderStyle.width,2);
     assert.deepEqual(w.appearanceCharacteristics.borderColor,[.1,.2,.9]);
     assert.deepEqual(w.appearanceCharacteristics.backgroundColor,[1,.9,.7]);
     assert.notEqual(appearance(a,'next'),appearance(b,'next'));
   }}
];

commands('Field tree, live widgets, import policy, appearance and local actions',cases.map(c=>({capture,...c,id:'KM2-'+c.id})));
