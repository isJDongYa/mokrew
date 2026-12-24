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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {select,open,source} from '../docx-session-command.mjs';
import {book,command,properties,modelCopy,verifyModel,checkModel,findModel,modelState,poster,standalone} from '../docx-model-object.mjs';

for(const missing of [false,true]){
  select('drawing-model','D109',missing?'poster':'local',()=>({
    command,archive:true,invalid:[
      {...command,drawingId:'1'},{...command,width:90},{...command,removeDrawingExtension:null},
      ...[{uri:'urn:survey:track'},{length:'2s'},{count:1},{name:'Expand'},{auto:true}].map(v=>
        ({...command,removeDrawingExtension:{...properties,...v}})),
    ],
    async read({w,ui,query}){
      const {item}=await query('drawings',{id:'73'});
      const state=modelState(findModel(w));
      assert.deepEqual(state,modelState(findModel(ui)));
      assert.deepEqual(state,modelState(item));
      assert.equal(item.objectKind,'model3d');
      assert.deepEqual(item.operations,state.drawingExtensions.length?['word.setImageProperties']:[]);
      return state;
    },
    verify(a,b){
      checkModel(a.value,missing,false);checkModel(b.value,missing,true);
      return {removed:a.value.drawingExtensions,retained:b.value};
    },
    inspect:verifyModel,
  }),bytes=>modelCopy(bytes,{missing}));
}

const sourceBytes=readFileSync(join(source,book[0]));
test('A live model and an absent model both keep the same raster and image branch',async()=>{
  const validate=async session=>{
    const result=await session.validateSchema(undefined,'word/document.xml');
    assert.equal(result.checkedParts,1);assert.equal(result.issueCount,0);
  };
  for(const missing of [false,true]){
    const input=modelCopy(sourceBytes,{missing}),s=open(book[0],input);
    try {
      const state=()=>modelState(findModel(s.ast().word));
      await validate(s);checkModel(state(),missing,false);
      assert.deepEqual(s.apply(command).changedParts,['word/document.xml']);
      checkModel(state(),missing,true);assert.throws(()=>s.apply(command));
      assert.ok(s.undo());checkModel(state(),missing,false);
      assert.ok(s.redo());checkModel(state(),missing,true);
      const bytes=s.save();verifyModel(bytes,input);
      const cold=open(book[0],bytes);
      try{await validate(cold);checkModel(modelState(findModel(cold.ast().word)),missing,true)}finally{cold.close()}
      assert.equal(s.state().format,'docx');
    } finally{s.close()}
  }
});
test('Animation and poster identifiers resolve within the embedded model',()=>{
  for(const [options,status,posterStatus] of [
    [{edit:s=>s.replace('animId="1"','animId="2"')},'unknown-index','matched'],
    [{edit:s=>s.replace('animId="0"','animId="5"')},'matched','unknown-index'],
    [{model:m=>m.animations[1].channels[0].target.node=2},'invalid-channel','matched'],
    [{model:m=>m.animations[1].samplers[0].output=2.1},'invalid-channel','matched'],
    [{model:m=>m.bufferViews[2].byteLength=1},'matched','invalid-channel'],
    [{relationship:r=>r.replace('/relationships/model3d','/relationships/image')},'missing-model','missing-model'],
    [{relationship:r=>r.replace('Target="media/survey.glb"','TargetMode="External" Target="urn:missing"')},'missing-model','missing-model'],
  ]){
    const input=modelCopy(sourceBytes,options),s=open(book[0],input);
    try{
      const obj=findModel(s.ast().word);
      assert.equal(obj.resourceId,poster);
      assert.equal(obj.model3d.embeddedAnimation.status,status);
      assert.equal(obj.model3d.posterFrame.status,posterStatus);
      s.apply(command);verifyModel(s.save(),input);
    }finally{s.close()}
  }
});
test('Only a selected top-level animation extension with legal properties can be removed',()=>{
  for(const edit of [
    s=>s.replace('noSelect="0"','noSelect="1"'),
    s=>s.replace('Requires="am"','xmlns:z="urn:unknown" Requires="z"'),
    s=>s.replace('uri="http://schemas.microsoft.com/office/drawing/2017/model3d"','uri="urn:another"'),
    s=>s.replace(standalone,standalone+standalone),s=>s.replace(standalone,''),
    s=>s.replace('fov="2160000"','fov="10800001"'),s=>s.replace('auto="0"','auto="11"'),
    s=>s.replace('count="3"','count="-1"'),s=>s.replace('length="1.5s"','length="1sec"'),
    s=>s.replace('offset="125ms"','offset="4day"'),
    s=>s.replace(standalone,standalone.replaceAll('an:','ma:')),
    s=>s.replace('<an:extLst/>','<an:unknown/>'),
  ]){
    const input=modelCopy(sourceBytes,{edit}),s=open(book[0],input);
    try {
      const before=s.ast();assert.throws(()=>s.apply(command),String(edit));assert.equal(s.ast(),before);
      assert.equal(s.state().format,'docx');
    }finally{s.close()}
  }
});
test('Tracked changes and enforced document restrictions block animation edits',()=>{
  for(const control of [{kind:'word.setTrackChanges',enabled:true},
    {kind:'word.setDocumentProtection',protection:{edit:'readOnly',enforcement:true,formatting:false}}]){
    const s=open(book[0],modelCopy(sourceBytes));
    try {
      s.apply(control);const before=s.ast();
      assert.throws(()=>s.apply(command));assert.equal(s.ast(),before);
      checkModel(modelState(findModel(s.ast().word)),false,false);
    }finally{s.close()}
  }
});
