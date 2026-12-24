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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve,basename} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync} from 'fflate';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

export const narrationFixtures=['regressions/xsd-vendor-transitions/ms-pptx-media-animation-attributes.pptx',
  'regressions/xsd-dml-media-build/media/gauge-tone.wav'];
const sha=data=>createHash('sha256').update(data).digest('hex');
const slidePart='ppt/slides/slide1.xml';
const open=async()=>{
  const runtime=join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js');
  return (await import(pathToFileURL(runtime))).createPptxDocumentSession;
};
const query=(slideId,shapeId)=>({view:'pptx-agent-ast',selector:{scope:'shape',slideId,shapeId}});
const inspect=({resourceId,sourceRelationshipId,narration,shapeNarration,playback})=>
  ({resourceId,sourceRelationshipId,narration,shapeNarration,timing:playback.narration});
const read=(doc,id,shapeId)=>inspect(doc.preview(query(id,shapeId)).pptx.shape.media);
const playback=(slideId,shapeId,values)=>({kind:'presentation.setMediaPlayback',slideId,shapeId,playback:values});
const edit=(doc,command)=>{
  const initial=doc.ast();
  doc.preflight(command);
  assert.strictEqual(doc.ast(),initial);
  assert.ok(doc.apply(command).changed);
  const result=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),initial);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),result);
};
async function prepare(file,tone){
  const source=readFileSync(file);
  const doc=(await open())(file,source);
  try{
    const slideId=doc.ast().presentation.slides[0].id;
    const original=read(doc,slideId,'91');
    assert.equal(original.timing,false);
    assert.equal(original.shapeNarration,true);
    assert.equal(original.narration,true);
    assert.throws(()=>doc.apply(playback(slideId,'90',{narration:true})),/audio/u);
    // The corpus reuses the original cue under both filenames. Give the
    // companion tone its own PCM samples in memory, retaining the WAV format.
    const background=readFileSync(tone);
    assert.equal(background.toString('ascii',36,40),'data');
    assert.equal(background.readUInt16LE(34),16);
    const rate=background.readUInt32LE(24);
    for(let i=44;i<background.length;i+=2) background.writeInt16LE(Math.round(2600*Math.sin(Math.PI*330*(i-44)/rate)),i);
    edit(doc,{kind:'presentation.addAudio',shapeId:'93',slideId,name:basename(tone),mimeType:'audio/wav',
      dataBase64:background.toString('base64'),bounds:{x:5200000,y:5400000,width:1300000,height:450000}});
    const bg=read(doc,slideId,'93');
    assert.equal(bg.narration,false);
    assert.notEqual(bg.resourceId,original.resourceId);
    const bytes=doc.serialize();
    const parts=unzipSync(bytes);
    const digests=Object.fromEntries([original,bg].map(({resourceId})=>[resourceId,sha(parts[resourceId])]));
    assert.equal(new Set(Object.values(digests)).size,2);
    assert.equal(digests[bg.resourceId],sha(background));
    assert.equal(digests[original.resourceId],sha(unzipSync(source)[original.resourceId]));
    writeFileSync(file,bytes);
    return {source:sha(source),prepared:sha(bytes),slideId,original,bg,digests};
  }finally{doc.close()}
}
function compare(bytes,initial,digests){
  const parts=unzipSync(bytes);
  for(const [part,hash] of Object.entries(digests))assert.equal(sha(parts[part]),hash);
  assert.deepEqual(Object.keys(parts).sort(),Object.keys(initial).sort());
  assert.deepEqual(Object.keys(parts).filter(part=>!Buffer.from(parts[part]).equals(initial[part])),[slidePart]);
  const xml=Buffer.from(parts[slidePart]).toString();
  return {sha256:sha(bytes),flags:Array.from(xml.matchAll(/<p15:isNarration\b[^>]* val="([^"]+)"/gu),m=>m[1]),
    timings:Array.from(xml.matchAll(/<p:audio\b[^>]* isNarration="([^"]+)"/gu),m=>m[1])};
}
async function run(fixtures,out){
  mkdirSync(out,{recursive:true});
  const file=join(out,'P237-background.pptx');
  writeFileSync(file,readFileSync(join(fixtures,narrationFixtures[0])));
  const input=await prepare(file,join(fixtures,narrationFixtures[1]));
  const {slideId,original,bg,digests}=input;
  const initial=unzipSync(readFileSync(file));
  const session=await open(),doc=session(file,readFileSync(file));
  const outputs=[];
  try{
    assert.deepEqual(read(doc,slideId,'91'),original);
    const second=read(doc,slideId,'93');
    assert.equal(second.resourceId,bg.resourceId);
    assert.equal(second.narration,false);
    for(const [target,settings] of [['91',{volume:18}],['91',{narration:false}],['91',{narration:true}],
      ['93',{narration:true}],['93',{narration:false}]]){
      const other=target==='91'?'93':'91';
      const prior=read(doc,slideId,other);
      edit(doc,playback(slideId,target,settings));
      assert.deepEqual(read(doc,slideId,other),prior);
      const now=read(doc,slideId,target);
      if(settings.narration!==undefined){
        assert.equal(now.shapeNarration,settings.narration);
        assert.equal(now.timing,settings.narration);
      }else assert.deepEqual(now,original);
      for(const archiveMode of ['incremental','full']){
        const path=join(out,'narration-'+outputs.length+'.pptx');
        writeFileSync(path,doc.serialize({archiveMode}));
        const bytes=readFileSync(path),proof=compare(bytes,initial,digests);
        const cold=session(path,bytes);
        try{
          assert.deepEqual(read(cold,slideId,target),now);
          assert.deepEqual(read(cold,slideId,other),prior);
          const checks=[];
          for(const edition of process.env.MOKREW_OOXML_2026_SCHEMA_DIR?['ecma-2016','iso-2026']:['ecma-2016']){
            const result=await cold.validateSchema({part:slidePart,edition});
            assert.equal(result.invalidParts,0,JSON.stringify(result.issues.slice(0,1)));
            checks.push(edition);
          }
          outputs.push({target,settings,archiveMode,now,unchanged:prior,checks,...proof});
        }finally{cold.close()}
      }
    }
    writeFileSync(join(out,'narration.json'),JSON.stringify({build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),input,outputs},null,2)+'\n');
    console.log('PPTX narration, background audio, targeted edits and cold writes',outputs.length);
  }finally{doc.close()}
}
if(pathToFileURL(resolve(process.argv[1])).href===import.meta.url)await run(...process.argv.slice(2));

export async function checkPptxNarration(context){
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}=context;
  const name=basename(narrationFixtures[0]),file=join(project,name);
  const input=await prepare(file,join(project,basename(narrationFixtures[1])));
  const initial=unzipSync(readFileSync(file)),g=pptxGuideDesktopDriver(context);
  const read=async id=>inspect((await host.runtime.dispatch('document.preview',{id:await activeDocument(),...query(input.slideId,id)})).content.pptx.shape.media);
  const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const ribbon='.document-ribbon:not([hidden])';
  const button=ribbon+' button[aria-label="标记为旁白"]:not(:disabled)';
  const choose=async(id,state)=>{
    await hit('select audio '+id,page+' [data-slide-shape="'+id+'"]');
    await hit('open audio controls',ribbon+' [role=tab][data-office-tab="media"]');
    await g.wait(button,'audio narration button mounted');
    assert.equal(await evaluate(ui(button)+'.getAttribute("aria-pressed")'),String(state));
  };
  const outputs=[];
  await resize(1660,1020);
  await openOffice(name,page);
  await g.edit();
  const background=await read('93');
  assert.equal(background.narration,false);
  assert.deepEqual(await read('91'),input.original);
  for(const value of [false,true]){
    await choose('91',!value);
    await hit('toggle the selected narration',button);
    for(const [action,expected] of [['apply',value],['撤销',!value],['重做',value]]){
      if(action!=='apply')await g.history(action);
      await until(async()=> (await read('91')).narration===expected,action+' audio flag');
      await g.painted();
      assert.deepEqual(await read('93'),background);
    }
    await saveDocument();
    const bytes=readFileSync(file);
    const evidence=compare(bytes,initial,input.digests);
    await reopenSavedOffice(name,page);
    await g.edit();
    const current=await read('91');
    assert.equal(current.shapeNarration,value);
    assert.equal(current.timing,value);
    assert.equal(current.resourceId,input.original.resourceId);
    assert.deepEqual(await read('93'),background);
    await choose('93',false);
    await choose('91',value);
    await shot('pptx-audio-narration-'+value);
    outputs.push({...evidence,current,background});
    writeFileSync(join(savedChecklistSamples,'narration-'+value+'.pptx'),bytes);
  }
  writeFileSync(join(savedChecklistSamples,'narration-desktop.json'),JSON.stringify({input,outputs},null,2)+'\n');
  passed('PPTX-narration-and-independent-background-audio');
  await toggleMax(false);
}
