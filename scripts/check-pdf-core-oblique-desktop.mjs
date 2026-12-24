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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {join} from 'node:path';
import {tool,stage,page,editReady} from './check-pdf-core-metrics-desktop.mjs';

export const pdfCoreObliqueFixtures=['pdf-core-mokrew-k135-oblique-objects-20261214-25de.pdf'];
export const pdfCoreMasksFixtures=['pdf-42-native-image-filters-and-stencils.pdf'];

async function editor(ctx,file){
  const {host,activeDocument,hit,until,saveDocument,reopenSavedOffice,project,savedChecklistSamples,evaluate,ui,shot}=ctx;
  await editReady(ctx,file,1);
  const path=join(project,file),original=readFileSync(path),out=savedChecklistSamples??project;
  const query=async scope=>(await tool(ctx,'document_read',{id:await activeDocument(),
    pdf:{scope,page:1,limit:100,...(scope==='text'?{order:'drawing',glyphDetails:true}:{})}})).content.items;
  const text=()=>query('text');
  const objects=async type=>(await query('objects')).filter(i=>i.type===type);
  const apply=async edit=>{
    const id=await activeDocument();
    const {revision}=await host.runtime.dispatch('document.status',{id});
    return tool(ctx,'document_edit',{id,revision,edit});
  };
  async function painted(){
    const id=await activeDocument();
    const {revision}=(await tool(ctx,'document_read',{id,pdf:{scope:'text',page:1,limit:1}})).content;
    await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(revision))),
      '视图更新到 AST 版本 '+revision);
  }
  const history=async (label,ready)=>{
    await painted();
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await until(ready,label+'后读取当前 AST');
    await painted();
  };
  const persist=async name=>{
    await painted();
    await saveDocument();
    await reopenSavedOffice(file,page(1));
    const target=join(out,name+'.pdf');
    copyFileSync(path,target);
    await shot('pdf-core-'+name);
    return target;
  };
  const enter=async()=>{
    if(await evaluate('Boolean('+ui('button.document-mode[aria-label="编辑"]')+')'))
      await hit('编辑已保存副本','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui(stage(1)+' [data-office-pdf-text]')+')'),'重新进入编辑器');
  };
  return {objects,text,apply,history,persist,enter,out,unchanged:()=>assert.deepEqual(readFileSync(path),original)};
}

export async function checkPdfCoreObliqueDesktop(ctx){
  const {until,ui,evaluate,shot}=ctx;
  const {objects,text,apply,history,persist,enter,out,unchanged}=await editor(ctx,pdfCoreObliqueFixtures[0]);
  const words=async()=>(await text()).map(i=>i.text).join('\n');
  const both='FIRST ROW\nSECOND ROW',updated='FIRST ROW\nSECOND TWO',before=await words();
  assert.equal(before,'NEIGHBOR');
  await apply({operation:'appendText',pageNumber:1,x:260,y:330,fontSize:12,text:both,boxWidth:142});
  const complete=async value=>(await words())===before+'\n'+value;
  const block=async options=>apply({operation:'setTextBlockGeometry',pageNumber:1,target:(await text())[1].editTarget,...options});
  await history('撤销',async()=>await words()===before);
  await history('重做',()=>complete(both));
  const readings=[];
  for(const opts of [{dx:5,dy:8},{width:151},{scaleGlyphs:true,width:166.1},{rotationDelta:17}]){
    await block(opts);
    assert.ok(await complete(both));
    readings.push((await text()).slice(1).map(i=>[i.x,i.y,i.width]));
  }
  assert.deepEqual(readings[0].map(i=>i[2]),readings[1].map(i=>i[2]));
  assert.ok(Math.abs(readings[2][0][2]/readings[1][0][2]-1.1)<.0001);
  unchanged();
  await persist('rotated-block');
  assert.ok(await complete(both));
  const copied=await until(()=>evaluate(`(()=>{
    const root=${ui(stage(1)+' .pdf-text')};
    if(!root)return;
    const spans=[...root.querySelectorAll('span')];
    const part=text=>spans.find(s=>s.textContent===text)?.firstChild;
    const a=part('FIRST ROW'),b=part('SECOND ROW');
    if(!a||!b)return;
    const selection=getSelection(),range=document.createRange();
    range.setStart(a,0);range.setEnd(b,b.textContent.length);
    selection.removeAllRanges();selection.addRange(range);
    const clipboardData=new DataTransfer();
    const event=new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData});
    root.dispatchEvent(event);
    return {text:clipboardData.getData('text/plain'),handled:event.defaultPrevented};
  })()`),'选择重开的两行斜排文字');
  assert.equal(copied.handled,true);
  assert.equal(copied.text,both);
  await shot('pdf-core-rotated-selection');
  await evaluate('getSelection().removeAllRanges()');
  await enter();
  await block({text:updated});
  await history('撤销',()=>complete(both));
  await history('重做',()=>complete(updated));
  await persist('rotated-revised');
  assert.ok(await complete(updated));
  await enter();
  await apply({operation:'batch',edits:(await text()).slice(1).map(i=>({
    operation:'replaceText',pageNumber:1,target:i.editTarget,text:''}))});
  await history('撤销',()=>complete(updated));
  await history('重做',async()=>await words()===before);
  const image=async()=>(await objects('image'))[0].item;
  const item=await image(),p=item.editablePlacement;
  assert.equal(p.flipX,true);
  await apply({operation:'setImagePlacement',pageNumber:1,imageName:item.name,target:item.editTarget,
    x:p.x+5,y:p.y-5,width:p.width,height:p.height,rotation:p.rotation+11});
  const moved=(await image()).transform;
  await history('撤销',async()=>(await image()).transform[4]===item.transform[4]);
  await history('重做',async()=>(await image()).transform[4]===moved[4]);
  const paths=()=>objects('path');
  await apply({operation:'setVectorVertices',pageNumber:1,target:(await paths())[0].item.source,
    points:[30,80,80,188,140,30,200,100]});
  const clip=(await paths())[1].clipEffects[0];
  const change={operation:'setVectorVertices',pageNumber:1,target:clip.source,points:[300,80,80,80]};
  await assert.rejects(apply(change),/剪裁影响/u);
  await apply({...change,expectedAffected:clip.affected});
  await history('撤销',async()=>(await paths())[1].rect[2]===410);
  await history('重做',async()=>(await paths())[1].rect[2]===380);
  await persist('oblique-paths');
  const result=await paths(),placement=(await image()).editablePlacement;
  assert.equal(placement.flipX,true);
  assert.ok(Math.abs(placement.skewX-p.skewX)<.0001);
  assert.deepEqual((await image()).transform,moved);
  assert.deepEqual(result[0].item.points,[0,30,80,2,80,188,140,30,200,100]);
  assert.deepEqual(result[1].rect,[300,80,380,160]);
  assert.equal(await words(),before);
  writeFileSync(join(out,'oblique.json'),JSON.stringify({readings,copied,placement,moved,clip,rects:result.map(i=>i.rect)}));
}

export async function checkPdfCoreMasksDesktop(ctx){
  const {objects,apply,history,persist,out,unchanged}=await editor(ctx,pdfCoreMasksFixtures[0]);
  const images=async()=>(await objects('image')).map(i=>i.item);
  const initial=await images(),targets=[];
  const python=process.env.MOKREW_PDF_VERIFY_PYTHON??'python3';
  const dataBase64=execFileSync(python,['-c',`import sys
from PIL import Image
Image.new('RGB',(4,8),(0,0,255)).save(sys.stdout.buffer,format='PNG')`]).toString('base64');
  for(const name of ['Soft','Key','Explicit']){
    const current=await images();
    const index=current.findIndex(i=>i.name===name),item=current[index];
    await apply({operation:'replaceImageOccurrence',pageNumber:1,imageName:name,target:item.editTarget,
      mimeType:'image/png',dataBase64,fit:'preserve'});
    const check=async(w,h)=>{const i=(await images())[index];return i.width===w&&i.height===h;};
    await history('撤销',()=>check(item.width,item.height));
    await history('重做',()=>check(4,8));
    targets.push([index,name]);
  }
  unchanged();
  const saved=await persist('masks-reopened');
  const after=await images();
  assert.deepEqual(after.map(i=>i.transform),initial.map(i=>i.transform));
  const names=targets.map(([i])=>after[i].name);
  const result=JSON.parse(execFileSync(python,['-c',`import pikepdf,json,sys
with pikepdf.open(sys.argv[1],attempt_recovery=False) as d:
 assert not d.check_pdf_syntax()
 soft,key,explicit=[d.pages[0].Resources.XObject['/'+name] for name in sys.argv[2:]]
 assert all((i.Width,i.Height)==(4,8) for i in (soft,key,explicit))
 assert list(soft.SMask.read_bytes())==[0,128,255,0]
 assert list(key.SMask.read_bytes())==([0,0,255,255]*4+[255,255,0,0]*4)
 assert explicit.Mask.ImageMask
 print(json.dumps([list(m.read_bytes()) for m in (soft.SMask,key.SMask,explicit.Mask)]))`,saved,...names],{encoding:'utf8'}));
  writeFileSync(join(out,'masks.json'),JSON.stringify({targets,names,result}));
}
