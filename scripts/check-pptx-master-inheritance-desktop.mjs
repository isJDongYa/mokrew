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
import {typeInSlideShape} from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync,copyFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { masterPairFiles, makePair, inspectPair, masterAction } from './check-pptx-master-inheritance.mjs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
export { masterPairFiles };
const name=masterPairFiles[0];
const sha=data=>createHash('sha256').update(data).digest('hex');
const surface='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
export function preparePair(project){
  writeFileSync(join(project,name),makePair());
}

export async function checkMasterInheritance(ctx){
  const {host,activeDocument,tree,project,workspace,shot,resize,savedChecklistSamples,until,saveDocument,reopenSavedOffice}=ctx;
  const path=join(project,name);
  const g=pptxGuideDesktopDriver(ctx);
  const result={name,build:sha(readFileSync(join(tree,'tree-lock.json'))),input:sha(readFileSync(path)),events:[]};
  const append=(phase,detail)=>{
    result.events.push({phase,...detail});
    writeFileSync(join(savedChecklistSamples,'pair.json'),JSON.stringify(result,null,2)+'\n');
    console.log('Master',phase);
  };
  const invoke=async(name,args)=>{
    let r=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input:{...args,id:await activeDocument()}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource).toString('utf8'));
    assert.ok(r.ok,r.text.slice(0,260));
    return r.value??JSON.parse(r.text);
  };
  const session=async()=>host.runtime.tree.startById('mokrew.document.pptx').get(await activeDocument()).native;
  const inspect=async(phase,step)=>{
    const src=inspectPair(await session(),step),fonts=[];
    const {revision,cursor,dirty}=await g.status();
    for(const [i,page] of [1,7].entries()){
      const read=await invoke('document_read',{pptx:{scope:'layout',page,shapeId:'2',detail:true,characterLimit:32}});
      assert.equal(read.document.revision,revision);
      const box=read.content.pptx.boxes.items[0],font=box.fonts[0];
      assert.equal(font.requested,src[i].face);
      assert.equal(font.token,src[i].token);
      fonts.push({font,lines:box.lines.map(v=>v.bounds)});
    }
    if(step===1)assert.notEqual(fonts[0].font.family,fonts[1].font.family);
    else assert.deepEqual(fonts[0].lines,fonts[1].lines);
    append(phase,{step,src,fonts,revision,cursor,dirty});
    return fonts;
  };
  await resize(1520,950);
  await g.open(name);
  copyFileSync(path,join(savedChecklistSamples,'initial.pptx'));
  let base=await inspect('initial',0);
  for(const step of [1,2]){
    const previous=await activeDocument(),s=await session();
    const before=s.ast(),control=before.presentation.slides.find(v=>v.id==='261');
    const {revision,cursor}=await g.status();
    const command=masterAction(s,step===2);
    await invoke('document_edit',{command,revision,requestId:'master-'+step});
    await until(async()=>(await g.status()).cursor===cursor+1,'one master or override change');
    assert.equal(s.ast().presentation.slides.find(v=>v.id==='261'),control);
    const after=await inspect('apply-'+step,step);
    if(step===1)assert.deepEqual(after[1],base[1]);
    else assert.deepEqual(after[0],base[0]);
    await g.painted();
    await shot('pair-'+step);
    await g.history('撤销');
    await until(async()=>(await g.status()).cursor===cursor,'undo font change');
    assert.deepEqual(await inspect('undo-'+step,step-1),base);
    await g.history('重做');
    await until(async()=>(await g.status()).cursor===cursor+1,'redo font change');
    assert.deepEqual(await inspect('redo-'+step,step),after);
    await saveDocument();
    const file=step+'.pptx';
    copyFileSync(path,join(savedChecklistSamples,file));
    append('disk-'+step,{file,sha:sha(readFileSync(path))});
    await reopenSavedOffice(name,surface);
    assert.notEqual(await activeDocument(),previous);
    assert.equal((await g.status()).dirty,false);
    await g.edit();
    assert.deepEqual(await inspect('reopen-'+step,step),after);
    base=after;
  }
  if(process.env.MOKREW_PPTX_417_EDIT==='live-motion'){
    await typeInSlideShape(ctx,surface,'2','Inherited heading'.length,'2');
    await until(async()=>(await g.status()).dirty,'author title after changing inheritance');
    const text=await invoke('document_read',{pptx:{scope:'shape',page:1,shapeId:'2',detail:true}});
    assert.equal(text.content.pptx.shape.text,'Inherited heading2');
    const lines=await invoke('document_read',{pptx:{scope:'layout',page:1,shapeId:'2',detail:true}});
    assert.equal(lines.content.pptx.boxes.items[0].fonts[0].requested,'Georgia');
    append('continued',{text,lines});
    await shot('master-title-continued');
    await g.history('撤销');
    await until(async()=>!(await g.status()).dirty,'return to saved title');
    assert.deepEqual(await inspect('restored-title',2),base);
  }
}
