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
import { createHash } from 'node:crypto';
import { existsSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';
import { playbackSamples } from './check-pptx-playback-revisions-desktop.mjs';
import { chooseLocal } from './check-pptx-review-extensions-desktop.mjs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

export { playbackSamples };
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const panel='.office-slide-comparison[open]';

export async function checkOutputOrigins(ctx){
  const {host,workspace,project,tree,savedChecklistSamples:out,activeDocument,resize,until,hit,
    ui,evaluate,shot,reopenSavedOffice}=ctx;
  const g=pptxGuideDesktopDriver(ctx);
  const name=basename(playbackSamples[0]),path=join(project,name),raw=readFileSync(path);
  const target=join(project,'Inspection page 2.png');
  const report={name,original:digest(raw),build:digest(readFileSync(join(tree,'tree-lock.json'))),steps:[]};
  const append=(step,result)=>{
    report.steps.push({step,...result});
    writeFileSync(join(out,'sources.json'),JSON.stringify(report,null,2)+'\n');
    console.log('Origins',step);
  };
  await resize(1630,1000);
  await g.open(name);
  const id=await activeDocument();
  const engine=host.runtime.tree.startById('mokrew.document.pptx');
  const owner=host.runtime.tree.startById('mokrew.documents');
  const state=async()=>{
    const {cursor,revision,version,dirty,historyNode,savedNode}=await g.status();
    const entry=owner.store.read().documents.find(v=>v.id===id);
    return {cursor,revision,version,dirty,historyNode,savedNode,path:entry.path,
      history:digest(JSON.stringify(entry.history)),source:digest(readFileSync(path)),mtime:String(statSync(path,{bigint:true}).mtimeNs)};
  };
  const request=(op,input)=>host.runtime.dispatch('document.'+op,{workspace:workspace.id,id,...input});
  const read=async(disk=false)=>{
    let r=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name:'document_read',
      input:{...(disk?{path}:{id:await activeDocument()}),pptx:{scope:'slide',page:2,detail:true}}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource));
    assert.ok(r.ok,r.text.slice(0,200));
    const {content,document}=r.value??JSON.parse(r.text);
    const {slide,shapes}=content.pptx;
    assert.equal(slide.slideId,'257');
    return {snapshot:content.snapshot,revision:document.revision,slideId:slide.slideId,
      origin:document.readSource,titles:shapes.items.map(x=>x.text).filter(Boolean)};
  };
  const edit=async command=>{
    const before=await state();
    await request('command',{revision:before.revision,command});
    await until(async()=>(await g.status()).cursor===before.cursor+1,'the next slide history entry');
    await g.painted();
  };
  const history=async(label,cursor)=>{
    await g.history(label);
    await until(async()=>(await g.status()).cursor===cursor,label);
    await g.painted();
  };
  const original=await read();
  assert.ok(original.titles.includes('Service archive'));
  await edit({kind:'document.batch',commands:[
    {kind:'presentation.replaceText',slideId:'257',search:'Service archive',replacement:'Local archive 417'},
    {kind:'presentation.replaceImage',slideId:'257',shapeId:'5',imageResourceId:'ppt/media/image5.png'},
  ]});
  await history('撤销',0);
  assert.deepEqual((await read()).titles,original.titles);
  await history('重做',1);
  const before=await state(),root=engine.get(id).native.ast();
  assert.equal(before.source,report.original);
  const disk=await read(true),live=await read();
  assert.deepEqual(disk.titles,original.titles);
  assert.ok(live.titles.includes('Local archive 417'));
  assert.notEqual(live.snapshot,disk.snapshot);
  const view='presentation-import-source';
  const compare=async fields=>(await request('preview',{view,...fields})).content;
  const {sourceToken,comparison}=await compare({dataBase64:raw.toString('base64'),reviewComparison:true});
  append('comparison',{before,original,disk,live,comparison});
  assert.equal(comparison.baseline.snapshot,'import@'+sourceToken);
  assert.equal(comparison.current.snapshot,live.snapshot);
  const images=comparison.differences.items.filter(x=>x.kind==='resource-content');
  const row=images.find(x=>x.slideId==='257'&&x.previousSlideId==='257'&&x.shapeId==='5'&&x.field==='resourceId');
  assert.ok(row);
  const previous=await compare({sourceToken,resource:row.before.resource});
  const active=await request('resource',{resource:row.after.resource,revision:before.revision});
  const sourceBytes=Buffer.from(previous.base64,'base64'),activeBytes=Buffer.from(active.base64,'base64');
  assert.equal(digest(sourceBytes),row.before.sha256);
  assert.equal(digest(activeBytes),row.after.sha256);
  assert.notDeepEqual(activeBytes,sourceBytes);
  assert.equal(digest(unzipSync(raw)[row.before.resource]),row.before.sha256);
  for(const [file,bytes]of [['previous.png',sourceBytes],['active.png',activeBytes]])writeFileSync(join(out,file),bytes);
  await compare({sourceToken,release:true});
  await assert.rejects(compare({sourceToken,resource:row.before.resource}),/expired/u);
  await g.tab('审阅');
  await g.tool('文档比对');
  await chooseLocal(ctx,path);
  await g.wait(panel,'display changes against the unmodified file');
  const text=await evaluate(ui(panel)+'.innerText');
  append('dialog',{text});
  assert.ok(text.includes('Service archive')&&text.includes('Local archive 417'));
  await shot('compare-live-with-original');
  await hit('return to the source',panel+' header button');
  await until(()=>evaluate('!'+ui(panel)),'dismiss comparison');
  assert.deepEqual(await state(),before);
  assert.equal(root,engine.get(id).native.ast());
  const draw=async version=>{
    const page=await engine.project(id,{view:'pptx-agent-page',
      selector:{snapshot:version.snapshot,page:2,width:960,compareSaved:true}},new AbortController().signal);
    assert.equal(page.snapshot,version.snapshot);
    assert.equal(page.metadata.page,2);
    assert.ok(page.metadata.comparison.changedPixels>0);
    const clean=await engine.project(id,{view:'pptx-agent-page',
      selector:{snapshot:version.snapshot,page:2,width:960}},new AbortController().signal);
    assert.equal(clean.snapshot,page.snapshot);
    assert.equal(clean.metadata.comparison,undefined);
    assert.notEqual(digest(page.bytes),digest(clean.bytes));
    writeFileSync(join(out,'comparison-'+version.revision+'.png'),page.bytes);
    return {bytes:Buffer.from(clean.bytes),snapshot:clean.snapshot,metadata:page.metadata};
  };
  const output=(p,version,image)=>request('save',{copy:'pptx-output',path:p,revision:version.revision,base64:image.bytes.toString('base64')});
  const first=await draw(live);
  assert.equal(existsSync(target),false);
  assert.deepEqual(await state(),before);
  const copy=join(project,'First preview.png');
  const imageReceipt=await output(copy,before,first);
  assert.deepEqual(readFileSync(copy),first.bytes);
  assert.deepEqual(await state(),before);
  assert.equal(root,engine.get(id).native.ast());
  writeFileSync(join(out,'first.png'),first.bytes);
  append('isolated',{source:before,metadata:first.metadata,snapshot:first.snapshot,sha:digest(first.bytes),imageReceipt});
  await edit({kind:'presentation.replaceText',slideId:'257',search:'Local archive 417',replacement:'Current room 418'});
  await history('撤销',1);
  assert.deepEqual((await read()).titles,live.titles);
  await history('重做',2);
  assert.equal((await read(true)).origin,disk.origin);
  const latest=await read(),pending=await state();
  assert.ok(latest.titles.includes('Current room 418'));
  assert.equal(pending.source,report.original);
  assert.notEqual(latest.snapshot,live.snapshot);
  await assert.rejects(output(target,before,first),/原稿已变更/u);
  assert.equal(existsSync(target),false);
  const second=await draw(latest);
  assert.notEqual(digest(first.bytes),digest(second.bytes));
  assert.deepEqual(await state(),pending);
  append('ready',{pending,latest,metadata:second.metadata,snapshot:second.snapshot,sha:digest(second.bytes)});
  const [picture,saved]=await Promise.all([output(target,pending,second),request('save',{revision:pending.revision})]);
  const done=await state();
  const page=readFileSync(target),fresh=readFileSync(path);
  append('published',{picture,saved:{path:saved.path,version:saved.version,revision:saved.revision},done});
  assert.deepEqual(page,second.bytes);
  assert.equal(picture.path,target);
  assert.equal(saved.path,path);
  assert.equal(saved.version,done.version);
  assert.notEqual(picture.version,saved.version);
  assert.equal(done.dirty,false);
  assert.notEqual(done.source,report.original);
  for(const key of ['path','history','cursor','historyNode'])assert.equal(done[key],pending[key]);
  writeFileSync(join(out,'second.png'),page);
  writeFileSync(join(out,'updated.pptx'),fresh);
  assert.deepEqual(readFileSync(copy),first.bytes);
  const parts=unzipSync(fresh);
  const slideXml=Buffer.from(parts['ppt/slides/slide2.xml']).toString('utf8');
  assert.match(slideXml,/Current room 418/u);
  assert.ok(!slideXml.includes('Service archive')&&!slideXml.includes('Local archive 417'));
  assert.ok(Object.entries(parts).some(([k,v])=>k.startsWith('ppt/media/')&&digest(v)===row.after.sha256));
  await reopenSavedOffice(name,'.document-body .slide-surface[data-document-page="1"]:not([hidden])');
  const id2=await activeDocument();
  assert.notEqual(id2,id);
  const cold=await read();
  assert.deepEqual(cold.titles,latest.titles);
  const rendered=await engine.project(id2,{view:'pptx-agent-page',selector:{snapshot:cold.snapshot,page:2,width:960}},new AbortController().signal);
  assert.equal(digest(rendered.bytes),digest(second.bytes));
  assert.equal((await g.status()).dirty,false);
  await shot('published-cold');
  append('cold',{cold,sha:digest(rendered.bytes),source:digest(readFileSync(path))});
}
