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
// Check read-only requests on the mounted document and its live AST.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {copyFileSync, readFileSync, statSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';

const sha = value => createHash('sha256').update(value).digest('hex');
const fileHash = file => sha(readFileSync(file));
const controls = {
  docx: ['mokrew-docx-visual-locked-picture-anchor-20261210-01.docx','word/media/image2.png'],
  xlsx: ['xlsx-visual-094-alpha-hit-routing-20261211.xlsx','xl/media/image1.png'],
  pptx: ['pptx-24-picture-colour-and-luminance.pptx','ppt/media/image.png'],
};

export async function checkSessionDesktop(ctx, options) {
  const {host, project, openOffice, activeDocument, resize, evaluate, ui, until, shot, valueOf, tree} = ctx;
  const {name, surface, scope={}, query, show, initial} = options;
  const target = join(project, name);
  const original = fileHash(target);
  const report = {name,original,build:fileHash(join(tree,'tree-lock.json')),steps:[]};
  const output = ctx.savedChecklistSamples;
  const note = (stage, data) => {
    report.steps.push({stage,...data});
    writeFileSync(join(output,'reads.json'),JSON.stringify(report,null,2)+'\n');
    console.log('Reads', stage);
  };
  await resize(1620,970);
  await openOffice(name,surface);
  const id = await activeDocument();
  const runtime = host.runtime;
  const workspace = ctx.workspace?.id ?? (await runtime.dispatch('document.status',{id,...scope})).workspaceId;
  const call = (op,args={}) => runtime.dispatch('document.'+op,{...scope,workspace,id,...args});
  const invoke = async (name,input) => {
    let result = await runtime.dispatch('tool.invoke',{...scope,workspace,name,input});
    if (result.detailResource) result = JSON.parse(runtime.resources.bytes(result.detailResource));
    assert.equal(result.ok,true,result.text);
    return result;
  };
  const {format} = await call('status');
  const owner = runtime.tree.startById('mokrew.documents');
  const engine = runtime.tree.startById('mokrew.document.'+format);
  const state = async (doc, file) => {
    const {revision,binding,historyNode,savedNode,dirty,cursor,version} = await call('status',{id:doc});
    const entry = owner.store.read().documents.find(d => d.id===doc);
    return {revision,binding,historyNode,savedNode,dirty,cursor,version,history:sha(JSON.stringify(entry.history)),
      disk:fileHash(file),mtime:String(statSync(file,{bigint:true}).mtimeNs)};
  };
  await show(initial);
  const before = await state(id,target);
  const root = engine.get(id).native.ast();
  assert.equal(before.disk,original);
  note('initial',{before});
  if (format === 'pdf') {
    await ctx.call('Emulation.setDeviceMetricsOverride',{width:1620,height:970,deviceScaleFactor:2,mobile:false});
    await valueOf('.document-reading-controls:not([hidden]) input[data-zoom]','400%');
    await until(()=>evaluate('Boolean('+ui('.pdf-stage[data-page="1"] canvas.pdf-page-tile')+')'),'PDF title tiles');
    await evaluate(ui('.pdf-stage[data-page="1"] .pdf-text span')+'.scrollIntoView({block:"center",inline:"center"})');
    await until(()=>evaluate('Boolean('+ui('.pdf-stage[data-page="1"] .pdf-page-tiles canvas')+')'),'scrolled title tiles');
    note('viewport',{ratio:await evaluate('devicePixelRatio'),zoom:await evaluate(ui('.pdf-zoom-status')+'.textContent')});
  }
  const selectors = {
    docx:[surface+' p[data-paragraph]'],
    xlsx:['td[data-cell="A1"]','td[data-cell="B1"]'],
    pptx:[surface+' [data-slide-text-object="slide:2"]'],
    pdf:['.pdf-stage[data-page="1"] .pdf-text span'],
  }[format];
  const measure = () => evaluate(`(() => {
    const result = [], elements=[${selectors.map(x=>ui(x)).join(',')}];
    for (const e of elements) {
      if (!e) return null;
      const runs=[];
      const walker=document.createTreeWalker(e, NodeFilter.SHOW_TEXT);
      for (let node=walker.nextNode();node;node=walker.nextNode()) {
        const parent=node.parentElement;
        if (!parent) continue;
        const style=getComputedStyle(parent);
        for (let i=0; i<node.length; i++) {
          const range=document.createRange();
          range.setStart(node,i);
          range.setEnd(node,i+1);
          const {x,y,width,height}=range.getBoundingClientRect();
          if (width>0 && height>0) runs.push([node.data[i],x,y,width,height,style.fontSize,style.fontFamily]);
        }
      }
      const rect=e.getBoundingClientRect();
      result.push({text:e.textContent.trim(),page:e.closest('[data-document-page]')?.dataset.documentPage,
        rect:[rect.x,rect.y,rect.width,rect.height],runs});
    }
    return result;
  })()`);
  // A visible paragraph may already have its text while an ancestor is
  // still zooming into the page. Wait before sampling, never between the
  // two measured reads. Neither measurement is retried or rounded.
  if (format==='docx') {
    const readiness = await evaluate(`(async () => {
      const target=${ui(selectors[0])};
      const ancestors=[];
      for (let e=target; e; e=e.parentElement) ancestors.push(e);
      const frame=()=>new Promise(resolve=>requestAnimationFrame(resolve));
      const animations=ancestors.flatMap(e=>e.getAnimations())
        .filter(a=>Number.isFinite(a.effect?.getComputedTiming().endTime));
      const snapshot=()=>({width:target.getBoundingClientRect().width,
        transforms:ancestors.map(e=>getComputedStyle(e).transform).filter(v=>v!=='none')});
      const start=snapshot();
      await document.fonts.ready;
      await Promise.allSettled(animations.map(a=>a.finished));
      await frame();
      await frame();
      return {start,settled:snapshot(),animations:animations.map(a=>a.animationName??a.transitionProperty??'layout')};
    })()`);
    note('ready',readiness);
  }
  const positions = [];
  for (let index=0; index<2; index++) {
    const selected = await query(async selector=>{
      const r = await invoke('document_read',{id,...selector});
      return r.value ?? JSON.parse(r.text);
    });
    assert.equal(selected.value,initial);
    assert.equal(selected.reply.document.revision,before.revision);
    const geometry = await measure();
    note('geometry',{index,geometry,value:selected.value,revision:selected.reply.document.revision});
    assert.equal(geometry[0].text,String(initial));
    if (format==='xlsx') assert.equal(geometry[1].text,'418');
    if (format==='docx') assert.equal(geometry[0].page,'1');
    for (const item of geometry) {
      assert.ok(item.rect[2]>0 && item.rect[3]>0);
      assert.equal(item.runs.map(r=>r[0]).join('').trim(),item.text);
    }
    positions.push(geometry);
    const request = format==='xlsx' ? {sheet:'workbook:sheet:1',rowStart:1,columnStart:1,rowCount:2,columnCount:3} : {page:1};
    const preview = await call('preview',request);
    assert.equal(preview.document.revision,before.revision);
    note('preview',{index,sha:sha(JSON.stringify(preview.content)),revision:preview.document.revision});
    if (format==='pdf') {
      const tile = await evaluate(`(() => {
        const stage=${ui('.pdf-stage[data-page="1"]:not([hidden])')};
        const glyph=stage.querySelector('.pdf-text span').getBoundingClientRect();
        const box=stage.getBoundingClientRect();
        const candidates=[...stage.querySelectorAll('canvas.pdf-page-tile')];
        return candidates.flatMap(t=>{
          const tile=t.getBoundingClientRect();
          const left=Math.max(glyph.left,tile.left), top=Math.max(glyph.top,tile.top);
          const right=Math.min(glyph.right,tile.right), bottom=Math.min(glyph.bottom,tile.bottom);
          if (left>=right || top>=bottom) return [];
          const x=Math.floor((left-tile.left)*t.width/tile.width), y=Math.floor((top-tile.top)*t.height/tile.height);
          const w=Math.ceil((right-left)*t.width/tile.width), h=Math.ceil((bottom-top)*t.height/tile.height);
          const pixels=t.getContext('2d').getImageData(x,y,w,h).data;
          let ink=0;
          for(let n=0; n<pixels.length;n+=4) if (pixels[n+3] && Math.min(...pixels.subarray(n,n+3))<160) ink++;
          return [{origin:[Number(t.dataset.tileX),Number(t.dataset.tileY)],size:[t.width,t.height],
            box:[x,y,w,h],page:[box.width,box.height],ink,png:t.toDataURL()}];
        });
      })()`);
      assert.ok(tile.length && tile.some(t=>t.ink>0));
      const tiles = tile.map(({png,...meta},n)=>{
        const bytes = Buffer.from(png.split(',')[1],'base64');
        const file = 'title-'+index+'-'+n+'.png';
        writeFileSync(join(output,file),bytes);
        return {...meta,file,sha:sha(bytes)};
      });
      const image=await invoke('document_render',{id,page:1});
      const bytes=Buffer.from(runtime.resources.bytes(image.resources[0]));
      assert.equal(bytes.subarray(1,4).toString(),'PNG');
      writeFileSync(join(output,'page-'+index+'.png'),bytes);
      note('resource',{index,tiles,sha:sha(bytes)});
    } else {
      await assert.rejects(call('resource',{resource:controls[format][1],revision:before.revision}),
        e=>/not found|找不到|不存在/u.test(e.message));
      note('absent',{index,resource:controls[format][1]});
    }
    assert.deepEqual(await state(id,target),before);
    assert.ok(root===engine.get(id).native.ast());
  }
  assert.deepEqual(positions[0],positions[1]);
  const previews = report.steps.filter(s=>s.stage==='preview');
  assert.equal(previews[0].sha,previews[1].sha);
  if (format==='pdf') {
    const viewport = report.steps.find(s=>s.stage==='viewport');
    assert.equal(viewport.ratio,2);
    assert.equal(viewport.zoom,'400%');
    const resources = report.steps.filter(s=>s.stage==='resource');
    assert.equal(resources[0].sha,resources[1].sha);
    const tiles = resource => resource.tiles.map(({file,...tile})=>tile).sort((a,b)=>
      a.origin[0]-b.origin[0] || a.origin[1]-b.origin[1]);
    assert.deepEqual(tiles(resources[0]),tiles(resources[1]));
  }
  await shot('reads');
  if (format!=='pdf') {
    // The original 417 files contain no image resources. Exercise a positive
    // resource request in a second real document using the same binding.
    const [file, resource] = controls[format];
    const source = join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__',format,file);
    const copy = join(project,file);
    copyFileSync(source,copy);
    const bytes = unzipSync(readFileSync(copy))[resource];
    const other = (await call('open',{path:copy,id:undefined})).id;
    const prior = await state(other,copy);
    const reference = engine.get(other).native.ast();
    for (let index=0;index<2;index++) {
      const answer = await call('resource',{id:other,resource,revision:prior.revision});
      const png = Buffer.from(answer.base64,'base64');
      assert.equal(sha(png),sha(bytes));
      writeFileSync(join(output,'resource-'+index+'.png'),png);
      assert.deepEqual(await state(other,copy),prior);
      assert.ok(reference===engine.get(other).native.ast());
    }
    note('positive',{file,resource,prior,sha:sha(bytes),sameResource:true,sameRoot:true});
    assert.equal(fileHash(source),prior.disk);
  }
  const after=await state(id,target);
  assert.deepEqual(after,before);
  assert.ok(root===engine.get(id).native.ast());
  note('verified',{after,sameRoot:true});
}
