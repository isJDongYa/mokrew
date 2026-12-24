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
import {join} from 'node:path';
import {exposePdfRibbonCommand} from './check-pdf-local-desktop.mjs';
const fleet='pdf-02-page-boxes-rotation-labels.pdf';
const boundary='pdf-42-native-image-filters-and-stencils.pdf';
const signed='comparison-38-certified-with-later-annotation.pdf';
const artwork='signature-30-green-review.png';
const presets=['同意','不同意','已批准','不批准','已阅','已审阅','驳回','作废','分送','已归档','对号','叉号','圈注'];
export const customStampFixtures=[fleet,boundary,artwork];
export const signedStampFixtures=[signed,fleet];

export const checkCustomStamps=ctx=>exercise(ctx,false);
export const checkApprovalStamps=ctx=>exercise(ctx,true);
export const checkMovingStamps=ctx=>exercise(ctx,'motion');
export const checkSignedStamps=ctx=>exercise(ctx,false,true);
async function exercise(ctx,preset,certified=false){
  const {activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples:out,
    shot,toggleMax,ui,until,valueOf}=ctx;
  const stage='.pdf-stage[data-page="1"]:not([hidden])',canvas=stage+' canvas.pdf-page';
  const box='.pdf-stamp-gallery ',label=name=>box+'[aria-label="'+name+'"]';
  const command=async name=>hit(name,await exposePdfRibbonCommand(ctx,name));
  const gallery=()=>command('图章库');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const page=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const painted=async()=>{
    const {revision}=(await page()).astRevision;
    await until(()=>evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision==="'+revision+'"'),'actual stamp page at '+revision);
  };
  const stamps=async()=> (await page()).pages[0].annotations
    .filter(item=>item.subtype==='Stamp').map(a=>({caption:a.contents,name:a.iconName,rect:a.rect,id:a.id,ref:a.ref}));
  const select=async name=>{
    await valueOf(box+' input[type="search"]',name);
    await evaluate(ui(box+' input[type="search"]')+'.dispatchEvent(new Event("input",{bubbles:true}))');
    await hit('pick '+name,label(name)+':not([hidden])');
    const img=await until(()=>evaluate('('+ui(label(name)+' img')+'?.naturalWidth>0) && '+ui(label(name)+' img')+'.src'),'render '+name);
    return img;
  };
  const send=(type,p,down=false,modifiers=0)=>call('Input.dispatchMouseEvent',{type,...p,modifiers,
    button:down||type!=='mouseMoved'?'left':'none',buttons:down?1:0,clickCount:type==='mouseMoved'?0:1});
  const history=async(cursor,snapshot)=>{
    for(const [name,number] of [['撤销',cursor-1],['重做',cursor]]){
      await hit('history '+name,'.office-quick-actions button[aria-label="'+name+'"]:enabled');
      await until(async()=>(await status()).cursor===number,'reach '+number);
      await painted();
      assert.deepEqual(await stamps(),snapshot[name]);
    }
  };
  const proof=[];
  const begin=async file=>{
    if(file!==fleet) await toggleMax(false);
    await openOffice(file,canvas);
    await hit('fit page','button[aria-label="适应整页"]');
    if(await evaluate('!!'+ui('button.document-mode[aria-label="编辑"]')))await hit('edit','button.document-mode[aria-label="编辑"]');
    await hit('comments','.document-ribbon [role=tab][aria-label="批注"]');
  };
  const apply=async(file,name,x,y,create=false,asset=false)=>{
    await painted();
    await gallery();
    if(create){
      await hit('custom stamp creator',box+'summary');
      await valueOf(label('自制图章文字或名称'),name);
      if(asset){
        const {root}=await call('DOM.getDocument');
        const {nodeId}=await call('DOM.querySelector',{nodeId:root.nodeId,selector:box+'input[type="file"]'});
        assert.ok(nodeId);
        await call('DOM.setFileInputFiles',{nodeId,files:[join(project,artwork)]});
      }
      await hit('save a local template',label('保存为本地图章'));
      await until(()=>evaluate('!!'+ui(label(name)+'[aria-pressed=true]')),'persist '+name);
    }
    const src=await select(name);
    const before=await stamps(),cursor=(await status()).cursor;
    if(create||name==='驳回')await shot('pdf-stamp-choice-'+before.length+'-'+file.slice(4,6));
    if(!await evaluate('!!'+ui(label('在页上放置图章')))){
      await gallery();
      assert.equal(await select(name),src);
    }
    await hit('place the gallery choice',label('在页上放置图章')+':enabled');
    const [width,height]=file===boundary?[528,310]:[612,792];
    const p=await until(()=>evaluate(`(()=>{
      const page=${ui(stage+' .pdf-surface')},r=page.getBoundingClientRect(),x=r.left+r.width*${x}/${width},y=r.top+r.height*(1-${y}/${height});
      return page.contains(document.elementFromPoint(x,y))&&{x,y};
    })()`),'page point for '+name);
    await send('mouseMoved',p);
    const position=await evaluate(`(()=>{
      const page=${ui(stage+' .pdf-surface')},r=page.getBoundingClientRect();
      return {x:r.left+r.width*${x}/${width},y:r.top+r.height*(1-${y}/${height})};
    })()`);
    await send('mouseMoved',position);
    await until(()=>evaluate('('+ui(stage+' .pdf-stamp-ghost img')+'?.src)==='+JSON.stringify(src)),'same artwork in ghost');
    await send('mousePressed',position,true);await send('mouseReleased',position);
    await until(async()=>(await status()).cursor===cursor+1,'place '+name);
    await painted();
    const after=await stamps(),added=after.at(-1);
    assert.equal(after.length,before.length+1);
    assert.equal(added.caption,name);
    assert.equal(added.name,'Custom');
    assert.ok(Math.abs(added.rect[0]-x)<1.5&&Math.abs(added.rect[1]-y)<1.5,JSON.stringify(added));
    assert.deepEqual(after.slice(0,-1),before);
    if(preset==='motion'&&presets.indexOf(name)<4){
      const [from,to]=await evaluate(`(()=>{
        const r=${ui(stage+' .pdf-surface')}.getBoundingClientRect();
        return [0,12].map(d=>({x:r.left+r.width*(${x}+65+d)/612,y:r.top+r.height*(1-(${y}+20-d)/792)}));
      })()`);
      await send('mousePressed',from,true);await send('mouseMoved',to,true);
      await until(()=>evaluate('!!'+ui(stage+' .pdf-annotation-transform[data-pdf-image-dragging]')),'move '+name);
      await send('mouseReleased',to);
      await until(async()=>(await status()).cursor===cursor+2,'commit moved stamp');
      await painted();
      const moved=await stamps();
      assert.deepEqual(moved.slice(0,-1),before);
      // Drag targets within 5 pt of a guide can snap to that guide.
      const [x1,y1,x2,y2]=moved.at(-1).rect;
      assert.ok(Math.abs(x1-added.rect[0]-12)<=5.1 && Math.abs(y1-added.rect[1]+12)<=5.1);
      assert.ok(Math.abs(x2-x1-150)<.001 && Math.abs(y2-y1-40)<.001);
      assert.equal(moved.at(-1).ref,added.ref);
      await history(cursor+2,{撤销:after,重做:moved});
      proof.push({name:'移动 '+name,rect:moved.at(-1).rect,from:added.rect});
    }else if(name==='已归档'){
      const handle=stage+' .pdf-annotation-transform[data-pdf-stamp] [data-pdf-image-corner="1,1"]';
      const grip=await until(()=>evaluate(`(()=>{
        const c=${ui(handle)},r=c?.getBoundingClientRect();
        if(!r?.width) return;
        const x=r.left+r.width/2,y=r.top+r.height/2;
        return c.contains(document.elementFromPoint(x,y))&&{x,y};
      })()`),'grip on routing stamp');
      const target={x:grip.x+18,y:grip.y-4.8};
      await send('mousePressed',grip,true,4);await send('mouseMoved',target,true,4);await send('mouseReleased',target,false,4);
      await until(async()=>(await status()).cursor===cursor+2,'resize while keeping aspect ratio');
      await painted();
      const sized=await stamps();
      const [l,b,r,t]=sized.at(-1).rect;
      assert.ok(r-l>158 && Math.abs((r-l)/(t-b)-3.75)<.002);
      assert.deepEqual(sized.slice(0,-1),before);
      assert.ok(Math.abs(added.rect[0]-l)<.1&&Math.abs(added.rect[1]-b)<.1);
      await history(cursor+2,{撤销:after,重做:sized});
      proof.push({name:'等比放大',rect:sized.at(-1).rect});
    }else await history(cursor+1,{撤销:before,重做:after});
    proof.push({file,name,rect:added.rect});
    writeFileSync(join(out,'stamp-actions.json'),JSON.stringify(proof,null,2));
    writeFileSync(join(out,'stamp-preview-'+proof.length+'.png'),Buffer.from(src.split(',')[1],'base64'));
  };
  const save=async file=>{
    const before=await stamps();
    await saveDocument();
    copyFileSync(join(project,file),join(out,'stamped-'+file));
    await reopenSavedOffice(file,canvas);
    assert.deepEqual(await stamps(),before);
    await shot('pdf-stamp-reopened-'+file.slice(4,6));
  };
  await resize(1460,980);
  if(certified){
    const source=readFileSync(join(project,signed));
    await openOffice(signed,canvas);
    const report=async()=>{
      const {entries}= (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'signatures'})).content;
      assert.deepEqual(entries.map(e=>e.integrity),['valid','unsigned']);
      assert.deepEqual([entries[0].permission,entries[0].integrity,entries[0].changeScope.status],[3,'valid','permitted-annotations']);
      return entries[0].laterRevisions;
    };
    assert.equal(await report(),1);
    const disabled=await evaluate(ui('button.document-mode[aria-label="编辑"]')+'.disabled');
    console.log('Existing P=3 certified file edit disabled',disabled);
    await shot('pdf-stamp-existing-signature-before');
    await toggleMax(false);
    await begin(fleet);
    await apply(fleet,'核对副本',111,401,true);
    await save(fleet);
    const sealed=readFileSync(join(project,fleet));
    await hit('edit annotations','button.document-mode[aria-label="编辑"]');
    await hit('comments','.document-ribbon [role=tab][aria-label="批注"]');
    await gallery();
    await select('核对副本');
    await hit('delete the selected local template',label('删除所选本地模板'));
    await until(()=>evaluate('!'+ui(label('核对副本'))),'no remaining template');
    await hit('close the gallery','.document-ribbon [role=tab][aria-label="批注"]');
    await reopenSavedOffice(fleet,canvas);
    assert.deepEqual(readFileSync(join(project,fleet)),sealed);
    assert.equal((await stamps()).at(-1).caption,'核对副本');
    await shot('pdf-stamp-retained-on-unsigned-copy');
    await toggleMax(false);
    await openOffice(signed,canvas);
    await reopenSavedOffice(signed,canvas);
    assert.deepEqual(readFileSync(join(project,signed)),source);
    assert.equal(await report(),1);
    await hit('show the intact certification','button[aria-label="数字签名"]');
    await until(()=>evaluate('!!'+ui('.pdf-signatures-dialog[open] button[aria-label="查看签名修订"]')),'certification still valid');
    await shot('pdf-stamp-existing-signature-after');
    return;
  }
  await begin(fleet);
  if(preset){
    const selected=preset==='motion'?[...presets.slice(0,4),...presets.slice(10)]:presets;
    for(const [i,name] of selected.entries())await apply(fleet,name,20+186*(i%3),688-92*Math.floor(i/3));
    assert.equal(new Set((await stamps()).map(s=>s.ref)).size,selected.length);
    await shot('pdf-stamp-preset-grid');
    await save(fleet);
    if(preset==='motion'){
      const meter='.document-reading-controls:not([hidden]) input[data-zoom]';
      for(const n of [85,160]){
        await valueOf(meter,String(n));
        await until(()=>evaluate(ui(meter)+'.value==="'+n+'%"'),'zoom to '+n);
        await painted();
        await shot('pdf-stamp-zoom-'+n);
      }
    }
    return;
  }
  await apply(fleet,'现场核对 31',204,318,true);
  await apply(fleet,'绿章 30',390,318,true,true);
  await shot('pdf-stamp-custom-grid');
  await save(fleet);
  await begin(boundary);
  await apply(boundary,'现场核对 31',9,235);
  await apply(boundary,'绿章 30',215,228);
  await command('批注列表');
  const item='.pdf-review-row[aria-label="现场核对 31"]';
  await hit('select stamp over the text and the image',item);
  await until(()=>evaluate('!!'+ui(stage+' .pdf-annotation-transform[data-pdf-stamp]')),'independent stamp selection');
  await shot('pdf-stamp-text-image-boundary');
  await command('批注列表');
  await save(boundary);
  await hit('open editing tools','button.document-mode[aria-label="编辑"]');
  await hit('comments','.document-ribbon [role=tab][aria-label="批注"]');
  await gallery();
  for(const name of ['现场核对 31','绿章 30']){
    await select(name);
    await hit('remove template only',label('删除所选本地模板'));
    await until(()=>evaluate('!'+ui(label(name))),'template removed');
  }
  await shot('pdf-stamp-removed-local-templates');
  await hit('dismiss the gallery','.document-ribbon [role=tab][aria-label="批注"]');
  const saved=await stamps();
  await reopenSavedOffice(boundary,canvas);
  assert.deepEqual(await stamps(),saved);
  await shot('pdf-stamp-42-after-deletion');
  await toggleMax(false);
  await openOffice(fleet,canvas);
  await reopenSavedOffice(fleet,canvas);
  assert.deepEqual((await stamps()).map(a=>a.caption),['现场核对 31','绿章 30']);
  await shot('pdf-stamp-02-after-deletion');
  await hit('edit again','button.document-mode[aria-label="编辑"]');
  await hit('comments','.document-ribbon [role=tab][aria-label="批注"]');
  await gallery();
  await until(()=>evaluate('!'+ui(label('现场核对 31'))+'&&!'+ui(label('绿章 30'))),'templates permanently gone');
}
