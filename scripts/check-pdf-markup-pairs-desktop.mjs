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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {owner,tool,page,stage,action} from './check-pdf-core-metrics-desktop.mjs';

export const linkedSample=['arch07-R417-6664a25f.pdf'];
export const rotatedSample=['arch07-input-2319972b44bc.pdf'];
export const checkLinkedHighlight=ctx=>check(ctx,false);
export const checkRotatedHighlight=ctx=>check(ctx,true);
const hash=b=>createHash('sha256').update(b).digest('hex');
const near=(points,wanted)=>{
  assert.equal(points.length,wanted.length);
  for(const [n,x] of points.entries())assert.ok(Math.abs(x-wanted[n])<.01,JSON.stringify({points,wanted,n}));
};

async function check(ctx,rotated){
  const {tree,activeDocument,host,openOffice,resize,hit,call,until,ui,evaluate,project,shot,saveDocument,
    reopenSavedOffice,savedChecklistSamples:out}=ctx;
  const name=(rotated?rotatedSample:linkedSample)[0],file=join(project,name);
  const disk=()=>hash(readFileSync(file));
  const report={name,original:disk(),build:hash(readFileSync(join(tree,'tree-lock.json'))),events:[]};
  const log=(step,fields)=>{
    report.events.push({step,...fields});
    writeFileSync(join(out,'geometry.json'),JSON.stringify(report,null,2)+'\n');
    console.log('Markup',step);
  };
  await resize(1610,1020);
  await owner(ctx);
  await openOffice(name,page(1));
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read=async(scope,options={})=>(await tool(ctx,'document_read',{id:await activeDocument(),
    pdf:{scope,page:1,lastPage:1,...options}})).content.items;
  const annotations=async()=>(await read('annotations')).map(a=>a.annotation);
  const text=async()=> (await read('text',{glyphDetails:true})).find(t=>t.text.startsWith(rotated?'ROTATED':'CONTROL'));
  const state=async()=>{
    const {revision,cursor,historyNode,dirty}=await status();
    return {revision,cursor,historyNode,dirty,disk:disk()};
  };
  const inspect=async(step,types)=>{
    const before=await state(),rows=await annotations(),target=await text();
    log(step,{state:before,annotations:rows,text:target.text});
    assert.deepEqual(rows.map(a=>a.subtype),types);
    if(types.length===2){
      assert.equal(rows[0].popupRef,rows[1].ref);
      assert.equal(rows[1].parentRef,rows[0].ref);
    }
    assert.deepEqual(before,await state());
    return rows;
  };
  const edit=async()=>{
    if((await status()).mode!=='edit')await hit('enter edit mode','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','PDF editor');
  };
  const settled=async label=>{
    const current=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
    const version=String(current.astRevision.revision);
    const dom=()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.dataset.pdfRevision');
    try{
      await until(async()=>await dom()===version,label+' on screen');
    }catch(error){
      log('out-of-sync',{label,version,actual:await dom(),state:await state()});
      await shot('missed-refresh');
      throw error;
    }
  };
  const change=async (command,label)=>{
    const before=await state();
    await tool(ctx,'document_edit',{id:await activeDocument(),revision:before.revision,requestId:label,command});
    await until(async()=>(await status()).cursor===before.cursor+1,label);
    assert.equal(disk(),before.disk);
  };
  const history=async(label,cursor)=>{
    await settled('before '+label);
    await hit('history '+label,'.office-quick-actions '+action(label)+':enabled');
    try{
      await until(async()=>(await status()).cursor===cursor,label+' native operation');
    }catch(error){
      log('history-failed',{label,cursor,state:await state(),focus:await evaluate('document.activeElement.outerHTML.slice(0,150)')});
      await shot('missed-history');
      throw error;
    }
    await settled('after '+label);
  };
  const reopen=async label=>{
    const previous=await activeDocument();
    await saveDocument();
    writeFileSync(join(out,label+'.pdf'),readFileSync(file));
    await reopenSavedOffice(name,page(1));
    assert.notEqual(await activeDocument(),previous);
    assert.equal((await state()).dirty,false);
  };
  await edit();
  if(rotated){
    const initial=await text();
    assert.equal(initial.text,'ROTATED 27');
    await change({kind:'pdf.replaceText',pageNumber:1,target:initial.editTarget,text:'ROTATED 327'},'body');
    await history('撤销',0);
    assert.equal((await text()).text,initial.text);
    await history('重做',1);
    await reopen('body');
    await edit();
  }
  const target=await text();
  const selected=rotated?'ROTATED 327':'CONTRO';
  assert.equal(target.text.slice(0,selected.length),selected);
  const original=readFileSync(file).toString('latin1');
  assert.match(original,/\/BaseFont\s+\/Helvetica\s+\/Encoding\s+\/WinAnsiEncoding\s+\/Name\s+\/F1\s+\/Subtype\s+\/Type1\b/u);
  assert.doesNotMatch(original,/\/FontDescriptor\b/u);
  assert.deepEqual([target.fontName,target.fontSize,target.fontSource],['Helvetica',17,'standard-font']);
  assert.deepEqual(target.sourceCodes.slice(0,selected.length).map(g=>g.code),Array.from(Buffer.from(selected,'ascii')));
  // With no descriptor, annotations reserve a quarter em below the baseline.
  // This is independent of the narrower selection and caret bounds.
  assert.deepEqual(target.markupBounds,[800,-250]);
  const first=target.glyphs[0],last=target.glyphs[selected.length-1];
  const quad=(glyph,offset,ascent)=>glyph.baseline.map((v,i)=>v+offset*(glyph.endPoint[i]-v)+ascent*(glyph.emTop[i]-v));
  const expected=[...quad(first,0,.8),...quad(last,1,.8),...quad(first,0,-.25),...quad(last,1,-.25)];
  log('geometry',{state:await state(),target,selected,expected});
  await hit('fit the sheet','button[aria-label="适应整页"]');
  await hit('review tools','.document-ribbon [role=tab][aria-label="批注"]');
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==="annotation"'),'annotation routing');
  await hit('arm highlighter','.document-ribbon '+action('高亮'));
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfMarkup==="Highlight"'),'markup ready');
  const rect=await evaluate(ui(page(1))+'.getBoundingClientRect().toJSON()');
  const toScreen=point=>({x:rect.left+rect.width*point[0]/600,y:rect.bottom-rect.height*point[1]/720});
  const start=toScreen(quad(first,.22,.35)),end=toScreen(quad(last,.77,.35));
  const before=await state();
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
  const draft=await until(()=>evaluate(ui(stage(1)+' .pdf-text-markup-preview polygon')+'?.getAttribute("points")'),'highlight draft');
  assert.deepEqual(await state(),before);
  await shot('pending-highlight');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
  await until(async()=>(await status()).cursor===before.cursor+1,'commit one highlight');
  log('gesture',{rect,start,end,draft});
  const only=['Highlight'],both=['Highlight','Popup'];
  const [mark]=await inspect('highlight',only);
  near(mark.quadPoints,expected);
  await history('撤销',before.cursor);
  await inspect('undo-mark',[]);
  await history('重做',before.cursor+1);
  const [redone]=await inspect('redo-mark',only);
  near(redone.quadPoints,expected);
  await change({kind:'pdf.addPopupAnnotation',pageNumber:1,parentAnnotationId:redone.id,
    x:251,y:380,width:140,height:56,open:false},'link-popup');
  await inspect('linked',both);
  await history('撤销',before.cursor+1);
  await inspect('undo-link',only);
  await history('重做',before.cursor+2);
  await inspect('redo-link',both);
  await reopen('linked');
  const [cold]=await inspect('cold',both);
  near(cold.quadPoints,expected);
  await shot('highlight-reopened');
  if(rotated)await themes(ctx,log,state);
  await edit();
  const stored=await state();
  await change({kind:'pdf.deleteAnnotation',pageNumber:1,annotationId:cold.id},'remove-highlight');
  await inspect('deleted',[]);
  await history('撤销',stored.cursor);
  const [restored]=await inspect('restored',both);
  near(restored.quadPoints,expected);
  await history('重做',stored.cursor+1);
  await inspect('deleted-again',[]);
  await reopen('removed');
  await inspect('final',[]);
  assert.equal((await text()).text,target.text);
  await shot('pair-removed');
  log('verified',await state());
}

async function themes(ctx,log,state){
  const {hit,call,until,evaluate,ui,valueOf,shot,savedChecklistSamples:out}=ctx;
  const reader='.document-reading-controls:not([hidden])';
  const search=reader+' input[type=search]';
  const mark=stage(1)+' .pdf-active-search i';
  const theme=()=>evaluate('document.documentElement.dataset.theme');
  const change=async target=>{
    await hit('open preferences','#activity [data-rail-view="account"]');
    await hit('settings','.management-home '+action('设置'));
    await hit('general','.settings-tabs '+action('常规'));
    await hit(target,'.theme-options '+action(target==='light'?'浅色':'深色'));
    await hit('apply','.management-footer .primary-button');
    await until(async()=>await theme()===target,target+' theme');
    await hit('close preferences','.management-header '+action('关闭管理中心'));
  };
  const before=await state(),first=await theme();
  const other=first==='light'?'dark':'light';
  const capture=async(label,selected)=>{
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
    const snapshot=await evaluate('(()=>{const page='+ui(page(1))+',marker='+ui(mark)+',sheet=getComputedStyle(page);'+
      'return {theme:document.documentElement.dataset.theme,workbench:getComputedStyle('+ui(search)+').color,'+
      'overlay:marker&&getComputedStyle(marker).borderTopColor,selection:getSelection().toString(),filter:sheet.filter,'+
      'width:page.width,height:page.height,png:page.toDataURL()}})()');
    const pixels=Buffer.from(snapshot.png.split(',')[1],'base64');
    delete snapshot.png;
    snapshot.sha=hash(pixels);
    assert.equal(snapshot.filter,'none');
    assert.equal(!!snapshot.overlay,selected);
    assert.equal(snapshot.theme,label.split('-')[0]);
    writeFileSync(join(out,label+'.png'),pixels);
    log(label,snapshot);
    assert.deepEqual(await state(),before);
    return snapshot;
  };
  const compare=async name=>{
    await valueOf(reader+' input[data-zoom]','100');
    await until(()=>evaluate(ui('.pdf-zoom-status')+'?.textContent==="100%"&&'+ui(page(1))+'?.width>0'),'same display zoom');
    const clean=await capture(name+'-clean',false);
    await evaluate(ui(search)+'.focus();'+ui(search)+'.select()');
    await call('Input.insertText',{text:'ROTATED 327'});
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
    await until(()=>evaluate('Boolean('+ui(mark)+')&&getSelection().toString()==="ROTATED 327"'),'temporary selected range');
    const focus=await capture(name+'-selected',true);
    await shot(name+'-temporary-search');
    await hit('dismiss the temporary search','.pdf-find-navigation '+action('清除 PDF 查找'));
    await until(()=>evaluate('!'+ui(mark)),'dismiss the overlay');
    const cleared=await capture(name+'-cleared',false);
    await shot(name+'-native-highlight');
    assert.equal(clean.sha,focus.sha);
    assert.equal(clean.sha,cleared.sha);
    return focus;
  };
  const start=await compare(first);
  await change(other);
  const next=await compare(other);
  assert.notEqual(start.workbench,next.workbench);
  assert.notEqual(start.overlay,next.overlay);
  assert.equal(start.sha,next.sha);
  await change(first);
}
