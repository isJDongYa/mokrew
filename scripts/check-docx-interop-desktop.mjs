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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { existsSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync,zipSync,strFromU8,strToU8 } from 'fflate';
import { checkSessionDesktop } from './check-document-session-desktop.mjs';
import { attachPageFields,sectionFieldFixtures } from './check-docx-section-instances-desktop.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { probe } from './check-docx-page-geometry-desktop.mjs';

const scenario=process.env.MOKREW_DOCX_REVIEW_CASE??'handbook';
const handbook='docx-01-operations-handbook.docx';
const tableBase='docx-43-east-canal-shift-register.docx';
const textBase='docx-04-multilingual-formatting.docx';
const files={stale:textBase,attribute:textBase,cluster:textBase,inheritance:textBase,stripe:tableBase,above:tableBase,scope:handbook,views:sectionFieldFixtures[0],unchanged:'docx-41-interleaved-ledger.docx',longRegister:'docx-32-river-gate-asset-register.docx',sharedHeader:sectionFieldFixtures[0],pageCache:sectionFieldFixtures[0],pageHeader:sectionFieldFixtures[0],handbook,mask:handbook,switches:handbook,conflict:handbook,
  mode:'docx-80-legacy-layout-register.docx', damaged:'docx-48-damaged-import.docx',
  branches:'docx-98-alternate-content-text-box.docx', repeated:'docx-03-repeated-table-headers.docx'};
const closing=scenario==='damagedClose';
const name=files[closing||scenario==='damagedBatch'?'damaged':scenario];
export const interopFixtures=[name];
const surface='.document-body .office-page[data-document-page="1"]';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const target={product:'microsoft-word',platform:'macos',version:'16.118.26121439',language:'zh-CN',fonts:'device',purpose:'display'};
const targets=[target,{...target,product:'desktop-word',version:'12.1.29182'}];
const tableLook = xml=>xml.match(/<w:tblLook\b[^>]*\/>/u)?.[0];
const main='word/document.xml';
const mode='word/settings.xml';
const lookChanges={mask:'<w:tblLook w:val="04A0"/>',
  conflict:'<w:tblLook w:val="06A0" w:noHBand="0"/>',
  switches:'<w:tblLook w:firstColumn="1" w:firstRow="1" w:lastColumn="0" w:lastRow="0" w:noHBand="0" w:noVBand="1"/>'};

async function focusParagraph(ctx,id,position) {
  const selector='.document-body p[data-paragraph="'+id+'"]';
  const target=ctx.ui(selector);
  await ctx.until(()=>ctx.evaluate(target+'?.isContentEditable'),'live paper paragraph '+id);
  await ctx.evaluate(`(()=>{
    const p=${target};
    p.scrollIntoView({block:'center'});
    p.closest('[contenteditable=true]').focus();
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    let i=${position};
    while(walker.nextNode()){
      const n=walker.currentNode;
      if(n.parentElement.closest('[aria-hidden=true],[contenteditable=false]'))continue;
      if(i<=n.length){getSelection().setBaseAndExtent(n,i,n,i);return true}
      i-=n.length;
    }
    throw Error('Missing character');
  })()`);
  await ctx.evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
}

async function insert(ctx,id,position,text) {
  await focusParagraph(ctx,id,position);
  await ctx.call('Input.insertText',{text});
}

async function preserveMode(ctx,test,record) {
  const path=join(ctx.project,name),source=readFileSync(path),before=unzipSync(source);
  const check=async(step,left)=>{
    const section=(await test.read({scope:'overview'})).items[0];
    const {part}=await test.read({scope:'package',id:mode});
    assert.equal(section.pageLayout.margins.left,left);
    assert.equal(part.settings.compatibilityMode,'12');
    assert.equal(part.modified,false);
    record({step,left,mode:part.settings.compatibilityMode,modified:part.modified});
  };
  const id=await ctx.activeDocument();
  const state=await ctx.host.runtime.dispatch('document.status',{id});
  assert.equal(state.dirty,false);
  const saved=await ctx.host.runtime.dispatch('document.save',{id,revision:state.revision});
  assert.equal(saved.dirty,false);
  assert.equal(saved.historyNode,state.historyNode);
  assert.deepEqual(readFileSync(path),source);
  record({unchanged:sha(source),settings:sha(before[mode])});
  const section=(await test.read({scope:'overview'})).items[0];
  const left=section.pageLayout.margins.left;
  assert.notEqual(left,84);
  await check('before-layout',left);
  await test.edit({kind:'word.setSectionLayout',sectionId:section.id,margins:{left:84}});
  await check('layout',84);
  for (const [label,expected] of [['撤销',left],['重做',84]]) {
    await ctx.hit(label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await ctx.until(async()=>(await test.read({scope:'overview'})).items[0].pageLayout.margins.left===expected,label+' layout');
    await check(label,expected);
  }
  assert.deepEqual(readFileSync(path),source);
  await test.reopen();
  assert.notEqual(await ctx.activeDocument(),id);
  const output=readFileSync(path),after=unzipSync(output);
  assert.match(strFromU8(after[main]),/w:left="1680"/u);
  assert.notDeepEqual(after[main],before[main]);
  for(const [part,value] of Object.entries(before))if(part!==main&&!part.endsWith('/'))assert.deepEqual(after[part],value,part);
  await check('reopen-layout',84);
  record({saved:sha(output),settings:sha(after[mode])});
}

export async function checkInteropReview(ctx) {
  const {project,savedChecklistSamples:out,until,evaluate,ui,passed}=ctx;
  const path=join(project,name),raw=readFileSync(path);
  const test=probe(ctx,name);
  if(name===textBase)return (await import('./check-docx-anchored-edit-desktop.mjs')).anchoredEdit(ctx,test,{name,scenario,focusParagraph,targets});
  if(name===tableBase)return (await import('./check-docx-table-condition-desktop.mjs')).tableCondition(ctx,test,name,scenario==='above');
  if (scenario==='scope')return authorizedBody(ctx,test,raw);
  if (scenario==='views')return delayedViews(ctx,test,raw);
  if (scenario==='unchanged')return untouched(ctx,test,raw);
  if (scenario==='longRegister') return longRegister(ctx,test,raw);
  if (scenario==='sharedHeader') return sharedHeader(ctx,test,raw);
  if (scenario==='pageCache'||scenario==='pageHeader') {
    const input=scenario==='pageHeader'?attachPageFields(raw,'header'):
      readFileSync(join(process.env.MOKREW_DOCX_SAMPLE_DIR,'R3-F.docx'));
    writeFileSync(path,input);
    writeFileSync(join(out,'input-'+name),input);
    if(scenario==='pageHeader')return pageHeader(ctx,test,input);
    return pageCache(ctx,test,input);
  }
  const initialInput=sha(raw);
  if (lookChanges[scenario]) test.prepare(xml=>xml.replace(tableLook(xml),lookChanges[scenario]));
  if (scenario==='branches') test.prepare((xml,parts)=>{
    parts['extension/preserved.bin']=strToU8('extension-001');
    const types='[Content_Types].xml';
    parts[types]=strToU8(strFromU8(parts[types]).replace('</Types>',
      '<Override PartName="/extension/preserved.bin" ContentType="application/octet-stream"/></Types>'));
    return xml;
  });
  const bytes=readFileSync(path),before=unzipSync(bytes);
  const evidence={scenario,name,initialInput,source:sha(bytes),events:[]};
  const record=data=>{evidence.events.push(data);test.report('review',evidence)};
  if(scenario==='damagedBatch')return checkRecoveryBatch(ctx,record,bytes);
  if (name===files.damaged) return checkRetainedImport(ctx,test,record,before,bytes);
  const table=name===handbook,marker='Q';
  let id;
  const initial=table?'北岸':{damaged:'Fuel Lock Import Recovery',mode:'Installed legacy layout register',
    branches:'Vendor Extension Compatibility',repeated:'跨页巡检记录'}[scenario];
  const readDetail=async read=>{
    let cell,grid;
    if(table) {
      const body=(await read({word:{scope:'body',limit:100}})).content.word;
      const tableId=body.items.find(b=>b.type==='table').id;
      grid=(await read({word:{scope:'table',id:tableId,limit:100,explainFormat:true}})).content.word;
      const row=grid.items.find(r=>r.cells[0].firstBlock.preview==='NB-001');
      const visible=grid.items.flatMap(r=>r.cells).filter(c=>c.masterCellId===c.id);
      assert.equal(visible.length,34);
      assert.equal(visible.filter(c=>c.shading?.fill).length,15);
      assert.equal(grid.items.flatMap(r=>r.cells).filter(c=>c.shading?.fill).length,16);
      assert.equal(grid.table.lookDeclaration.switches.noHBand.conflict,scenario==='conflict');
      cell=row.cells[1];
      assert.equal(cell.styleTrace.shadingSource,'band1Horz');
      id=cell.firstBlock.id;
    } else id=(await read({})).content.word.firstEditablePosition.paragraphId;
    const reply=await read({word:{scope:'paragraph',id}});
    const review=(await read({review:{stage:'save',targets}})).content;
    assert.equal(review.results.length,2);
    assert.notEqual(review.results[0].key,review.results[1].key);
    for(const result of review.results){
      const codes=result.issues.map(i=>i.code);
      if(scenario==='mode')assert.ok(result.decisions.some(d=>d.rule==='compatibility-mode' && d.behavior==='12' && d.basis==='document'));
      if(scenario==='damaged')assert.ok(codes.includes('damaged-import-retained'));
      if(scenario==='branches')for(const code of ['alternate-representations','recipient-reedit-and-resave','opaque-part'])
        assert.ok(codes.includes(code),code);
    }
    return {reply,grid,review,id,value:reply.content.word.text};
  };
  const changed=initial+marker;
  await checkSessionDesktop(ctx,{name,surface,initial,changed,query:readDetail,
    async show(expected){
      if(!id) id=table?(await test.read({scope:'search',query:'北岸'})).items.find(p=>p.target.cellId).paragraphId:
        (await test.read({scope:'overview'})).firstEditablePosition.paragraphId;
      const selector='.document-body p[data-paragraph="'+id+'"]';
      await until(()=>evaluate(ui(selector)+'?.textContent.trim()==='+JSON.stringify(expected)),'expected live paragraph '+expected);
      await evaluate(ui(selector)+'.scrollIntoView({block:"center"})');
    },
    manual:({id})=>insert(ctx,id,initial.length,marker),
    agent:({id})=>({kind:'word.editTextSelection',paragraphId:id,startOffset:initial.length,endOffset:initial.length,text:marker}),
    compare:(a,b)=>assert.deepEqual(a.reply.content.word.runs,b.reply.content.word.runs)
  });
  const saved=unzipSync(readFileSync(path));
  for (const part of Object.keys(before)) if(part!==main && !part.endsWith('/')) assert.deepEqual(saved[part],before[part],part);
  record({output:sha(readFileSync(path)),sameParts:Object.keys(before).filter(p=>p!==main&&!p.endsWith('/')),directories:Object.keys(before).filter(p=>p.endsWith('/'))});
  if (table) {
    assert.equal(tableLook(strFromU8(saved[main])),tableLook(strFromU8(before[main])));
    const visible=await evaluate(`Array.from(document.querySelectorAll('.document-body .office-page [data-word-cell]'),
      c=>({id:c.dataset.wordCell,fill:getComputedStyle(c).backgroundColor,page:c.closest('[data-document-page]').dataset.documentPage}))`);
    record({visible,look:tableLook(strFromU8(saved[main]))});
    assert.equal(visible.length,34);
    const detail=JSON.parse(readFileSync(join(out,'session.json'),'utf8')).steps.find(s=>s.step==='reopen').detail.grid;
    for (const cell of detail.items.flatMap(r=>r.cells).filter(c=>c.masterCellId===c.id)) {
      const match=visible.find(c=>c.id===cell.id);
      assert.ok(match);
      const rgb=cell.shading?.fill?.slice(1).match(/../gu)?.map(n=>parseInt(n,16));
      assert.equal(match.fill,rgb?'rgb('+rgb.join(', ')+')':'rgba(0, 0, 0, 0)');
    }
  }
  if (scenario==='branches') {
    const branch=xml=>xml.match(/<mc:AlternateContent\b[\s\S]*?<\/mc:AlternateContent>/u)?.[0];
    assert.ok(branch(strFromU8(before[main])));
    const normalize=xml=>branch(xml).replaceAll('&#xA;','&#10;');
    const a=branch(strFromU8(before[main])),b=branch(strFromU8(saved[main]));
    assert.equal(normalize(strFromU8(saved[main])),normalize(strFromU8(before[main])));
    record({branch:[sha(a),sha(b)],newline:[a.split('&#xA;').length-1,b.split('&#10;').length-1],
      normalized:sha(normalize(strFromU8(saved[main])))});
    const activeId=await ctx.activeDocument();
    const result=await ctx.host.runtime.dispatch('document.preview',{id:activeId,view:'document-compatibility',
      review:{stage:'save',targets,object:id}});
    assert.ok(result.content.results.every(f=>f.unchecked.includes('outside-requested-object')));
    record({local:result.content});
  }
  await ctx.hit('edit after disk reopen','button.document-mode[aria-label="编辑"]');
  if (scenario==='mode') await preserveMode(ctx,test,record);
  else {
    const current=await test.read({scope:'paragraph',id});
    await test.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:current.text.length,endOffset:current.text.length,text:'R'});
    const verify=await test.read({scope:'paragraph',id});
    assert.equal(verify.text,changed+'R');
    record({continued:verify.text,id});
  }
  passed('DOCX compatibility '+scenario);
}

async function checkRetainedImport(ctx,test,record,before,bytes) {
  const {project,hit,until,evaluate,ui,shot,host}=ctx;
  const path=join(project,name),part='word/import/a48-damaged-receipt.xml';
  const inspect=async (label,expected)=>{
    const id=await ctx.activeDocument();
    const state=await host.runtime.dispatch('document.status',{id});
    const paragraph=(await test.read({scope:'overview'})).firstEditablePosition.paragraphId;
    const {text}=await test.read({scope:'paragraph',id:paragraph});
    const local=(await host.runtime.dispatch('document.preview',{id,view:'document-compatibility',review:{stage:'save',targets}})).content;
    const warning=await evaluate(ui(surface+' [data-word-alt-chunk-state=source-retained]')+'?.innerText');
    assert.ok(warning?.includes(part));
    assert.ok(local.results.every(result=>result.issues.some(i=>i.code==='damaged-import-retained')));
    assert.equal(text,expected);
    assert.deepEqual(readFileSync(path),bytes);
    record({label,revision:state.revision,id,paragraph,text,local,warning,source:sha(bytes)});
    return paragraph;
  };
  await test.open();
  const initial='Fuel Lock Import Recovery';
  const paragraphId=await inspect('start',initial);
  const id=await ctx.activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const history=async(cursor,label)=>{
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await until(async()=>(await status()).cursor===cursor,label);
  };
  await insert(ctx,paragraphId,initial.length,'Q');
  await until(async()=>(await status()).dirty,'manual edit');
  await inspect('manual',initial+'Q');
  await history(0,'撤销');
  await inspect('undo',initial);
  await history(1,'重做');
  await inspect('redo',initial+'Q');
  const cmd={kind:'word.editTextSelection',paragraphId,startOffset:initial.length+1,endOffset:initial.length+1,text:'R'};
  await test.edit(cmd);
  await inspect('agent',initial+'QR');
  await until(()=>evaluate(ui(surface+' p[data-paragraph]')+'?.textContent.trim()==='+JSON.stringify(initial+'QR')),'agent revision visible');
  assert.equal((await status()).cursor,2);
  await history(1,'撤销');
  await inspect('undo-agent',initial+'Q');
  await history(2,'重做');
  await inspect('redo-agent',initial+'QR');
  await assert.rejects(host.runtime.dispatch('document.save',{id}),{code:'docx-recovery-copy-required',action:'save-as'});
  const picker='.path-picker[open]',accept=picker+' .path-picker-accept:not(:disabled)';
  const copy=name.replace(/\.docx$/u,'-recovered.docx');
  const filename=picker+' .path-picker-details input';
  const openDestination=async()=>{
    if(closing) {
      const dialog='.editor-close-dialog[open][data-word-close]';
      await hit('close the recovery draft','.tab button.title[aria-label="'+name+'"] ~ .tab-close');
      await until(()=>evaluate('Boolean('+ui(dialog)+')'),'one document close prompt');
      assert.deepEqual(await evaluate('Array.from('+ui(dialog)+'.querySelectorAll("li"),n=>n.innerText)'),[name]);
      await hit('save on close',dialog+' .actions button[aria-label="保存"]');
    } else await hit('save recovered copy','.office-quick-actions button[aria-label="保存"]');
    await until(()=>evaluate('Boolean('+ui(accept)+')'),'recovery destination');
    assert.equal(await evaluate(ui(filename)+'?.value'),copy);
  };
  if(closing) {
    await ctx.toggleMax(false);
    const current=await status();
    assert.equal(current.docxRecovery.source,current.path);
    await openDestination();
    await evaluate(ui(filename)+'.select()');
    await ctx.call('Input.insertText',{text:name});
    assert.equal(await evaluate(ui(filename)+'.value'),name);
    await hit('try the original recovery name',accept);
    const alert=picker+' .path-picker-error[role=alert]:not([hidden])';
    const message=await until(()=>evaluate(ui(alert)+'?.innerText'),'source protection');
    assert.match(message,/请另存副本，原件不会被覆盖/u);
    record({label:'overwrite refused',message,source:sha(readFileSync(path))});
    await shot('source-protected');
    await hit('cancel save as',picker+' .path-picker-action[aria-label="取消"]');
    await until(()=>evaluate('!'+ui(picker)),'cancel close');
    assert.equal(await ctx.activeDocument(),id);
    const kept=await status();
    assert.deepEqual([kept.path,kept.dirty,kept.cursor,kept.revision],[current.path,true,2,current.revision]);
    assert.ok(!existsSync(join(project,copy)));
    await inspect('cancel-close',initial+'QR');
  }
  await openDestination();
  await shot('destination');
  await ctx.click(accept);
  await until(async()=>(await status()).name===copy,'separate file');
  if(closing){
    await until(()=>evaluate('!'+ui('.tab[data-document-id="'+id+'"]')),'recovered draft tab closed');
    assert.equal((await status()).dirty,false);
    await host.runtime.dispatch('document.discard',{id});
    await ctx.openOffice(copy,surface);
    const reader='button.document-mode[aria-label="只读"]';
    if(await evaluate('Boolean('+ui(reader)+')'))await hit('read the recovered copy',reader);
    await until(()=>evaluate('Boolean('+ui('.document-reading-controls:not([hidden])')+')'),'reopened in reading mode');
    assert.notEqual(await ctx.activeDocument(),id);
  } else await ctx.reopenSavedOffice(copy,surface);
  await inspect('cold',initial+'QR');
  await shot('retained');
  const after=readFileSync(join(project,copy)),parts=unzipSync(after);
  for(const key of Object.keys(before))if(key!==main && !key.endsWith('/'))assert.deepEqual(parts[key],before[key],key);
  writeFileSync(join(ctx.savedChecklistSamples,copy),after);
  await hit('continue after disk reopen','button.document-mode[aria-label="编辑"]');
  await test.edit({...cmd,startOffset:0,endOffset:0,text:'R'});
  await inspect('continued','R'+initial+'QR');
  record({copy,sha:sha(after),retainedPart:sha(parts[part]),relationships:sha(parts['word/_rels/document.xml.rels'])});
  ctx.passed(closing?'DOCX recovery copy on close':'DOCX recovery copy');
}

async function resumeEditing(ctx) {
  const button='button.document-mode[aria-label="编辑"]';
  if(await ctx.evaluate('Boolean('+ctx.ui(button)+')'))await ctx.hit('Resume paper editing',button);
  await ctx.until(()=>ctx.evaluate('Boolean(document.querySelector(".document-body[data-word-paper-editor]"))'),'editable paper');
}

async function pageCache(ctx,test,input) {
  const {host,activeDocument,until,evaluate,hit,shot,savedChecklistSamples:out}=ctx;
  const file=join(ctx.project,name);
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const drive=localDocxDriver(ctx);
  const timeline=[];
  const menu=async command=>{
    await hit('Open field controls','[role=tab][aria-label="引用"]');
    await drive.command(command);
  };
  const fields=async()=> (await test.read({scope:'fields',limit:100})).items;
  const readState=async(label,count,expected)=>{
    const before=await status();
    const disk=sha(readFileSync(file));
    await until(()=>evaluate('document.querySelectorAll(".document-body .office-page[data-document-page]").length==='+count),label+' complete sheets');
    const pages=await test.pages(label);
    const live=await fields(),instances=[];
    for(let page=1;page<=count;page++)instances.push(await test.read({scope:'fields',page}));
    const data={label,document:before,live,instances,disk};
    timeline.push(data);
    test.report('cache-history',timeline);
    assert.deepEqual(live.slice(0,3).map(f=>f.result),expected,label);
    assert.deepEqual(live.filter(f=>f.locked).map(f=>f.result),['9876','9880']);
    const first=instances[count===2?0:1];
    assert.equal(first.stable,true);
    assert.equal(first.storedPageCount,1);
    assert.deepEqual(first.items.slice(0,3).map(f=>f.cached),expected);
    assert.deepEqual(first.items.slice(0,3).map(f=>f.candidate),[String(count-1),String(count),String(count)]);
    assert.equal(first.pageCount,count);
    assert.equal(first.layoutId,pages[0].layoutId);
    assert.deepEqual(await fields(),live);
    const after=await status();
    for(const k of ['revision','cursor','dirty','historyNode'])assert.equal(after[k],before[k]);
    assert.equal(sha(readFileSync(file)),disk);
    return {pages,live};
  };
  await test.open();
  assert.equal(sha(input),sha(readFileSync(file)));
  const stale=['9871','9872','9873'],two=['1','2','2'],selected=['1','3','2'],three=['2','3','3'];
  await readState('open',2,stale);
  const update=async(label,count,expected,fn)=>{
    const before=await status();
    await fn();
    await until(async()=>(await status()).revision!==before.revision,label+' revision');
    return readState(label,count,expected);
  };
  const refresh=()=>menu('更新所有正文域');
  const initial=await update('explicit-initial',2,two,refresh);
  const anchor=initial.pages[0].items.find(p=>p.text==='Anchor 2026');
  assert.ok(anchor);
  await test.edit({kind:'word.insertHardBreak',paragraphId:anchor.paragraphId,offset:anchor.text.length,breakType:'page'});
  await test.reopen();
  const saved=readFileSync(file);
  writeFileSync(join(out,'added-page.docx'),saved);
  const xml=strFromU8(unzipSync(saved)[main]);
  assert.equal((xml.match(/<w:br w:type="page"/gu)??[]).length,2);
  const old=await readState('cold-after-break',3,two);
  await shot('stale-cache');
  await resumeEditing(ctx);
  const pagination={count:3,paragraphs:{}};
  for(const page of old.pages)for(const item of page.items)pagination.paragraphs[item.paragraphId]??={
    physical:page.physical,label:page.label,section:1,sectionPages:3};
  const change=()=>test.edit({kind:'word.refreshFields',fieldIds:[old.live[1].id],pagination,report:true});
  await update('agent-one',3,selected,change);
  await update('undo-one',3,two,()=>test.history('撤销'));
  await update('redo-one',3,selected,()=>test.history('重做'));
  await update('manual-all',3,three,refresh);
  await update('undo-all',3,selected,()=>test.history('撤销'));
  await update('redo-all',3,three,()=>test.history('重做'));
  await test.reopen();
  await readState('cold-all',3,three);
  await shot('explicit-updates');
  const reopened=await test.read({scope:'overview'});
  const id=reopened.firstEditablePosition.paragraphId;
  await test.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:0,endOffset:0,text:'R'});
  await readState('continued',3,three);
  ctx.passed('DOCX-07-DF-01','DOCX-07-DF-03');
}

async function pageHeader(ctx,test,input) {
  const {until,evaluate,shot,project}=ctx;
  const timeline=[];
  const part='word/header1.xml';
  const verify=async(label,start)=>{
    const visible=await until(async()=>{
      const rows=await evaluate('Array.from(document.querySelectorAll(".document-body .office-page[data-document-page]"),p=>({label:p.dataset.pageLabel,'+
        'fields:Object.fromEntries(Array.from(p.querySelectorAll("header [data-word-page-field]"),f=>[f.dataset.wordPageField,f.textContent]))}))');
      return rows.length>2 && rows[1].label===String(start) && rows.every(r=>r.fields.SECTIONPAGES) && rows;
    },label+' header instances');
    const pages=await test.pages(label),instances=[];
    for(let page=1;page<=pages.length;page++)instances.push(await test.read({scope:'fields',page}));
    timeline.push({label,visible,instances});
    test.report('header-history',timeline);
    const ids=instances[0].items.filter(f=>f.sourcePartPath===part).map(f=>f.id);
    assert.equal(ids.length,4);
    for(const [i,row] of instances.entries()){
      const header=row.items.filter(f=>f.sourcePartPath===part);
      assert.deepEqual(header.map(f=>f.id),ids);
      assert.ok(header.every(f=>f.cached==='999'&& f.reason===(row.precision?'font-substitution':'shared-instance')));
      const values=Object.fromEntries(header.map(f=>[f.instruction.trim(),f.candidate]));
      assert.deepEqual(values,{PAGE:String(i?start+i-1:1),NUMPAGES:String(pages.length),SECTION:i?'2':'1',SECTIONPAGES:i?String(pages.length-1):'1'});
      assert.deepEqual(visible[i].fields,values);
      assert.ok(header.every(f=>f.sourceSectionId===pages[0].sectionId));
    }
    await shot('header-'+label);
    return pages[1].sectionId;
  };
  await test.open();
  const sectionId=await verify('initial',8);
  const set=value=>test.edit({kind:'word.setSectionLayout',sectionId,pageNumberStart:value});
  await set(36); await verify('change',36);
  await test.history('撤销'); await verify('undo',8);
  await test.history('重做'); await verify('redo',36);
  await test.reopen(); const reopened=await verify('cold',36);
  assert.deepEqual(unzipSync(readFileSync(join(project,name)))[part],unzipSync(input)[part]);
  await test.edit({kind:'word.setSectionLayout',sectionId:reopened,pageNumberStart:7});
  await verify('continued',7);
  ctx.passed('DOCX-07-DF-02');
}

async function sharedHeader(ctx,test,raw) {
  const {project,until,evaluate,shot,savedChecklistSamples:out}=ctx;
  const path=join(project,name);
  const d=localDocxDriver(ctx);
  const input=unzipSync(attachPageFields(raw,'header')),part='word/header1.xml';
  const same='Front sheet',replacement='North sheet';
  input[part]=strToU8(strFromU8(input[part]).replace('<w:p>','<w:p><w:r><w:t>Front sheet</w:t></w:r>'));
  writeFileSync(path,zipSync(input));
  await test.open();
  await test.edit({kind:'word.insertTextBox',name:'Dispatch',text:same,width:166,height:54});
  await until(async()=> (await test.read({scope:'search',storyId:'*',query:same})).items.length===3,'three independent sources');
  await test.reopen();
  await resumeEditing(ctx);
  const base=unzipSync(readFileSync(path));
  writeFileSync(join(out,'shared-input.docx'),readFileSync(path));
  const log=[];
  const find=async query=>(await test.read({scope:'search',storyId:'*',query})).items;
  const inspect=async(label,changed=false)=>{
    const text=changed?replacement:same;
    const visible=await until(async()=>{
      const list=await evaluate('Array.from(document.querySelectorAll(".document-body .office-page[data-document-page] header [data-word-page-field=PAGE]"),h=>h.closest("header").textContent)');
      test.report('visible-'+label,list);
      return list.length>2&&list.every(v=>v.includes(text))&&list;
    },label+' shared headers');
    const pages=await test.pages('header-'+label);
    const first=pages[0],second=pages[1],header=second.stories.find(s=>s.kind==='header');
    const [hits,replaced]=await Promise.all([find(same),find(replacement)]);
    const active=(changed?replaced:hits).find(item=>item.storyKind==='header');
    const title=await test.read({scope:'paragraph',storyId:active.storyId,id:active.paragraphId});
    const state=await d.status();
    log.push({label,visible,hits,replaced,title,state,header});
    test.report('header-edits',log);
    assert.equal(header.shared,true);
    assert.equal(header.inherited,true);
    assert.equal(header.sourceSectionId,first.sectionId);
    assert.equal(header.storyId,active.storyId);
    assert.deepEqual(header.references.map(i=>i.sectionId),[first.sectionId,second.sectionId]);
    assert.equal(hits.length,changed?2:3);
    assert.deepEqual(hits.filter(i=>i.storyKind!=='header').map(i=>i.storyKind).sort(),['body','text-box']);
    assert.equal(replaced.length,changed?1:0);
    assert.ok(title.text.startsWith(text));
    return {kind:'word.editPageStory',action:'editRange',story:'header',type:header.slot,
      sectionId:second.sectionId,paragraph:0,startOffset:active.startOffset,endOffset:active.endOffset,
      pageInstance:header.pageInstance,confirmedScope:header.scope,text:changed?same:replacement};
  };
  const command=await inspect('base');
  const before=await d.status();
  for(const invalid of [{...command,confirmedScope:undefined},{...command,confirmedScope:'another'},
    {...command,pageInstance:{...command.pageInstance,physical:1}}]){
    await assert.rejects(test.edit(invalid),e=>{
      log.push({rejected:e.message});
      return /共享|过期|范围|确认/u.test(e.message);
    });
    assert.equal((await d.status()).revision,before.revision);
  }
  await test.edit(command);
  await inspect('agent',true);
  assert.equal((await d.status()).cursor,before.cursor+1);
  await test.history('撤销');await inspect('undo');
  await assert.rejects(test.edit(command),/共享|过期|确认/u);
  await test.history('重做');await inspect('redo',true);
  await shot('shared-headers');
  await test.reopen();
  const current=await inspect('reopened',true);
  const result=unzipSync(readFileSync(path));
  const changed=Object.keys(result).filter(k=>!Buffer.from(result[k]).equals(base[k]));
  assert.deepEqual(changed,[part]);
  assert.equal(strFromU8(result[part]).split(replacement).length,2);
  await test.edit(current);await inspect('continued');
  ctx.passed('DOCX-07-DS-02');
}

async function longRegister(ctx,test,raw) {
  const {shot,until,evaluate,project}=ctx,drive=localDocxDriver(ctx);
  const before=unzipSync(raw),file=join(project,name),results={input:sha(raw),changes:[]};
  const log=()=>test.report('register',results);
  const a='Surface reading',b='End of register record RG-123.';
  function inspect(xml) {
    const tables=xml.match(/<w:tbl\b/gu)??[];
    const ids=Array.from(xml.matchAll(/\br:embed="([^"]+)"/gu),m=>m[1]);
    const sections=Array.from(xml.matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu),m=>sha(m[0]));
    assert.equal(tables.length,123);
    assert.equal(ids.length,123,'missing picture reference');
    assert.equal(sections.length,3);
    const first=xml.indexOf('</w:tbl>'),last=xml.lastIndexOf('</w:tbl>')+8;
    assert.ok(first>0 && last>first);
    return {tables:tables.length,ids,sections,middle:sha(xml.slice(first,last))};
  }
  const xml=strFromU8(before[main]);
  results.initial=inspect(xml);
  let index=0;
  const damaged=xml.replace(/\br:embed="[^"]+"/gu,m=>++index===62?'':m);
  assert.throws(()=>inspect(damaged),e=>{
    results.negative=e.message;
    return e.message.includes('missing picture reference');
  });
  await test.open();
  const find=async query=>(await test.read({scope:'search',query,limit:1})).items[0];
  const first=await find(a),last=await find(b);
  const addresses=await test.read({scope:'overview'});
  assert.deepEqual(addresses.items.map(s=>s.id),['word:section:0','word:section:1','word:section:2']);
  results.sections=addresses.items;
  const table=await test.read({scope:'table',id:first.tableId});
  assert.match(table.items[1].cells[0].firstBlock.preview,/^RG-001 /u);
  const state=async(label,x,y)=>{
    const left=a+x,right=b+y;
    const get=async p=>(await test.read({scope:'paragraph',id:p.paragraphId})).text;
    const values=await until(async()=>{
      const values=[await get(first),await get(last)];
      return values[0]===left&&values[1]===right&&values;
    },label+' AST endpoints');
    const snapshot=await drive.status();
    results.changes.push({label,values,revision:snapshot.revision,cursor:snapshot.cursor,dirty:snapshot.dirty,disk:sha(readFileSync(file))});
    log();
  };
  await state('initial','','');
  await insert(ctx,first.paragraphId,a.length,'Q');
  await state('manual','Q','');
  await shot('register-first');
  await drive.history('撤销');await state('undo-first','','');
  await drive.history('重做');await state('redo-first','Q','');
  const editEnd=(offset,text)=>test.edit({kind:'word.editTextSelection',paragraphId:last.paragraphId,startOffset:offset,endOffset:offset,text});
  await editEnd(b.length,'Z');await state('agent','Q','Z');
  await drive.history('撤销');await state('undo-last','Q','');
  await drive.history('重做');await state('redo-last','Q','Z');
  const selector='p[data-paragraph="'+last.paragraphId+'"]';
  await evaluate('document.querySelector('+JSON.stringify(selector)+')?.scrollIntoView({block:"center"})');
  await shot('register-last');
  await test.reopen();await state('cold','Q','Z');
  const saved=unzipSync(readFileSync(file));
  results.after=inspect(strFromU8(saved[main]));
  results.changedParts=Object.keys(saved).filter(key=>!Buffer.from(saved[key]).equals(before[key]));
  results.media=Object.keys(before).filter(k=>k.includes('/media/')).map(k=>[k,sha(saved[k])]);
  log();
  assert.deepEqual(results.initial,results.after);
  assert.deepEqual(results.changedParts,[main]);
  assert.deepEqual(Object.keys(before).filter(k=>!k.endsWith('/')).sort(),Object.keys(saved).filter(k=>!k.endsWith('/')).sort());
  await editEnd(b.length+1,'R');await state('continued','Q','ZR');
  ctx.passed('DOCX-07-DQ-04');
}

async function untouched(ctx,test,raw){
  const {host,project,workspace,openOffice,reopenSavedOffice,activeDocument,shot,savedChecklistSamples:out}=ctx;
  const digest=sha(raw),file=join(project,name),path=join(project,'ledger-copy.docx');
  const evidence={source:digest,events:[]};
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  async function event(label){
    const state=await status(),first=await test.read({scope:'body',limit:2});
    const item={label,state,first,sha:sha(readFileSync(file))};
    evidence.events.push(item);test.report('paths',evidence);
    assert.equal(item.sha,digest);
    assert.equal(state.dirty,false);
    return state;
  }
  await openOffice(name,surface);
  const first=await event('readonly');
  assert.equal(first.mode,'read');
  await shot('readonly-ledger');
  await reopenSavedOffice(name,surface);
  const before=await event('reopened');
  const native=host.runtime.tree.startById('mokrew.document.docx').get(before.id).native;
  const root=native.ast(),state=native.state();
  const output=native.serialize();
  evidence.serial=sha(output);
  assert.equal(evidence.serial,digest);
  const after=await event('serialization');
  for(const key of ['revision','cursor','historyNode'])assert.equal(before[key],after[key]);
  assert.strictEqual(root,native.ast());
  assert.equal(state.revision,native.state().revision);
  assert.throws(()=>native.outputReceipt(output.slice(0,-1)),/原件/u);
  const copy=await host.runtime.dispatch('document.save',{workspace:workspace.id,id:before.id,revision:before.revision,path});
  const bytes=readFileSync(path);
  writeFileSync(join(out,'ledger-copy.docx'),bytes);
  evidence.copy=copy;
  evidence.saved=sha(bytes);
  test.report('paths',evidence);
  assert.equal(sha(readFileSync(file)),digest);
  assert.equal(evidence.saved,digest);
  assert.equal(copy.dirty,false);
  assert.equal(copy.cursor,before.cursor);
  assert.strictEqual(native.ast(),root);
  assert.equal(native.state().revision,state.revision);
  assert.equal(copy.historyNode,before.historyNode);
  await shot('save-as-unchanged');
  await ctx.toggleMax(false);
  const title='.tab button.title[aria-label="'+name+'"]';
  const closed=await ctx.evaluate('Boolean('+ctx.ui(title)+')');
  if (closed) {
    await ctx.hit('Close original reader after Save As',title+' ~ .tab-close');
    await ctx.until(()=>ctx.evaluate('!'+ctx.ui(title)),'close source reader');
    await host.runtime.dispatch('document.discard',{id:before.id});
    await openOffice('ledger-copy.docx',surface);
  } else await reopenSavedOffice('ledger-copy.docx',surface);
  const readCopy=await event('copy-cold');
  assert.equal(readCopy.name,'ledger-copy.docx');
  assert.deepEqual(evidence.events.at(-1).first.items,evidence.events[0].first.items);
  ctx.passed('DOCX-07-DQ-01');
}

async function delayedViews(ctx,test,raw){
  const {host,activeDocument,hit,until,shot}=ctx;
  const evidence={input:sha(raw),reads:[]};
  const log=()=>test.report('views',evidence);
  await test.open();
  const id=await activeDocument(),native=host.runtime.tree.startById('mokrew.document.docx').get(id).native;
  const root=native.ast();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const a='first-reader',before=await status();
  const original=await test.pages('standard');
  const rows=original.map(row=>({
    sectionId:row.sectionId,storyType:row.storyType,label:row.label,width:row.paper.width,height:row.paper.height,
    spans:row.items.map(item=>({paragraphId:item.paragraphId,start:item.startOffset,end:item.endOffset,repeated:item.repeated})),
  }));
  const position=item=>({paragraphId:item.paragraphId,offset:item.startOffset});
  const select=item=>({start:position(item),end:{...position(item),offset:item.startOffset+1}});
  const publish=async(serial,count,complete,close=false)=>{
    const response=await host.runtime.dispatch('document.preview',{id,view:'word-paper-positions',
      revision:before.revision,viewId:a,complete,serial,close,profile:'standard',
      selection:select(original[0].items[0]),environment:original[0].environment,pages:rows.slice(0,count)});
    evidence.reads.push({serial,count,complete,close,recorded:response.content.recorded});log();
    return response.content.recorded;
  };
  assert.equal(await publish(1,1,false),true);
  const read=(viewId,page)=>test.read({viewId,scope:'page',page});
  const alpha=await read(a,1);
  assert.equal(alpha.pageCount,undefined);
  await assert.rejects(read(a,rows.length),/分页|排版/u);
  await hit('Open view tools','.document-ribbon [role=tab][aria-label="视图"]');
  await hit('Request a different line profile','.document-ribbon button[aria-label="兼容断行"]:enabled');
  const beta=await until(async()=>{
    const page=await read(undefined,1).catch(()=>undefined);
    return page?.environment?.includes('/desktop/')&&page?.pageCount&&page;
  },'desktop target stable');
  const b=beta.viewId,last=await read(b,beta.pageCount);
  const verify=async label=>{
    const current=await read(b,beta.pageCount);
    assert.equal(current.layoutId,last.layoutId);
    assert.deepEqual(current.items,last.items);
    const first=await read(b,1);
    assert.deepEqual(first.items,beta.items);
    evidence.reads.push({label,first,last:current});
    log();
  };
  evidence.before={alpha,beta};
  await shot('second-view');
  await verify('B-stable');
  assert.equal(await publish(2,rows.length,true),true);
  const tail=await read(a,rows.length);
  assert.notEqual(tail.layoutId,last.layoutId);
  const selection=await test.read({scope:'selection',viewId:a});
  assert.equal(selection.items[0].text,original[0].items[0].text.slice(0,1));
  evidence.finishedA={tail,selection};
  await verify('after-A');
  const pending=native.scheduleWordFieldLayout({kind:'word.refreshFields'},undefined,undefined,a).then(
    ()=>({published:true}),error=>({name:error.name,message:error.message}));
  assert.equal(await publish(3,0,false,true),true);
  evidence.cancelled=await pending;
  evidence.tasks=native.layoutStatus();
  log();
  assert.equal(evidence.cancelled.name,'AbortError');
  assert.equal(await publish(4,rows.length,true),false);
  await assert.rejects(read(a,1),/分页|布局/u);
  await verify('closed-A');
  const after=await status();
  assert.strictEqual(native.ast(),root);
  assert.equal(sha(native.serialize()),evidence.input);
  for(const key of ['revision','cursor','historyNode','dirty'])assert.equal(before[key],after[key]);
  ctx.passed('DOCX-07-CM-05');
}

async function authorizedBody(ctx,test,raw) {
  const {host,project,workspace,activeDocument,until,shot}=ctx;
  const path=join(project,name),app=host.runtime;
  const {createDocxDocumentSession:open}=await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
  const session=open(name,raw);
  const hit=session.read({scope:'search',query:'北岸',limit:100}).word.items.find(row=>row.cellId);
  const secret='private-note-fixture';
  session.apply({kind:'word.addComment',startParagraphId:hit.paragraphId,endParagraphId:hit.paragraphId,
    startOffset:hit.startOffset,endOffset:hit.endOffset,author:'Reviewer',text:hit.text+' '+secret,date:'2026-12-18T17:00:00Z'});
  const prepared=session.save();session.close();
  writeFileSync(path,prepared);
  writeFileSync(join(ctx.savedChecklistSamples,'input-'+name),prepared);
  await test.open();
  const id=await activeDocument(),before=await test.read({scope:'paragraph',id:hit.paragraphId});
  await insert(ctx,hit.paragraphId,hit.endOffset,'Q');
  await until(async()=>(await test.read({scope:'paragraph',id:hit.paragraphId})).text===before.text+'Q','active-only edit');
  const info=()=>app.dispatch('document.status',{workspace:workspace.id,id});
  const prior=await info(),grant={id:'body-only',scopes:['body']};
  const context={...app.tree.startById('mokrew.documents').context({workspace:workspace.id},new AbortController().signal),documentAccess:grant};
  const query=async(input,scope=context)=>{
    const plan=await app.tools.prepare('document_read',input,scope);
    const output=await plan.execute();
    return JSON.parse(output.text);
  };
  const evidence={source:sha(prepared),prior,events:[]};
  const record=()=>test.report('authorization',evidence);
  const both={...context,documentAccess:{id:'body-and-comments',scopes:['body','comments']}};
  for(const side of [{id},{path}]) {
    const search={scope:'search',storyId:'*',query:hit.text,limit:100};
    const positive=await query({...side,word:search},both);
    assert.ok(positive.content.word.items.some(x=>x.storyKind==='comment'));
    const read=async(extra)=>{
      const response=await query({...side,...extra});
      assert.equal(JSON.stringify(response).includes(secret),false);
      return response;
    };
    const body=await read({word:search});
    assert.ok(body.content.word.items.every(item=>item.storyKind==='body'));
    const target=await read({word:{scope:'paragraph',id:hit.paragraphId}});
    assert.equal(target.content.word.text,before.text+('id' in side?'Q':''));
    const review=await read({review:{stage:'save',targets}});
    assert.ok(review.content.results.every(r=>r.unchecked.includes('restricted-scope')&&r.local==='unknown'));
    const ungranted=await read({word:{scope:'search',storyId:'*',query:secret}});
    assert.equal(ungranted.content.word.items.length,0);
    const denied=[];
    for(const word of [{scope:'comments'},{scope:'package'},{scope:'digest'},
      {scope:'paragraph',id:hit.paragraphId,storyId:positive.content.word.items.find(x=>x.storyKind==='comment').storyId}]){
      await assert.rejects(read({word}),e=>{
        denied.push({scope:word.scope,code:e.code});
        return !e.message.includes(secret) && /授权/u.test(e.message);
      });
    }
    const out={source:'id' in side?'active':'disk',origin:review.content.origin,authorizedComment:true,
      text:target.content.word.text,body:body.content.word.items.length,hidden:ungranted.content.word.items.length,review:review.content.results,denied};
    evidence.events.push(out);
    record();
  }
  assert.notEqual(evidence.events[0].origin.binding,evidence.events[1].origin.binding);
  const pages=await test.pages('published');
  for(const p of pages) {
    const page=await query({id,word:{scope:'page',page:p.physical}});
    assert.equal(JSON.stringify(page).includes(secret),false);
    assert.equal(page.content.word.stories,undefined);
  }
  const limited={scope:'page',page:1,limit:1};
  const first=await query({id,word:limited});
  const cursor=first.content.word.nextCursor;
  assert.ok(cursor);
  assert.ok((await query({id,word:{...limited,cursor}})).content.word.items.length>0);
  const rejected=[];
  for(const [label,where,word,scope] of [
    ['disk-no-layout',{path},limited,context],
    ['absent-view',{id},{...limited,viewId:'closed-view'},context],
    ['absent-page',{id},{...limited,page:pages.length+1},context],
    ['different-grant',{id},{...limited,cursor},both],
    ['no-body',{id},limited,{...context,documentAccess:{id:'comment-only',scopes:['comments']}}]
  ]) {
    await assert.rejects(query({...where,word},scope),error=>{
      rejected.push({label,code:error.code});
      return error.code==='DOCUMENT_SCOPE_DENIED'&&!error.message.includes(secret);
    });
  }
  evidence.pageRejections=rejected;
  const pending=await app.tools.prepare('document_read',{id,word:{scope:'search',storyId:'*',query:hit.text}},context);
  grant.scopes.push('comments');
  await assert.rejects(pending.execute(),/授权/u);
  grant.scopes.pop();
  assert.deepEqual(prior,await info());
  assert.equal(sha(readFileSync(path)),evidence.source);
  evidence.pages=pages.length;
  const driver=localDocxDriver(ctx);
  await driver.history('撤销');
  await until(async()=>(await test.read({scope:'paragraph',id:hit.paragraphId})).text===before.text,'restore body');
  await test.pages('restored');
  await assert.rejects(query({id,word:{...limited,cursor}}),error=>{
    rejected.push({label:'retired-page',code:error.code});
    return error.code==='DOCUMENT_SCOPE_DENIED';
  });
  await driver.history('重做');
  await until(async()=>(await test.read({scope:'paragraph',id:hit.paragraphId})).text===before.text+'Q','redo body');
  record();
  await shot('restricted-views');
  ctx.passed('DOCX-07-CM-04');
}

async function checkRecoveryBatch(ctx,record,bytes) {
  const {project,ui,evaluate,host,until,hit,shot,call,toggleMax}=ctx;
  // The payload is DOCX, never a legacy binary file. Its registered .doc alias
  // must still recover to the extension declared by the OOXML package.
  const files=['Recovery-A.doc','Recovery-B.doc'];
  const copies=files.map(file=>file.replace(/\.doc$/u,'-recovered.docx'));
  const paths=files.map(file=>join(project,file)),outputs=copies.map(file=>join(project,file));
  const ids=[],expected=[],revisions=[],original=unzipSync(bytes);
  for(const path of paths)writeFileSync(path,bytes,{flag:'wx'});
  await evaluate('document.querySelector("[aria-label=文件工作区]").dispatchEvent(new Event("change",{bubbles:true}))');
  const status=i=>host.runtime.dispatch('document.status',{id:ids[i]});
  const text=async t=>(await t.read({scope:'paragraph',id:(await t.read({scope:'overview'})).firstEditablePosition.paragraphId})).text;
  for(const [i,file] of files.entries()){
    if(i)await toggleMax(false);
    const t=probe(ctx,file);
    await t.open();
    ids.push(await ctx.activeDocument());
    const id=(await t.read({scope:'overview'})).firstEditablePosition.paragraphId;
    const first=await text(t),suffix=i?'B':'A';
    assert.equal(first,'Fuel Lock Import Recovery');
    expected.push(first+suffix);
    await insert(ctx,id,first.length,suffix);
    await until(async()=>(await status(i)).dirty,'paper input '+file);
    assert.equal(await text(t),expected[i]);
    const s=await status(i);
    assert.equal(s.path,paths[i]);assert.equal(s.docxRecovery?.source,s.path);assert.equal(s.format,'docx');
    revisions.push(s.revision);
    record({file,id:ids[i],text:expected[i],revision:s.revision,recovery:s.docxRecovery});
  }
  assert.notEqual(ids[0],ids[1]);
  await toggleMax(false);
  const prompt='.editor-close-dialog[open]',picker='.path-picker[open]',accept=picker+' .path-picker-accept:enabled';
  const tabs=()=>evaluate('Array.from(document.querySelectorAll(".tab[data-document-id]"),t=>t.dataset.documentId)');
  const verify=async (label,count)=>{
    await until(async()=>JSON.stringify(await tabs())===JSON.stringify(ids.slice(count)),'open drafts '+label);
    const hashes=[];
    for(const i of [0,1]){
      assert.deepEqual(readFileSync(paths[i]),bytes);
      assert.equal(existsSync(outputs[i]),i<count);
      const s=await status(i);
      assert.equal(s.dirty,i>=count);assert.equal(s.path,i<count?outputs[i]:paths[i]);
      if(i>=count)assert.equal(s.revision,revisions[i]);
      else hashes.push(sha(readFileSync(outputs[i])));
    }
    record({label,tabs:await tabs(),source:sha(bytes),hashes});
  };
  const closeAll=async()=>{
    const point=await ctx.mousePoint('.tab button.title[aria-label="'+files[1]+'"]');
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',
      {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await hit('close both recovery drafts','.menu[role=menu] button:is([aria-label="关闭所有文件"],[aria-label="关闭全部"])');
  };
  const answer=async(i,save,label)=>{
    await until(()=>evaluate('Boolean('+ui(prompt)+')'),'recovery close '+label);
    const listed=await evaluate('Array.from('+ui(prompt)+'.querySelectorAll("li"),n=>n.innerText)');
    record({label,listed});await shot(label);
    assert.deepEqual(listed,[files[i]]);
    await hit(label,prompt+'[data-word-close] .actions button[aria-label="'+(save?'保存':'取消')+'"]');
    await until(()=>evaluate('!'+ui(prompt)),'close prompt dismissed');
    if(!save)return;
    await until(()=>evaluate('Boolean('+ui(accept)+')'),'save as '+copies[i]);
    assert.equal(await evaluate(ui(picker+' .path-picker-details input')+'?.value'),copies[i]);
  };
  await verify('both dirty',0);
  await closeAll();await answer(0,true,'first-draft');
  await hit('cancel first destination',picker+' .path-picker-action[aria-label="取消"]');
  await until(()=>evaluate('!'+ui(picker)),'destination cancelled');
  await verify('first cancelled',0);
  await closeAll();await answer(0,true,'retry-first');await hit('save first copy',accept);
  await answer(1,false,'cancel-second');await verify('second cancelled',1);
  const saved=readFileSync(outputs[0]);
  await closeAll();await answer(1,true,'retry-second');await hit('save second copy',accept);
  await verify('both saved',2);
  assert.deepEqual(readFileSync(outputs[0]),saved);
  for(const i of [0,1]){
    const file=readFileSync(outputs[i]),parts=unzipSync(file);
    for(const k of Object.keys(original))if(k!==main&&!k.endsWith('/'))assert.deepEqual(parts[k],original[k],k);
    writeFileSync(join(ctx.savedChecklistSamples,copies[i]),file);
    await host.runtime.dispatch('document.discard',{id:ids[i]});
    if(i)await toggleMax(false);
    await ctx.openOffice(copies[i],surface);
    assert.ok(!ids.includes(await ctx.activeDocument()));
    const cold=await text(probe(ctx,copies[i]));
    assert.equal(cold,expected[i]);assert.deepEqual(readFileSync(paths[i]),bytes);
    record({label:'cold',name:copies[i],text:cold,sha:sha(file)});
  }
  ctx.passed('DOCX recovery copies on close all');
}
