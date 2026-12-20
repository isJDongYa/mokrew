import assert from 'node:assert/strict';
import {chmodSync,copyFileSync,existsSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {action,editReady,page,owner,reader,stage,tool} from './check-pdf-core-metrics-desktop.mjs';
import {historyStep,waitPage,gesture,glyph,openText,key,exposePdfRibbonCommand as expose} from './check-pdf-local-desktop.mjs';
import {profile} from './check-pdf-text-tools-desktop.mjs';

const A='pdf-ui-visual-native-backgrounds-20261210.pdf';
const E='pdf-09-page-organization.pdf';
const H='pdf-ui-overlap-routing-20261210.pdf';
const tab=name=>'.document-ribbon [role=tab][aria-label="'+name+'"]';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const grid='.office-workspace[data-pdf-grid] ';
const card=n=>grid+'[data-office-pdf-page="'+n+'"]';
const prepare=async(ctx,compact,file,number=1)=>{
  await editReady(ctx,file,number);
  const {checkSize,record}=profile(ctx,compact);
  await checkSize();
  const {host,activeDocument,project,savedChecklistSamples}=ctx;
  const query=async(scope,params={})=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope,...params}})).content;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const path=join(project,file),source=hash(readFileSync(path));
  let prior=source;
  const persist=async name=>{
    assert.equal(hash(readFileSync(path)),prior);
    await ctx.saveDocument();
    copyFileSync(path,join(savedChecklistSamples,name+'.pdf'));
    const saved=hash(readFileSync(path));
    assert.notEqual(saved,prior);
    prior=saved;
    if(compact)await ctx.toggleMax(true);
    await ctx.reopenSavedOffice(file,page(1));await checkSize();
    assert.equal((await status()).dirty,false);
    return saved;
  };
  return {query,status,persist,record,path,source};
};
async function press(ctx,selector,modifiers=0,count=1) {
  const {evaluate,ui,call,until}=ctx;
  await evaluate(ui(selector)+'?.scrollIntoView({block:"center",inline:"nearest"})');
  const p=await until(()=>evaluate(`(()=>{
    const n=${ui(selector)},b=n?.getBoundingClientRect();
    if(!b?.width)return;
    const x=b.left+b.width/2,y=b.top+b.height/2;
    if(n.contains(document.elementFromPoint(x,y)))return {x,y};
  })()`),'physical target '+selector).catch(async error=>{
    const report=await evaluate(`(()=>{
      let node=${ui(selector)},list=[];
      for(let n=node;n&&list.length<9;n=n.parentElement){
        const {x,y,width,height}=n.getBoundingClientRect();
        list.push([n.className,x,y,width,height,getComputedStyle(n).display,getComputedStyle(n).overflow]);
      }
      return list;
    })()`);
    console.log('grid-diagnosis',JSON.stringify(report));
    await ctx.shot('grid-obstructed');throw error;
  });
  for(let clickCount=1;clickCount<=count;clickCount++)
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...p,modifiers,button:'left',clickCount,buttons:type==='mousePressed'?1:0});
  return p;
}
export const pageFixtures=[E];
const pageSeries=async(ctx,compact)=>{
  const {until,evaluate,ui,hit,host,activeDocument}=ctx;
  const {persist,record,source,status}=await prepare(ctx,compact,E);
  const input=grid+'input[aria-label="选择物理页码"]';
  const selection=()=>evaluate(`({pages:[...document.querySelectorAll("[data-pdf-grid] [data-office-pdf-page][aria-pressed=true]")].map(n=>+n.dataset.officePdfPage),
    count:${ui('.pdf-organize-count')}?.textContent,labels:${ui(grid+'.pdf-grid-labels')}?.textContent,range:${ui(input)}?.value})`);
  const angles=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pageSizes.map(p=>p.rotation??0);
  const original=[0,0,0,90,0,0],rotated=[90,90,0,90,90,0];
  assert.deepEqual(await angles(),original);
  await record('grid-before');
  await hit('page organization',tab('页面'));
  await press(ctx,await expose(ctx,'多列组织页面'));
  await until(()=>evaluate('document.querySelectorAll("[data-pdf-grid] [data-office-pdf-page]").length===6'),'six cards');
  await record('grid-entered');
  await press(ctx,card(1));await press(ctx,card(2),8);
  const spot=await press(ctx,card(5),process.platform==='darwin'?4:2);
  const verify=async(phase,expected,point)=>{
    await until(async()=>JSON.stringify(await angles())===JSON.stringify(expected),'rotation '+phase);
    const seen=await selection();
    console.log(phase,seen,expected);
    assert.deepEqual(seen.pages,[1,2,5]);assert.match(seen.count,/3 页已选/);
    assert.equal(seen.range,'1-2,5');
    await record(phase,point,{selection:seen,angles:expected});
  };
  await verify('grid-three',original,spot);
  const rotate=await press(ctx,grid+action('右旋所有选中页'));
  await verify('grid-rotated',rotated,rotate);
  await historyStep(ctx,'撤销',0);await verify('grid-undo',original);
  await historyStep(ctx,'重做',1);await verify('grid-redo',rotated);
  assert.equal(await evaluate(ui(card(3)+' small')+'.textContent'),'DIVIDER');
  await record('grid-divider-before');
  const divider=await press(ctx,card(3),0,2);
  await until(()=>evaluate('!document.querySelector("[data-pdf-grid]") && !!'+ui(page(3))+'?.width'),'double click opens DIVIDER');
  await until(()=>evaluate(ui('.pdf-page-status')+'.textContent.startsWith("3 / 6")'),'physical page three');
  assert.equal((await status()).cursor,1);
  await record('grid-divider-opened',divider,{label:'DIVIDER'});
  const saved=await persist('grid');
  assert.deepEqual(await angles(),rotated);
  await record('grid-reopened',undefined,{source,saved,angles:await angles()});
};
export const pagesWide=ctx=>pageSeries(ctx,false);
export const pagesCompact=ctx=>pageSeries(ctx,true);

export const quickFixtures=[E,A];
const title=name=>'.tab button.title[aria-label="'+name+'"]';
const fileRow=name=>'.file-row[aria-label="'+name+'"]';
const draft='.pdf-inline-text-input';
const dirty='.pdf-dirty-status:not([hidden])';
const fastSave='.office-quick-actions '+action('保存');
const tabState=({evaluate})=>evaluate(`[...document.querySelectorAll('[data-view=document] .tab')].map(n=>({
  name:n.querySelector('.title')?.getAttribute('aria-label'),selected:n.dataset.active==='true',id:n.dataset.documentId,
  dirty:!!n.querySelector('.tab-dirty:not([hidden])')}))`);
async function focusSeries(ctx,compact) {
  const {ui,hit,evaluate,until,activeDocument,resize,openOffice,toggleMax,project}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  await resize(1460,980);
  await owner(ctx);
  await openOffice(E,page(1));
  if(compact)await checkSize();
  else await toggleMax(false);
  const original=hash(readFileSync(join(project,A)));
  await record('file-before');
  const spot=await press(ctx,fileRow(A),0,2);
  await key(ctx,'ArrowDown',40);
  await until(()=>evaluate('!!'+ui(title(A))+' && !!'+ui(page(1))+'?.width && !!'+ui(fileRow(A)+'[aria-current=true]')),'file tree activated A');
  const state=await tabState(ctx);
  const focus=()=>evaluate(`[document.activeElement.className,document.activeElement.closest('.document-pane')?.className,document.activeElement.closest('.pdf-document')?.className]`);
  console.log('file',state,'focus',await focus());
  await record('file-arrow',spot,{state,focus:await focus()});
  assert.deepEqual(state.filter(t=>t.selected).map(t=>t.name),[A]);
  assert.equal(state.filter(t=>t.name===A).length,1);
  assert.equal(state.find(t=>t.name===A).id,await activeDocument());
  assert.ok((await focus())[2]);
  await key(ctx,'ArrowRight',39);
  assert.ok((await focus())[2]);
  if(!compact){await toggleMax(true);await checkSize()}
  else assert.ok(Math.abs(await evaluate(ui('[data-window="editor"] .document-pane')+'.getBoundingClientRect().width')-416)<2);
  await record('file-selected');
  assert.equal(hash(readFileSync(join(project,A))),original);
}
export const focusWide=ctx=>focusSeries(ctx,false);
export const focusCompact=ctx=>focusSeries(ctx,true);

const bodyText=async query=>(await query('text',{page:1})).items.map(n=>n.text).join('');
async function propose(ctx) {
  const {ui,evaluate,until,call}=ctx;
  await openText(ctx,'BOLD ',1);
  await evaluate(ui(draft)+'.setSelectionRange(6,10)');
  await call('Input.insertText',{text:'RED'});
  await until(()=>evaluate('!!'+ui('.pdf-inline-page-preview')+' && '+ui(draft)+'?.value==="Plain RED Italic"'),'native range preview');
}
async function quickSeries(ctx,compact) {
  const {ui,evaluate,until,host,savedChecklistSamples,activeDocument}=ctx;
  const {record,status,path,source,query}=await prepare(ctx,compact,A);
  const first=await status();
  const prior=await bodyText(query);
  await record('save-before');
  await propose(ctx);
  assert.match(await evaluate(ui(dirty)+'.textContent'),/输入待提交/u);
  assert.equal((await status()).dirty,false);
  assert.equal(await bodyText(query),prior);
  await record('save-draft',undefined,{source,prior});
  const current=await activeDocument();
  const service=host.runtime.tree.startById('mokrew.documents');
  const original=service.save;
  const dispatch=[];
  let release;
  const pause=new Promise(resolve=>{release=resolve});
  service.save=async function(id,...args){
    if(id===current){
      dispatch.push(id);
      await pause;
    }
    return original.call(this,id,...args);
  };
  try {
    const point=await press(ctx,fastSave);
    await until(()=>dispatch.length===1,'save reached the document service');
    const info=await evaluate(`({label:${ui(dirty)}?.textContent,disabled:${ui(fastSave)}.disabled,busy:${ui(fastSave)}.getAttribute('aria-busy')})`);
    console.log('quick-save',info);
    assert.deepEqual(info,{label:'正在保存…',disabled:true,busy:'true'});
    assert.equal((await status()).cursor,first.cursor+1);
    assert.equal((await status()).dirty,true);
    assert.equal(await bodyText(query),prior.replace('BOLD','RED'));
    await press(ctx,fastSave);
    await record('save-pending',point,{info,calls:dispatch.length});
    assert.equal(dispatch.length,1);
  } finally {
    release();
    service.save=original;
  }
  await until(async()=>!(await status()).dirty&&await evaluate('!'+ui(dirty)+' && !'+ui(fastSave)+'.disabled'),'completed save');
  assert.equal(dispatch.length,1);
  const saved=hash(readFileSync(path));
  assert.notEqual(saved,source);
  copyFileSync(path,join(savedChecklistSamples,'quick.pdf'));
  await record('save-done',undefined,{saved,calls:dispatch.length});
  await historyStep(ctx,'撤销',0);
  assert.equal(await bodyText(query),prior);
  await historyStep(ctx,'重做',1);
  assert.equal(await bodyText(query),prior.replace('BOLD','RED'));
  if(compact)await ctx.toggleMax(true);
  await ctx.reopenSavedOffice(A,page(1));
  await profile(ctx,compact).checkSize();
  assert.equal(await bodyText(query),prior.replace('BOLD','RED'));
  await record('save-reopened',undefined,{saved});
}
export const quickWide=ctx=>quickSeries(ctx,false);
export const quickCompact=ctx=>quickSeries(ctx,true);

async function switchSeries(ctx,compact){
  const {ui,openOffice,resize,toggleMax,evaluate,until,activeDocument,project}=ctx;
  await resize(1460,980);
  await owner(ctx);await openOffice(E,page(1));
  const e=await activeDocument(),eHash=hash(readFileSync(join(project,E)));
  await toggleMax(false);
  const {record,status,source,query,persist}=await prepare(ctx,compact,A);
  const a=await activeDocument(),before=await bodyText(query);
  const expect=before.replace('BOLD','RED');
  const inspect=async(active,changed)=>{
    const tabs=await tabState(ctx);
    assert.deepEqual(tabs.filter(t=>t.selected).map(t=>t.id),[active]);
    assert.deepEqual(tabs.filter(t=>t.dirty).map(t=>t.id),changed?[a]:[]);
    return tabs;
  };
  await record('switch-before',undefined,{source,eHash,tabs:await inspect(a,false)});
  await propose(ctx);
  assert.equal((await status()).dirty,false);
  await record('switch-typed',undefined,{tabs:await inspect(a,true)});
  const change=async(file,id)=>{
    const point=await press(ctx,title(file));
    await until(async()=>await activeDocument()===id&&await evaluate('!!'+ui(page(1))+'?.width'),'activate '+file);
    return point;
  };
  const atE=await change(E,e);
  assert.equal((await query('overview')).pageCount,6);
  assert.equal((await status()).cursor,0);
  assert.equal(await evaluate('!!'+ui(draft)+' || !!'+ui(dirty)),false);
  assert.doesNotMatch(await bodyText(query),/Plain RED/u);
  await record('switch-organization',atE,{tabs:await inspect(e,true)});
  const back=await change(A,a);
  await until(async()=>await bodyText(query)===expect,'active A contains its own edit');
  assert.equal((await status()).cursor,1);
  assert.equal((await status()).dirty,true);
  await record('switch-return',back,{tabs:await inspect(a,true),body:await bodyText(query)});
  await historyStep(ctx,'撤销',0);
  assert.equal(await bodyText(query),before);
  await historyStep(ctx,'重做',1);
  assert.equal(await bodyText(query),expect);
  const saved=await persist('switch');
  assert.equal(await bodyText(query),expect);
  assert.equal(hash(readFileSync(join(project,E))),eHash);
  await record('switch-reopened',undefined,{saved,eHash,tabs:await inspect(await activeDocument(),false)});
}
export const switchWide=ctx=>switchSeries(ctx,false);
export const switchCompact=ctx=>switchSeries(ctx,true);

const panel='.pdf-decoration-form ';
const decorationField=(name,tag='input')=>panel+tag+'[aria-label="'+name+'"]';
const watermarkSelector=decorationField('水印预设','select');
const watermarkFile='pdf-49-canal-map-background-and-image-watermark.pdf';
export const markFixtures=[watermarkFile];
async function inspectPaper(ctx,n,record,phase,before=''){
  const {valueOf,evaluate,until,ui,savedChecklistSamples}=ctx;
  await valueOf(decorationField('预览页'),String(n));
  const point=await press(ctx,panel+action('预览实际页面'));
  const image=ui(panel+'.pdf-decoration-draft'),label=ui(panel+'.pdf-decoration-status');
  const caption=await until(()=>evaluate(`
   !${image}?.hidden && ${image}.complete && ${image}.naturalWidth>0 &&
   ${label}.textContent.includes('第 ${n} 页') && ${label}.textContent`),'rendered draft '+n)
    .catch(async error=>{throw new Error(error.message+' '+await evaluate(label+'?.textContent'))});
  const bytes=Buffer.from(await evaluate(image+'.src.split(",")[1]'),'base64');
  const digest=hash(bytes);
  assert.notEqual(digest,before);
  writeFileSync(join(savedChecklistSamples,phase+'.png'),bytes);
  await record(phase,point,{caption,digest,previewPage:n});
  return digest;
}
async function waterSeries(ctx,compact){
  const {until,ui,hit,evaluate,valueOf}=ctx;
  const {query,status,persist,record,source}=await prepare(ctx,compact,E);
  const initial=await status();
  const marks=async()=>Promise.all(Array.from({length:6},async(_,i)=>(await query('page',{page:i+1})).decorations??[]));
  const clean=await marks();
  const body=await bodyText(query);
  await record('preset-before');
  await hit('organize pages',tab('页面'));
  await press(ctx,await expose(ctx,'添加文字水印'));
  await until(()=>evaluate('!!'+ui(watermarkSelector)),'choose a watermark preset');
  const seen=new Set();
  const value=name=>evaluate(ui(decorationField(name))+'.value');
  for(const [index,text] of ['绝密','严禁复制','内部资料','保密'].entries()){
    await valueOf(watermarkSelector,text);
    assert.equal(await value('文字'),text);
    assert.equal(await value('不透明度（%）'),'32');
    assert.equal(await value('旋转角度'),'32');
    assert.equal(await value('颜色'),text==='内部资料'?'#475d74':'#b0232a');
    const digest=await inspectPaper(ctx,1,record,'preset-'+index+'-first');
    assert.ok(!seen.has(digest));seen.add(digest);
    if(text!=='保密'){
      await valueOf(decorationField('文字'),text+'7');
      await inspectPaper(ctx,1,record,'preset-'+index+'-changed',digest);
    }else await inspectPaper(ctx,6,record,'preset-last',digest);
    assert.deepEqual(await marks(),clean);
    assert.deepEqual(await status(),initial);
  }
  const apply=await press(ctx,panel+action('应用'));
  await until(async()=>(await status()).cursor===1,'apply six real stamps').catch(async error=>{
    throw new Error(error.message+' '+await evaluate(ui(panel+'.pdf-decoration-status')+'?.textContent'));
  });
  const verify=async()=>{
    const found=await marks();
    for(const items of found){
      assert.equal(items.length,1);
      const item=items[0];
      assert.equal(item.text,'保密');
      assert.equal(item.decoration.role,'watermark');
      assert.ok(Math.abs(item.opacity-.32)<.00001);
      assert.equal(item.color.map(n=>Math.round(n*255)).join(','),'176,35,42');
    }
    assert.ok((await bodyText(query)).includes(body));
    return found;
  };
  const applied=await verify();
  await record('preset-applied',apply,{applied});
  await historyStep(ctx,'撤销',0);
  assert.deepEqual(await marks(),clean);
  await record('preset-undo');
  await historyStep(ctx,'重做',1);
  await verify();
  await record('preset-redo');
  const saved=await persist('preset');
  const reopened=await verify();
  await record('preset-reopened',undefined,{source,saved,reopened});
}
export const waterWide=ctx=>waterSeries(ctx,false);
export const waterCompact=ctx=>waterSeries(ctx,true);

async function removeSeries(ctx,compact){
  const {until,ui,hit,evaluate,valueOf,activeDocument}=ctx;
  const {query,status,persist,record,source}=await prepare(ctx,compact,watermarkFile);
  const original=await status();
  const start=async()=>{
    await hit('page controls',tab('页面'));
    return press(ctx,await expose(ctx,'删除水印'));
  };
  await record('remove-before');
  const untouched=await start();
  const notice=await until(()=>evaluate(ui('#notice')+'?.textContent.includes("未找到可独立删除") && '+ui('#notice')+'.textContent'),'leave unrecognized stream alone');
  assert.deepEqual(await status(),original);
  await record('remove-ambiguous',untouched,{notice});
  const stamp=(id,y)=>({operation:'appendText',pageNumber:1,x:73,y,text:'DRAFT',fontSize:22,
    opacity:.54,rotationDegrees:28,decoration:{role:'watermark',id}});
  const edits=[{operation:'appendText',pageNumber:1,x:83,y:205,text:'DRAFT',fontSize:14},
    {operation:'appendText',pageNumber:1,x:89,y:262,text:'DRAFT',fontSize:11,decoration:{role:'header',id:'release'}},
    stamp('other',96),stamp('release',144)];
  await tool(ctx,'document_edit',{id:await activeDocument(),revision:original.revision,edit:{operation:'batch',edits}});
  const marks=async deleted=>{
    const page=(await query('page',{page:1}));
    const state=page.decorations.map(t=>[t.decoration.role,t.decoration.id,t.text]);
    assert.deepEqual(state,[['header','release','DRAFT'],['watermark','other','DRAFT'],...(deleted?[]:[['watermark','release','DRAFT']])]);
    const items=(await query('text',{page:1,order:'drawing'})).items;
    assert.equal(items.filter(t=>t.text==='DRAFT'&&t.fontSize===14).length,1);
    assert.equal(items.filter(t=>t.text==='DRAFT').length,deleted?3:4);
    return state;
  };
  await marks(false);
  const staged=await persist('equal-text');
  await marks(false);
  await hit('edit saved marked copy','button.document-mode[aria-label="编辑"]');
  await record('remove-seeded',undefined,{source,staged});
  const opened=await start();
  const select=decorationField('选择水印组','select');
  await until(()=>evaluate('!!'+ui(select)),'select one authored group');
  const options=await evaluate('[...'+ui(select)+'.options].map(o=>[o.value,o.textContent])');
  assert.deepEqual(options.map(pair=>pair[0]),['other','release']);
  await valueOf(select,'release');
  await valueOf(decorationField('结束页'),'1');
  await record('remove-chosen',opened,{options,selection:'release',range:[1,1]});
  const preview=await inspectPaper(ctx,1,record,'remove-preview');
  await marks(false);
  const applied=await press(ctx,panel+action('应用'));
  await until(async()=>(await status()).cursor===1,'remove one independent stamp').catch(async error=>{
    throw new Error(error.message+' '+await evaluate(ui(panel+'.pdf-decoration-status')+'?.textContent'));
  });
  await record('remove-applied',applied,{preview,state:await marks(true)});
  await historyStep(ctx,'撤销',0);await record('remove-undo',undefined,{state:await marks(false)});
  await historyStep(ctx,'重做',1);await record('remove-redo',undefined,{state:await marks(true)});
  const saved=await persist('equal-removed');
  await record('remove-reopened',undefined,{source,staged,saved,state:await marks(true)});
}
export const removeWide=ctx=>removeSeries(ctx,false);
export const removeCompact=ctx=>removeSeries(ctx,true);

async function markQueue(ctx,compact){
  const {project,until,evaluate,ui,hit,valueOf,savedChecklistSamples}=ctx;
  const readOnly='read-only.pdf';
  const path=name=>join(project,name);
  copyFileSync(path(E),path(readOnly));
  const originals=new Map([A,E,readOnly].map(name=>[name,hash(readFileSync(path(name)))]));
  const {record,status,query}=await prepare(ctx,compact,A);
  const initial=await status(),initialBody=await bodyText(query);
  const root='.pdf-office-batch[open] ',files='.path-picker[open] ';
  const field=name=>root+'[aria-label="'+name+'"]';
  const button=name=>root+action(name);
  const row=(n,selector)=>root+'li:nth-child('+n+') '+selector;
  const messages=()=>evaluate('Array.from(document.querySelectorAll(".pdf-office-batch-state"),n=>n.textContent)');
  const queueReady=()=>until(()=>evaluate(ui(button('检查输出'))+'?.disabled===false'),'queue is ready');
  const choose=async file=>{
    await press(ctx,button('添加 PDF'));
    await hit('select '+file,files+'.path-picker-row[data-path='+JSON.stringify(path(file))+']');
    await hit('append file',files+'.path-picker-accept:enabled');
    await until(()=>evaluate('!'+ui(files.trim())),'return from picker');
    await queueReady();
  };
  const run=async label=>{
    const hit=await press(ctx,button(label)+':enabled');
    await queueReady();
    const output=await messages();
    console.log('watermark queue',label,output);
    return {hit,output};
  };
  const unchanged=async()=>{
    for(const [file,digest] of originals)assert.equal(hash(readFileSync(path(file))),digest);
    assert.deepEqual(await status(),initial);
    assert.equal(await bodyText(query),initialBody);
  };
  const open=async name=>{
    await hit('open page tools',tab('页面'));
    await press(ctx,await expose(ctx,name));await queueReady();
  };
  const close=async()=>{
    await press(ctx,button('关闭'));
    await until(()=>evaluate('!'+ui(root.trim())),'close batch');
  };
  const setName=(index,name)=>valueOf(row(index,'input[aria-label="输出文件名"]'),name);
  const remember=(file,label)=>{
    const bytes=readFileSync(path(file));
    copyFileSync(path(file),join(savedChecklistSamples,label+'.pdf'));
    return hash(bytes);
  };
  await record('mark-queue-before');
  chmodSync(path(readOnly),0o444);
  try{
    await open('批量添加水印');
    await choose(E);await choose(readOnly);
    await valueOf(field('水印组名'),'release');
    await valueOf(field('水印文字'),'保密');
    await valueOf(field('应用到'),'odd');
    for(const [i,name] of ['A-marked','E-marked','readonly-marked'].entries())await setName(i+1,name);
    const before=await run('检查输出');
    assert.match(before.output[0],/选中页 1/u);
    assert.match(before.output[1],/选中页 1, 3, 5/u);
    assert.match(before.output[2],/只读.*未写入页 1, 3, 5/u);
    await unchanged();
    await record('mark-queue-planned',before.hit,before);
    const created=await run('生成水印副本');
    assert.match(created.output[0],/已保存.*写入页 1$/u);
    assert.match(created.output[1],/已保存.*写入页 1, 3, 5$/u);
    assert.match(created.output[2],/只读/u);
    assert.ok(!existsSync(path('readonly-marked.pdf')));
    originals.set('A-marked.pdf',remember('A-marked.pdf','A-marked'));
    originals.set('E-marked.pdf',remember('E-marked.pdf','E-marked'));
    await record('mark-queue-written',created.hit,created);
    await close();await unchanged();
    await record('mark-queue-closed',undefined,{originals:[...originals]});
  }finally{chmodSync(path(readOnly),0o644)}
  const locked='E-marked.pdf';
  chmodSync(path(locked),0o444);
  try{
    await open('批量删除水印');
    await choose('A-marked.pdf');await choose(locked);
    await valueOf(field('选择水印组'),JSON.stringify(['release','保密']));
    for(const [i,name]of ['no-match','A-clean','E-clean'].entries())await setName(i+1,name);
    const before=await run('检查输出');
    assert.match(before.output[0],/无匹配.*未写出/u);
    assert.match(before.output[1],/选中页 1$/u);
    assert.match(before.output[2],/只读/u);
    await record('unmark-queue-planned',before.hit,before);
    const done=await run('生成水印副本');
    assert.match(done.output[1],/已保存.*写入页 1$/u);
    assert.ok(!existsSync(path('no-match.pdf'))&&!existsSync(path('E-clean.pdf')));
    originals.set('A-clean.pdf',remember('A-clean.pdf','A-clean'));
    await unchanged();
    await record('unmark-queue-partial',done.hit,done);
    chmodSync(path(locked),0o644);
    await press(ctx,row(3,action('重试此文件')));
    await queueReady();
    const retry=await run('检查输出');
    assert.match(retry.output[1],/已保存/u);
    assert.match(retry.output[2],/选中页 1, 3, 5$/u);
    await record('unmark-queue-retry',retry.hit,retry);
    const last=await run('生成水印副本');
    assert.match(last.output[2],/已保存.*写入页 1, 3, 5.*未匹配页 2, 4, 6/u);
    assert.ok(!existsSync(path('no-match.pdf'))&&!existsSync(path('A-clean (2).pdf')));
    remember('E-clean.pdf','E-clean');
    await record('unmark-queue-finished',last.hit,last);
    await close();await unchanged();
    await record('unmark-queue-closed',undefined,{originals:[...originals]});
    for(const [key,file] of [['A',A],['E',E]])copyFileSync(path(file),join(savedChecklistSamples,key+'-original.pdf'));
  }finally{chmodSync(path(locked),0o644)}
}
export const markQueueWide=ctx=>markQueue(ctx,false);
export const markQueueCompact=ctx=>markQueue(ctx,true);

const tagged='pdf-84-tagged-and-ruled-table-conversion.pdf';
const basic='pdf-51-harbor-tag-table-controls.pdf';
const merged='pdf-core-design2-20261218-b1fe91-merged-harbor.pdf';
export const taggedGrid=[tagged],harborGrid=[basic],mergedGrid=[merged];
const reviewDialog='dialog.pdf-table-review[open] ';
const cellButton=(table,row,column)=>reviewDialog+'.pdf-review-cell[data-table="'+table+'"][data-row="'+row+'"][data-column="'+column+'"]';
const cellInput=reviewDialog+'input[aria-label="单元格内容"]';
const confirmCell=reviewDialog+'input[type="checkbox"]';
const applyCell=reviewDialog+action('只修改此格');
async function checkedGrid(ctx,compact,file){
  const {project,until,evaluate,ui,valueOf}=ctx;
  const {record,persist,status,query,source}=await prepare(ctx,compact,file);
  const cells=async()=>query('tables',{page:1,tableBoundaries:true,limit:100});
  const before=await cells();
  const initial=await status();
  const verifyPrivate=async()=>{
    assert.deepEqual(await status(),initial);
    assert.deepEqual(await cells(),before);
    assert.equal(hash(readFileSync(join(project,file))),source);
  };
  const open=async()=>{
    const point=await press(ctx,await expose(ctx,'识别并编辑表格'));
    await until(()=>evaluate(ui(reviewDialog+'img')+'?.naturalWidth>0'),'original paper and editable table boundaries').catch(async e=>{
      throw new Error(e.message+' '+await evaluate(ui('#notice')+'?.textContent'));
    });
    return point;
  };
  const read=selector=>evaluate(ui(selector)+'?.textContent');
  const chosen=()=>read(reviewDialog+'.pdf-review-chosen');
  const disabled=selector=>evaluate(ui(selector)+'.disabled');
  await record('table-before',undefined,{tables:before.boundaries});
  const first=await open();
  const summary=await read(reviewDialog+'.pdf-review-summary');
  if(file===tagged){
    assert.match(summary,/4 行 × 3 列.*2 个合并格.*虚线边界/u);
    const top=await press(ctx,cellButton(1,1,1));
    assert.ok(await disabled(cellInput));
    assert.match(await chosen(),/Harbor manifest/u);
    await record('table-merged',top,{summary});
    const amount=await press(ctx,cellButton(1,3,2));
    assert.match(await chosen(),/24/u);
    assert.ok(!await disabled(cellInput));
    await record('table-read-cell',amount,{selection:await chosen()});
    const second=await press(ctx,cellButton(2,2,2));
    const next=await read(reviewDialog+'.pdf-review-summary');
    assert.match(next,/3 行 × 3 列.*线框/u);
    assert.match(await chosen(),/5.25/u);
    await record('table-second-grid',second,{next});
    await press(ctx,reviewDialog+action('关闭'));
    await until(()=>evaluate('!'+ui(reviewDialog.trim())),'grid released normal selection');
    await verifyPrivate();
    await openText(ctx,'Inspection ledger',5).catch(async error=>{
      await record('table-body-check');
      console.log('body check',await evaluate('JSON.stringify({tool:document.querySelector(".document-body.pdf-document")?.dataset.pdfTool,active:document.activeElement?.outerHTML.slice(0,240),notice:document.querySelector("#notice")?.textContent,range:getSelection()?.toString(),input:document.querySelector(".pdf-inline-text-input")?.value})'));
      throw error;
    });
    assert.equal(await evaluate(ui(draft)+'.value'),'Inspection ledger');
    await record('table-normal-body');
    await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(draft)),'body editing exited');
    await verifyPrivate();
    await record('table-body-released');
    return;
  }
  const row=file===merged?3:2;
  assert.ok(summary.includes(row+' 行 × 2 列'));
  assert.ok(summary.includes((row===3?1:0)+' 个合并格'));
  await record('table-inferred',first,{summary});
  const selected=await press(ctx,cellButton(1,row,2));
  assert.equal(await evaluate(ui(cellInput)+'.value'),'940 kg');
  const grip=reviewDialog+'.pdf-review-column:not([hidden])';
  const move=async dest=>{
    const [from,to]=await evaluate(`(()=>{
      const box=${ui(reviewDialog+'.pdf-review-paper')}.getBoundingClientRect(),r=${ui(grip)}.getBoundingClientRect();
      const y=r.top+r.height/2;
      return [{x:r.left+r.width/2,y},{x:box.left+box.width*${dest}/420,y}];
    })()`);
    await gesture(ctx,from,to,true);
    await until(()=>evaluate('Math.abs(Number('+ui(grip)+'.getAttribute("aria-valuenow"))-'+dest+')<1.1'),'drag divider to '+dest);
    return {from,to};
  };
  const bad=await move(174);
  assert.ok(await disabled(cellInput));
  assert.match(await read(reviewDialog+'.pdf-table-error'),/列线越过文字/u);
  await record('table-misplaced',bad.to,bad);
  await verifyPrivate();
  const restored=await move(149);
  assert.ok(!await disabled(cellInput));
  await valueOf(cellInput,'960 kg');
  assert.ok(await disabled(applyCell));
  await verifyPrivate();
  await record('table-reviewed',selected,{restored,caption:await chosen()});
  await press(ctx,confirmCell);
  assert.ok(!await disabled(applyCell));
  const accepted=await press(ctx,applyCell);
  await until(async()=>await evaluate('!'+ui(reviewDialog.trim()))&&(await status()).cursor===1,'one native cell edit')
    .catch(async e=>{throw new Error(e.message+' '+await read(reviewDialog+'.pdf-table-error')+' '+await read('#notice'))});
  const outline=items=>items.map(({text,rowIndex,columnIndex,columnSpan,rowSpan,role})=>[text,rowIndex,columnIndex,columnSpan,rowSpan,role]);
  const original=outline(before.items);
  const final=original.map(([text,...rest])=>[text==='940 kg'?'960 kg':text,...rest]);
  const verify=async wanted=>assert.deepEqual(outline((await cells()).items),wanted);
  await verify(final);
  await record('table-applied',accepted,{final});
  await historyStep(ctx,'撤销',0);await verify(original);await record('table-undo');
  await historyStep(ctx,'重做',1);await verify(final);await record('table-redo');
  const saved=await persist('revised');
  await verify(final);
  copyFileSync(join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pdf',file),join(ctx.savedChecklistSamples,'original.pdf'));
  await record('table-reopened',undefined,{source,saved,final});
}
export const taggedWide=ctx=>checkedGrid(ctx,false,tagged);
export const taggedCompact=ctx=>checkedGrid(ctx,true,tagged);
export const harborWide=ctx=>checkedGrid(ctx,false,basic);
export const harborCompact=ctx=>checkedGrid(ctx,true,basic);
export const mergedWide=ctx=>checkedGrid(ctx,false,merged);
export const mergedCompact=ctx=>checkedGrid(ctx,true,merged);

const workflow='pdf-31-control-room-signoff.pdf';
export const signoffFixtures=[workflow],draftFinalizeFixtures=[A];
const finalDialog='dialog.pdf-finalization[open] ';
async function startFinalization(ctx){
  const {ui,evaluate,hit,until}=ctx;
  await hit('protection tools',tab('保护'));
  const where=await press(ctx,await expose(ctx,'文档定稿'));
  await until(()=>evaluate('!!'+ui(finalDialog.trim())),'finalization review').catch(async e=>{
    throw new Error(e.message+' '+await evaluate(ui('#notice')+'?.textContent'));
  });
  return where;
}
async function finalizeDraft(ctx,compact){
  const {ui,evaluate,until}=ctx;
  const {record,status,query,source,path}=await prepare(ctx,compact,A);
  const text=await bodyText(query);
  const before=await status();
  await propose(ctx);
  await record('final-draft-before');
  await press(ctx,'.office-file-menu');
  const point=await press(ctx,'[role=menuitem][aria-label="文档定稿"]');
  await until(()=>evaluate('!!'+ui(finalDialog.trim())),'review from File without changing the active text tool');
  const state=async()=>{
    const changed=await status();
    assert.deepEqual(changed,before);
    assert.equal(await bodyText(query),text);
    assert.equal(hash(readFileSync(path)),source);
    const value=await evaluate(ui(draft)+'?.value');
    assert.equal(value,'Plain RED Italic');
    return value;
  };
  const caption=await evaluate(ui(finalDialog.trim())+'.innerText');
  console.log('final draft',caption);
  assert.match(caption,/草稿未提交/u);
  assert.match(caption,/固化/u);
  assert.ok(await evaluate(ui(finalDialog+action('另存定稿副本'))+'.disabled'));
  await record('final-draft-protected',point,{caption,draft:await state()});
  await press(ctx,finalDialog+action('取消'));
  await until(()=>evaluate('!'+ui(finalDialog.trim())),'dismiss finalization');
  await record('final-draft-returned',undefined,{draft:await state()});
  await evaluate(ui(draft)+'.focus()');
  await key(ctx,'Escape',27);
  await until(()=>evaluate('!'+ui(draft)),'explicitly cancel original draft');
  assert.deepEqual(await status(),before);
}
async function finalizeSelected(ctx,compact){
  const {approvalEdits}=await import('./pdf-finalization-edits.mjs');
  const {ui,evaluate,until,activeDocument,project,savedChecklistSamples,hit,valueOf,host}=ctx;
  const {record,status,persist,path,query}=await prepare(ctx,compact,workflow);
  const original=await status();
  await tool(ctx,'document_edit',{id:await activeDocument(),revision:original.revision,edit:{operation:'batch',edits:approvalEdits}});
  const staged=await persist('before-finalization');
  await hit('edit the prepared copy','button.document-mode[aria-label="编辑"]');
  const before=await status();
  await record('final-before',undefined,{staged,fields:(await query('fields')).items.map(f=>f.name)});
  const open=await startFinalization(ctx);
  const pick=selector=>press(ctx,finalDialog+'input'+selector);
  const check=finalDialog+action('预检定稿');
  const save=finalDialog+action('另存定稿副本');
  const summary=()=>evaluate(ui(finalDialog+'.pdf-finalization-summary')+'?.textContent');
  assert.equal(await evaluate('document.querySelectorAll("dialog.pdf-finalization input:disabled").length'),3);
  assert.ok(await evaluate(ui(save)+'.disabled'));
  await pick('[aria-label^="Released"]');
  await pick('[aria-label*="Square"]');
  await record('final-choice',open);
  const preflight=await press(ctx,check);
  await until(()=>evaluate('!'+ui(save)+'.disabled'),'successful preflight').catch(async e=>{throw new Error(e.message+' '+await summary())});
  const report=await summary();console.log('finalization report',report);
  assert.match(report,/固化 1 个字段、1 条批注/u);
  assert.match(report,/可填写字段 Further notes/u);
  assert.match(report,/保留 3 个签名字段，未新增签名/u);
  assert.deepEqual(await status(),before);
  await record('final-review',preflight,{report});
  await pick('[aria-label*="Square"]');
  assert.ok(await evaluate(ui(save)+'.disabled'));
  await pick('[aria-label*="Square"]');
  await press(ctx,check);
  await until(()=>evaluate('!'+ui(save)+'.disabled'),'confirm the reviewed choice');
  await press(ctx,save);
  const target='design2-finalized.pdf',picker='.path-picker[open] ',name=picker+'.path-picker-details input';
  await until(()=>evaluate('!!'+ui(name)),'choose a finalization path');
  assert.match(await evaluate(ui(name)+'.value'),/-final\.pdf$/u);
  await valueOf(name,target);
  await press(ctx,picker+'.path-picker-accept:enabled');
  const output=join(project,target);
  await until(async()=>existsSync(output)&&!await evaluate('!!'+ui(finalDialog.trim())),'independent finalized file')
    .catch(async e=>{throw new Error(e.message+' '+await evaluate(ui(picker.trim())+'?.innerText'))});
  assert.deepEqual(await status(),before);
  assert.equal(hash(readFileSync(path)),staged);
  copyFileSync(output,join(savedChecklistSamples,'after-finalization.pdf'));
  if(!compact)await ctx.toggleMax(false);
  await until(()=>evaluate('!!'+ui('.file-list')),'restore file tree');
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await hit('refresh the file tree','[role=menuitem][aria-label="刷新"]');
  await ctx.openOffice(target,page(1));
  await ctx.reopenSavedOffice(target,page(1));
  await profile(ctx,compact).checkSize();
  const fields=(await query('fields')).items;
  const notes=(await query('annotations',{page:2})).items;
  assert.equal(fields.length,4);
  assert.ok(fields.some(field=>field.name==='Further notes'&&field.value==='review later'));
  assert.ok(!fields.some(field=>field.name==='Released'));
  assert.ok(notes.some(a=>a.annotation.subtype==='Text'));
  await record('final-saved',undefined,{output:hash(readFileSync(output)),fields:fields.map(f=>f.name),notes:notes.map(n=>n.annotation.subtype)});
}
export const finalizeDraftWide=ctx=>finalizeDraft(ctx,false);
export const finalizeDraftCompact=ctx=>finalizeDraft(ctx,true);
export const finalizeSelectedWide=ctx=>finalizeSelected(ctx,false);
export const finalizeSelectedCompact=ctx=>finalizeSelected(ctx,true);

const localFiles=['user','command','agent'];
const localPageOutput={crop:[2,3,4,5],turn:90,color:'gray',printComments:false,printForms:true};
async function offlineExport(ctx,actor,id,record) {
  const {ui,evaluate,call,valueOf,host,until,savedChecklistSamples,hit}=ctx;
  const send=(name,args)=>host.runtime.dispatch(name,{id,...args});
  const request={page:1,dpi:96,background:'white'};
  const options={...localPageOutput,...request};
  const pngPath=join(savedChecklistSamples,actor+'.png');
  if(actor==='user'){
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:savedChecklistSamples});
    try{
      await hit('conversion tools',tab('转换'));
      await press(ctx,await expose(ctx,'当前页转图片'));
      const d='dialog.pdf-image-output[open] ';
      const input=caption=>d+'[aria-label="'+caption+'"]';
      const accept=d+action('导出 PNG')+':enabled';
      await until(()=>evaluate('!!'+ui(d+'img')+'?.naturalWidth'),'render initial page').catch(async e=>{
        await ctx.shot('pdf-offline-failure');
        console.error(await evaluate('['+ui(d.trim())+'?.innerText,'+ui('#notice')+'?.innerText,document.activeElement?.outerHTML.slice(0,180)]'));
        throw e;
      });
      await record('export-ready');
      await valueOf(input('分辨率 (dpi)'),'96');
      await valueOf(input('顺时针旋转'),'90');
      await valueOf(input('输出颜色'),'gray');
      for(const [i,side] of ['左','上','右','下'].entries())await valueOf(input(side+'裁剪 (pt)'),String(i+2));
      await press(ctx,input('真实批注'));
      await until(()=>evaluate('!!'+ui(accept)+' && !!'+ui(d+'img')+'?.naturalWidth'),'custom page preview');
      const controls=await evaluate(`[...document.querySelectorAll('dialog.pdf-image-output input,dialog.pdf-image-output select')].map(x=>[x.getAttribute('aria-label'),x.type==='checkbox'?x.checked:x.value])`);
      console.log('settings',controls);
      const preview=Buffer.from((await evaluate(ui(d+'img')+'.src')).split(',')[1],'base64');
      await record('export-configured',undefined,{controls});
      await press(ctx,accept);
      const actual=join(savedChecklistSamples,A.replace(/\.pdf$/u,'-1.png'));
      await until(()=>existsSync(actual)&&readFileSync(actual).length===preview.length,'output file');
      assert.deepEqual(hash(readFileSync(actual)),hash(preview));
      copyFileSync(actual,pngPath);
      await until(()=>evaluate('!'+ui(d.trim())),'finish page export');
    }finally{await call('Page.setDownloadBehavior',{behavior:'default'})}
    return readFileSync(pngPath);
  }
  let png;
  if(actor==='command'){
    const file=(await send('document.preview',{...options,view:'scan-export',mode:'page',pageNumbers:[1]})).content;
    assert.equal(file.mimeType,'image/png');
    png=Buffer.from(file.base64,'base64');
  }else{
    const invoke=async input=>{
      let result=await host.runtime.dispatch('tool.invoke',{name:'document_render',input,session:ctx.firstChat.id,workspace:ctx.workspace.id});
      if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource));
      if(!result.ok)throw new Error(result.text);
      return result;
    };
    const {snapshot}=(await tool(ctx,'document_read',{id,pdf:{scope:'overview'}})).content;
    const opts={id,...request,imageMode:'page',snapshot,pdfPageOutput:localPageOutput};
    for(const bad of [{imageMode:'placement'},{rect:[1,1,10,10]},{snapshot:'invalid'},
      {pdfPageOutput:{color:'indexed'}},{pdfPageOutput:{turn:10}},{pdfPageOutput:{printForms:0}},
      {pdfPageOutput:{crop:[0,1,2,3,4]}},{pdfPageOutput:{extra:true}},{dpi:601}]){
      await assert.rejects(invoke({...opts,...bad}));
    }
    const result=await invoke(opts);
    png=host.runtime.resources.bytes(result.resources[0]);
    console.log('rendered',result.text.slice(0,360));
  }
  assert.equal(png.subarray(1,4).toString(),'PNG');
  writeFileSync(pngPath,png);
  return png;
}

async function offline(ctx,compact){
  const {ui,evaluate,until,activeDocument,host,project,savedChecklistSamples,hit}=ctx;
  const probe=()=>JSON.parse(readFileSync(join(savedChecklistSamples,'network.json')));
  assert.deepEqual(probe().probes.map(p=>p.result),['ERR_OFFLINE','ERR_OFFLINE']);
  const name=actor=>actor==='user'?A:'offline-'+actor+'.pdf';
  for(const actor of localFiles.slice(1))copyFileSync(join(project,A),join(project,name(actor)));
  await owner(ctx);
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await hit('refresh the file tree','[role=menuitem][aria-label="刷新"]');
  const started=performance.now(),runs=[];
  for(const actor of localFiles){
    const file=name(actor);
    const {query,status,record,path,source}=await prepare(ctx,compact,file);
    const id=await activeDocument(),send=(name,args)=>host.runtime.dispatch(name,{id,...args});
    const summary=await query('overview');
    const capability=await query('capabilities');
    const {capabilities,permissions,pageCount}=summary;
    assert.deepEqual(capabilities,{read:true,edit:true});
    assert.equal(permissions.encrypted,false);
    assert.equal(capability.total,0);
    const before=await bodyText(query);
    const expected=before.replace('BOLD','RED');
    assert.notEqual(before,expected);
    await record(actor+'-opening',undefined,{actor,file,source,capabilities,permissions,before});
    const {revision}=await status();
    if(actor==='user'){
      await propose(ctx);
      await key(ctx,'Enter',13);
    }else{
      const target=(await query('text',{page:1})).items.find(node=>node.text==='BOLD ').editTarget;
      assert.ok(target);
      const edit={operation:'replaceText',target,pageNumber:1,text:'RED '};
      if(actor==='agent')await tool(ctx,'document_edit',{id,revision,edit});
      else await send('document.pdfEdit',{revision,edit});
    }
    await until(async()=> (await status()).cursor===1,actor+' committed one edit');
    assert.equal(await bodyText(query),expected);
    assert.equal(source,hash(readFileSync(path)));
    await record(actor+'-change');
    await historyStep(ctx,'撤销',0);
    assert.equal(await bodyText(query),before);
    await historyStep(ctx,'重做',1);
    assert.equal(await bodyText(query),expected);
    if(actor==='user')await press(ctx,fastSave);
    else if(actor==='command')await send('document.save',{revision:(await status()).revision});
    else await tool(ctx,'document_save',{id,revision:(await status()).revision});
    await until(async()=>!(await status()).dirty&&await evaluate('!'+ui(dirty)+' && !'+ui(fastSave)+'.disabled'),actor+' finished save');
    const saved=hash(readFileSync(path));
    assert.notEqual(source,saved);
    copyFileSync(path,join(savedChecklistSamples,actor+'.pdf'));
    const png=await offlineExport(ctx,actor,id,record);
    const output={png:hash(png),width:png.readUInt32BE(16),height:png.readUInt32BE(20)};
    console.log('offline',actor,source,saved,output);
    await record(actor+'-export',undefined,output);
    if(compact)await ctx.toggleMax(true);
    await ctx.reopenSavedOffice(file,page(1));
    await profile(ctx,compact).checkSize();
    assert.equal((await status()).dirty,false);
    assert.equal(await bodyText(query),expected);
    const result={source,before,expected,pageCount,capabilities,permissions,...output};
    runs.push({actor,file,id,saved,result,elapsedMs:performance.now()-started});
    writeFileSync(join(savedChecklistSamples,'offline.json'),JSON.stringify(runs,null,2));
    await record(actor+'-reopened',undefined,result);
    if(actor==='user'){
      await hit('resume editing after a fresh local open','button.document-mode[aria-label="编辑"]');
      await benchTab(ctx,'编辑');
      await openText(ctx,'RED ',1);
      assert.equal(await evaluate(ui(draft)+'.value'),'Plain RED Italic');
      await evaluate(ui(draft)+'.setSelectionRange(6,9)');
      await ctx.call('Input.insertText',{text:'SUN'});
      await until(()=>evaluate('!!'+ui('.pdf-inline-page-preview')+' && '+ui(draft)+'?.value==="Plain SUN Italic"'),'re-edit saved text without a connection');
      await record('re-edit-saved-word');
      await key(ctx,'Escape',27);
      assert.equal(hash(readFileSync(path)),saved);
      assert.equal(await bodyText(query),expected);
      assert.equal((await status()).dirty,false);
      await hit('return to the reader before opening a new local file','button.document-mode[aria-label="只读"]');
      await until(()=>evaluate('!!'+ui('button.document-mode[aria-label="编辑"]')),'exit user editing');
    }
    copyFileSync(join(savedChecklistSamples,'trace.json'),join(savedChecklistSamples,'trace-'+actor+'.json'));
    if(!compact)await ctx.toggleMax(false);
  }
  for(const current of runs.slice(1))assert.deepEqual(current.result,runs[0].result);
  const desktop=JSON.parse(readFileSync(join(savedChecklistSamples,'electron-network.json')));
  assert.ok(desktop.sessions>0&&desktop.requests.some(r=>r.via==='chromium'));
  for(const test of [probe(),desktop]){
    assert.deepEqual(test.probes.map(p=>p.result),['ERR_OFFLINE','ERR_OFFLINE']);
    assert.deepEqual(test.rejected.map(x=>x.host),['192.0.2.1','2001:db8::1']);
    assert.deepEqual(test.requests.filter(item=>!['localhost','127.0.0.1','::1','[::1]'].includes(item.host)),[]);
  }
}
export const localWide=ctx=>offline(ctx,false);
export const localCompact=ctx=>offline(ctx,true);

const reviewFile='pdf-18-annotation-review-and-measurement.pdf';
export const sideFixtures=[reviewFile];
async function sideReview(ctx,compact){
  const {evaluate,ui,until,hit,valueOf}=ctx;
  const {record,status,source,path,query}=await prepare(ctx,compact,reviewFile);
  const before=await status(),annotations=await query('annotations',{page:2});
  await record('review-entry');
  await hit('review ribbon',tab('批注'));
  await press(ctx,await expose(ctx,'批注列表'));
  await until(()=>evaluate('document.querySelectorAll(".pdf-review-row").length===4'),'four original cards');
  const reviewCaption='Review lift clearance';
  const card='.pdf-review-row[aria-label="'+reviewCaption+'"]';
  await press(ctx,card);
  const selected=stage(2)+' .pdf-selected-annotation';
  await until(()=>evaluate('!!'+ui(selected)),'activate the paper annotation');
  console.log('width controls',await evaluate(`[...document.querySelectorAll('[aria-label="适应宽度"]')].map(node=>[node.parentElement.className,node.offsetWidth,node.closest('[role="tabpanel"]')?.getAttribute('aria-label')])`));
  await record('review-selected');
  const quick='.office-quick-actions '+action('快速打印');
  const dialog='dialog.pdf-print-preview[open] ';
  await evaluate(`(()=>{
    window.officePrintJobs=[];
    window.beforePrintWatch=()=>officePrintJobs.push('print');
    window.addEventListener('beforeprint',beforePrintWatch);
    window.localPrintObserver=new MutationObserver(events=>{for(const event of events)for(const node of event.addedNodes)
      if(node.matches?.('.office-print-frame,.office-print-export'))officePrintJobs.push(node.className)});
    localPrintObserver.observe(document.body,{childList:true,subtree:true});
  })()`);
  const where=await press(ctx,quick);
  const image=dialog+'[data-pdf-print-page="2"] img';
  await until(()=>evaluate('!!'+ui(dialog+action('打印'))+'?.offsetWidth && !!'+ui(image)+'?.naturalWidth'),'print preview including selected page');
  const select=caption=>dialog+'[aria-label="'+caption+'"]';
  await record('quick-preview',where);
  await valueOf(select('打印页范围预设'),'selected');
  await press(ctx,select('打印批注'));
  await press(ctx,dialog+action('应用打印范围和设置'));
  await until(()=>evaluate('document.querySelectorAll("[data-pdf-print-page]").length===1 && !!'+ui(image)+'?.naturalWidth'),'selected sheet only');
  const info=await evaluate(`({
    range:${ui(select('打印页码范围'))}.value,policy:${ui(select('打印页范围预设'))}.value,
    printComments:${ui(select('打印批注'))}.checked,printFields:${ui(select('打印表单外观'))}.checked,
    file:!!${ui(dialog+action('导出打印版 PDF')+':enabled')},device:!!${ui(dialog+action('打印')+':enabled')},
    printer:${ui(select('打印机'))}?.selectedOptions?.[0]?.textContent
  })`);
  console.log('print settings',info);
  assert.equal(info.range,'2');assert.equal(info.policy,'selected');assert.equal(info.printComments,false);assert.ok(info.printFields&&info.file&&info.device);
  await record('quick-policy',undefined,info);
  await press(ctx,dialog+action('关闭'));
  await until(()=>evaluate('!'+ui(dialog.trim())),'closed without print');
  const jobs=await evaluate('(()=>{localPrintObserver.disconnect();window.removeEventListener("beforeprint",beforePrintWatch);return officePrintJobs})()');
  assert.deepEqual(jobs,[]);
  assert.ok(await evaluate('!!'+ui(selected)));
  assert.deepEqual(await status(),before);
  assert.deepEqual(await query('annotations',{page:2}),annotations);
  assert.equal(hash(readFileSync(path)),source);
  await record('quick-return',undefined,{jobs});
}
export const reviewQuickWide=ctx=>sideReview(ctx,false);
export const reviewQuickCompact=ctx=>sideReview(ctx,true);

const physical='pdf-02-page-boxes-rotation-labels.pdf';
export const physicalFixtures=[physical];
async function pageBounds({evaluate,ui},n){
  return evaluate(`(()=>{
    const viewport=${ui('.pdf-document')},side=${ui('.office-properties')};
    const rect=node=>node?.getBoundingClientRect().toJSON();
    return {view:rect(viewport),client:[viewport.clientWidth,viewport.clientHeight],
      stage:rect(${ui(stage(n))}),side:rect(side),overlay:getComputedStyle(side).position,
      zoom:${ui('.pdf-zoom-status')}?.textContent,devicePixelRatio};
  })()`);
}
async function sideWidth(ctx,compact){
  const {evaluate,ui,until,hit}=ctx;
  const {record,status,source,path}=await prepare(ctx,compact,reviewFile);
  const before=await status();
  await record('sidebar-entry');
  await hit('review ribbon',tab('批注'));
  await press(ctx,await expose(ctx,'批注列表'));
  await until(()=>evaluate('document.querySelectorAll(".pdf-review-row").length===4'),'four original cards');
  await hit('home ribbon',tab('开始'));
  const shown=await pageBounds(ctx,1);
  await record('sidebar-open',undefined,shown);
  const target=await press(ctx,await expose(ctx,'适应宽度'));
  await until(()=>evaluate(ui('.office-page-tools '+action('适应宽度'))+'?.getAttribute("aria-pressed")==="true"'),'select width');
  if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  const after=await pageBounds(ctx,1);
  console.log('side width',JSON.stringify(after));
  await record('sidebar-fit',target,after);
  assert.ok(after.side.width>0);
  assert.ok(Math.abs(after.stage.width+24-after.client[0])<1);
  assert.ok(after.view.right<=after.side.left+1&&after.stage.right<=after.side.left);
  assert.ok(after.stage.left>after.view.left);
  assert.deepEqual(await status(),before);
  assert.equal(hash(readFileSync(path)),source);
}
export const widthWide=ctx=>sideWidth(ctx,false);
export const widthCompact=ctx=>sideWidth(ctx,true);
async function fitPhysical(ctx,compact){
  const {evaluate,ui,until,hit}=ctx;
  const {record,status,source,path,query}=await prepare(ctx,compact,physical,3);
  const before=await status();
  const text=await bodyText(query);
  await record('size-open');
  await hit('home ribbon',tab('开始'));
  const choose=async name=>{
    const visible='.office-group-popup '+action(name);
    return press(ctx,await evaluate('!!'+ui(visible)+'?.offsetWidth')?visible:await expose(ctx,name));
  };
  const point=await choose('顺时针旋转视图');
  const paper=await until(async()=>{
    const box=await pageBounds(ctx,3);
    if(box.stage.width>box.stage.height)return box;
  },'cropped paper shown with a quarter turn');
  await record('size-rotated',point,paper);
  const actual=await choose('原始大小');
  const real=await pageBounds(ctx,3);
  console.log('actual',JSON.stringify(real));
  const exported=(await ctx.host.runtime.dispatch('document.preview',{id:await ctx.activeDocument(),view:'scan-export',
    mode:'page',pageNumbers:[3],dpi:96,turn:90})).content;
  const pixels=Buffer.from(exported.base64,'base64');
  const dimensions=[pixels.readUInt32BE(16),pixels.readUInt32BE(20)];
  writeFileSync(join(ctx.savedChecklistSamples,'size-actual.png'),pixels);
  assert.ok(Math.abs(dimensions[0]-real.stage.width)<1&&Math.abs(dimensions[1]-real.stage.height)<1);
  await record('size-actual',actual,{...real,dimensions});
  assert.ok(Math.abs(real.stage.width-547.276*96/72)<1);
  assert.ok(Math.abs(real.stage.height-371.528*96/72)<1);
  const fitted=await choose('适应整页');
  if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  const result=await pageBounds(ctx,3);
  console.log('fitted',JSON.stringify(result));
  await record('size-fit',fitted,result);
  const {stage:page,view,client}=result;
  const expected=Math.min((client[0]-24)/547.276,(client[1]-24)/371.528);
  assert.ok(page.top>=view.top-1&&page.bottom<=view.bottom+1&&page.left>=view.left-1&&page.right<=view.right+1);
  assert.ok(Math.abs(page.width-547.276*expected)<1&&Math.abs(page.height-371.528*expected)<1);
  assert.deepEqual(await status(),before);
  assert.equal(await bodyText(query),text);
  assert.equal(hash(readFileSync(path)),source);
}
export const physicalWide=ctx=>fitPhysical(ctx,false);
export const physicalCompact=ctx=>fitPhysical(ctx,true);

const canal='pdf-50-canal-native-links-bookmarks-and-text.pdf';
export const canalFixtures=[canal];
async function linkFlow(ctx,compact){
  const {evaluate,ui,call,until,valueOf,activeDocument,host}=ctx;
  const {record,status,source,persist,path,query}=await prepare(ctx,compact,canal);
  const links=async()=> (await query('annotations',{page:1})).items.filter(i=>i.annotation.subtype==='Link')
    .map(i=>({id:i.annotation.id,rect:i.rect,page:i.annotation.destination?.pageNumber,raw:i.annotation.rect}));
  const prior=await links();
  const sheets=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0];
  const {width,height}=await sheets();
  const point=async(x,y)=>{
    const {stage:sheet}=await pageBounds(ctx,1);
    return {x:sheet.left+sheet.width*x/width,y:sheet.bottom-sheet.height*y/height};
  };
  const target=await press(ctx,await expose(ctx,'在页上创建链接'));
  await until(()=>evaluate('!!'+ui('.pdf-document[data-pdf-drawing="link-area"]')),'arm new link');
  await record('link-start',target,{width,height,prior});
  const top=await point(54,195),bottom=await point(146,158);
  await gesture(ctx,top,bottom,true);
  const type='.form-popover select[aria-label="链接类型"]',to='.form-popover input[aria-label="目标页码"]';
  await until(()=>evaluate(ui(type)+'?.value==="page"'),'link to a physical page');
  await valueOf(to,'3');
  await record('link-draw',top,{bottom});
  await press(ctx,'.form-popover button[type=submit]');
  await until(async()=> (await status()).cursor===1,'commit page link');
  const drawn=await links();console.log('link on 50',JSON.stringify(drawn));
  assert.equal(drawn.length,prior.length+1);
  const item=drawn.at(-1);
  assert.equal(item.page,3);
  assert.ok(item.rect.every((v,i)=>Math.abs(v-[54,158,146,195][i])<2));
  await until(()=>evaluate('document.querySelectorAll("'+stage(1).replaceAll('"','\\"')+' .pdf-link-target-outline").length===2 && !!'+ui(page(1))+'?.width'),'remount both link outlines');
  const first=await point(100,176.5);
  await gesture(ctx,first);
  const frame=stage(1)+' .pdf-annotation-transform[data-pdf-link]';
  await until(()=>evaluate('!!'+ui(frame)),'select new link rectangle').catch(async e=>{
    await record('link-missing',first);throw e;
  });
  await record('link-selected',first);
  const movedPoint=await point(136,111);
  await gesture(ctx,first,movedPoint,true);
  await until(async()=> (await status()).cursor===2,'commit moved link').catch(async e=>{
    await record('link-unmoved',movedPoint,{drawn,current:await links()});throw e;
  });
  const moved=await links();console.log('moved',JSON.stringify(moved));
  assert.equal(moved.at(-1).page,3);
  assert.ok(Math.abs(moved.at(-1).rect[0]-item.rect[0]-36)<6);
  assert.ok(Math.abs(moved.at(-1).rect[1]-item.rect[1]+65.5)<6);
  assert.deepEqual(moved.slice(0,-1),prior);
  await record('link-moved',movedPoint,{moved});
  for(const [step,n,expected] of [['撤销',1,drawn],['撤销',0,prior],['重做',1,drawn],['重做',2,moved]]){
    await historyStep(ctx,step,n);assert.deepEqual(await links(),expected);
  }
  assert.equal(hash(readFileSync(path)),source);
  const saved=await persist('moving-link');
  assert.deepEqual(await links(),moved);
  const link=stage(1)+' button[data-pdf-link][aria-label="跳到 PDF 第 3"]';
  const current=()=>evaluate(ui('.pdf-page-status')+'?.textContent');
  await valueOf(reader+' input[data-zoom]','250%');
  const align=async()=>evaluate(`(()=>{
    const control=${ui(link)};control.scrollIntoView({block:'center',inline:'center'});
    const r=control.getBoundingClientRect(),x=r.left+r.width/2,y=r.top+r.height/2;
    return {x,y,hit:control.contains(document.elementFromPoint(x,y)),scroll:${ui('.pdf-document')}.scrollTop}
  })()`);
  const hand=reader+' '+action('拖动画布');
  await press(ctx,hand);
  await until(()=>evaluate('!!'+ui('.pdf-document[data-pdf-pan]')),'hand active');
  await until(()=>evaluate(ui('.pdf-zoom-status')+'?.textContent==="250%"'),'zoomed to the link');
  await until(async()=>{
    const reached=await align();
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
    return reached.scroll>100&&await evaluate(ui(link)+'.contains(document.elementFromPoint('+reached.x+','+reached.y+'))');
  },'keep the link centered after the first remount');
  const origin=await align();
  assert.ok(origin.hit);
  await record('link-pan-before',{x:origin.x,y:origin.y},{origin,saved});
  assert.ok(await evaluate(ui(link)+'.contains(document.elementFromPoint('+origin.x+','+origin.y+'))'));
  const mouse=(type,p)=>call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1});
  const from={x:origin.x,y:origin.y},end={x:origin.x,y:origin.y+63};
  await evaluate(`(()=>{
    window.linkCaptures=[];
    const v=${ui('.pdf-document')};
    for(const type of ['gotpointercapture','lostpointercapture']){
      v.addEventListener(type,e=>window.linkCaptures.push([type,e.pointerId,e.target===v]),{capture:true});
    }
  })()`);
  await mouse('mousePressed',from);
  await mouse('mouseMoved',{x:origin.x,y:origin.y+2});
  assert.deepEqual(await evaluate('linkCaptures'),[]);
  assert.equal(await evaluate(ui('.pdf-document')+'.scrollTop'),origin.scroll);
  await mouse('mouseMoved',end);
  await mouse('mouseMoved',{x:end.x,y:end.y+4});
  await key(ctx,'Escape',27);
  await mouse('mouseReleased',end);
  await until(()=>evaluate('!'+ui('.pdf-document[data-pdf-panning]')),'release the hand after Escape');
  assert.equal(await evaluate(ui('.pdf-document')+'.scrollTop'),origin.scroll);
  assert.match(await current(),/^1 \/ 3/u);
  await record('link-cancel',end,{captures:await evaluate('linkCaptures')});
  await mouse('mousePressed',from);
  await mouse('mouseMoved',{x:end.x,y:end.y-2});
  await mouse('mouseMoved',end);
  const moving=await evaluate(`({position:${ui('.pdf-document')}.scrollTop,hand:!!${ui('.pdf-document[data-pdf-panning]')}})`);
  await record('link-panning',end,moving);
  await mouse('mouseReleased',end);
  const now=await current();
  console.log('pan',origin,moving,now);
  const captures=await evaluate('linkCaptures');
  await record('link-release',end,{now,captures});
  assert.deepEqual(captures.map(c=>c[0]),['gotpointercapture','lostpointercapture','gotpointercapture','lostpointercapture']);
  assert.ok(moving.hand);
  assert.ok(Math.abs(origin.scroll-moving.position-63)<2);
  assert.match(now,/^1 \/ 3/u);
  await press(ctx,hand);
  const next=await align();assert.ok(next.hit);
  await gesture(ctx,{x:next.x,y:next.y});
  await until(async()=>await current()==='3 / 3 · SHEET-9','click the moved link to reach page 3');
  assert.equal(hash(readFileSync(path)),saved);
  assert.equal((await status()).dirty,false);
  await record('link-destination',next,{page:await current()});
}
export const linkFlowWide=ctx=>linkFlow(ctx,false);
export const linkFlowCompact=ctx=>linkFlow(ctx,true);

async function replaceCurrent(ctx,compact){
  const {searchPdfText}=await import('./check-pdf-local-desktop.mjs');
  const {ui,evaluate,until,valueOf}=ctx;
  const {record,query,status,persist}=await prepare(ctx,compact,A);
  const before=await bodyText(query);
  const count=async()=>(await query('search',{query:'te'})).items.length;
  assert.equal(await count(),3);
  await record('replace-opening');
  await searchPdfText(ctx,'te',3);
  const panel='.pdf-results:not([hidden]) ',replace=panel+action('预览文字替换');
  const dialog='dialog.pdf-find-replace[open] ';
  const confirm=dialog+action('替换已确认项目');
  const row=dialog+'.pdf-find-replace-match[aria-current] ';
  const span=panel+'output.pdf-result-change:not([hidden])';
  await record('replace-three');
  const change=async(replacement,n,previous,next)=>{
    const where=await press(ctx,replace);
    await until(()=>evaluate('!!'+ui(row+'input:not(:disabled)')),'preselected result available');
    assert.equal(await evaluate(ui(row+'mark')+'.textContent'),'te');
    await valueOf(dialog+'input[aria-label="替换为"]',replacement);
    assert.ok(await evaluate(ui(confirm)+'.disabled'));
    await press(ctx,row+'input');
    const ready=await until(()=>evaluate('!'+ui(confirm)+'?.disabled && '+ui(dialog+'[role=status]')+'?.textContent'),'preview current replacement');
    console.log('current',ready,await evaluate(ui(row+'input')+'.getAttribute("aria-label")'));
    assert.match(ready,/替换后定位下一项/u);
    assert.equal(await bodyText(query),previous);
    await record('replace-plan-'+n,where,{replacement,previous});
    const at=await press(ctx,confirm);
    await until(()=>evaluate('!'+ui(dialog.trim())),'close replacement after edit');
    const read=()=>evaluate(`({
      text:${ui(span)}?.textContent,count:${ui('.pdf-find-count')}?.textContent,
      current:${ui(panel+'.pdf-result-row[aria-current]')}?.dataset.match,
      excerpt:${ui(panel+'.pdf-result-row[aria-current]')}?.textContent,
      rows:document.querySelectorAll('.pdf-results .pdf-result-row').length,
      hit:getSelection()?.toString(),focus:document.activeElement?.className
    })`);
    await until(async()=>{const s=await read();return s.text&&s.rows===2&&s.hit==='te'},'refreshed results and the next occurrence',5600)
      .catch(async e=>{console.log('unexpected',await read(),await status());await record('replace-error-'+n);throw e});
    const result=await read();console.log('result',result);
    assert.equal(await bodyText(query),next);
    assert.equal(await count(),2);
    assert.equal(result.current,String(n));
    assert.equal(result.count,n+' / 2');
    assert.ok(result.text.endsWith('te → '+replacement));
    await record('replace-result-'+n,at,{result,previous,next});
    return result;
  };
  const middle=before.replace('White','Whiz');
  const first=await change('z',1,before,middle);
  assert.match(first.text,/第 1 页 · 片段 1 · 字符 4–5/u);
  assert.match(first.excerpt,/Whiz native text/u);
  const after=middle.replace('native text','native te!xt');
  const follow=await change('te!',2,middle,after);
  assert.match(follow.excerpt,/footer/u);
  assert.ok((await status()).dirty);
  for(const [step,n,expected] of [['撤销',1,middle],['撤销',0,before],['重做',1,middle],['重做',2,after]]){
    await historyStep(ctx,step,n);
    assert.equal(await bodyText(query),expected);
    assert.equal(await count(),n?2:3);
  }
  const saved=await persist('replace-next');
  assert.equal(await bodyText(query),after);
  assert.equal(await count(),2);
  await record('replace-saved',undefined,{saved,after});
}
export const replaceCurrentWide=ctx=>replaceCurrent(ctx,false);
export const replaceCurrentCompact=ctx=>replaceCurrent(ctx,true);

const fieldPage='dialog.pdf-field-editor[open] ';
const fieldValue=(name,type='input')=>fieldPage+type+'[aria-label="'+name+'"]';
const fieldControl=caption=>fieldPage+action(caption);
const dateWitness='pdf-ui-form-date-calculation-20261210.pdf';
export const formSamples=[H],validationSamples=[dateWitness];
async function benchTab(ctx,name){
  const {ui,evaluate,until}=ctx;
  await until(()=>evaluate('!!'+ui(tab(name))+'?.offsetWidth || !!'+ui('.document-ribbon .office-tab-overflow')+'?.offsetWidth'),'mount tabs including '+name);
  if(await evaluate(ui(tab(name))+'?.getAttribute("aria-selected")==="true"'))return;
  if(await evaluate('(()=>{const t='+ui(tab(name))+',b=t?.getBoundingClientRect();return !!b?.width&&t.contains(document.elementFromPoint(b.left+b.width/2,b.top+b.height/2))})()'))await press(ctx,tab(name));
  else{
    await press(ctx,'.document-ribbon .office-tab-overflow');
    await press(ctx,'[role=menuitem][aria-label="'+name+'"]');
  }
  await until(()=>evaluate(ui(tab(name))+'?.getAttribute("aria-selected")==="true"'),'show '+name);
}
async function enterFields(ctx,fill){
  const {ui,evaluate,until}=ctx;
  await benchTab(ctx,'填写并签名');
  const command=fill?'填写字段':'设计字段',tool=fill?'fill':'form';
  if(!await evaluate(ui('.pdf-document')+'.dataset.pdfTool==="'+tool+'"'))
    await press(ctx,await expose(ctx,command));
  if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  await until(()=>evaluate(ui('.pdf-document')+'.dataset.pdfTool==="'+tool+'"'),'enter '+command);
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
}
async function inspectField(ctx,compact){
  const {selectWidget,saveSettings}=await import('./check-pdf-local-desktop.mjs');
  const {evaluate,ui,until,valueOf,hit}=ctx;
  const {record,query,status,persist,path,source}=await prepare(ctx,compact,H,2);
  const fields=async()=> (await query('fields')).items;
  const current=async()=> (await fields()).find(f=>f.name==='next');
  const original=await current();
  assert.equal(original.widgets[0].borderStyle.width,1);
  assert.equal(original.widgets[0].borderStyle.style,'S');
  await enterFields(ctx,false);
  await record('form-opening');
  const duplicate=async(label)=>{
    const old=await status(),before=await fields();
    await selectWidget(ctx,'next');
    await valueOf(fieldValue('字段名'),'overlap');
    const feedback=await until(()=>evaluate(ui(fieldPage+'.pdf-field-feedback')+'?.textContent'),'explain duplicate field');
    assert.match(feedback,/同名.*overlap/u);
    assert.ok(await evaluate(ui(fieldControl('应用字段属性'))+'.disabled'));
    await record('form-duplicate-'+label,undefined,{feedback});
    await press(ctx,fieldControl('关闭'));
    await until(()=>evaluate('!'+ui(fieldPage.trim())+' && !!'+ui('.pdf-widget-transform-label[data-field-name="next"]')),'return to the same selected field');
    assert.deepEqual(await status(),old);
    assert.deepEqual(await fields(),before);
  };
  await duplicate('original');
  assert.equal(source,hash(readFileSync(path)));
  await selectWidget(ctx,'next');
  await press(ctx,fieldControl('外观'));
  const appearance=async()=>evaluate(`Object.fromEntries([...document.querySelectorAll("dialog.pdf-field-editor input,dialog.pdf-field-editor select")].filter(n=>['字号（pt）','字体','文字颜色','填充颜色','边框颜色','边框线型','边框宽度（pt）'].includes(n.getAttribute('aria-label'))).map(n=>[n.getAttribute('aria-label'),n.value]))`);
  const prior=await appearance();console.log('prior',prior);
  await record('form-before',undefined,{prior});
  for(const [label,value] of [['文字颜色','#007722'],['边框颜色','#2233ee'],['填充颜色','#ffedbb'],['边框宽度（pt）','2']])await valueOf(fieldValue(label),value);
  await valueOf(fieldValue('边框线型','select'),'D');
  const aimed=await appearance();
  assert.equal(aimed['字号（pt）'],'12');
  assert.ok(aimed['字体']&&aimed['字体']!=='—');
  assert.equal(aimed['边框线型'],'D');
  assert.equal(aimed['边框宽度（pt）'],'2');
  await record('form-aim',undefined,{aimed});
  await saveSettings(ctx,1);
  const expected=await current();
  assert.deepEqual(expected.widgets[0].borderStyle,{width:2,style:'D',dashPattern:[3]});
  await historyStep(ctx,'撤销',0);assert.deepEqual((await current()).widgets[0].borderStyle,original.widgets[0].borderStyle);
  await historyStep(ctx,'重做',1);assert.deepEqual((await current()).widgets[0].borderStyle,expected.widgets[0].borderStyle);
  const saved=await persist('styled-next');
  const reopened=await current();
  assert.deepEqual(reopened.widgets[0].borderStyle,expected.widgets[0].borderStyle);
  assert.equal(reopened.value,'Next value');
  assert.equal((await fields()).find(f=>f.name==='overlap').value,'Original');
  await valueOf(reader+' input[type=number]','2');
  await hit('edit the return copy','button.document-mode[aria-label="编辑"]');
  await enterFields(ctx,false);
  await until(()=>evaluate('!!'+ui(page(2))+'?.width && '+ui('.pdf-page-status')+'?.textContent.startsWith("2 /")'),'second page active');
  await selectWidget(ctx,'next');
  await press(ctx,fieldControl('外观'));
  const actual=await appearance();console.log('reopened',actual);
  assert.deepEqual(actual,aimed);
  await record('form-reopened',undefined,{saved,actual,reopened});
  await press(ctx,fieldControl('关闭'));
  await until(()=>evaluate('!!'+ui('.pdf-widget-transform-label[data-field-name="next"]')),'reselect next from its appearance dialog');
  await duplicate('return');
  await record('form-finish',undefined,{prior,aimed});
  assert.equal(saved,hash(readFileSync(path)));
}
export const inspectFieldWide=ctx=>inspectField(ctx,false);
export const inspectFieldCompact=ctx=>inspectField(ctx,true);

async function verifyLines(ctx,compact){
  const {selectWidget,saveSettings}=await import('./check-pdf-local-desktop.mjs');
  const {evaluate,ui,until,call}=ctx;
  const {record,query,status,persist,source,path}=await prepare(ctx,compact,H,2);
  const next=async()=> (await query('fields')).items.find(f=>f.name==='next');
  const control=tag=>stage(2)+' .pdf-page-widget '+tag+'[aria-label="Second page field"]';
  await enterFields(ctx,true);
  const single=control('input');
  await press(ctx,single);await key(ctx,'Enter',13);
  assert.equal(await evaluate(ui(single)+'.value'),'Next value');
  assert.equal((await status()).cursor,0);
  await record('lines-single');
  await enterFields(ctx,false);
  await selectWidget(ctx,'next');
  await press(ctx,fieldControl('选项'));
  const mode=fieldValue('多行');
  assert.ok(!await evaluate(ui(mode)+'.checked'));
  const at=await press(ctx,mode);
  assert.ok(!((await next()).flags&4096));
  await record('lines-option',at);
  await saveSettings(ctx,1);
  assert.ok((await next()).flags&4096);
  await enterFields(ctx,true);
  const multi=control('textarea');
  await press(ctx,multi);
  await evaluate(ui(multi)+'.select()');
  await call('Input.insertText',{text:'First'});
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13,text:'\r'});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await call('Input.insertText',{text:'Second'});
  assert.equal(await evaluate(ui(multi)+'.value'),'First\nSecond');
  assert.equal((await next()).value,'Next value');
  await record('lines-input');
  await key(ctx,'Tab',9);
  await until(async()=> (await status()).cursor===2,'commit multiline text');
  assert.equal((await next()).value.replace(/\r\n?/gu,'\n'),'First\nSecond');
  await record('lines-commit');
  for(const [step,n] of [['撤销',1],['撤销',0],['重做',1],['重做',2]]){
    await historyStep(ctx,step,n);
    const f=await next();
    assert.equal(!!(f.flags&4096),n!==0);
    assert.equal(f.value.replace(/\r\n?/gu,'\n'),n===2?'First\nSecond':'Next value');
  }
  assert.equal(hash(readFileSync(path)),source);
  const saved=await persist('two-lines');
  const final=await next();
  assert.ok(final.flags&4096);
  assert.equal(final.value.replace(/\r\n?/gu,'\n'),'First\nSecond');
  await record('lines-reopened',undefined,{saved,final});
}
export const linesWide=ctx=>verifyLines(ctx,false);
export const linesCompact=ctx=>verifyLines(ctx,true);
async function validateNumber(ctx,compact){
  const {selectWidget,saveSettings}=await import('./check-pdf-local-desktop.mjs');
  const {evaluate,ui,until,call,valueOf}=ctx;
  const {record,query,status,persist,source,path}=await prepare(ctx,compact,dateWitness);
  const amount=async()=> (await query('fields')).items.find(f=>f.name==='units_a');
  const total=async()=> (await query('fields')).items.find(f=>f.name==='units_total');
  await enterFields(ctx,false);
  await selectWidget(ctx,'units_a');
  await press(ctx,fieldControl('格式与验证'));
  await valueOf(fieldValue('格式','select'),'number');
  await valueOf(fieldValue('数值验证','select'),'bounds');
  await valueOf(fieldValue('最小值'),'1');
  await valueOf(fieldValue('最大值'),'4');
  await record('number-options');
  await saveSettings(ctx,1);
  await enterFields(ctx,true);
  const input=stage(1)+' .pdf-page-widget input[aria-label="Accepted units"]';
  const other=stage(1)+' .pdf-page-widget input[aria-label="Additional units"]';
  const read=()=>evaluate(`(()=>{
    const control=${ui(input)},issue=document.getElementById(control.getAttribute('aria-describedby'));
    const a=control.getBoundingClientRect(),b=issue.getBoundingClientRect();
    return {value:control.value,focused:document.activeElement===control,invalid:control.getAttribute('aria-invalid'),
      message:issue.innerText,visible:!!b.width&&!!b.height&&b.right>=a.left&&b.left<=a.right&&b.top<=a.bottom+12&&b.bottom>=a.top-12,
      control:a.toJSON(),feedback:b.toJSON()};
  })()`);
  const type=async value=>{
    await press(ctx,input);
    await evaluate(ui(input)+'.select()');
    await call('Input.insertText',{text:value});
    await press(ctx,other);
  };
  const initial=await status();
  assert.equal((await amount()).value,'2');
  await record('number-old',undefined,{entry:await read()});
  for(const bad of ['5','0']){
    await type(bad);
    const invalid=await until(async()=>{
      const r=await read();
      return r.focused&&r.invalid==='true'&&r.message&&r;
    },'invalid value returns focus '+bad,4000).catch(async e=>{console.log('focus error',await read(),await amount());await record('number-missing');throw e});
    console.log('invalid',JSON.stringify(invalid));
    await record('number-error-'+bad,undefined,invalid);
    assert.equal(invalid.value,bad);
    assert.ok(invalid.visible);assert.match(invalid.message,/1|4/u);
    assert.deepEqual(await status(),initial);
    assert.equal((await amount()).value,'2');
    assert.equal((await total()).value,'5');
    await key(ctx,'Escape',27);
    const restored=await read();
    assert.equal(restored.invalid,'false');
    assert.equal(restored.value,'2');
  }
  await type('4');
  await until(async()=> (await status()).cursor===2,'commit inclusive limit');
  const changed=await amount();
  assert.equal(Number(changed.value),4);
  await record('number-valid',undefined,{changed,total:await total()});
  for(const [step,n] of [['撤销',1],['撤销',0],['重做',1],['重做',2]]){
    await historyStep(ctx,step,n);
    assert.equal(Number((await amount()).value),n===2?4:2);
    assert.equal(!!(await amount()).numberRule,n!==0);
  }
  assert.equal(hash(readFileSync(path)),source);
  const saved=await persist('number-on-limit');
  const final=await amount();
  assert.equal(Number(final.value),4);
  assert.deepEqual(final.numberRule.range,{min:1,max:4});
  await record('number-reopened',undefined,{saved,final});
}
export const validateNumberWide=ctx=>validateNumber(ctx,false);
export const validateNumberCompact=ctx=>validateNumber(ctx,true);

export {prepare,press,benchTab,hash};

const offlineScan='pdf-05-image-only-ocr.pdf';
export const offlineScanFixtures=[offlineScan];
async function offlineOcr(ctx,compact){
  const {ui,evaluate,until,hit,openOffice,resize,activeDocument,project,savedChecklistSamples:dir}=ctx;
  const file=join(project,offlineScan),source=hash(readFileSync(file));
  const {record,checkSize}=profile(ctx,compact);
  await resize(1460,980);await owner(ctx);await openOffice(offlineScan,page(1));
  await hit('fit image-only page',reader+' '+action('适应整页'));
  await hit('edit scan','button.document-mode[aria-label="编辑"]');
  await checkSize();
  const status=async()=>ctx.host.runtime.dispatch('document.status',{id:await activeDocument()});
  const text=async()=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1,order:'drawing'}})).content.items;
  assert.deepEqual(await text(),[]);
  const initial=await status();
  const panel='.pdf-ocr-panel ',language=panel+'select[aria-label="识别语言"]';
  const start=panel+action('识别当前页')+':enabled',apply=panel+action('写入可搜索文字层')+':enabled';
  await benchTab(ctx,'工具');
  await press(ctx,await expose(ctx,'扫描识别'));
  if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
  await until(()=>evaluate('!!'+ui(language+' option[value="en-US"]')),'local English pack');
  await ctx.valueOf(language,'en-US');
  await record('offline-ocr-before');
  await press(ctx,start);
  const selected=panel+'[data-ocr-page="1"][data-ocr-status="done"] textarea';
  await until(()=>evaluate('!!'+ui(selected)),'recognize local page',30000);
  const lines=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selected)+'),x=>x.value)');
  assert.ok(lines.join('').length>3);
  assert.equal((await status()).revision,initial.revision);
  assert.deepEqual(await text(),[]);
  await record('offline-ocr-candidates',undefined,{lines});
  await press(ctx,apply);
  await until(async()=>(await status()).cursor===1,'commit recognized page',30000);
  const recognized=async()=>(await text()).filter(x=>x.sourceType==='ocr-hidden').map(x=>x.text);
  const actual=await recognized();
  console.log('recognized',lines,actual);
  assert.deepEqual(actual,lines);
  await historyStep(ctx,'撤销',0);
  assert.deepEqual(await text(),[]);
  await historyStep(ctx,'重做',1);
  assert.deepEqual(await recognized(),lines);
  assert.equal(hash(readFileSync(file)),source);
  await ctx.saveDocument();
  assert.notEqual(hash(readFileSync(file)),source);
  copyFileSync(file,join(dir,'offline-layer.pdf'));
  if(compact)await ctx.toggleMax(true);
  await ctx.reopenSavedOffice(offlineScan,page(1));
  await checkSize();
  assert.equal((await status()).dirty,false);
  assert.deepEqual(await recognized(),lines);
  const token=actual.join(' ').match(/[a-zA-Z]{4,}/u)?.[0];
  assert.ok(token);
  const count=actual.join(' ').toLowerCase().split(token.toLowerCase()).length-1;
  const {searchPdfText}=await import('./check-pdf-local-desktop.mjs');
  await searchPdfText(ctx,token,count);
  await record('offline-ocr-reopened',undefined,{source,lines,token,count});
  for(const name of ['network.json','electron-network.json']){
    const item=JSON.parse(readFileSync(join(dir,name)));
    assert.deepEqual(item.probes.map(p=>p.result),['ERR_OFFLINE','ERR_OFFLINE']);
    assert.deepEqual(item.rejected.map(x=>x.host),['192.0.2.1','2001:db8::1']);
    assert.deepEqual(item.requests.filter(item=>!['localhost','127.0.0.1','::1','[::1]'].includes(item.host)),[]);
  }
}
export const localOcrWide=ctx=>offlineOcr(ctx,false);
export const localOcrCompact=ctx=>offlineOcr(ctx,true);

async function checkPersistentColumns(ctx,compact) {
  const {evaluate,ui,until}=ctx;
  const {record,status,query,persist}=await prepare(ctx,compact,basic);
  const inspect=async()=>{
    const report=await query('tables',{page:1,tableBoundaries:true,limit:100});
    const table=report.boundaries.tables[0];
    return {id:table.id,x:table.xs,rows:table.rows,columns:table.columns,
      cells:table.cells.map(c=>({id:c.id,text:c.text,row:c.row,column:c.column,role:c.role,frame:c.frame,parts:c.parts}))};
  };
  const before=await inspect();
  assert.deepEqual(before.x,[42,152.5,263]);
  await press(ctx,await expose(ctx,'识别并编辑表格'));
  const grip=reviewDialog+'.pdf-review-column:not([hidden])';
  const commit=reviewDialog+action('应用整列宽度');
  await until(()=>evaluate(ui(reviewDialog+'img')+'?.naturalWidth>0'),'show cell frames');
  assert.ok(await evaluate('!!'+ui(commit)+'?.offsetWidth && '+ui(commit)+'.disabled'));
  const [from,to]=await evaluate(`(()=>{
    const box=${ui(reviewDialog+'.pdf-review-paper')}.getBoundingClientRect(),r=${ui(grip)}.getBoundingClientRect();
    const y=r.top+r.height/2;
    return [{x:r.left+r.width/2,y},{x:box.left+box.width*137/420,y}];
  })()`);
  await gesture(ctx,from,to,true);
  const x=await until(()=>evaluate('!'+ui(commit)+'.disabled && Number('+ui(grip)+'.getAttribute("aria-valuenow"))'),'allow new width');
  assert.ok(Math.abs(x-137)<1.1);
  assert.deepEqual(await inspect(),before);
  assert.equal((await status()).cursor,0);
  await record('column-width-draft',to,{before,x});
  await press(ctx,commit);
  await until(async()=>!await evaluate('!!'+ui(reviewDialog.trim()))&&(await status()).cursor===1,'apply one column change')
    .catch(async e=>{throw new Error(e.message+' '+await evaluate(ui(reviewDialog+'.pdf-table-error')+'?.textContent'))});
  const expected=structuredClone(before);
  expected.x[1]=x;
  for(const row of expected.cells){
    if(row.column===1)row.frame[2]=x-.5;
    else row.frame[0]=x+.5;
  }
  const compare=async wanted=>{
    const actual=await inspect();
    const normalize=table=>({...table,x:table.x.map(v=>+v.toFixed(3)),
      cells:table.cells.map(c=>({...c,frame:c.frame.map(v=>+v.toFixed(3))}))});
    assert.deepEqual(normalize(actual),normalize(wanted));
  };
  await compare(expected);
  await record('column-width-changed',undefined,{expected});
  await historyStep(ctx,'撤销',0);await compare(before);
  await historyStep(ctx,'重做',1);await compare(expected);
  const saved=await persist('resized-table');
  await compare(expected);
  await record('column-width-reopened',undefined,{saved,reopened:await inspect()});
}
export const columnWidthsWide=ctx=>checkPersistentColumns(ctx,false);
export const columnWidthsCompact=ctx=>checkPersistentColumns(ctx,true);

const tileSettings={'文字':'审阅2026','水印字体':'SimSun','字号（pt）':'16','不透明度（%）':'42','旋转角度':'20','平铺间距（pt）':'100'};
async function watermarkForm(ctx,values){
  for(const [label,value] of Object.entries(values)){
    const field=panel+'[aria-label="'+label+'"]';
    await ctx.until(()=>ctx.evaluate('Boolean('+ctx.ui(field)+')'),'watermark field '+label);
    await ctx.valueOf(field,value);
  }
}
async function applyDecoration(ctx,status,step){
  await press(ctx,panel+action('应用'));
  await ctx.until(async()=>(await status()).cursor===step,'apply decoration '+step).catch(async cause=>{
    throw new Error(cause.message+' '+await ctx.evaluate(ctx.ui(panel+'.pdf-decoration-status')+'?.textContent'),{cause});
  });
}
async function verifyTile(ctx,query,pages,angle){
  const data=[];
  for(let page=1;page<=3;page++){
    const items=(await query('page',{page})).decorations??[];
    assert.equal(items.length,pages.includes(page)?1:0,'one group on the selected pages only '+page);
    for(const mark of items){
      assert.equal(mark.text,'审阅2026');
      assert.equal(mark.fontSize,16);
      assert.equal(mark.decoration.id,'tiles');
      assert.equal(mark.decoration.face,'SimSun');
      assert.deepEqual(mark.decoration.grid,[1,1,100,100]);
      assert.ok(Math.abs(mark.opacity-.42)<.00001);
      assert.ok(Math.abs(mark.rotationDegrees-(page===2?90:0)-angle)<.001);
    }
    data.push(items);
  }
  const id=await ctx.activeDocument();
  const search=await ctx.host.runtime.dispatch('document.preview',{id,view:'search',query:'Canal map'});
  assert.ok(search.content.matches.length);
  return data;
}
async function tiles(ctx,compact){
  const {query,status,persist,record}=await prepare(ctx,compact,watermarkFile);
  await ctx.hit('page tools',tab('页面'));
  await press(ctx,await expose(ctx,'背景颜色'));
  await watermarkForm(ctx,{'结束页':'3','颜色':'#c7dfc7'});
  await applyDecoration(ctx,status,1);
  await historyStep(ctx,'撤销',0);
  await historyStep(ctx,'重做',1);
  await waitPage(ctx);
  await press(ctx,await expose(ctx,'添加文字水印'));
  await watermarkForm(ctx,{...tileSettings,'组名（同组替换）':'tiles','结束页':'2'});
  const single=await inspectPaper(ctx,1,record,'watermark-single');
  await watermarkForm(ctx,{'水印排列':'tile','平铺间距（pt）':'80','旋转角度':'30'});
  const dense=await inspectPaper(ctx,1,record,'watermark-dense',single);
  await watermarkForm(ctx,{'平铺间距（pt）':'100','旋转角度':'20'});
  await inspectPaper(ctx,1,record,'watermark-regular',dense);
  await applyDecoration(ctx,status,2);
  const initial=()=>verifyTile(ctx,query,[1,2],20);
  await initial();
  await historyStep(ctx,'撤销',1);
  await verifyTile(ctx,query,[],20);
  await historyStep(ctx,'重做',2);
  await initial();
  await persist('watermark-tiled');
  await initial();
  if(await ctx.evaluate('Boolean('+ctx.ui(action('编辑')+'.document-mode')+')'))await ctx.hit('enable editing',action('编辑')+'.document-mode');
  await ctx.hit('page tools',tab('页面'));
  const prior=(await status()).cursor;
  await waitPage(ctx);
  await ctx.evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  await press(ctx,await expose(ctx,'更新文字水印'));
  await watermarkForm(ctx,{'选择水印组':'tiles','起始页':'2','结束页':'3','旋转角度':'-25'});
  await inspectPaper(ctx,2,record,'watermark-new-range');
  await applyDecoration(ctx,status,prior+1);
  const updated=()=>verifyTile(ctx,query,[2,3],-25);
  await updated();
  await historyStep(ctx,'撤销',prior);
  await initial();
  await historyStep(ctx,'重做',prior+1);
  await updated();
  await persist('watermark-updated');
  await record('watermark-updated-reopen',undefined,{marks:await updated()});
}
export const tilesWide=ctx=>tiles(ctx,false);
export const tilesCompact=ctx=>tiles(ctx,true);

const watermarkArt='signature-30-green-review.png';
export const waterStyleSamples=[A,E,watermarkArt];
async function saveWater(ctx,compact){
  const {ui,evaluate,until,project,hit,valueOf}=ctx;
  const first=await prepare(ctx,compact,A);
  const text=async()=>press(ctx,await expose(ctx,'添加文字水印'));
  const close=async()=>{
    await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(panel.trim())),'close unsaved preview');
  };
  const save=async(name,control)=>{
    await watermarkForm(ctx,{'样式名称':name});
    await press(ctx,panel+action(control));
    await until(()=>evaluate(ui(panel+'.pdf-decoration-status')+'?.textContent.includes("已保存到本机")'),'save a local style');
    await close();
  };
  const image=async(useTemplate)=>{
    await press(ctx,await expose(ctx,'图片水印'));
    if(useTemplate)await valueOf('.form-popover [aria-label="图片水印样式"]','测试画稿');
    await evaluate(ui('.form-popover form')+'.requestSubmit()');
    if(!useTemplate){
      const picker='.path-picker[open] ';
      await hit('select the original PNG',picker+'.path-picker-row[data-path='+JSON.stringify(join(project,watermarkArt))+']');
      await hit('use PNG',picker+action('确认')+':enabled');
    }
    await until(()=>evaluate(ui(panel+'.pdf-decoration-draft:not([hidden])')+'?.naturalWidth'),'image watermark preview');
  };
  await hit('page controls',tab('页面'));
  await text();
  await watermarkForm(ctx,{...tileSettings,'组名（同组替换）':'source-only'});
  await save('测试字样','保存水印样式');
  await image(false);
  await watermarkForm(ctx,{'不透明度（%）':'66','图片层次':'back'});
  await inspectPaper(ctx,1,first.record,'style-save-art');
  await save('测试画稿','保存图片及样式');
  assert.equal((await first.status()).dirty,false);
  const stored=await evaluate(`JSON.parse(Object.entries(localStorage).find(([k])=>k.endsWith(':pdf-watermark-styles'))[1])`);
  assert.equal(stored.length,2);
  assert.ok(!JSON.stringify(stored).includes('source-only'));
  for(const style of stored){
    const keys=Object.keys(style.values);
    for(const key of ['group','last','first','name','document','path','revision'])assert.ok(!keys.includes(key));
  }
  assert.equal(stored[1].image.dataBase64,readFileSync(join(project,watermarkArt)).toString('base64'));
  await ctx.hit('reader before restart',action('只读')+'.document-mode');
  await until(()=>evaluate('!!'+ui('.document-reading-controls:not([hidden])')),'reader active');
  await ctx.toggleMax(false);
  const title='.tab button.title[aria-label='+JSON.stringify(A)+']';
  await hit('close source',title+' ~ .tab-close');
  await until(()=>evaluate('!'+ui(title)),'source closed before restart');
  const restart=await ctx.restartPdfWindow();
  assert.ok(restart.currentPid>0&&restart.priorPid!==restart.currentPid);
  const {query,status,record,persist}=await prepare(ctx,compact,E);
  await hit('page controls',tab('页面'));
  await text();
  await valueOf(watermarkSelector,'saved:测试字样');
  for(const [key,value] of Object.entries(tileSettings))assert.equal(await evaluate(ui(panel+'[aria-label="'+key+'"]')+'.value'),value);
  assert.equal(await evaluate(ui(decorationField('组名（同组替换）'))+'.value'),'watermark');
  assert.equal(await evaluate(ui(decorationField('结束页'))+'.value'),'6');
  await watermarkForm(ctx,{'结束页':'1'});
  await inspectPaper(ctx,1,record,'restored-watermark-text');
  await applyDecoration(ctx,status,1);
  await historyStep(ctx,'撤销',0);await historyStep(ctx,'重做',1);
  await waitPage(ctx);
  await image(true);
  assert.equal(await evaluate(ui(decorationField('不透明度（%）'))+'.value'),'66');
  assert.equal(await evaluate(ui(decorationField('图片层次','select'))+'.value'),'back');
  await inspectPaper(ctx,1,record,'restored-watermark-image');
  await applyDecoration(ctx,status,2);
  await historyStep(ctx,'撤销',1);await historyStep(ctx,'重做',2);
  await persist('watermark-style-reuse');
  const marks=(await query('page',{page:1})).decorations;
  assert.equal(marks.length,1);
  assert.equal(marks[0].text,'审阅2026');
  assert.equal(hash(readFileSync(first.path)),first.source);
  await record('restored-styles-reopened',undefined,{restart,marks,styles:stored.map(item=>({name:item.name,keys:Object.keys(item.values)}))});
}
export const saveWaterWide=ctx=>saveWater(ctx,false);
export const saveWaterCompact=ctx=>saveWater(ctx,true);
