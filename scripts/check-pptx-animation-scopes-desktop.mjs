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
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { setTimeout as delay } from 'node:timers/promises';

const file='pptx-17-master-layout-design.pptx';
export const pptxAnimationScopeFixtures=[file];
const ribbon='.document-ribbon:not([hidden])';
const tab=ribbon+' [role=tab][aria-label="动画"]';
const control=name=>ribbon+' button[aria-label="'+name+'"]:not(:disabled)';
const nav=n=>'.office-nav [data-slide-number="'+n+'"]';
const page=n=>'.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
const quick=label=>'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)';

export async function checkPptxAnimationScopesDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,mousePoint,hit,ui,until,resize,shot,passed,
    valueOf,saveDocument,reopenSavedOffice,host,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const source=open(path,readFileSync(path));
  try {
    for(const slideId of ['256','257','258']) {
      const shape=(shapeId,preset)=>source.apply({kind:'presentation.addAnimation',slideId,shapeId,preset,
        durationMs:500,delayMs:0,trigger:'onClick'});
      shape('2','appear');shape('3','wipe');shape('2','fade');
    }
    writeFileSync(path,source.serialize());
  } finally {source.close()}
  const rows=[];
  const preview=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation;
  const revision=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const read=async()=>(await preview()).slides.map(s=>s.animations.map(a=>[a.id,a.targetShapeId,a.preset]));
  const observe=async(name,expected)=>{
    const result=await until(async()=>{
      const result=await read();
      return JSON.stringify(expected)===JSON.stringify(result)?result:undefined;
    },'read animation sequence '+name);
    const at=await revision();
    rows.push({name,at,result});
    await until(()=>evaluate('Boolean('+ui('.document-body .slide-surface[data-document-revision="'+at+'"]')+')'),'paint '+name);
    return at;
  };
  const scopes=['删除选中对象所有动画','删除选中幻灯片的所有动画','删除演示文稿中的所有动画','更多删除选项…'];
  const form='.form-popover form';
  const select=async number=>{
    await hit('open animation ribbon',tab);
    const button=control('选择要删除的动画');
    await until(()=>evaluate('Boolean('+ui(button)+')'),'activate remove animation menu');
    await mouseClick(button);
    const label=scopes[number];
    const item='[role=menuitem][aria-label="'+label+'"]';
    await until(()=>evaluate('Boolean('+ui(item+':not(:disabled)')+')'),'enable '+label);
    await mouseClick(item);
    await until(()=>evaluate('Boolean('+ui(form)+')'),'confirm '+label);
    if (number===3) {
      await valueOf(form+' select[aria-label="删除范围"]','deck');
      await valueOf(form+' select[aria-label="指定效果"]','wipe');
    }
  };
  const change=async(index,expected,restore=true)=>{
    const label=scopes[index];
    const before=await revision();
    await select(index);
    await mouseClick(form+' button[aria-label="取消"]');
    await until(()=>evaluate('!'+ui(form)),'close without editing');
    assert.equal(await observe('cancel '+label,initial),before);
    await select(index);
    await shot('pptx-animation-delete-'+index);
    await mouseClick(form+' button[type=submit]');
    assert.equal(await observe('apply '+label,expected),before+1);
    await hit('undo deletion',quick('撤销'));
    assert.equal(await observe('undo '+label,initial),before+2);
    await hit('redo deletion',quick('重做'));
    assert.equal(await observe('redo '+label,expected),before+3);
    await saveDocument();
    const saved=open(path,readFileSync(path));
    try {
      const fromDisk=saved.ast().presentation.slides.map(s=>s.animations.map(a=>[a.id,a.targetShapeId,a.preset]));
      assert.deepEqual(fromDisk,expected);
      rows.push({name:'save and reopen '+label,result:fromDisk});
    } finally {saved.close()}
    if(restore) {
      const savedRevision=await revision();
      await hit('restore source effects',quick('撤销'));
      assert.equal(await observe('restore '+label,initial),savedRevision+1);
    }
  };
  await resize(1670,975);
  await openOffice(file,page(1));
  await hit('enable editing','.document-mode[aria-label="编辑"]');
  const initial=await read();
  assert.deepEqual(initial.map(s=>s.length),[3,3,3,0,0,0]);
  await hit('pick object 2',page(1)+' [data-slide-shape="2"]');
  await change(0,initial.map((list,i)=>i?list:list.filter(row=>row[1]!=='2')));
  await mouseClick(nav(1));
  const shift=await mousePoint(nav(2));
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...shift,
    button:'left',buttons:type==='mousePressed'?1:0,clickCount:1,modifiers:8});
  await until(()=>evaluate('Boolean('+ui(page(2))+')'),'finish switching pages before opening the menu');
  // Navigation schedules the new selection's ribbon on the next paint.
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  await change(1,initial.map((list,i)=>i>=2?list:[]));
  await change(2,initial.map(()=>[]));
  const retained=initial.map(list=>list.filter(row=>row[2]!=='wipe'));
  await change(3,retained,false);
  await reopenSavedOffice(file,page(1));
  assert.deepEqual(await read(),retained);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'animation-scopes.json'),JSON.stringify({file,initial,rows,retained},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'animation-scopes.pptx'),readFileSync(path));
  }
  passed('U-G31','U-G32','U-G33','U-G34');
}

export async function checkPptxAnimationDirectionsDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,mousePoint,hit,ui,until,resize,shot,passed,
    valueOf,saveDocument,reopenSavedOffice,host,savedChecklistSamples}=context;
  const dispatch=async (name,args={})=>host.runtime.dispatch('document.'+name,{id:await activeDocument(),...args});
  const read=async()=> (await dispatch('preview')).content.presentation.slides[0].animations;
  const timing=async()=> (await dispatch('preview',{view:'pptx-agent-ast',selector:{scope:'timing',detail:true,slideId:'256'}})).content.pptx;
  const revision=async()=>(await dispatch('status')).revision;
  const pane='.office-properties:not([hidden])';
  const row=id=>pane+' [data-slide-animation="'+id+'"]';
  const shape=id=>page(1)+' [data-slide-shape="'+id+'"]';
  const toolbar=label=>ribbon+' button[aria-label="'+label+'"]';
  const form='.form-popover form';
  const find=selector=>until(()=>evaluate('Boolean('+ui(selector)+')'),'locate '+selector);
  const change=async(name,run)=>{
    const before=await revision();
    await run();
    await until(async()=> (await revision())===before+1,'change '+name);
    await until(()=>evaluate(ui(page(1))+'?.dataset.documentRevision==="'+(before+1)+'"'),'paint '+name);
    const current=await read();
    assert.deepEqual((await timing()).animations.items,JSON.parse(JSON.stringify(current)));
    return current;
  };
  const choose=async(scope,name,value)=>{
    const selector=scope+' select[aria-label="'+name+'"]:not(:disabled)';
    await find(selector);
    if(await evaluate(ui(selector)+'.value')===String(value))return read();
    return change(name+' '+value,()=>valueOf(selector,String(value)));
  };
  const chooseRow=async id=>{
    const item=row(id)+' button[data-animation-control="select"]';
    await hit('select the animation '+id,item);
    await find(item+'[aria-pressed=true]');
    await find(row(id)+' select[aria-label="更改效果"]');
  };
  const addAgain=async preset=>{
    await hit('add another animation',control('添加动画'));
    await find(form);
    await valueOf(form+' select[aria-label="效果"]',preset);
    return change('add '+preset,()=>mouseClick(form+' button[type=submit]'));
  };
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await resize(1790,1070);
  await openOffice(file,page(1));
  await hit('edit the deck','.document-mode[aria-label="编辑"]');
  await hit('activate animations',tab);
  assert.equal((await read()).length,0);
  const availability=async()=>evaluate(`[${['出现','飞入','预览动画','删除动画'].map(label=>ui(toolbar(label))+'.disabled').join(',')}]`);
  const empty=await availability();
  assert.deepEqual(empty,[true,true,true,true]);
  await hit('pick the title',shape(2));
  const selection=await availability();
  assert.deepEqual(selection,[false,false,true,true]);
  const [appear]=await change('appear',()=>mouseClick(control('出现')));
  assert.deepEqual([appear.targetShapeId,appear.preset,appear.durationMs],['2','appear',500]);
  const after=await addAgain('appear');
  assert.equal(after.length,2);
  const [first,second]=after;
  assert.notEqual(first.id,second.id);
  assert.equal(first.preset,second.preset);
  await hit('open animation pane',control('动画窗格'));
  await chooseRow(second.id);
  const [before,fly]=await choose(row(second.id),'更改效果','fly-in');
  assert.deepEqual(before,first);
  assert.deepEqual([fly.id,fly.behaviorTimeNodeId,fly.preset,fly.presetSubtype,fly.durationMs,fly.trigger],
    [second.id,second.behaviorTimeNodeId,'fly-in',4,500,'onClick']);
  const directions=[];
  const direction=scope=>scope+' select[aria-label="飞入方向"]';
  for(const flags of [4,8,2,1,12,6,9,3]) {
    const from=(directions.length%2===0)?ribbon:row(second.id);
    const current=await choose(from,'飞入方向',flags);
    assert.equal(current[1].presetSubtype,flags);
    for (const scope of [ribbon,row(second.id)])await until(()=>evaluate(ui(direction(scope))+'?.value==="'+flags+'"'),'synchronize '+scope+' '+flags);
    await mouseClick(control('预览动画'));
    const frame=await until(()=>evaluate(`(() => {
      const node=${ui(shape(2))}, surface=${ui(page(1))};
      const effect=node.getAnimations().find(item=>item.effect.getKeyframes()[0].translate)?.effect;
      if(!effect)return;
      const [from,to]=effect.getKeyframes();
      return {from:from.translate,to:to.translate,ms:effect.getTiming().duration,stage:surface.offsetWidth};
    })()`),'play fly-in from '+flags);
    const [x,y=0]=frame.from.split(' ').map(v=>parseFloat(v));
    assert.equal(Math.sign(x),flags&8?-1:flags&2?1:0);
    assert.equal(Math.sign(y),flags&1?-1:flags&4?1:0);
    assert.equal(frame.ms,500);
    assert.ok(frame.to.split(' ').every(v=>parseFloat(v)===0));
    directions.push({flags,frame});
    if(await evaluate('Boolean('+ui(control('停止动画预览'))+')'))await mouseClick(control('停止动画预览'));
  }
  const speeds=[];
  for(const ms of [20000,5000,3000,2000,1000,500]) {
    const [a,b]=await choose(row(second.id),'速度',ms);
    assert.equal(b.durationMs,ms);
    assert.deepEqual(a,first);
    const input=ribbon+' input[aria-label="持续 (秒)"]';
    await until(()=>evaluate('Number('+ui(input)+'?.value)==='+ms/1000),'speed in ribbon');
    speeds.push(ms);
  }
  const starts=[];
  for (const [trigger,scope,start] of [['afterPrevious',row(second.id),500],['withPrevious',ribbon,0],['onClick',row(second.id),0]]) {
    const [a,b]=await choose(scope,'开始',trigger);
    assert.equal(b.trigger,trigger);
    const data=await timing();
    const schedule=data.schedule.items;
    assert.deepEqual(a,first);
    starts.push({trigger,schedule});
    for(const location of [ribbon,row(second.id)]) {
      const selector=location+' select[aria-label="开始"]';
      await until(()=>evaluate(ui(selector)+'?.value==="'+trigger+'"'),'sync trigger');
    }
    assert.equal(schedule[1].start,start);
  }
  const timingInput=label=>ribbon+' input[aria-label="'+label+' (秒)"]';
  for(const [label,value] of [['延迟','0.27'],['持续','0.75'],['延迟','0']]) {
    const field=label==='延迟'?'delayMs':'durationMs';
    const [,updated]=await change(label+' '+value,()=>valueOf(timingInput(label),value));
    assert.equal(updated[field],Math.round(Number(value)*1000));
    const unchanged=await revision();
    for(const invalid of ['-0.01','0.001']) {
      await valueOf(timingInput(label),invalid);
      assert.equal(await evaluate('Number('+ui(timingInput(label))+'.value)'),Number(value));
      assert.equal(await revision(),unchanged);
    }
  }
  await hit('select a different shape',shape(3));
  const other=await availability();
  assert.deepEqual(other,[false,false,true,true]);
  assert.equal(await evaluate('document.querySelectorAll("[data-slide-animation]").length'),2);
  await chooseRow(second.id);
  const recents=await evaluate(`[...${ui(row(second.id))}.querySelectorAll('select[aria-label="更改效果"] optgroup option')].map(o=>o.value)`);
  assert.ok(recents.includes('fly-in') && recents.includes('appear'),recents.join(','));
  await shot('pptx-eight-direction-fly-in');
  const final=await read();
  await hit('undo timing',quick('撤销'));
  await until(async()=> (await read())[1]?.delayMs===270,'undo to 270 ms');
  await hit('redo timing',quick('重做'));
  await until(async()=> (await read())[1]?.delayMs===0,'redo to zero delay');
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  assert.deepEqual(await read(),final);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'animation-directions.json'),JSON.stringify({file,empty,selection,other,recents,after,fly,directions,speeds,starts,final},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'animation-directions.pptx'),readFileSync(join(project,file)));
  }
  passed('U-G01','U-G14','U-G15','U-G16','U-G17','U-G18');
}

export async function checkPptxAnimationTextDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,hit,ui,until,resize,shot,passed,
    valueOf,saveDocument,reopenSavedOffice,host,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const src=open(path,readFileSync(path));
  const target={slideId:'256',shapeId:'2'};
  const lines=['中 W','A e\u0301'];
  const expected=['中',' ','W','A',' ','e\u0301'];
  try {
    src.apply({kind:'presentation.setShapeText',...target,paragraphs:lines.map(text=>({runs:[{text}]}))});
    src.apply({kind:'presentation.addAnimation',...target,preset:'appear',trigger:'onClick',durationMs:500});
    src.apply({kind:'presentation.setShowProperties',selection:{kind:'all'},loop:false,useTimings:false});
    writeFileSync(path,src.serialize());
  } finally {src.close()}
  const live=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
    selector:{scope:'timing',detail:true,slideId:'256'}})).content.pptx;
  const revision=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const key=async(key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const form='.form-popover form';
  const build=form+' select[aria-label="文字构建"]';
  const interval=form+' input[aria-label="逐字间隔（毫秒）"]';
  const node=page(1)+' [data-slide-shape="2"]';
  const ruler='.office-slideshow[open] [data-presentation-shape="2"]';
  const rows=[];
  const configure=async(value,cancel=false)=>{
    const before=await revision();
    await hit('open text properties',control('文本属性'));
    await until(()=>evaluate('Boolean('+ui(build)+')'),'show text build selector');
    if(cancel) {
      assert.equal(await evaluate(ui(build)+'.value'),'lt');
      assert.equal(await evaluate(ui(interval)+'.value'),'90');
    }
    await valueOf(build,value);
    await valueOf(interval,cancel?'620':'90');
    if(cancel)await key('Escape',27);else await mouseClick(form+' button[type=submit]');
    await until(()=>evaluate('!'+ui(form)),'close text options');
    await until(async()=>await revision()===before+Number(!cancel),'apply '+value);
    const timing=await live();
    const animation=timing.animations.items[0];
    const mode=cancel?'lt':value;
    assert.equal(animation.textIntervalMs,mode==='lt'?90:undefined);
    assert.equal(animation.paragraphBuild,mode==='p'?'p':undefined);
    if(mode==='p')assert.deepEqual(timing.schedule.items.map(item=>[item.branch,item.paragraph]),[['click:1',0],['click:2',1]]);
    else assert.equal(timing.schedule.items[0].end,mode==='lt'?950:500);
    rows.push({value,cancel,animation,schedule:timing.schedule.items});
    if(cancel)return;
    await until(()=>evaluate(ui(page(1))+'?.dataset.documentRevision==="'+(before+1)+'"'),'render text revision');
    await hit('undo '+value,quick('撤销'));
    await until(async()=>await revision()===before+2,'undo '+value);
    await hit('redo '+value,quick('重做'));
    await until(async()=>await revision()===before+3,'redo '+value);
    await saveDocument();
    const reopened=open(path,readFileSync(path));
    try {
      const first=reopened.ast().presentation.slides[0];
      assert.deepEqual(JSON.parse(JSON.stringify(first.animations[0])),JSON.parse(JSON.stringify(animation)));
      assert.equal(first.elements.find(shape=>shape.id==='2').text,lines.join('\n'));
      const schema=await reopened.validateSchema({part:first.partPath});
      assert.equal(schema.checkedParts,1);
      assert.equal(schema.issueCount,0);
    } finally {reopened.close()}
    await hit('reselect title',node);
    await hit('return to animation ribbon',tab);
  };
  const delays=async(selector,number)=>until(()=>evaluate(`(() => {
    const items=[...document.querySelectorAll(${JSON.stringify(selector)})];
    const frames=items.map(node=>({text:node.textContent,delay:node.getAnimations()[0]?.effect.getTiming().delay}));
    return frames.length===${number}&&frames.every(item=>item.delay!==undefined)&&frames;
  })()`),'read '+number+' live timing targets');
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await resize(1720,1010);
  await openOffice(file,page(1));
  await hit('edit text animation','.document-mode[aria-label="编辑"]');
  await hit('choose title',node);
  await hit('choose animation ribbon',tab);
  await configure('p');
  await mouseClick(control('预览动画'));
  const paragraphs=await delays(node+' .slide-text-paragraph',2);
  assert.deepEqual(paragraphs.map(item=>item.delay),[0,500]);
  await mouseClick(control('停止动画预览'));
  await configure('whole');
  await mouseClick(control('预览动画'));
  const whole=await delays(node,1);
  assert.deepEqual(whole.map(item=>item.delay),[0]);
  await mouseClick(control('停止动画预览'));
  await configure('lt');
  await configure('whole',true);
  await mouseClick(control('预览动画'));
  const letters=await delays(node+' [data-animation-glyph]',6);
  assert.deepEqual(letters.map(item=>item.delay),[0,90,180,270,360,450]);
  assert.deepEqual(letters.map(item=>item.text),expected);
  await mouseClick(control('停止动画预览'));
  await until(()=>evaluate('!'+ui(node+' [data-animation-glyph]')),'remove temporary glyphs');
  await reopenSavedOffice(file,page(1));
  const saved=await live();
  assert.equal(saved.animations.items[0].textIntervalMs,90);
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  await until(()=>evaluate('Boolean('+ui(ruler+' [data-animation-glyph]')+')'),'prepare glyphs on stage');
  await key('ArrowRight',39);
  const staged=await delays(ruler+' [data-animation-glyph]',6);
  assert.deepEqual(staged,letters);
  await shot('pptx-letters-on-stage');
  await key('Escape',27);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'animation-text.json'),JSON.stringify({file,lines,rows,paragraphs,whole,letters,staged},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'animation-text.pptx'),readFileSync(path));
  }
  passed('U-G27','U-G28','U-G29','U-G30');
}

export async function checkPptxAnimationPaneDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,mousePoint,hit,ui,until,resize,shot,passed,
    valueOf,saveDocument,reopenSavedOffice,host,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const src=open(path,readFileSync(path));
  try {
    for(const [shapeId,preset] of [['2','appear'],['3','wipe'],['4','fade']]) {
      src.apply({kind:'presentation.addAnimation',slideId:'256',shapeId,preset,durationMs:500,trigger:'onClick'});
    }
    src.apply({kind:'presentation.addAnimation',slideId:'257',shapeId:'2',preset:'appear',durationMs:500,trigger:'onClick'});
    writeFileSync(path,src.serialize());
  } finally {src.close()}
  const actions=[];
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation.slides[0].animations;
  const rev=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const pane='.office-properties:not([hidden])';
  const row=id=>pane+' [data-slide-animation="'+id+'"]';
  const selector=id=>row(id)+' [data-animation-control="select"]';
  const marker=id=>page(1)+' [data-slide-animation-marker="'+id+'"]';
  const form='.form-popover form';
  const ribbonTab=async()=>hit('animations tab',tab);
  const state=async(name,n,rows)=>until(()=>evaluate(`(() => {
    const page=${ui(page(n))};
    if(!page)return;
    const visible=[...document.querySelectorAll('${pane} [data-slide-animation]')].filter(el=>el.getClientRects().length);
    if(visible.length!==${rows})return;
    return {name:${JSON.stringify(name)},width:page.getBoundingClientRect().width,workspace:page.closest('.document-body')?.clientWidth,
      labels:visible.map(el=>el.querySelector('[data-animation-control="select"]').textContent)};
  })()`),'display '+name);
  await resize(1720,1000);
  await openOffice(file,page(1));
  await hit('edit deck','.document-mode[aria-label="编辑"]');
  await ribbonTab();
  const initial=await read();
  const [a,b,c]=initial;
  const start=await state('before',1,0);
  await hit('open animation pane',control('动画窗格'));
  const openState=await state('opened',1,3);
  await hit('middle effect',selector(b.id));
  await until(()=>evaluate(ui(marker(b.id))+'?.ariaPressed==="true"'),'highlight the middle object');
  await mouseClick(marker(c.id));
  await until(()=>evaluate(ui(selector(c.id))+'?.ariaPressed==="true"'),'select effect from mark');
  await mouseClick(nav(2));
  const other=await state('next',2,1);
  await mouseClick(nav(1));
  const returned=await state('return',1,3);
  assert.deepEqual(returned.labels,openState.labels);
  await ribbonTab();
  await hit('close pane',control('动画窗格'));
  const closed=await state('closed',1,0);
  assert.ok(closed.workspace>openState.workspace||closed.width>openState.width,JSON.stringify({openState,closed}));
  await hit('reopen pane',control('动画窗格'));
  await hit('select wipe',selector(b.id));
  const menu=async label=>{
    await until(()=>evaluate(`(() => {
      const button=${ui(selector(b.id))};
      if (!button)return;
      button.scrollIntoView({block:'nearest',inline:'nearest'});
      const rect=button.getBoundingClientRect();
      return button.contains(document.elementFromPoint(rect.left+rect.width/2,rect.top+rect.height/2));
    })()`),'reach the middle animation after layout');
    const point=await mousePoint(selector(b.id));
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'right',
      buttons:type==='mouseReleased'?0:2,clickCount:1});
    const choice='[role^=menuitem][aria-label="'+label+'"]';
    await until(()=>evaluate('Boolean('+ui(choice)+')'),'right-click '+label);
    await mouseClick(choice);
    actions.push(label);
  };
  for(const [label,trigger] of [['与上一动画同时','withPrevious'],['上一动画之后','afterPrevious'],['单击时','onClick']]) {
    await menu(label);
    await until(async()=> (await read())[1].trigger===trigger,'context trigger '+label);
    await until(()=>evaluate(ui(row(b.id)+' select[aria-label="开始"]')+'?.value==="'+trigger+'"'),'refresh trigger');
  }
  const before=await rev();
  await menu('效果选项');
  await until(()=>evaluate('Boolean('+ui(form+' input[aria-label="持续（毫秒）"]')+')'),'open effect options');
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(form)),'cancel effect options');
  assert.equal(await rev(),before);
  await menu('计时');
  await until(()=>evaluate('Boolean('+ui(form)+')'),'open effect timing');
  await valueOf(form+' input[aria-label="持续（秒）"]','0.625');
  await valueOf(form+' input[aria-label="延迟（秒）"]','0.125');
  await mouseClick(form+' button[type=submit]');
  const changed=await until(async()=>{
    const current=await read();
    return current[1].durationMs===625 && current[1].delayMs===125 && current;
  },'apply precise timing');
  for(const hidden of [true,false]){
    await menu('显示高级日程表');
    await until(()=>evaluate(ui(row(b.id)+' .office-slide-animation-track')+'?.hidden==='+hidden),'toggle timeline');
  }
  await shot('pptx-select-middle-animation');
  await menu('删除');
  const removed=await state('removed',1,2);
  assert.deepEqual(await read(),[a,c]);
  assert.ok(removed.labels[1].startsWith('2 · '));
  await hit('undo removal',quick('撤销'));
  await until(async()=>(await read()).length===3,'restore all three');
  assert.deepEqual(await read(),changed);
  await hit('redo removal',quick('重做'));
  await until(async()=>(await read()).length===2,'delete middle again');
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  assert.deepEqual(await read(),[a,c]);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'animation-pane.json'),JSON.stringify({file,start,openState,other,returned,closed,
      actions,initial,changed,removed},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'animation-pane.pptx'),readFileSync(path));
  }
  passed('U-G19','U-G20');
}

export async function checkPptxAnimationPathsDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,hit,ui,until,resize,shot,passed,
    saveDocument,reopenSavedOffice,host,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const source=open(path,readFileSync(path));
  try {
    source.apply({kind:'presentation.addShape',slideId:'256',shapeId:'22',name:'Path source',preset:'ellipse',
      bounds:{x:3000000,y:2780000,width:1700000,height:1230000}});
    writeFileSync(path,source.serialize());
  } finally {source.close()}
  const object=id=>page(1)+' [data-slide-shape="'+id+'"]';
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
    selector:{scope:'timing',detail:true,slideId:'256'}})).content.pptx.animations.items;
  const draft=page(1)+' .office-motion-draft';
  const paths=[];
  const ready=selector=>until(()=>evaluate('Boolean('+ui(selector)+')'),'find '+selector);
  const choose=async(label)=>{
    await hit('activate animations',tab);
    await hit('draw custom animation',control('绘制自定义路径'));
    const item='[role=menuitem][aria-label="'+label+'"]';
    await ready(item);
    await mouseClick(item);
    if(label!=='沿自选图形轮廓')await ready(draft);
  };
  const key=async(key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const draw=async(name,drag,points,cancel=false)=>{
    const original=await read();
    await choose(name);
    const rect=await evaluate(ui(page(1))+'.getBoundingClientRect().toJSON()');
    const press=async (type,[x,y])=>call('Input.dispatchMouseEvent',{type,button:'left',buttons:type==='mouseReleased'?0:1,
      x:rect.left+rect.width*x,y:rect.top+rect.height*y,clickCount:1});
    if(drag) {
      await press('mousePressed',points[0]);
      for(const point of points.slice(1)){await press('mouseMoved',point);await delay(35)}
      await press('mouseReleased',points.at(-1));
    } else if(points.length) {
      for(const pt of points) {
        await press('mousePressed',pt);
        await press('mouseReleased',pt);
      }
      await key(cancel?'Escape':'Enter',cancel?27:13);
    }
    if(cancel) {
      await until(()=>evaluate('!'+ui(draft)),'discard partial path');
      assert.deepEqual(await read(),original);
      return;
    }
    const effect=await until(async()=>{
      const data=await read();
      return data.length===original.length+1&&data.at(-1);
    },'commit '+name);
    assert.equal(effect.targetShapeId,'22');
    assert.equal(effect.preset,'motion-path');
    const overlay=page(1)+' .office-slide-motion-path:not(.office-motion-draft)';
    await ready(overlay+' .office-motion-direction');
    await until(()=>evaluate(ui(overlay+' .office-slide-motion-trace')+'?.getAttribute("d")==='+JSON.stringify(effect.motionPath.slice(0,-2))),'refresh selected '+name+' trace');
    const handles=await evaluate('Array.from('+ui(overlay)+'.querySelectorAll("[data-slide-motion-handle]"),b=>b.dataset.slideMotionHandle)');
    assert.ok(handles.length>1,JSON.stringify(handles));
    const path=effect.motionPath;
    if(name==='直线')assert.deepEqual(path.split(' ').filter(v=>isNaN(Number(v))),['M','L','E']);
    if(name==='曲线')assert.equal((path.match(/ C /gu)??[]).length,points.length-1);
    if(name==='任意多边形')assert.ok(path.endsWith(' Z E'));
    if(name==='自由曲线')assert.ok(handles.length>=4,JSON.stringify({handles,path}));
    if(name==='沿自选图形轮廓')assert.ok(path.endsWith(' Z E')&&handles.length>=60,JSON.stringify({path,handles}));
    const row='.office-properties:not([hidden]) [data-slide-animation="'+effect.id+'"]';
    const preview=row+' [data-animation-control="preview"]';
    await ready(preview);
    await evaluate(ui(preview)+'.scrollIntoView({block:"nearest"})');
    await mouseClick(preview);
    const frames=await until(()=>evaluate(`(() => {
      const effect=${ui(object(22))}.getAnimations().find(a=>a.effect.getKeyframes()[0]?.translate)?.effect;
      return effect?.getKeyframes().map(item=>item.translate);
    })()`),'preview '+name);
    assert.ok(frames.length>10&&new Set(frames).size>5);
    await mouseClick(control('停止动画预览'));
    paths.push({name,effect,handles,frames});
    await hit('undo path',quick('撤销'));
    await until(async()=>(await read()).length===original.length,'undo '+name);
    assert.deepEqual(await read(),original);
    await hit('redo path',quick('重做'));
    await until(async()=>(await read()).at(-1)?.motionPath===path,'redo '+name);
    await hit('restore selected object',object(22));
  };
  await resize(1750,1050);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(file,page(1));
  await hit('enable editing','.document-mode[aria-label="编辑"]');
  await hit('animations tab',tab);
  assert.equal(await evaluate('Boolean('+ui(control('绘制自定义路径'))+')'),false);
  await hit('select ellipse',object(22));
  const points=[[.32,.48],[.41,.27],[.50,.52],[.67,.37],[.79,.49]];
  await draw('任意多边形',false,points.slice(0,3),true);
  await hit('select ellipse again',object(22));
  await draw('直线',true,points.slice(0,2));
  await draw('曲线',false,points);
  await draw('任意多边形',false,[...points,points[0]]);
  await draw('自由曲线',true,points);
  await draw('沿自选图形轮廓',false,[]);
  await shot('pptx-motion-path-outline');
  const before=await read();
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  assert.deepEqual(await read(),before);
  const cold=open(path,readFileSync(path));
  try {
    const schema=await cold.validateSchema({part:cold.ast().presentation.slides[0].partPath});
    assert.equal(schema.checkedParts,1);
    assert.equal(schema.issueCount,0);
  } finally {cold.close()}
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'animation-paths.json'),JSON.stringify({file,paths},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'animation-paths.pptx'),readFileSync(path));
  }
  passed('U-G22','U-G23','U-G24','U-G25','U-G26');
}

const painter='pptx-20-object-painters-and-drawing.pptx';
export const pptxAnimationBrushFixtures=[painter];
export async function checkPptxAnimationBrushDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,hit,ui,until,resize,shot,passed,
    saveDocument,reopenSavedOffice,host,savedChecklistSamples}=context;
  await resize(1770,1040);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(painter,page(1));
  await hit('enable editing','.document-mode[aria-label="编辑"]');
  const object=(n,id)=>page(n)+' [data-slide-shape="'+id+'"]';
  const brush='.document-body[data-slide-brush="animation"]';
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation.slides;
  const revision=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const go=async n=>{
    await until(()=>evaluate('Boolean('+ui(object(1,'4'))+' || '+ui(object(2,'4'))+')'),'ready edited scene');
    if(!await evaluate('Boolean('+ui(nav(n)+'[aria-current="page"]')+')'))await mouseClick(nav(n));
    await until(()=>evaluate('Boolean('+ui(page(n))+')'),'activate page '+n);
  };
  const armed=async value=>until(()=>evaluate('Boolean('+ui(brush)+')==='+value),'set animation painter '+value);
  const leave=async()=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await armed(false);
  };
  const start=async name=>{
    const btn=control(name);
    if(!await evaluate('Boolean('+ui(btn)+'?.getClientRects().length)')) {
      await hit('open compact animation tools',ribbon+' button.office-group-trigger[aria-label="对象动画"]');
      await mouseClick('.office-group-popup button[aria-label="'+name+'"]');
    } else await mouseClick(btn);
    await armed(true);
  };
  const state=(page,id)=>page.elements.find(shape=>shape.id===id);
  const effect=(page,id)=>page.animations.filter(effect=>effect.targetShapeId===id).map(({preset,durationMs,delayMs,trigger})=>
    [preset,durationMs,delayMs,trigger]);
  const pick=async()=>{
    await go(1);
    await mouseClick(object(1,'4'));
    await hit('activate animations',tab);
  };
  const initial=await read();
  const before=await revision();
  const original=effect(initial[0],'4');
  assert.deepEqual(original,[['fade',860,120,'onClick']]);
  await pick();
  await mouseClick(control('预览动画'));
  await until(()=>evaluate(ui(object(1,'4'))+'.getAnimations().length>0'),'start original animation');
  await mouseClick(control('停止动画预览'));
  await until(()=>evaluate(ui(object(1,'4'))+'.getAnimations().length===0'),'stop original animation');
  await start('动画刷');
  await leave();
  assert.equal(await revision(),before);
  await start('连续动画刷');
  await go(2);
  const changes=[];
  for(const id of ['4','5']) {
    const next=await revision()+1;
    await armed(true);
    await mouseClick(object(2,id));
    await until(async()=>await revision()===next,'apply repeat brush '+id);
    await until(()=>evaluate(ui(page(2))+'?.dataset.documentRevision==="'+next+'"'),'render repeat '+id);
    const [,pageTwo]=await read();
    assert.deepEqual(effect(pageTwo,id),original);
    const shape=state(pageTwo,id),prior=state(initial[1],id);
    assert.deepEqual([shape.text,shape.bounds,shape.fill,shape.line],[prior.text,prior.bounds,prior.fill,prior.line]);
    changes.push({revision:next,animations:pageTwo.animations,shapeId:id,text:shape.text,fill:shape.fill});
  }
  await armed(true);
  await shot('pptx-continuous-animation-painter');
  await leave();
  await hit('undo second recipient',quick('撤销'));
  await until(async()=>await revision()===before+3,'undo second recipient');
  const undone=(await read())[1];
  assert.deepEqual(effect(undone,'4'),original);
  assert.deepEqual(effect(undone,'5'),effect(initial[1],'5'));
  await hit('redo second recipient',quick('重做'));
  await until(async()=>await revision()===before+4,'redo second recipient');
  await saveDocument();
  await reopenSavedOffice(painter,page(1));
  const [first,second]=await read();
  assert.deepEqual(first.animations,initial[0].animations);
  for(const id of ['4','5'])assert.deepEqual(effect(second,id),original);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'animation-brush.json'),JSON.stringify({file:painter,original,changes,
      initial:initial[1].animations,undone:undone.animations,final:second.animations},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'animation-brush.pptx'),readFileSync(join(project,painter)));
  }
  passed('U-G21');
}

export async function checkPptxAnimationGalleryDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,hit,ui,until,resize,shot,passed,
    saveDocument,reopenSavedOffice,host,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const source=open(path,readFileSync(path));
  try {
    source.apply({kind:'presentation.setShapeTransform',slideId:'256',shapeId:'2',transformProperty:'rotation',value:17});
    writeFileSync(path,source.serialize());
  } finally {source.close()}
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation;
  const effects=async()=>(await read()).slides[0].animations;
  const revision=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).revision;
  const shape=page(1)+' [data-slide-shape="2"]';
  const panel='.office-anim-gallery';
  const ready=selector=>until(()=>evaluate('Boolean('+ui(selector)+')'),'locate '+selector);
  const click=async selector=>{
    await ready(selector);
    await evaluate(ui(selector)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
    await mouseClick(selector);
  };
  const openPalette=async()=>{
    if(!await evaluate('Boolean('+ui(control('效果库'))+')'))await hit('animations tab',tab);
    await click(control('效果库'));
    await ready(panel);
  };
  await resize(1780,1060);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(file,page(1));
  await hit('enable editing','.document-mode[aria-label="编辑"]');
  await hit('select title',shape);
  await hit('open animation tools',tab);
  const size=(await read()).slideSize;
  assert.equal((await read()).slides[0].elements.find(o=>o.id==='2').rotation,17);
  await openPalette();
  const grouped=await evaluate(`[...${ui(panel)}.querySelectorAll('[data-effect-group]')].map(section=>({
    group:section.dataset.effectGroup,cards:[...section.querySelectorAll('[data-animation-key]')].map(card=>({
      key:card.dataset.animationKey,label:card.title,visible:!!card.getClientRects().length,
      d:card.querySelector('svg path')?.getAttribute('d'),arrow:card.querySelector('svg path[transform]')?.getAttribute('transform')}))}))`);
  const groups=['basic','lines','special'];
  assert.deepEqual(grouped.map(s=>s.group),['entr','emph','exit',...groups,'draw']);
  const paths=grouped.filter(s=>groups.includes(s.group));
  assert.deepEqual(paths.map(g=>g.cards.length),[18,30,16]);
  assert.deepEqual(paths.map(g=>g.cards.filter(c=>c.visible).length),[7,7,7]);
  const proofs=[];
  for(const {group,cards} of paths)for(const card of cards) {
    const index=proofs.length;
    if(index)await openPalette();
    if(index>=2) {
      const recents=await evaluate(`[...${ui(panel)}.querySelectorAll('[data-effect-group="recent"] [data-animation-key]')].map(b=>b.dataset.animationKey)`);
      assert.deepEqual(recents,proofs.slice(-6).reverse().map(item=>item.key));
    }
    const section=panel+' [data-effect-group="'+group+'"]';
    const chosen=section+' [data-animation-key="'+card.key+'"]';
    if(!card.visible)await click(section+' .office-anim-heading');
    if(card===cards.at(-1))await shot('pptx-gallery-expanded-'+group);
    const before=await revision();
    await click(chosen);
    await until(()=>evaluate('!'+ui(panel)),'close gallery for '+card.key);
    const frames=await until(()=>evaluate(`(() => {
      const node=${ui(shape)};
      const frames=node?.getAnimations().find(a=>a.effect.getKeyframes()[0]?.translate)?.effect?.getKeyframes();
      if(!frames)return;
      return {width:${ui(page(1))}.offsetWidth,height:${ui(page(1))}.offsetHeight,
        values:frames.map(item=>item.translate.split(' ').map(parseFloat))};
    })()`),'read animated '+card.key);
    assert.equal(await revision(),before+1);
    const seq=await effects(),effect=seq.at(-1);
    assert.equal(seq.length,index+1);
    assert.equal(effect.preset,'motion-path');
    assert.equal(effect.targetShapeId,'2');
    assert.equal(effect.durationMs,2000);
    const p=effect.motionPath;
    assert.ok(!proofs.some(previous=>previous.path===p));
    assert.ok(p.startsWith('M 0 0 L '));
    assert.equal(p.endsWith(' Z E'),group!=='lines');
    assert.ok(card.arrow.startsWith('translate('));
    const points=p.replace(/^M |(?: Z)? E$/gu,'').split(' L ').map(pair=>pair.split(' ').map(Number));
    const xs=points.map(([x])=>x*size.width),ys=points.map(([,y])=>y*size.height);
    const span=Math.max(Math.max(...xs)-Math.min(...xs),Math.max(...ys)-Math.min(...ys));
    assert.ok(Math.abs(span/Math.min(size.width,size.height)-.26)<.00001);
    const [x,y]=group==='lines'?points.at(-1):[0,0];
    const [dx,dy=0]=frames.values.at(-1);
    assert.ok(Math.abs(dx-x*frames.width)<.05 && Math.abs(dy-y*frames.height)<.05,JSON.stringify({card,x,y,dx,dy}));
    assert.deepEqual(frames.values[0].filter(n=>n!==0),[]);
    let cursor=0;
    for(const [index,[u,v]] of points.entries()) {
      if(index && points[index-1][0]===u && points[index-1][1]===v)continue;
      const step=frames.values.slice(cursor).findIndex(([fx,fy=0])=>Math.abs(fx-u*frames.width)<.05 && Math.abs(fy-v*frames.height)<.05);
      assert.notEqual(step,-1,card.key+' playback missed vertex '+index);
      cursor+=step+1;
    }
    if(['path-up','path-down','path-left','path-right'].includes(card.key)) {
      assert.equal(Math.sign(dx),card.key==='path-left'?-1:card.key==='path-right'?1:0);
      assert.equal(Math.sign(dy),card.key==='path-up'?-1:card.key==='path-down'?1:0);
    }
    await click(control('停止动画预览'));
    await click(quick('撤销'));
    await until(async()=>(await effects()).length===index,'undo '+card.key);
    await click(quick('重做'));
    await until(async()=>(await effects()).at(-1)?.motionPath===p,'redo '+card.key);
    proofs.push({group,key:card.key,label:card.label,id:effect.id,revision:before+1,path:p,frames});
    await hit('pick title for next path',shape);
    await hit('activate animation ribbon',tab);
    console.log('animation gallery',index+1,card.key);
  }
  const original=await effects();
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  assert.deepEqual(await effects(),original);
  const cold=open(path,readFileSync(path));
  try {
    const schema=await cold.validateSchema({part:cold.ast().presentation.slides[0].partPath});
    assert.equal(schema.checkedParts,1);
    assert.equal(schema.issueCount,0);
  } finally {cold.close()}
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'animation-gallery.json'),JSON.stringify({file,size,grouped,proofs},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'animation-gallery.pptx'),readFileSync(path));
  }
  passed('U-G02','U-G11','U-G12','U-G13');
}

export const checkPptxEntranceDesktop=context=>checkEffects(context,'entr',[20,4,12,17]);
export const checkPptxExitDesktop=context=>checkEffects(context,'exit',[19,4,12,17]);
export const checkPptxEmphasisDesktop=context=>checkEffects(context,'emph',[9,13,4,5]);

async function checkEffects(context,tone,counts) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,hit,ui,until,resize,shot,passed,
    saveDocument,reopenSavedOffice,host,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  if(tone==='emph'){
    const initial=open(path,readFileSync(path));
    try{
      initial.apply({kind:'presentation.setShapeText',slideId:'256',shapeId:'2',paragraphs:[{runs:[{text:'Test label',bold:false}]}]});
      writeFileSync(path,initial.serialize());
    }finally{initial.close()}
  }
  const effects=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation.slides[0].animations;
  const shape=page(1)+' [data-slide-shape="2"]';
  const panel='.office-anim-gallery';
  const group=panel+' [data-effect-group="'+tone+'"]';
  const ready=selector=>until(()=>evaluate('Boolean('+ui(selector)+')'),'locate '+selector);
  const click=async selector=>{
    await ready(selector);
    await evaluate(ui(selector)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
    await mouseClick(selector);
  };
  const openGroup=async()=>{
    if(!await evaluate('Boolean('+ui(control('效果库'))+')'))await hit('animations tab',tab);
    const target=control('效果库');
    await until(()=>evaluate(`(async()=>{
      const button=${ui(target)};
      await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
      return button?.isConnected&&button===${ui(target)};
    })()`),'settle animation toolbar');
    await click(target);
    await click(group+' .office-anim-heading');
    await ready(group+' [aria-expanded="true"]');
  };
  await resize(1780,1060);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(file,page(1));
  await hit('enable editing','.document-mode[aria-label="编辑"]');
  await hit('select title',shape);
  await hit('open animation tools',tab);
  await openGroup();
  const grouped=await evaluate(`(()=>{
    const rows=[];
    for(const child of ${ui(group)}.querySelector('.office-anim-tiles').children){
      if(child.tagName==='STRONG')rows.push({name:child.textContent,cards:[]});
      else rows.at(-1).cards.push({key:child.dataset.animationKey,label:child.title,disabled:child.disabled,tone:child.dataset.tone});
    }
    return rows;
  })()`);
  assert.deepEqual(grouped.map(s=>s.name),['基本型','细微型','温和型','华丽型']);
  assert.deepEqual(grouped.map(s=>s.cards.length),counts);
  const cards=grouped.flatMap(g=>g.cards);
  if(tone==='entr'){
    const counter=cards.shift();
    assert.deepEqual([counter.key,counter.label,counter.disabled],['count-up','动态数字',true]);
  }
  assert.equal(new Set(cards.map(card=>card.key)).size,cards.length);
  await click(group+' .office-anim-heading');
  assert.equal(await evaluate(`[...${ui(group)}.querySelectorAll('[data-animation-key]')].filter(b=>b.getClientRects().length).length`),7);
  await click(group+' .office-anim-heading');
  const proofs=[];
  for(const [index,card] of cards.entries()) {
    if(index)await openGroup();
    assert.equal(card.tone,tone);
    assert.ok(!card.disabled,card.label);
    const chosen=group+' [data-animation-key="'+card.key+'"]';
    await evaluate(ui(chosen)+'.scrollIntoView({block:"center"})');
    if(grouped.some(g=>g.cards[0]===card))await shot('pptx-'+tone+'-'+index);
    await mouseClick(chosen);
    await until(()=>evaluate('!'+ui(panel)),'close gallery for '+card.key);
    const frames=await until(()=>evaluate(`(()=>{
      const node=${ui(shape)};
      const list=node?.getAnimations({subtree:true}).filter(a=>a.effect.getTiming().duration>=500);
      if(!list?.length)return;
      const result=list.map(animation=>{
        const effect=animation.effect, target=effect.target;
        const points=effect.getKeyframes(),keys=Object.keys(points[0]).filter(k=>!['offset','easing','composite','computedOffset'].includes(k));
        const read=()=>Object.fromEntries(keys.map(key=>[key,getComputedStyle(target)[key]?.slice(0,108)]));
        animation.pause();effect.updateTiming({fill:'both'});
        const states=[0,.25,.5,.75,1].map(ratio=>{animation.currentTime=effect.getTiming().duration*ratio;return read()});
        return {count:points.length,keys,states};
      });
      return result;
    })()`),'read animated '+card.key);
    const current=await effects();
    const effect=current.at(-1);
    assert.equal(current.length,index+1);
    assert.equal(effect.preset,card.key);
    assert.equal(effect.presetClass,tone);
    assert.equal(effect.targetShapeId,'2');
    if(tone==='exit'){
      assert.equal(frames[0].states[0].visibility,'visible');
      assert.equal(frames[0].states[4].visibility,'hidden');
    }
    if(tone==='entr')assert.equal(frames[0].states[4].visibility,'visible');
    if(tone==='emph')assert.ok(frames.some(({states})=>new Set(states.map(state=>JSON.stringify(state))).size>1),JSON.stringify({card,frames}));
    await click(control('停止动画预览'));
    await click(quick('撤销'));
    await until(async()=>(await effects()).length===index,'undo '+card.key);
    await click(quick('重做'));
    await until(async()=>(await effects()).at(-1)?.preset===card.key,'redo '+card.key);
    proofs.push({...card,id:effect.id,frames});
    console.log('animation',tone,index+1,card.key);
    await hit('pick title for next animation',shape);
  }
  const original=await effects();
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  assert.deepEqual(await effects(),original);
  const cold=open(path,readFileSync(path));
  try {
    const schema=await cold.validateSchema({part:cold.ast().presentation.slides[0].partPath});
    assert.equal(schema.checkedParts,1);
    assert.equal(schema.issueCount,0,JSON.stringify(schema).slice(0,750));
  } finally {cold.close()}
  const stage='.office-slideshow[open] [data-presentation-shape="2"]';
  const key=async(key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  for(let repeat=0;repeat<2;repeat++){
    await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
    await ready(stage);
    assert.equal(await evaluate('getComputedStyle('+ui(stage)+').visibility'),'visible');
    for(const [i,proof] of proofs.entries()) {
      await key('ArrowRight',39);
      const current=await until(()=>evaluate(`(()=>{
        const node=${ui(stage)};
        if(!node)return;
        const list=node.getAnimations({subtree:true}).filter(animation=>animation.playState==='running');
        if(!list.length)return;
        for(const animation of list)animation.finish();
        const rect=node.getBoundingClientRect(),root=node.getRootNode();
        const middle=root.elementFromPoint(rect.x+rect.width/2,rect.y+rect.height/2);
        return {visible:getComputedStyle(node).visibility,active:node.contains(middle),count:list.length};
      })()`),'play '+i+' '+proof.key);
      if(tone==='exit')assert.deepEqual([current.visible,current.active],['hidden',false]);
      else assert.equal(current.visible,'visible');
      (proof.steps??=[]).push(current);
    }
    await key('Escape',27);
    await until(()=>evaluate('!'+ui(stage)),'close show');
  }
  await hit('edit after show','.document-mode[aria-label="编辑"]');
  await hit('select unmodified shape',shape);
  assert.equal(await evaluate('getComputedStyle('+ui(shape)+').visibility'),'visible');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'animation-'+tone+'.json'),JSON.stringify({file,grouped,proofs},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'animation-'+tone+'.pptx'),readFileSync(path));
  }
  passed('animation '+tone);
}

export async function checkPptxCountDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,hit,ui,until,resize,passed,
    saveDocument,reopenSavedOffice,host,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const source=open(path,readFileSync(path));
  try{
    const slideId='256',shapeId='2';
    source.apply({kind:'presentation.addShape',slideId,shapeId:'22',name:'Whole object',preset:'ellipse',
      bounds:{x:3000000,y:2780000,width:1700000,height:1230000}});
    assert.throws(()=>source.apply({kind:'presentation.addAnimation',slideId,shapeId:'22',preset:'change-font'}),/text shape/u);
    assert.throws(()=>source.apply({kind:'presentation.addAnimation',slideId,shapeId,preset:'count-up'}),/numeric label/u);
    source.apply({kind:'presentation.setShapeText',slideId,shapeId,paragraphs:[{runs:[{text:'124.5%'}]}]});
    writeFileSync(path,source.serialize());
  }finally{source.close()}
  const effects=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation.slides[0].animations;
  const shape=page(1)+' [data-slide-shape="2"]';
  const gallery='.office-anim-gallery';
  const counter=gallery+' [data-effect-group="entr"] [data-animation-key="count-up"]';
  await resize(1780,1060);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(file,page(1));
  await hit('enable editing','.document-mode[aria-label="编辑"]');
  await hit('plain ellipse',page(1)+' [data-slide-shape="22"]');
  await hit('animation tab',tab);
  await hit('show effects',control('效果库'));
  await until(()=>evaluate('Boolean('+ui(counter+':disabled')+')'),'disable counting for shapes');
  const plain=await evaluate(`Object.fromEntries([...${ui(gallery)}.querySelectorAll('[data-animation-key]')].map(b=>[b.dataset.animationKey,!b.disabled]))`);
  for(const key of ['change-font-size','change-font','change-font-color','change-font-style','count-up'])assert.equal(plain[key],false);
  for(const key of ['grow-shrink','change-line-color','change-fill-color','spin','transparency','fly-in'])assert.equal(plain[key],true);
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await hit('numeric title',shape);
  await hit('animation tab',tab);
  await mouseClick(control('效果库'));
  await until(()=>evaluate('Boolean('+ui(counter+':not(:disabled)')+')'),'show numeric effect');
  await evaluate(ui(counter)+'.scrollIntoView({block:"center"})');
  await mouseClick(counter);
  const measure=selector=>until(()=>evaluate(`(async()=>{
    const node=${ui(selector)},animation=node?.getAnimations()[0];
    if(!animation)return;
    animation.pause();
    const results=[];
    for(const ms of [0,250,500]){
      animation.currentTime=ms;
      await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
      results.push(node.querySelector('.slide-text-paragraph').textContent);
    }
    return results;
  })()`),'measure counter');
  const expected=['0.0%','62.3%','124.5%'];
  const preview=await measure(shape);
  assert.deepEqual(preview,expected);
  await mouseClick(control('停止动画预览'));
  await hit('undo count animation',quick('撤销'));
  await until(async()=>(await effects()).length===0,'undo numeric effect');
  await hit('redo count animation',quick('重做'));
  await until(async()=>(await effects())[0]?.preset==='count-up','redo numeric effect');
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  assert.equal((await effects())[0].preset,'count-up');
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  const stage='.office-slideshow[open] [data-presentation-shape="2"]';
  await until(()=>evaluate('Boolean('+ui(stage)+')'),'show numeric title');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'ArrowRight',code:'ArrowRight',windowsVirtualKeyCode:39});
  const live=await measure(stage);
  assert.deepEqual(live,expected);
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  const cold=open(path,readFileSync(path));
  try{
    assert.equal(cold.ast().presentation.slides[0].elements.find(item=>item.id==='2').text,'124.5%');
    const schema=await cold.validateSchema({part:cold.ast().presentation.slides[0].partPath});
    assert.equal(schema.checkedParts,1);
    assert.equal(schema.issueCount,0);
  }finally{cold.close()}
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'animation-count.json'),JSON.stringify({file,preview,live,plain},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'animation-count.pptx'),readFileSync(path));
  }
  passed('U-G03 counter');
}

export async function checkPptxEmphasisRepeatDesktop(context) {
  const {openOffice,project,call,evaluate,mouseClick,ui,until,resize,passed,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const source=open(path,readFileSync(path));
  const names=['grow-with-color','teeter','flicker','flash-bulb','blast','wave','bold-reveal','style-emphasis','blink'];
  try{
    for(const preset of names) source.apply({kind:'presentation.addAnimation',slideId:'256',shapeId:'2',preset,
      durationMs:500,trigger:'onClick',autoReverse:true,repeatTimes:2});
    writeFileSync(path,source.serialize());
  }finally{source.close()}
  await resize(1780,1060);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(file,page(1));
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  const stage='.office-slideshow[open] [data-presentation-shape="2"]';
  await until(()=>evaluate('Boolean('+ui(stage)+')'),'wait for emphasis tests');
  const rows=[];
  for(const preset of names){
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'ArrowRight',code:'ArrowRight',windowsVirtualKeyCode:39});
    const result=await until(()=>evaluate(`(()=>{
      const list=${ui(stage)}?.getAnimations({subtree:true}).filter(a=>a.playState==='running');
      if(!list?.length)return;
      return list.map(animation=>{
        const target=animation.effect.target;
        const props=Object.keys(animation.effect.getKeyframes()[0]).filter(k=>!['offset','easing','computedOffset','composite'].includes(k));
        const states=[0,125,875,1125,2000].map(time=>{
          animation.currentTime=time;
          return props.map(p=>getComputedStyle(target)[p]);
        });
        animation.finish();
        const {duration,direction,iterations}=animation.effect.getTiming();
        return {states,duration,direction,iterations};
      });
    })()`),'play repeated '+preset);
    for(const {duration,direction,iterations,states} of result){
      assert.deepEqual([duration,direction,iterations],[500,'alternate',4]);
      assert.deepEqual(states[1],states[2]);
      assert.deepEqual(states[1],states[3]);
      assert.deepEqual(states[0],states[4]);
    }
    rows.push({preset,result});
  }
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'animation-repeat.json'),JSON.stringify({file,rows},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'animation-repeat.pptx'),readFileSync(path));
  }
  passed('U-G08');
}

export async function checkPptxRelativeMotionDesktop(context) {
  const {activeDocument,openOffice,project,call,evaluate,mouseClick,hit,ui,until,resize,passed,
    saveDocument,reopenSavedOffice,host,savedChecklistSamples}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file);
  const source=open(path,readFileSync(path));
  const motionPath='M 0 0 l 0.17 0 l 0 0.23 E';
  try {
    for(const [index,slideId] of ['256','257','258'].entries()) {
      const edit=(kind,properties)=>source.apply({kind:'presentation.'+kind,slideId,...properties});
      for(const [shapeId,x] of [['22',1800000],['23',5100000]])edit('addShape',{shapeId,
        name:'Motion '+shapeId,preset:'rect',bounds:{x,y:2780000,width:1300000,height:823000}});
      edit('addAnimation',{shapeId:'22',preset:'motion-path',motionPath,durationMs:3600});
      const check=(name,changes)=>{
        const current=()=>source.ast().presentation.slides[index];
        const before=current();
        edit(name,changes);
        const after=current();
        assert.equal(after.animations[0].motionPath,motionPath);
        source.undo();
        assert.deepEqual(current(),before);
        source.redo();
        assert.deepEqual(current(),after);
      };
      check('setShapeTransform',{shapeId:'22',bounds:{x:3100000,y:2530000,width:1300000,height:823000}});
      if(index)check('groupShapes',{shapeIds:['22','23'],name:'Motion'});
      if(index===2) {
        check('setShapeTransform',{shapeId:'24',bounds:source.ast().presentation.slides[index].elements.at(-1).bounds,rotation:32,flipHorizontal:true});
        check('setShapeTransform',{shapeId:'22',transformProperty:'rotation',value:19});
      }
    }
    writeFileSync(path,source.serialize());
  } finally {source.close()}
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await resize(1740,1010);
  await openOffice(file,page(1));
  await hit('enable editing','.document-mode[aria-label="编辑"]');
  await hit('open animations tab',tab);
  await hit('open animation pane',control('动画窗格'));
  const read=async n=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
    selector:{scope:'timing',detail:true,page:n}})).content.pptx.animations.items[0];
  const checks=[];
  for(const n of [1,2,3]) {
    const object=page(n)+' [data-slide-shape="22"]';
    const info=await read(n);
    assert.deepEqual([info.motionOrigin,info.motionPath,info.targetShapeId],['layout',motionPath,'22']);
    if(n>1)await mouseClick(nav(n));
    await until(()=>evaluate('Boolean('+ui(object)+')'),'moved shape '+n);
    const row='.office-properties:not([hidden]) [data-slide-animation="'+info.id+'"]';
    await hit('select relative motion path '+n,row+' [data-animation-control="select"]');
    const overlay=page(n)+' .office-slide-motion-path';
    await until(()=>evaluate('Boolean('+ui(overlay)+')'),'motion overlay '+n);
    const base=await evaluate(`(() => {
      const target=${ui(object)}, slide=${ui(page(n))}.getBoundingClientRect();
      function center(node) {
        const r=node.getBoundingClientRect();
        return {x:r.x+r.width/2,y:r.y+r.height/2};
      }
      return {width:slide.width,height:slide.height,origin:center(target),group:target.parentElement.dataset.slideShape,
        handles:Array.from(${ui(overlay)}.querySelectorAll('[data-slide-motion-handle]'),center)};
    })()`);
    assert.equal(base.group,n>1?'24':undefined);
    await hit('preview local path '+n,row+' [data-animation-control="preview"]');
    const measured=await until(()=>evaluate(`(() => {
      const target=${ui(object)}, slide=${ui(page(n))};
      const animation=target.getAnimations().find(a=>a.effect.getKeyframes()[0]?.translate);
      if(!animation)return;
      animation.pause();
      const turn=.17*slide.offsetWidth/(.17*slide.offsetWidth+.23*slide.offsetHeight);
      // Preview ends with fill:none. Sample the last active instant and record its authored end frame.
      const end=animation.effect.getKeyframes().at(-1).translate;
      return [0,turn,1-.001].map(offset=>{
        animation.currentTime=offset*animation.effect.getTiming().duration;
        const box=target.getBoundingClientRect();
        return {offset,x:box.x+box.width/2,y:box.y+box.height/2,end};
      });
    })()`),'sample real motion frames '+n);
    for(const points of [base.handles,measured]) {
      assert.equal(points.length,3);
      for(const [i,{x,y}] of points.entries()) {
        const dx=x-base.origin.x-(i ? .17 : 0)*base.width;
        const dy=y-base.origin.y-(i===2 ? .23 : 0)*base.height;
        assert.ok(Math.hypot(dx,dy)<1.5,JSON.stringify({n,i,dx,dy,base,measured}));
      }
    }
    checks.push({n,info,base,measured});
    await mouseClick(control('停止动画预览'));
  }
  const end=page(3)+' [data-slide-motion-handle=end]';
  await until(()=>evaluate('Boolean('+ui(end)+')'),'edit end handle after rotated playback');
  await evaluate(ui(end)+'.focus()');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'ArrowDown',code:'ArrowDown',windowsVirtualKeyCode:40});
  const updated='M 0 0 L 0.17 0 L 0.17 0.231 E';
  const expect=async expected=>until(async()=>(await read(3)).motionPath===expected,'read back '+expected);
  await expect(updated);
  await hit('undo end point',quick('撤销'));
  await expect(motionPath);
  await hit('redo end point',quick('重做'));
  await expect(updated);
  await saveDocument();
  await reopenSavedOffice(file,page(1));
  await expect(updated);
  for(const n of [1,2])assert.equal((await read(n)).motionPath,motionPath);
  const cold=open(path,readFileSync(path));
  try {
    for(const slide of cold.ast().presentation.slides.slice(0,3)) {
      const schema=await cold.validateSchema({part:slide.partPath});
      assert.equal(schema.checkedParts,1);
      assert.equal(schema.issueCount,0);
    }
  } finally {cold.close()}
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'relative-motion.json'),JSON.stringify({file,checks,updated},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'relative-motion.pptx'),readFileSync(path));
  }
  passed('PL-25');
}
