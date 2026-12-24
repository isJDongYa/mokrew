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
import {open,q,book,mixed,ribbon,action,sha} from './check-docx-story-paper-desktop.mjs';
import {strFromU8} from 'fflate';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
export {book,mixed};

const probe=(c,fn,...args)=>c.evaluate('('+fn+')(...'+q(args)+')');
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const enter=async c=>{
  for(const type of ['keyDown','keyUp'])await c.call('Input.dispatchKeyEvent',{
    type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,...(type==='keyDown'?{text:'\r',unmodifiedText:'\r'}:{})});
};

export async function keyboard(c){
  const t=await open(c,book[0],'keyboard-menus'),{d}=t;
  await c.resize(2700,614);await c.until(()=>c.evaluate('innerWidth===2700&&innerHeight===614'),'room for all page groups');
  await t.idle();
  const body=d.line('E0000000');
  await d.select(body,body,2,2);
  const menu='.menu[role=menu][data-word-menu]';
  const step=(key,n,m=0)=>d.press(key,key,n,m);
  const focus=async(label,role)=>{
    const state=await probe(c,()=>{
      const b=document.activeElement,r=b.getBoundingClientRect(),cs=getComputedStyle(b);
      const list=b.closest('[role=menu]'),bounds=list?.getBoundingClientRect();
      return {name:b.ariaLabel,role:b.getAttribute('role'),selected:b.ariaSelected,disabled:b.disabled,
        rect:r.toJSON(),visible:b.matches(':focus-visible'),outline:[cs.outlineStyle,cs.outlineWidth],
        hit:b.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2)),
        clipped:!!bounds&&(r.top<bounds.top-1||r.bottom>bounds.bottom+1),
        scroll:list?.scrollTop,max:list&&list.scrollHeight-list.clientHeight};
    });
    t.log('keyboard focus',{state});assert.equal(state.name,label);
    if(role)assert.equal(state.role,role);
    assert.ok(state.visible&&!state.disabled&&state.hit&&!state.clipped,label);
    assert.equal(state.outline[0],'solid');assert.ok(parseFloat(state.outline[1])>0);
    if(role==='tab')assert.equal(state.selected,'true');
    return state;
  };
  const seek=async(label,back=false)=>{
    const path=[];
    const count=await probe(c,s=>document.querySelector(s).querySelectorAll('button,input,select').length,ribbon);
    for(let i=0;i<count;i++){
      await step('Tab',9,back?8:0);
      const item=await c.evaluate('({name:document.activeElement.ariaLabel,disabled:document.activeElement.disabled})');
      path.push(item.name);
      assert.ok(!item.disabled);
      if(item.name===label)break;
    }
    t.log('Tab order',{back,path});await focus(label);
    await enter(c);await d.observe(menu);
    await c.until(()=>probe(c,s=>getComputedStyle(document.querySelector(s)).opacity==='1',menu),'menu visible');
  };
  // No pointer events from F6 through the command's history entry.
  await c.evaluate('window.wordMenuClicks=0;document.addEventListener("pointerdown",window.wordMenuPointer=()=>window.wordMenuClicks++,true)');
  try{
    await step('F6',117);await d.observe(tab('home')+':focus-visible');await focus('开始','tab');
    await step('ArrowRight',39);await focus('插入','tab');
    await step('ArrowLeft',37);await focus('开始','tab');
    await step('ArrowRight',39);await focus('插入','tab');
    await step('ArrowRight',39);await d.observe(tab('layout')+':focus-visible');await focus('页面','tab');
    await seek('分隔符');
    await d.observe(menu+' button[aria-label="从新栏开始"]:disabled');
    await focus('分页符','menuitem');await step('ArrowDown',40);await focus('换行符','menuitem');
    await c.shot('keyboard-skipped-disabled');
    await step('ArrowUp',38);await focus('分页符','menuitem');
    await step('Escape',27);await focus('分隔符');
    await seek('纸张大小',true);
    const first=await focus('A4','menuitemradio');assert.equal(first.scroll,0);
    await step('End',35);const last=await focus('其他纸张大小','menuitem');
    assert.ok(last.max>0&&last.scroll>0);await c.shot('keyboard-scrolled-end');
    await step('Home',36);await focus('A4','menuitemradio');
    for(const [letter,label] of [['b','B5 (JIS)'],['l','Letter'],['l','Legal'],['l','Letter'],['l','Legal']]){
      await d.press(letter,'Key'+letter.toUpperCase(),letter.toUpperCase().charCodeAt(0));
      await focus(label,'menuitemradio');
    }
    await c.shot('keyboard-legal');
    assert.equal((await d.status()).cursor,0);
    await t.edit(()=>enter(c));
    assert.equal(await c.evaluate('window.wordMenuClicks'),0);
  }finally{
    await c.evaluate('document.removeEventListener("pointerdown",window.wordMenuPointer,true);delete window.wordMenuPointer;delete window.wordMenuClicks');
  }
  const check=async(stage,changed)=>{
    const w=await d.word(),layout=w.sections[0].pageLayout;
    t.log(stage,{width:layout.width,height:layout.height,margins:layout.margins});
    assert.equal(w.sections.length,1);assert.deepEqual([layout.width,layout.height],[612,changed?1008:792]);
    assert.deepEqual(layout.margins,t.word.sections[0].pageLayout.margins);
    assert.deepEqual(w.blocks.map(b=>b.text),t.word.blocks.map(b=>b.text));
  };
  await check('applied',true);await t.round(check);await t.save();await check('cold',true);
  d.record('keyboard-menus',book[0],t.report);await c.shot('keyboard-legal-reopen');
  c.passed('UI-G015');
}


export async function units(c){
  const t=await open(c,mixed[0],'margin-units'),{d}=t;
  const layout=w=>w.sections.map(s=>s.pageLayout),original=layout(t.word);
  const pt=cm=>Math.round(cm*1440/2.54)/20;
  const target=t.word.blocks[t.word.sections[1].startBlockIndex];
  assert.equal(target.text,'横向设备台账');
  assert.deepEqual(original.map(p=>[p.width,p.height,p.margins.top]),[[612,792,56.15],[792,612,56.15],[612,792,56.15]]);
  const row='.document-body .office-page p[data-paragraph="'+target.id+'"]';
  const field=ribbon+' .word-centimeters input[aria-label="上（厘米）"]';
  const form='.form-popover form',points=form+' input[aria-label="上（pt）"]';
  const read=s=>probe(c,s=>document.querySelector(s)?.value,s);
  const shown=async()=>{
    await d.observe(row);await d.clickGlyph(row,1);await t.idle();
    if(!await probe(c,s=>document.querySelector(s).ariaSelected==='true',tab('layout')))await t.click(tab('layout'));
    await d.observe(field+':enabled');
  };
  const type=async(s,text)=>{
    await t.click(s);await probe(c,s=>{document.querySelector(s).select();return true},s);
    if(text)await d.typing(text);else await d.press('Backspace','Backspace',8);
    assert.equal(await read(s),text);
  };
  const check=async(stage,top)=>{
    const w=await d.word(),expected=structuredClone(original);
    expected[1].margins.top=top;
    const sizes=layout(w);
    const cm=Number((top*2.54/72).toFixed(2));
    if(stage!=='cold')await c.until(async()=>Number(await read(field))===cm,stage+' publishes the selected section in centimeters');
    const display=await read(field);
    const status=await d.status();
    t.log(stage,{pt:top,display,cursor:status.cursor,sections:sizes.map(p=>p.margins)});
    assert.deepEqual(sizes,expected,stage);
    assert.deepEqual(w.blocks.map(b=>b.text),t.word.blocks.map(b=>b.text));
    if(stage!=='cold')assert.equal(Number(display),cm,stage);
  };
  await shown();await check('initial',56.15);
  const status=await d.status();
  for(const [value,key,code] of [['','Tab',9],['-0.15','Enter',13],['353','Enter',13],['21','Tab',9],['2.45','Escape',27]]){
    await type(field,value);await d.press(key,key,code);
    await c.until(async()=>await read(field)==='1.98','restore rejected cm '+value);
    await t.idle();await check('rejected cm '+value,56.15);
    const after=await d.status();assert.deepEqual([after.cursor,after.revision,after.dirty],[status.cursor,status.revision,false]);
    await c.shot('units-restore-'+(value||'empty'));
  }
  const wheel=async deltaY=>{
    const point=await c.mousePoint(field);
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
    await c.call('Input.dispatchMouseEvent',{type:'mouseWheel',...point,deltaX:0,deltaY});
    await t.idle();
  };
  await d.clickGlyph(row,2);await t.idle();await wheel(-120);await check('unfocused wheel',56.15);
  assert.equal((await d.status()).cursor,0);
  let previous=56.15;
  const edit=async(label,next,run)=>{
    const start=await d.status();
    await t.edit(run);await check(label,next);
    await t.round((stage,changed)=>check(label+' '+stage,changed?next:previous));
    assert.equal((await d.status()).cursor,start.cursor+1);
    previous=next;
  };
  await edit('Enter cm',pt(2.1),async()=>{await type(field,'2.10');await d.press('Enter','Enter',13)});
  for(const [method,next] of [['ArrowUp',2.2],['wheel down',2.1],['wheel up',2.2],['ArrowDown',2.1]]){
    await shown();await d.observe(field+':enabled');await t.idle();
    await edit(method,pt(next),async()=>{
      const inspect=async stage=>{
        const state=await probe(c,s=>{
          const n=document.querySelector(s);
          return {focused:n===document.activeElement,active:document.activeElement?.ariaLabel,
            disabled:n.disabled,value:n.value,valid:n.validity.valid,notice:document.querySelector('#notice')?.textContent};
        },field);
        t.log(method+' '+stage,{...state,cursor:(await d.status()).cursor});return state;
      };
      await t.click(field+':enabled');
      const fieldState=await inspect('focus');
      assert.ok(fieldState.focused&&fieldState.valid&&!fieldState.disabled);
      if(method.startsWith('wheel'))await wheel(method==='wheel up'?-120:120);
      else await d.press(method,method,method==='ArrowUp'?38:40);
      await t.idle();await inspect('after input');
    });
    await c.shot('units-'+method.replace(' ','-'));
  }
  await edit('Tab cm',pt(2.2),async()=>{await type(field,'2.20');await d.press('Tab','Tab',9)});
  const openPoints=async()=>{
    await shown();await t.idle();
    await t.click(action('页边距'));await d.observe(points);
    await c.until(()=>probe(c,s=>getComputedStyle(document.querySelector(s).closest('.form-popover')).opacity==='1',points),'points dialog visible');
  };
  await openPoints();
  assert.equal(await read(points),'62.35');
  const prior=await d.status();
  for(const value of ['','-1','610']){
    await type(points,value);await enter(c);await t.idle();
    const error=form+' [role=alert]:not([hidden])';
    const warning=await probe(c,s=>document.querySelector(s)?.textContent,error);
    t.log('invalid points',{value,warning,current:await read(points),cursor:(await d.status()).cursor,
      notice:await c.evaluate('document.querySelector("#notice").textContent')});
    await c.shot('units-points-'+(value||'empty'));
    assert.match(warning,value==='610'?/小于纸张高度/u:/非负/u);
    await d.observe(form+' button[type=submit]:enabled');
    const after=await d.status();assert.deepEqual([after.cursor,after.revision],[prior.cursor,prior.revision]);
    assert.equal(await read(points),value);await check('rejected pt '+value,pt(2.2));
  }
  assert.equal(pt(2.1),59.55);assert.equal(pt(2.2),62.35);
  await edit('recover pt',pt(2.1),async()=>{await type(points,'59.55');await enter(c)});
  await openPoints();assert.equal(await read(points),'59.55');
  await edit('confirm pt',pt(2.2),async()=>{await type(points,'62.35');await t.click(form+' button[type=submit]')});
  const {b}=await t.save();await check('cold',pt(2.2));
  const margins=Array.from(strFromU8(b['word/document.xml']).matchAll(/<w:pgMar\b[^>]*\bw:top="(\d+)"/gu),m=>Number(m[1]));
  assert.deepEqual(margins,[1123,1247,1123]);t.log('twips',{margins});
  d.record('margin-units',mixed[0],t.report);await c.shot('units-cold');c.passed('UI-G017');
}

export const handoffFiles=[...book,...mixed];

// Hold one completed local preview between JSON decoding and its UI handler.
// No response field, document revision or cancellation signal is substituted.
function holdPreview(id){
  const native=window.fetch;
  const gate=window.wordFindGate={close(){window.fetch=native;gate.release?.();delete window.wordFindGate}};
  window.fetch=async function(url,opts){
    const request=url==='/api/action'&&typeof opts?.body==='string'?JSON.parse(opts.body):undefined;
    const {action,args}=request??{};
    if(gate.claimed||action!=='document.preview'||args.id!==id||args.view!=='workbench')return native.call(this,url,opts);
    gate.claimed=true;
    const response=await native.call(this,url,opts),read=response.json.bind(response);
    response.json=async()=>{
      const body=await read(),owner=body.result?.document;
      gate.held={id:owner?.id,name:owner?.name,revision:owner?.revision,mode:owner?.mode,
        blocks:body.result?.content?.word?.blocks?.length,view:args.view,status:response.status,
        panel:document.querySelector('.word-navigation-find [data-word-find-options]')?.textContent,at:performance.now()};
      await new Promise(resolve=>gate.release=resolve);
      gate.delivered={at:performance.now(),aborted:!!opts.signal?.aborted,
        active:document.querySelector('.tab[data-active="true"][data-document-id]')?.dataset.documentId};
      return body;
    };
    return response;
  };
  return true;
}

export async function handoff(c){
  const other=await open(c,mixed[0],'handoff-destination'),idB=await c.activeDocument();
  await c.toggleMax(false);
  const first=await open(c,book[0],'handoff-source'),idA=await c.activeDocument();
  assert.notEqual(idA,idB);
  const panel='.word-navigation-find:not([hidden])',input=panel+' input[type=search]';
  const nav='[data-word-nav-tab=find]';
  const sourceText='北湾观测站运行手册',destText='横向设备台账';
  const verify=async(t,name,term,stage)=>{
    const state=await probe(c,s=>{
      const panel=document.querySelector(s),owner=panel.querySelector('[data-word-find-options]'),
        results=panel.querySelector('.word-navigation-results'),page=document.querySelector('.document-body[role=document]');
      return {name:page.ariaLabel,query:panel.querySelector('input').value,caption:owner.textContent,
        label:results.ariaLabel,visible:owner.getClientRects().length>0,clipped:owner.scrollWidth-owner.clientWidth,
        hits:Array.from(results.querySelectorAll('[data-result]'),b=>b.ariaLabel),
        selected:getSelection().toString(),count:panel.querySelector('output').dataset.matches,
        overlays:Array.from(document.querySelectorAll('.overlay-layer .backdrop,dialog[open]')).filter(n=>n.getClientRects().length).length};
    },panel);
    t.log(stage,state);
    assert.equal(state.name,name);assert.equal(state.query,term);
    assert.equal(state.label,state.caption);assert.equal(state.caption,name+' · 正文 · 全部');
    assert.ok(state.visible&&state.clipped<=1);assert.equal(state.count,'1');
    assert.equal(state.hits.length,1);assert.ok(state.hits[0].includes(term));assert.equal(state.selected,term);
    assert.equal(state.overlays,0);
    await c.shot('handoff-'+stage);
    return state;
  };
  const query=async(t,name,term,stage)=>{
    if(!await probe(c,s=>!!document.querySelector(s),ribbon))await t.click('button.document-mode[aria-label="编辑"]');
    await t.click(tab('layout'));
    if(!await probe(c,s=>!!document.querySelector(s)?.getClientRects().length,nav))await t.click(action('章节导航'));
    await t.click(nav);await t.click(input);
    await probe(c,s=>{document.querySelector(s).select();return true},input);
    await t.d.typing(term);await t.d.observe(panel+' output[data-matches="1"]');
    await t.click(panel+' [data-result="1"]');
    await c.until(()=>probe(c,term=>getSelection().toString()===term,term),'select the actual result in '+name);
    return verify(t,name,term,stage);
  };
  await query(first,book[0],sourceText,'original');
  await probe(c,holdPreview,idA);
  try{
    await c.mouseClick('button.document-mode[aria-label="只读"]');
    const held=await c.until(()=>c.evaluate('window.wordFindGate.held'),'real reading preview held for the source document');
    first.log('pending',held);
    assert.equal(held.status,200);assert.equal(held.id,idA);assert.equal(held.name,book[0]);assert.equal(held.mode,'read');
    assert.equal(held.blocks,first.word.blocks.length);
    assert.equal(held.panel,book[0]+' · 正文 · 全部');
    await c.mouseClick('.tab[data-document-id='+q(idB)+'] button.title');
    await c.until(async()=>await c.activeDocument()===idB,'document B active');
    await other.d.observe('.document-body[aria-label='+q(mixed[0])+'] .office-page');
    const prior=await query(other,mixed[0],destText,'before-response');
    const before=await other.d.status();
    await c.evaluate('window.wordFindGate.release()');
    const delivered=await c.until(()=>c.evaluate('window.wordFindGate.delivered'),'delivery of delayed A while B active');
    await other.idle();first.log('delivered',{...delivered,delay:delivered.at-held.at});
    assert.equal(delivered.active,idB);assert.ok(delivered.at>held.at);
    assert.deepEqual(await verify(other,mixed[0],destText,'after-response'),prior);
    const after=await other.d.status();
    assert.deepEqual([after.id,after.revision,after.cursor,after.dirty],[idB,before.revision,0,false]);
    assert.deepEqual((await other.d.word()).blocks,other.word.blocks);
  }finally{
    await c.evaluate('window.wordFindGate.close()');
  }
  const {d}=other;
  const row=d.line('E000000C');
  await d.clickGlyph(row,2);await other.idle();
  const caret=await d.cursor();assert.equal(caret.id,'word:para:E000000C');
  await d.select(row,row,2,2);await other.edit(()=>d.typing('复核'));
  const unchanged=async()=>{
    const owner=await c.host.runtime.dispatch('document.status',{id:idA});
    assert.equal(owner.cursor,0);assert.equal(owner.dirty,false);
    assert.deepEqual((await c.host.runtime.dispatch('document.preview',{id:idA})).content.word.blocks,first.word.blocks);
    assert.equal(sha(readFileSync(join(c.project,book[0]))),first.report.initial);
  };
  const check=async(stage,changed)=>{
    const w=await d.word();
    assert.deepEqual(w.blocks.map(b=>b.text),other.word.blocks.map(b=>changed&&b.id==='word:para:E000000C'?'横向复核设备台账':b.text));
    other.log(stage,{name:mixed[0],text:w.blocks.find(b=>b.id==='word:para:E000000C').text});
    await unchanged();
  };
  await check('edit',true);await other.round(check);await other.save();await check('cold',true);
  d.record('handoff-destination',mixed[0],other.report);await c.shot('handoff-cold');c.passed('UI-G018');
}

export const resizeFixtures=['arch07-D417-d1983d44.docx'];
export async function modeResize(c){
  const name=resizeFixtures[0], surface='.document-body .office-page[data-document-page="1"]';
  const metrics=()=>c.evaluate(`(() => ({
    editor:document.querySelector('.office-workspace').dataset.editable==='true',
    pressed:document.querySelector('.document-mode').getAttribute('aria-pressed')==='true',
    busy:document.querySelector('.document-mode').hasAttribute('aria-busy'),
    spell:!document.querySelector('[data-word-status="spell"]').hidden,
    title:document.querySelector('.office-page p[data-paragraph]')?.textContent.trim(),
    width:document.querySelector('.document-body').clientWidth,
    height:document.querySelector('.editor-status').clientHeight,
    errors:window.modeErrors,
  }))()`);
  const paint=()=>c.evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  await c.resize(1620,970);
  await c.evaluate(`(() => {
    window.modeErrors=[];
    window.addEventListener('error',event=>window.modeErrors.push(event.error?.stack||event.message));
    window.addEventListener('unhandledrejection',event=>window.modeErrors.push(event.reason?.stack||String(event.reason)));
  })()`);
  await c.openOffice(name,surface);
  const id=await c.activeDocument();
  for(const [mode,label,width] of [['edit','编辑',1360],['read','只读',1620]]){
    await paint();
    const before=await metrics();
    assert.equal(before.title,'ALPHA 417');
    assert.equal(before.editor,mode==='read');
    assert.equal(before.spell,before.editor);
    await probe(c,holdPreview,id);
    try{
      await c.hit('switch to '+mode,'button.document-mode[aria-label="'+label+'"]');
      const pending=await c.until(()=>c.evaluate('window.wordFindGate.held'),'hold real workbench preview for '+mode);
      assert.equal(pending.status,200);
      assert.equal(pending.id,id);
      assert.equal(pending.mode,mode);
      // Deliver a real viewport resize to the old surface after the session
      // mode changed, before the new pages and toolbar have been mounted.
      await c.resize(width,970);
      await paint();
      const during=await metrics();
      console.log('DOCX mode resize',mode,JSON.stringify({before,during}));
      assert.ok(during.busy);
      assert.notEqual(during.width,before.width);
      assert.deepEqual(during.errors,[]);
      assert.equal(during.title,before.title);
      assert.equal(during.editor,before.editor);
      assert.equal(during.pressed,during.editor);
      assert.equal(during.spell,during.editor);
      await c.shot('mode-resize-'+mode+'-pending');
    }finally{await c.evaluate('window.wordFindGate.close()')}
    await c.until(()=>c.evaluate('!document.querySelector(".document-mode").hasAttribute("aria-busy")'),'mount '+mode);
    await paint();
    const after=await metrics();
    assert.equal(after.editor,mode==='edit');
    assert.equal(after.pressed,after.editor);
    assert.equal(after.spell,after.editor);
    assert.equal(after.title,before.title);
    assert.deepEqual(after.errors,[]);
    assert.equal(await c.activeDocument(),id);
    await c.shot('mode-resize-'+mode+'-ready');
  }
  c.passed('DOCX mode change during page zoom');
}
