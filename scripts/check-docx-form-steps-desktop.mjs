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
import { strFromU8 } from 'fflate';
import { setup } from './check-docx-region-transfer-desktop.mjs';
import { probe } from './check-docx-page-geometry-desktop.mjs';

export const formStepFixtures=['docx-39-west-reach-calibration-release.docx'];
export const formGuardFixtures=['docx-76-protected-inspection-form.docx'];
const widget=n=>'.document-body .office-page [data-word-control-id$=":'+n+'"]';
const [permit,date,decision,gate]=[3902,3903,3904,3905].map(widget);
const info=(w,n)=>w.contentControls.find(c=>c.contentControlId.endsWith(':'+n));
const main=/^word\/document\.xml$/u;
const xml=zip=>strFromU8(zip['word/document.xml']);
const tick='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))';
async function show({evaluate},selector) {
  await evaluate('document.querySelector('+JSON.stringify(selector)+').scrollIntoView({block:"center"})');
  await evaluate(tick);
}

export async function checkFormChoices(context) {
  const {mouseClick,evaluate,shot,until,passed}=context;
  const d=await setup(context,formStepFixtures[0],'form-choices');
  const {original,step,count,word,save,back,observe,press,expect,status}=d;
  const choice=n=>'[role=menuitemradio][aria-label="'+n+'"]:enabled';
  const check=async(value,on)=>{
    await expect(decision,value);
    await expect(gate,on?'☒':'☐');
    const w=await word();
    assert.equal(info(w,3904).text,value);
    assert.equal(info(w,3905).checked,on);
    for (const n of [3902,3903,3906]) assert.equal(info(w,n).text,info(original,n).text);
    return {value,on};
  };
  const open=async current=>{
    await show(context,decision);
    await mouseClick(decision);
    for(const label of ['Approved','Hold']) {
      await observe(choice(label));
      assert.equal(await evaluate('document.querySelector('+JSON.stringify(choice(label))+').ariaChecked'),String(current===label));
    }
  };
  await check('Approved',true);
  const before=await status();
  for(const cancel of [true,false]) {
    await open('Approved');
    await press('End','End',35);
    const focused=await evaluate('document.activeElement.ariaLabel');
    assert.equal(focused,'Hold');
    await step(cancel?'cancel candidate':'confirm candidate',{focused});
    await shot('form-choices-'+(cancel?'cancel':'confirm'));
    await (cancel?press('Escape','Escape',27):press(' ','Space',32));
    await until(()=>evaluate('!document.querySelector("[role=menuitemradio]")'),'dismiss list');
    await count(cancel?0:1);
    if(cancel) assert.equal((await status()).revision,before.revision);
    await step('menu closed',await check(cancel?'Approved':'Hold',true));
  }
  await open('Hold');
  await press('Escape','Escape',27);
  for(const n of [2,3]) {
    await show(context,gate);
    await mouseClick(gate);
    await count(n);
    await step('toggle '+n,await check('Hold',n===3));
    await shot('form-choices-toggle-'+n);
  }
  for(const n of [2,1,0,1,2,3]) {
    await back(n<(await status()).cursor-d.baseline?'撤销':'重做',n);
    await check(n?'Hold':'Approved',n!==2);
  }
  const saved=await save(main);
  assert.match(xml(saved),/w:lastValue="hold"/u);
  await check('Hold',true);
  passed('UI-E075');
}

export async function checkFormBreak(context) {
  const {evaluate,shot,passed,until}=context;
  const d=await setup(context,formStepFixtures[0],'form-break');
  const {read}=probe(context,formStepFixtures[0]);
  const {original,step,count,word,save,back,press,cursor,clickGlyph,typing}=d;
  const initial=await d.text(permit);
  assert.equal(initial,'R-620');
  await clickGlyph(permit,3);
  const position=await cursor();
  assert.equal(position.offset,3);
  const anchor=position.id;
  const inspect=async(value,offset,label)=>{
    const hasBreak=await evaluate('!!document.querySelector('+JSON.stringify(permit)+').querySelector("[data-word-soft-break],br")');
    const painted=(await d.text(permit)).replaceAll('\n','');
    const w=await word();
    const id=info(w,3902),caret=await cursor();
    const agent=(await read({scope:'controls',id:id.contentControlId})).control.text;
    await step(label,{value:id.text,agent,painted,hasBreak,caret});
    assert.equal(hasBreak,value.includes('\n'));
    assert.equal(painted,value.replaceAll('\n',''));
    assert.equal(id.text,value);
    assert.equal(agent,value);
    if(offset!==undefined) {
      assert.equal(caret.id,anchor);
      assert.equal(caret.offset,offset);
      assert.equal(caret.visible,true);
    }
    assert.equal(w.blocks.length,original.blocks.length);
    for(const n of [3903,3904,3905,3906]) assert.equal(info(w,n).text,info(original,n).text);
    assert.equal(id.title,info(original,3902).title);
    assert.equal(await d.text(date),'22 Jan 2025');
  };
  const steps=[initial,'R-6\n20','R-6\n续20','R-6续20'];
  await press('Enter','Enter',13);
  await count(1);
  await until(()=>evaluate('!!document.querySelector('+JSON.stringify(permit)+').querySelector("[data-word-soft-break],br")'),'new line');
  await inspect(steps[1],4,'line');
  await typing('续');
  await count(2);
  await evaluate(tick);
  await inspect(steps[2],5,'type');
  const geometry=()=>evaluate('('+function(selector){
    const node=document.querySelector(selector);
    const rect=b=>[b.x,b.y,b.width,b.height];
    const range=document.createRange();
    range.selectNodeContents(node);
    return {rows:[...range.getClientRects()].map(rect),caret:rect(getSelection().getRangeAt(0).getBoundingClientRect()),
      spans:[...node.children].map(n=>[n.textContent,n.hasAttribute('data-word-soft-break'),rect(n.getBoundingClientRect())])};
  }+')('+JSON.stringify(permit)+')');
  await step('lower',{geometry:await geometry()});
  await shot('form-break-second-line');
  await press('ArrowUp','ArrowUp',38);
  const up=await cursor();
  await step('upper',{geometry:await geometry()});
  assert.equal(up.id,anchor);
  assert.ok(up.offset<4);
  await press('ArrowDown','ArrowDown',40);
  const down=await cursor();
  await step('arrows',{up,down});
  assert.equal(down.id,anchor);
  assert.ok(down.offset>=4);
  for(let n=down.offset;n>4;n--) await press('ArrowLeft','ArrowLeft',37);
  assert.equal((await cursor()).offset,4);
  await press('Backspace','Backspace',8);
  await count(3);
  await evaluate(tick);
  await inspect(steps[3],3,'join');
  await shot('form-break-joined');
  for(const n of [2,1,0,1,2,3]) {
    await back(n<(await d.status()).cursor-d.baseline?'撤销':'重做',n);
    await inspect(steps[n],undefined,'history '+n);
  }
  const saved=await save(main);
  assert.match(xml(saved),/w:multiLine="1"/u);
  await inspect(steps[3],undefined,'cold');
  passed('UI-E073');
}

export async function checkFormGuard(context) {
  const {evaluate,mouseClick,shot,passed}=context;
  const d=await setup(context,formGuardFixtures[0],'form-guard');
  const {original,step,word,save,count,back,press,clickGlyph,typing,status}=d;
  const operator=widget(76201),check=widget(76202),locked=widget(76203);
  const fixed='Fixed review record';
  const initial=await d.text(operator);
  const expected=initial.slice(0,3)+'值班'+initial.slice(3);
  const showState=async(edited,on)=>{
    const value=edited?expected:initial;
    await d.expect(operator,value);
    await d.expect(locked,fixed);
    await d.expect(check,on?'☒':'☐');
    const w=await word();
    assert.equal(info(w,76201).text,value);
    assert.equal(info(w,76202).checked,on);
    assert.equal(info(w,76203).text,fixed);
    assert.equal(w.blocks.length,original.blocks.length);
  };
  await showState(false,false);
  await clickGlyph(operator,3);
  await typing('值班');
  await count(1);
  await showState(true,false);
  await show(context,check);
  await mouseClick(check);
  await count(2);
  await showState(true,true);
  await step('fields',{initial,expected});
  const old=await status(),content=(await word()).blocks;
  const guard=async(label,includeOutside)=>{
    await show(context,locked);
    const selected=await evaluate('('+function(selector,includeOutside){
      const section=document.querySelector(selector);
      const p=section.closest('p');
      const area=document.createRange();
      area.selectNodeContents(section);
      if(includeOutside) area.setStart(p,0);
      const live=getSelection();
      live.removeAllRanges();
      live.addRange(area);
      section.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0}));
      return {value:live.toString(),outside:!section.contains(live.anchorNode),locked:section.contentEditable,
        outerEditable:p.isContentEditable,editable:section.isContentEditable};
    }+')('+JSON.stringify(locked)+','+includeOutside+')');
    assert.ok(selected.value.includes(fixed));
    assert.equal(selected.outside,includeOutside);
    assert.equal(selected.locked,'false');
    assert.equal(selected.editable,false);
    assert.equal(selected.outerEditable,false);
    await shot('form-guard-'+label);
    let blocked;
    if(!includeOutside) await press('Delete','Delete',46);
    else {
      blocked=await evaluate('('+function(selector) {
        const data=new DataTransfer();
        data.setData('text/plain','invalid replacement');
        const field=document.querySelector(selector);
        return [field,field.closest('p')].map(node=>{
          const event=new ClipboardEvent('paste',{clipboardData:data,cancelable:true,bubbles:true});
          node.dispatchEvent(event);
          return {prevented:event.defaultPrevented,editable:node.isContentEditable};
        });
      }+')('+JSON.stringify(locked)+')');
      assert.ok(blocked.every(b=>b.prevented||!b.editable));
    }
    await evaluate(tick);
    await step(label,{selected,blocked});
    await showState(true,true);
    assert.equal((await status()).cursor,old.cursor);
    assert.equal((await status()).revision,old.revision);
    assert.deepEqual((await word()).blocks,content);
  };
  await guard('delete',false);
  await guard('paste',true);
  for (const n of [1,0,1,2]) {
    await back(n<(await status()).cursor-d.baseline?'撤销':'重做',n);
    await showState(n>0,n>1);
  }
  const saved=await save(/^(?:word\/document|customXml\/item\d+)\.xml$/u);
  assert.match(xml(saved),/Fixed review record/u);
  assert.ok(Object.entries(saved).some(([key,bytes])=>/^customXml\/item\d+\.xml$/u.test(key)&&strFromU8(bytes).includes(expected)));
  await showState(true,true);
  passed('UI-E076');
}

export async function checkFormDate(context) {
  const {mouseClick,evaluate,until,shot,passed}=context;
  const d=await setup(context,formStepFixtures[0],'form-date');
  const {step,count,word,back,observe,press,expect,status}=d;
  const popup='.word-date-picker';
  const action=label=>popup+' button[aria-label="'+label+'"]:enabled';
  const before='2025-01-22',after='2025-02-19';
  const check=async day=>{
    const label=day===before?'22 Jan 2025':'19 Feb 2025';
    await expect(date,label);
    const w=await word(),control=info(w,3903);
    assert.equal(control.text,label);
    assert.equal(control.date.fullDate.slice(0,10),day);
    for(const n of [3902,3904,3905,3906]) assert.equal(info(w,n).text,info(d.original,n).text);
    await step('value',{day,label});
  };
  const open=async day=>{
    await show(context,date);
    await mouseClick(date);
    await observe(action(day)+'[aria-pressed=true]');
    const view=await evaluate('('+function() {
      const picker=document.querySelector('.word-date-picker');
      const selected=picker.querySelector('[aria-pressed=true]');
      const rect=selected.getBoundingClientRect();
      return {input:picker.querySelector('input').value,selected:selected.getAttribute('aria-label'),
        count:picker.querySelectorAll('[aria-pressed=true]').length,hit:document.elementFromPoint(rect.x+rect.width/2,rect.y+rect.height/2)===selected};
    }+')()');
    assert.deepEqual(view,{input:day,selected:day,count:1,hit:true});
    await step('calendar',view);
  };
  const closed=()=>until(()=>evaluate('!document.querySelector(".word-date-picker")'),'calendar closed');
  await check(before);
  const initial=await status();
  await open(before);
  await shot('form-date-jan');
  await mouseClick(action('下个月'));
  await observe(action(after));
  assert.equal(await evaluate('document.querySelectorAll(".word-date-days button").length'),28);
  await shot('form-date-browse');
  await mouseClick(action('取消'));
  await closed();
  await check(before);
  assert.equal((await status()).revision,initial.revision);
  await count(0);
  await open(before);
  await mouseClick(action('下个月'));
  await mouseClick(action(after));
  await closed();
  await count(1);
  await check(after);
  await open(after);
  await shot('form-date-selected');
  await press('Escape','Escape',27);
  await closed();
  await back('撤销',0);
  await check(before);
  await back('重做',1);
  await check(after);
  const zip=await d.save(main);
  assert.match(xml(zip),/w:fullDate="2025-02-19/u);
  assert.match(xml(zip),/w:dateFormat w:val="dd MMM yyyy"/u);
  await check(after);
  const edit='button.document-mode[aria-label="编辑"]';
  if(await evaluate('!!document.querySelector('+JSON.stringify(edit)+')')) await mouseClick(edit);
  await observe('.document-ribbon:not([hidden])');
  await open(after);
  await shot('form-date-cold');
  await press('Escape','Escape',27);
  await closed();
  passed('UI-E074');
}
