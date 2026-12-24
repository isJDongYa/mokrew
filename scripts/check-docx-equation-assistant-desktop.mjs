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
import { buildId } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {strFromU8,unzipSync} from 'fflate';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {localDocxDriver,localWordFixtures,paperInlineEquationFixtures} from './check-docx-visual-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export const fixtures=[localWordFixtures[0],...paperInlineEquationFixtures];
const [book,flow,guarded]=fixtures;
const ratio='E0000042',first='33000001',second='33000002',sequence='33000003';
const build=buildId;
const digest=v=>createHash('sha256').update(JSON.stringify(v)).digest('hex');
const q=JSON.stringify;
const ribbon='.document-ribbon:not([hidden]) ';
const button=text=>'button[aria-label='+q(text)+']';
const menu=text=>'.menu[role=menu] '+button(text);
const tab=id=>ribbon+'[data-office-tab='+id+']';
const eqTab=tab('equation')+'[aria-selected=true]';
const frame=' [data-word-equation-ordinal="0"]',term=' [data-word-math-slot][tabindex]';
const field='.form-popover input[aria-label="公式项内容"]';
const panel='.menu[data-equation-library]';
const slotOf=(sel,path)=>sel+' [data-word-math-slot='+q(path)+']';
const astNode=node=>node.kind==='element'?[node.name,(node.attributes??[]).map(a=>[a.name,a.value]),(node.children??[]).map(astNode)]:node.text??node.value;
const paraOf=(word,id)=>word.blocks.find(b=>b.id==='word:para:'+id);
const stable=(word,id)=>{
  const p=paraOf(word,id);
  return {text:p.text,expressions:p.runs.filter(r=>r.math).map(r=>astNode(r.math.ast)),surrounding:p.runs.filter(r=>!r.math).map(r=>r.text).join('')};
};
const snap=word=>digest(word.blocks.map(p=>p.type==='paragraph'?[p.text,p.styleId,p.runs.filter(r=>r.math).map(r=>astNode(r.math.ast))]:p.type));
async function scene(context,key,name=book,id=ratio){
  const d=localDocxDriver(context),source=assertTestCopy(context.project,name);
  const {line,word,status,observe,history,typing,press}=d;
  const {mouseClick,evaluate,until,call,saveDocument,reopenSavedOffice,activeDocument,project}=context;
  const report={name,source:source.hash,build:build(),steps:[]};
  const note=(step,extra={})=>{console.log(step,JSON.stringify(extra).slice(0,202));report.steps.push({step,...extra});d.record(key,null,report)};
  const shot=async tag=>context.shot(key+'-'+tag);
  const finish=(...ids)=>{report.finishBuild=build();d.record(key,name,report);context.passed(...ids.map(i=>'UI-'+i))};
  const check=(fn,...args)=>evaluate('('+fn+')('+args.map(v=>q(v)).join(',')+')');
  const show=async s=>{
    await observe(s);
    await check(sel=>{document.querySelector(sel).scrollIntoView({block:'center',inline:'nearest',behavior:'instant'})},s);
  };
  const click=async s=>{await observe(s);await mouseClick(s)};
  const visible=s=>check(sel=>{
    const b=document.querySelector(sel),r=b?.getBoundingClientRect();
    return !!(r&&r.width&&r.height&&!b.closest('[inert]')&&b.contains(document.elementFromPoint(r.left+r.width/2,r.top+r.height/2)));
  },s);
  const command=async text=>{
    const s=button(text)+'.office-action:enabled';
    if(await visible(ribbon+s))await click(ribbon+s);
    else await clickWordRibbon(context,s);
  };
  const keypress=(k,n,m=0)=>press(k,k,n,m);
  const double=async s=>{
    const at=await context.mousePoint(s);
    for(const clickCount of [1,2])for(const type of ['mousePressed','mouseReleased'])
      await call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mousePressed'?1:0,clickCount});
  };
  const focus=()=>check(()=>{
    const node=document.activeElement;
    return {active:node?.localName,slot:node?.getAttribute('data-word-math-slot'),text:node?.textContent?.slice(0,45),
      frame:node?.closest('[data-word-equation-ordinal]')?.dataset.wordEquationOrdinal,tab:document.querySelector('[data-office-tab=equation]')?.ariaSelected};
  });
  const p=line(id),row=p+frame;
  const state=async(selector=row)=>check(sel=>{
    const e=document.querySelector(sel),r=e.getBoundingClientRect(),parent=e.closest('[data-paragraph]').getBoundingClientRect();
    const bounds=n=>{const b=n.getBoundingClientRect();return [b.left-r.left,b.top-r.top,b.width,b.height].map(x=>Math.round(x*100)/100)};
    const math=e.querySelector('math')??e;
    const leaf='[data-word-math-slot][tabindex]';
    const slots=[...math.querySelectorAll(leaf)].filter(n=>!n.querySelector(leaf)).map(n=>({
      path:n.dataset.wordMathSlot??n.getAttribute('data-word-math-slot'),text:n.textContent,rect:bounds(n),blank:n.hasAttribute('data-word-math-placeholder'),
      focused:n===document.activeElement,font:getComputedStyle(n).fontSize,
    }));
    return {text:math.textContent,rect:bounds(e),lineHeight:parent.height,parentWidth:parent.width,slots,
      nodes:[...math.querySelectorAll('mfrac,mroot,msqrt,msup,msub,msubsup,mmultiscripts,mover,munder,munderover,mtable,mtr,mtd,mi,mo,mn,mrow[style],[data-word-fraction]')]
        .map(n=>({kind:n.localName,text:n.textContent,rect:bounds(n),style:n.getAttribute('style'),variant:n.getAttribute('mathvariant'),
          stretchy:n.getAttribute('stretchy'),fraction:n.getAttribute('data-word-fraction')}))};
  },selector);
  const depth=async()=> (await status()).cursor;
  const wait=async n=>{await until(async()=>await depth()===n,'equation history '+n);await new Promise(ok=>setTimeout(ok,105))};
  const travel=async(n,expected,title='撤销')=>{
    await history(title);await wait(n);
    const result=snap(await word());assert.equal(result,expected,title+' restores all formula trees and body blocks');
  };
  const change=async(step,action,inspect,redo=true)=>{
    const n=await depth(),before=snap(await word());await action();await wait(n+1);
    const w=await word(),after=snap(w);assert.notEqual(after,before);
    const extra=await inspect?.(w);
    await travel(n,before);
    if(redo)await travel(n+1,after,'重做');
    note(step+'-history',{before,after,undo:true,redo,depth:n,extra});return {before,after,n,w};
  };
  const cold=async(step,more=false)=>{
    const before=snap(await word()),prior=await activeDocument();
    await saveDocument();await reopenSavedOffice(name,'.document-body .office-page');
    assert.notEqual(await activeDocument(),prior);const expected=await word();
    assert.equal(snap(expected),before);
    const saved=source.check(),xml=strFromU8(unzipSync(readFileSync(join(project,name)))['word/document.xml']);
    const target=line(id);await show(target);
    note(step+'-cold',{saved,sourceIntact:true,signature:before,structure:stable(expected,id)});await shot(step+'-cold');
    if(more)await click('button.document-mode[aria-label="编辑"]');
    return {word:expected,xml};
  };
  const selectAll=async s=>{
    await click(s);
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'a',code:'KeyA',windowsVirtualKeyCode:65,
      modifiers:process.platform==='darwin'?4:2,...(type==='keyDown'?{commands:['selectAll']}:{})});
  };
  const fill=async(value)=>{
    await selectAll(field);await typing(value);
    assert.equal(await check(s=>document.querySelector(s).value,field),value);
    await click('.form-popover button[type=submit]');await until(()=>evaluate('!document.querySelector(".form-popover")'),'equation editor closes');
  };
  const choose=async(index,sel=row)=>{
    const slot=(await state(sel)).slots[index];assert.ok(slot,'missing leaf '+index);
    const s=slotOf(sel,slot.path);await show(s);
    if(slot.blank)await click(s);else await double(s);
    await observe(field);
    return s;
  };
  const type=async(index,value,sel=row)=>{
    const n=await depth();await choose(index,sel);await fill(value);await wait(n+1);
    const result=await state(sel);assert.equal(result.slots[index].text,value||'□');return result;
  };
  const enter=async(index=0,sel=row)=>{
    const leaf=(await state(sel)).slots[index],s=slotOf(sel,leaf.path);await show(s);await click(s);
    if(leaf.blank){await observe(field);await keypress('Escape',27)}
    await observe(eqTab);return s;
  };
  const begin=async(group,tag)=>{
    await command(group);await observe(panel);
    const entries=await check(s=>[...document.querySelectorAll(s+' button')].map(n=>[n.dataset.equationSection,n.ariaLabel]),panel);
    if(tag){note(tag+'-menu',{group,entries});await shot(tag+'-menu')}
    return entries;
  };
  const pick=async label=>{
    const s=panel+' '+button(label);await show(s);await mouseClick(s);
    await until(()=>evaluate('!document.querySelector('+q(panel)+')'),'gallery closes after selection');
  };
  await context.resize(2050,1040);await d.scenario(name);await show(p);
  const original=await word();note('initial',{id,structure:stable(original,id),signature:snap(original)});
  return {...d,note,shot,finish,click,check,show,visible,command,keypress,double,focus,p,row,state,depth,wait,travel,change,cold,
    selectAll,fill,choose,type,enter,begin,pick,original};
}


export async function eqTwin(context){
  const d=await scene(context,'eq-twin',flow,first);
  const before=await d.state(),other=stable(d.original,second),original=stable(d.original,first);
  const denominator=before.slots.findIndex(s=>s.text==='coefficient+3');
  const input=before.slots[denominator-1];
  const selector=slotOf(d.row,input.path);await d.click(selector);
  await d.keypress('ArrowDown',40);const selected=await d.focus();d.note('navigate',{before,selected});
  assert.equal(selected.slot,before.slots[denominator].path);
  const value='coefficient+31415926535';
  const edited=await d.change('extend',async()=>{await d.keypress('Enter',13);await d.fill(value)},async w=>{
    const after=await d.state(),now=stable(w,first);
    d.note('extended',{after,other});assert.deepEqual(stable(w,second),other);assert.equal(now.surrounding,original.surrounding);
    assert.equal(after.slots[denominator].text,value);assert.equal(after.slots[denominator-1].text,input.text);
    assert.ok(after.rect[2]>before.rect[2]);assert.ok(after.lineHeight>=after.rect[3]-1);await d.shot('changed');
  });
  const {word}=await d.cold('compare');assert.deepEqual(stable(word,second),other);
  assert.deepEqual(stable(word,first),stable(edited.w,first));d.finish('J075');
}
export async function eqContext(context){
  const d=await scene(context,'eq-context');
  const baseline=await d.depth(),start=await d.state();d.note('initial-math',{start});
  for(const i of [0,1]){
    const s=await d.enter(i);
    const f=await d.focus();d.note('term-'+i,f);assert.equal(f.slot,start.slots[i].path);
    await d.double(s);await d.observe(field);
    assert.equal(await d.check(s=>document.querySelector(s).value,field),start.slots[i].text);
    await d.shot('slot-'+i);await d.keypress('Escape',27);
  }
  for(const kind of ['whole','denominator']){
    if(kind==='whole')await d.click(d.row+' '+button('选择整式'));else await d.enter(1);
    const before=await d.focus();
    await d.click(d.row+' '+button('公式选项'));await d.observe(menu('线性输入'));
    const options=await d.check(()=>[...document.querySelectorAll('.menu[role=menu] button')].map(b=>[b.ariaLabel,b.disabled]));
    await d.shot(kind);await d.keypress('Escape',27);
    const after=await d.focus();d.note(kind,{before,after,options});
    assert.equal(after.slot,before.slot);assert.equal(after.frame,'0');assert.equal(options.length,3);
  }
  await d.clickGlyph(d.p,1);await context.until(()=>context.evaluate('!document.querySelector('+q(eqTab)+')'),'deactivate contextual tab');
  assert.equal((await d.cursor()).id,'word:para:'+ratio);assert.equal(await d.depth(),baseline);
  await d.shot('body');
  await d.enter(1);
  await d.change('target',async()=>{await d.keypress('Enter',13);await d.fill('21')});
  await d.cold('target');d.finish('O001','O003');
}


export async function eqNested(context){
  const d=await scene(context,'eq-nested');
  await d.enter();await d.begin('根式','root');
  const root=await d.change('root',()=>d.pick('平方根'),async w=>{
    const m=await d.state();d.note('root-slot',{m,focus:await d.focus()});
    assert.ok(m.nodes.some(a=>a.kind==='msqrt'));assert.equal(m.slots[0].text,'x+y');
    assert.ok(m.slots[0].focused);await d.shot('root');
  });
  await d.enter();
  await d.keypress('ArrowDown',40);assert.equal((await d.focus()).text,'2');
  await d.keypress('Tab',9,8);assert.equal((await d.focus()).text,'x+y');
  await d.change('backspace',()=>d.keypress('Backspace',8),async()=>{
    const m=await d.state();d.note('deleted',{m});assert.equal(m.slots[0].text,'x+');
  });
  await d.change('write',()=>d.type(0,'x+y+z'),async()=>{
    const m=await d.state();assert.ok(m.slots[0].rect[1]<m.slots[1].rect[1]);assert.ok(m.lineHeight>=m.rect[3]);
    d.note('placed',{m});await d.shot('placed');
  });
  await d.enter();await d.keypress('Tab',9);assert.equal((await d.focus()).text,'2');await d.keypress('Tab',9);
  const end=await d.cursor();d.note('after',{end});assert.equal(end.id,'word:para:'+ratio);
  await d.cold('structure');d.finish('O004');
}
export async function eqDelete(context){
  const d=await scene(context,'eq-delete',flow,first);
  const sibling=stable(d.original,second),original=stable(d.original,first);
  await d.enter();await d.click(d.row+' '+button('选择整式'));await d.shot('selected');
  await d.change('delete',()=>d.keypress('Delete',46),async w=>{
    const s=stable(w,first);assert.deepEqual(s.expressions,[]);assert.equal(s.text,original.surrounding);
    assert.deepEqual(stable(w,second),sibling);d.note('removed',s);await d.shot('removed');
  });
  await d.cold('removed');
  const fixture=assertTestCopy(context.project,guarded);
  await context.toggleMax(false);await d.scenario(guarded);
  const m='.document-body .office-page math',before=await d.depth(),sig=snap(await d.word());
  await d.show(m);await d.click(m);await d.keypress('Delete',46);await d.double(m+' mfrac');await d.keypress('Enter',13);
  const state=await d.check(q=>({value:document.querySelector(q).textContent,editor:!!document.querySelector('.form-popover'),
    active:!!document.querySelector('[data-word-equation-ordinal],[data-word-math-slot][tabindex]')}),m);
  d.note('protected',{source:fixture.hash,state,signature:sig});assert.equal(state.active,false);assert.equal(state.editor,false);
  assert.equal(await d.depth(),before);assert.equal(sig,snap(await d.word()));assert.equal(fixture.check(),fixture.hash);
  await d.shot('protected');d.finish('J077');
}
export async function eqBoundary(context){
  const d=await scene(context,'eq-boundary',flow,sequence),a=await d.state(),source=stable(d.original,sequence);
  await d.enter(1);
  await d.change('empty-slot',()=>d.keypress('Backspace',8),async()=>{
    const empty=await d.state();
    assert.ok(empty.slots[1].blank&&empty.slots[1].rect[2]>0);await d.shot('empty-slot');
    assert.equal(empty.slots[0].text,a.slots[0].text);return empty;
  },false);
  await d.enter();const seen=[(await d.focus()).slot];
  for(let i=1;i<a.slots.length;i++){await d.keypress('Tab',9);seen.push((await d.focus()).slot)}
  const paths=a.slots.map(s=>s.path);assert.deepEqual(seen,paths);await d.shot('last');
  const reversed=[seen.at(-1)];
  for(let i=a.slots.length-1;i>0;i--){await d.keypress('Tab',9,8);reversed.push((await d.focus()).slot)}
  assert.deepEqual(reversed,[...paths].reverse());d.note('sequence',{seen,reversed,a});
  await d.keypress('Tab',9,8);const left=await d.cursor();assert.equal(left.id,'word:para:'+sequence);
  await d.change('left',()=>d.typing('左'));
  await d.enter(a.slots.length-1);await d.keypress('Tab',9);const right=await d.cursor();assert.equal(right.id,left.id);
  await d.change('right',()=>d.typing('右'),async w=>{
    const changed=stable(w,sequence);
    d.note('boundary',{left,right,changed});assert.deepEqual(changed.expressions,source.expressions);
    assert.equal(changed.text,source.text.slice(0,left.offset)+'左'+source.text.slice(left.offset)+'右');
    assert.deepEqual(stable(w,second),stable(d.original,second));await d.shot('changed');
  });
  await d.cold('both');d.finish('J076');
}


const has=(m,kind)=>m.nodes.some(n=>n.kind===kind);
const height=n=>n.rect[3];
async function family(context,key,group,tests){
  const d=await scene(context,key),base=stable(d.original,ratio);
  const ids=[...new Set(tests.map(t=>t.id))];
  for(const [n,{id,name,fill,verify,enter,scroll}] of tests.entries()){
    const tag=id+'-'+n;
    await context.until(async()=>{const state=await d.state();return state.text==='x+y2'&&state.slots[0].path==='0.0.0.0'},'original slot repainted');
    await d.enter(0);
    const menu=await d.begin(group,tests[n-1]?.id!==id?tag:undefined);
    assert.ok(menu.some(e=>e[1]===name),name);
    if(scroll){await d.show(panel+' '+button(name));await d.shot(tag+'-scroll')}
    let original;
    const added=await d.change(tag,()=>d.pick(name),async w=>{
      const current=await context.until(async()=>{const m=await d.state();return m.slots[0]?.focused&&(m.slots[0]?.path!=='0.0.0.0'||m.text!=='x+y2')&&m},'nested structure painted '+name);
      original=current;
      assert.equal(stable(w,ratio).surrounding,base.surrounding);
      assert.equal(current.slots.at(-1).text,'2');assert.ok(current.slots[0].focused);
      d.note(tag+'-added',{name,current});
      return stable(w,ratio);
    });
    await context.until(async()=>{const n=await d.state();return n.text===original.text&&n.slots[0]?.path===original.slots[0]?.path},'structure repainted after redo '+name);
    const detail=enter?await enter(d,original,tag):undefined;
    const values=typeof fill==='function'?fill(original):fill;
    for(const [i,value] of Object.entries(values??{})){
      if((await d.state()).slots[Number(i)]?.text===value)continue;
      await d.type(Number(i),value);
    }
    const current=await d.state();d.note(tag+'-measured',{name,current,detail});
    assert.equal(current.slots.at(-1).text,'2');
    await verify?.(current,original,d);
    if(tests[n+1]?.id!==id||tests[n-1]?.id!==id||scroll)await d.shot(tag+'-paper');
    const edited=await d.depth();
    if(edited>added.n+1){
      const after=snap(await d.word());await d.history('撤销');await d.wait(edited-1);
      assert.notEqual(snap(await d.word()),after);await d.travel(edited,after,'重做');
      d.note(tag+'-write',{after,undo:true,redo:true,depth:edited});
    }
    if(n+1<tests.length){
      if(tests[n+1]?.id!==id){
        await context.saveDocument();
        d.note(tag+'-save',{structure:stable(await d.word(),ratio),sha:digest(readFileSync(join(context.project,book)))});
      }
      for(let cursor=edited;cursor>added.n;cursor--){await d.history('撤销');await d.wait(cursor-1)}
      assert.equal(snap(await d.word()),added.before);
    }
  }
  await d.cold('last');d.finish(...ids);
}
const controls=(id,operator)=>['无界','侧限','上下限',...(id==='O030'||id==='O031'?[]:['右下限','下限'])].map((label,i)=>({
  name:operator+label,id,scroll:['∰','⋀','⨂'].includes(operator)&&i===2,
  fill:!i?['f(x)']:i<3?['a','b','f(x)']:['i','f(x)'],
  verify:current=>{
    const glyph=current.nodes.find(n=>n.kind==='mo'&&n.text===operator);assert.ok(glyph,operator);
    assert.equal(current.slots.length,!i?2:i<3?4:3);
    if(i){
      assert.ok(has(current,['','msubsup','munderover','msub','munder'][i]));
      const x=current.slots[0].rect[0],start=glyph.rect[0];
      // Slanted integral subscripts sit under the right curve. Verify
      // both the side with a positive italic correction and the subscript's centre.
      if(i%2){
        assert.ok(x+current.slots[0].rect[2]/2>start+glyph.rect[2]/2);
        if(i===1)assert.ok(current.slots[1].rect[0]>=start+glyph.rect[2]-.5);
      }else assert.ok(x<start+glyph.rect[2]+1);
      if(i<3)assert.ok(current.slots[0].rect[1]>current.slots[1].rect[1]);
    }
  },
}));
export const eqIntegral=c=>family(c,'eq-integral','积分',[...'∫∬∭'].flatMap(s=>controls('O030',s)));
export const eqContour=c=>family(c,'eq-contour','积分',[...'∮∯∰'].flatMap(s=>controls('O031',s)));
export const eqSums=c=>family(c,'eq-sums','大型运算符',controls('O032','∑'));
export const eqProducts=c=>family(c,'eq-products','大型运算符',[
  ...[...'∏∐'].flatMap(s=>[controls('O033',s)[1],controls('O033',s)[2]]),
  ...[...'⋃⋂'].map(s=>controls('O034',s)[2]),...[...'⋁⋀'].map(s=>controls('O035',s)[2]),
]);
export const eqRoots=c=>family(c,'eq-roots','根式',[
  ...['平方根','任意根次','二次根','三次根'].map((name,i)=>({
    name,id:'O028',fill:i?['a+b+c+xy',String([0,5,2,3][i])]:['a+b+c+xy'],
    verify:(m,orig)=>{assert.ok(has(m,i?'mroot':'msqrt'));assert.ok(m.rect[2]>orig.rect[2]);if(i)assert.ok(m.slots[1].rect[0]<m.slots[0].rect[0])}
  })),
  ...['求根公式','平方和根式'].map((name,i)=>({name,id:'O029',fill:m=>({[m.slots.findIndex(s=>s.text==='2')]:'3'}),
    verify:m=>{assert.ok(has(m,'msqrt')&&has(m,'msup'));if(!i)assert.equal(m.nodes.filter(n=>n.kind==='mfrac').length,2)}
  })),
]);
export const eqScripts=c=>family(c,'eq-scripts','上下标',[
  ...['右上标','右下标','右侧双标','左侧双标'].map((name,i)=>({name,id:'O026',fill:i<2?['B','z']:['B','s','u'],
    verify:async(m,_,d)=>{
      assert.ok(has(m,['msup','msub','msubsup','mmultiscripts'][i]));
      const [base,script,upper]=m.slots;
      assert.ok(i===3?script.rect[0]<base.rect[0]:script.rect[0]>base.rect[0]);
      assert.ok(i===0?script.rect[1]<base.rect[1]:script.rect[1]>base.rect[1]);
      if(i>=2)assert.ok(upper.rect[1]<script.rect[1]);
      await d.enter(1);await d.keypress('Backspace',8);
      const n=await d.depth();await contextWait(d);assert.ok((await d.state()).slots[1].blank);
      await d.keypress('Backspace',8);assert.equal((await d.focus()).text,'B');await d.history('撤销');await contextWait(d);
    },
  })),
  ...['嵌套标记','复指数','平方','前置双标'].map((name,i)=>({name,id:'O027',fill:{[i===0?2:1]:'j9'},
    verify:(m,orig)=>{const p=m.slots.map(s=>s.text),expect=orig.slots.map(s=>s.text);expect[i===0?2:1]='j9';assert.deepEqual(p,expect)}
  })),
]);
const contextWait=()=>new Promise(ok=>setTimeout(ok,230));


export const eqFractions=c=>family(c,'eq-fractions','分数',[
  ...['横式分数','斜式分数','线性分数','小型分数'].map((name,i)=>({id:'O024',name,fill:['x+y+a+b+c','u+v+t+r+w'],
    verify:m=>{
      const [a,b]=m.slots;assert.equal(m.slots.length,3);
      assert.ok(a.rect[2]>8&&b.rect[2]>8);
      if(i===0||i===3){assert.equal(m.nodes.filter(n=>n.kind==='mfrac').length,2);assert.ok(a.rect[1]<b.rect[1])}
      else{assert.equal(m.nodes.find(n=>n.fraction)?.fraction,i===1?'skw':'lin');assert.ok(a.rect[0]<b.rect[0])}
    },
  })),
  ...['dy/dx','Δy/Δx','∂y/∂x','δy/δx','π/2'].map(name=>({id:'O025',name,fill:{1:'dt'},
    verify:(m,before)=>{
      assert.deepEqual(before.slots.slice(0,2).map(s=>s.text),name.split('/'));
      assert.deepEqual(m.slots.map(s=>s.text),[name.split('/')[0],'dt','2']);
      assert.ok(m.nodes.some(n=>n.fraction==='skw'));
    },
  })),
]);
export const eqMatrix=c=>family(c,'eq-matrix','矩阵',[[1,2],[2,1],[1,3],[3,1],[2,2],[2,3],[3,2],[3,3]].map(([h,w])=>({
  id:'O051',name:h+'×'+w,
  enter:async(d,m)=>{
    const rects=m.slots.slice(0,-1);assert.equal(rects.length,h*w);assert.ok(rects.every(r=>r.blank));
    const head=slotOf(d.row,rects[0].path);
    await d.show(head);await d.click(head);await d.observe(field);await d.keypress('Escape',27);
    const trail=[];
    if((await d.focus()).slot!==rects[0].path){
      await d.click(d.row+' '+button('选择整式'));await d.keypress('Tab',9);
    }
    for(const [i,rect] of rects.entries()){
      if(i)await d.keypress('Tab',9);
      const here=await d.focus();assert.equal(here.slot,rect.path);trail.push(here.slot);
    }
    await d.keypress('Backspace',8);
    assert.equal((await d.state()).slots.length,h*w+1);
    return trail;
  },
  fill:Array.from({length:h*w},(_,i)=>String(i+1)),
  verify:m=>{
    assert.equal(m.nodes.filter(n=>n.kind==='mtr').length,h);
    assert.equal(m.nodes.filter(n=>n.kind==='mtd').length,h*w);
    assert.deepEqual(m.slots.slice(0,-1).map(s=>s.text),Array.from({length:h*w},(_,i)=>String(i+1)));
    for(let i=1;i<h*w;i++){
      const prev=m.slots[i-1],next=m.slots[i];
      if(i%w===0)assert.ok(next.rect[1]>prev.rect[1]);else assert.ok(next.rect[0]>prev.rect[0]);
    }
  },
})));
async function innerFraction(d,m,tag){
  const head=slotOf(d.row,m.slots[0].path);
  if(m.slots[0].blank)await d.type(0,'a');
  await d.enter(0);
  await d.begin('分数');
  const n=await d.depth();await d.pick('横式分数');await d.wait(n+1);
  const added=await d.state();assert.ok(added.nodes.filter(n=>n.kind==='mfrac').length===2);
  return {head,tag};
}
export const eqBrackets=c=>family(c,'eq-brackets','括号',[
  ...['()','[]','{}','⟨⟩','⌊⌋','⌈⌉','||','‖‖','[)','(]','⟦⟧'].map(name=>({id:'O036',name,enter:innerFraction,fill:['a+b','c+d'],
    verify:m=>{
      const fences=m.nodes.filter(n=>n.stretchy==='true'&&n.text!=='');
      assert.deepEqual(fences.map(n=>n.text),[...name]);assert.ok(fences.every(f=>height(f)>height(m.slots[0])));
    },
  })),
  ...['(□|□)','[□|□|□]'].map((name,i)=>({id:'O037',name,enter:innerFraction,fill:i?['x','y','b','c']:['x','y','b'],
    verify:async(m,_,d)=>{
      const separators=m.nodes.filter(n=>n.stretchy==='true'&&n.text==='|');
      assert.equal(separators.length,i+1);assert.ok(separators.every(n=>height(n)>height(m.slots[2])));
      await d.enter(1);await d.keypress('Tab',9);assert.equal((await d.focus()).text,'b');
    },
  })),
  ...['单[','单]'].map(name=>({id:'O038',name,enter:innerFraction,fill:['x','z'],scroll:true,
    verify:m=>{const nonempty=m.nodes.filter(n=>n.stretchy==='true'&&n.text);assert.deepEqual(nonempty.map(n=>n.text),[name[1]])}
  })),
]);


async function insertion(context,test){
  const id=test?'33000007':'E0000001';
  const d=await scene(context,test?'eq-default':'eq-insert',test?flow:book,id),base=stable(d.original,id);
  const options=async tag=>{
    await d.clickGlyph(d.p,4);await d.select(d.p,d.p,4,4);await d.click(tab('insert'));
    await d.command('插入公式选项');await d.observe(menu('插入公式'));
    const names=await d.check(()=>Array.from(document.querySelectorAll('.menu[role=menu] button'),b=>b.ariaLabel));
    assert.deepEqual(names,['插入公式','插入LaTeX','公式结构库','线性输入','数学公式','物理公式','化学公式','我的收藏','管理收藏']);d.note(tag,{names});await d.shot(tag);
  };
  if(test){
    await options('terms');
    await d.click(menu('公式结构库'));await d.observe('.word-math-menu '+button('分式'));
    await d.shot('library');await d.keypress('Escape',27);
    await options('linear');await d.click(menu('线性输入'));const expr='.form-popover input[aria-label="数学表达式"]';
    await d.observe(expr);await d.click(expr);await d.typing('x+y');await d.shot('input');
    const write=await d.change('linear',()=>d.click('.form-popover button[type=submit]'),async w=>{
      const content=stable(w,id);assert.ok(content.text.includes('x+y'));assert.equal(base.expressions.length+1,content.expressions.length);
      return content;
    });
    await d.travel(write.n,write.before);
  }
  await options('new');
  await d.change('insert',()=>d.click(menu('插入公式')),async w=>{
    await d.observe(d.row+' mfrac');
    const shape=await d.state(),focus=await d.focus();d.note('new-equation',{shape,focus,element:stable(w,id)});
    assert.ok(shape.slots.every(s=>s.blank));assert.equal(shape.slots[0].path,focus.slot);
    assert.equal(stable(w,id).expressions.length,base.expressions.length+1);await d.shot('first');
  });
  await d.change('numerator',()=>d.type(0,'A+B'));
  await d.change('denominator',()=>d.type(1,'C'));
  await d.enter(1);await d.keypress('Tab',9);const point=await d.cursor();d.note('boundary',{point});
  assert.equal(point.id,'word:para:'+id);
  await d.change('text',()=>d.typing('文'),async w=>{
    const s=stable(w,id);assert.equal(s.surrounding,base.surrounding.slice(0,4)+'文'+base.surrounding.slice(4));return s;
  });
  await d.change('return',()=>d.type(1,'D'),async w=>{
    const shape=await d.state();
    assert.deepEqual(shape.slots.map(s=>s.text),['A+B','D']);d.note('final',{shape,content:stable(w,id)});await d.shot('final');
  });
  await d.cold('final');d.finish(test?'T142':'I109');
}
export const eqInsert=c=>insertion(c,false);
export const eqDefault=c=>insertion(c,true);

export async function eqConvert(context){
  const d=await scene(context,'eq-convert');
  const linear=d.row+' input.word-equation-linear',base=stable(d.original,ratio);
  await d.enter(0);await d.command('线性输入');await d.observe(linear);
  await d.selectAll(linear);await d.typing('(v_(in)^2+a)/(√(H+1))');await d.shot('linear');
  await d.command('公式转换');await d.observe(menu('转换为专业格式'));await d.shot('choose');
  await d.change('professional',()=>d.click(menu('转换为专业格式')),async w=>{
    await d.observe(d.row+' msqrt');const m=await d.state();
    assert.ok(has(m,'mfrac')&&has(m,'msqrt')&&has(m,'msubsup'));assert.equal(stable(w,ratio).surrounding,base.surrounding);
    await d.shot('professional');d.note('professional',{m});
  });
  await d.enter(0);await d.command('公式转换');await d.click(menu('转换为LaTeX代码'));
  const tex='dialog.word-settings[open] input[aria-label="LaTeX 表达式"]';await d.observe(tex);
  const value=await d.check(s=>document.querySelector(s).value,tex);
  d.note('latex',{value});assert.ok(value.includes('\\frac')&&value.includes('\\sqrt')&&value.includes('H'));
  await d.shot('tex');await d.fillSettings?.('tex',value);
  await d.selectAll(tex);await d.typing(value.replace('H','K'));await d.shot('latex-edited');
  await d.change('latex',()=>d.click('dialog.word-settings[open] button[type=submit]'),async w=>{
    const m=await d.state();assert.ok(m.text.includes('K')&&has(m,'mfrac')&&has(m,'msqrt')&&has(m,'msubsup'));
    d.note('roundtrip',{m,formula:stable(w,ratio)});assert.equal(stable(w,ratio).surrounding,base.surrounding);
  });
  await d.cold('converted');d.finish('O011','O012');
}


export async function eqDrag(context){
  const d=await scene(context,'eq-drag');
  await d.enter(0);
  const grip=d.row+' '+button('选择整式');
  await d.click(grip);
  const baseline=stable(d.original,ratio),before=await d.depth();
  const target=await d.check(s=>{
    const p=document.querySelector(s),r=document.createRange(),tree=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    let n;while((n=tree.nextNode())&&!n.textContent.includes('计算')){}
    r.setStart(n,0);r.setEnd(n,1);const b=r.getBoundingClientRect();
    return {x:b.x+b.width*.2,y:b.y+b.height/2};
  },d.p);
  const drag=async(cancel,tag)=>{
    const origin=await context.mousePoint(grip);
    const send=(type,point)=>context.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    await send('mousePressed',origin);await send('mouseMoved',target);await d.observe('.word-equation-drag');
    const info=await d.check(s=>{
      const frame=document.querySelector(s),drop=document.querySelector('.word-equation-drag'),box=drop.getBoundingClientRect();
      return {selected:frame.hasAttribute('data-selected'),hover:frame.hasAttribute('data-word-equation-moving'),
        active:document.activeElement===frame,selectedText:getSelection().toString(),feedback:drop.textContent,x:box.left,y:box.top};
    },d.row);
    d.note(tag,{info,target,origin});await d.shot(tag);assert.ok(info.selected&&info.hover&&info.active);assert.equal(info.selectedText,'');
    assert.equal(info.feedback,'x+y2');assert.ok(Math.abs(info.x-target.x-10)<2);
    if(cancel)await d.keypress('Escape',27);
    await send('mouseReleased',target);
    assert.equal(await context.evaluate('!!document.querySelector(".word-equation-drag,[data-word-equation-moving]")'),false);
  };
  await drag(true,'cancel');assert.equal(await d.depth(),before);assert.deepEqual(stable(await d.word(),ratio),baseline);
  await d.enter(0);await d.click(grip);
  await d.change('move',()=>drag(false,'place'),async w=>{
    const moved=stable(w,ratio);
    assert.deepEqual(moved.expressions,baseline.expressions);assert.equal(moved.surrounding,baseline.surrounding);
    assert.notEqual(moved.text,baseline.text);d.note('moved',{moved,baseline});await d.shot('moved');
  });
  await d.cold('moved');d.finish('O002');
}


const upright=(m,text)=>assert.ok(m.nodes.some(n=>n.kind==='mi'&&n.text===text&&n.variant==='normal'),text);
async function fractionArg(d,m){
  const i=m.slots.length-2;
  if(m.slots[i].blank)await d.type(i,'x');
  await d.enter(i);await d.begin('分数');
  const n=await d.depth();await d.pick('横式分数');await d.wait(n+1);
}
export const eqFunctions=c=>family(c,'eq-functions','函数',[
  ...['sin','cos','tan','csc','sec','cot','coth'].map(name=>({
    id:name.endsWith('h')?'O041':'O039',name,scroll:name.endsWith('h'),enter:fractionArg,fill:{1:'x',2:'y'},
    verify:m=>{
      upright(m,name);assert.equal(m.nodes.filter(n=>n.kind==='mfrac').length,2);
      assert.ok(m.slots[1].rect[0]>m.slots[0].rect[0]+m.slots[0].rect[2]);
    },
  })),
  ...['sin','cos','tan','csc','sec','cot'].map(name=>({
    id:'O040',name:name+'⁻¹',fill:{2:'abc'},verify:m=>{
      upright(m,name);assert.ok(m.nodes.some(n=>n.kind==='msup'&&n.text===name+'−1'));
      assert.deepEqual(m.slots.map(s=>s.text),[name,'−1','abc','2']);
    }
  })),
]);
export const eqLimits=c=>family(c,'eq-limits','极限和对数',[
  ...['带底对数','普通对数','lim','min','max','ln'].map((name,i)=>({
    id:'O046',name,fill:!i?{1:'3',2:'x'}:[1,5].includes(i)?{1:'x'}:{1:'x→1',2:'f(x)'},
    verify:m=>{upright(m,i<2?'log':name);if(!i)assert.ok(has(m,'msub'));if(i>=2&&i<5)assert.ok(has(m,'munder'))}
  })),
  {id:'O047',name:'趋于无穷',fill:{2:'10'},verify:m=>{assert.ok(has(m,'msup')&&has(m,'munder'));assert.ok(m.text.startsWith('limx→10'))}},
  {id:'O047',name:'区间最大值',fill:{1:'3≤x≤5'},verify:m=>{assert.ok(has(m,'munder'));assert.ok(m.text.startsWith('max3≤x≤5'))}},
]);


export const eqOperators=c=>family(c,'eq-operators','运算符结构',[
  ...[':=','==','+=','−=','≡','≈','≜'].map(name=>({id:'O048',name,verify:m=>{
    if(name==='≜'){assert.ok(has(m,'mover'));assert.ok(m.slots[1].rect[1]<m.slots[0].rect[1])}
    else assert.equal(m.slots[0].text,name);
  }})),
  ...['上←','下→','上↔','下⇐','上⇒','下⇔','yields','Δ'].map((name,i)=>({
    id:i<6?'O049':'O050',name,scroll:i>=6,fill:{1:'direction'},
    verify:(m,before)=>{
      const [arrow,label]=m.slots,below=name.startsWith('下');
      if(i>=6)assert.equal(before.slots[1].text,name);
      assert.equal(arrow.text,i<6?name[1]:'→');assert.ok(has(m,below?'munder':'mover'));
      assert.equal(label.rect[1]>arrow.rect[1],below);const head=m.nodes.find(n=>n.kind==='mo'&&n.stretchy==='true');
      assert.ok(head.rect[2]+1>=label.rect[2],JSON.stringify({head,label}));
    },
  })),
]);
export const eqAccent=c=>family(c,'eq-accent','导数符号',[
  ...['重音 dot','重音 hat','重音 arrow','上括弧','下括弧'].map((name,i)=>({
    id:'O042',name,fill:[i===0?'a':'x+y+z'],verify:m=>{
      assert.ok(has(m,i===4?'munder':'mover'));
      if(i)assert.ok(m.nodes.find(n=>n.kind==='mo'&&n.stretchy==='true').rect[2]+1>=m.slots[0].rect[2]);
    }
  })),
  ...['空框','带框等式'].map(name=>({
    id:'O043',name,fill:['long+expression'],verify:(m,before)=>{
      const box=m=>m.nodes.find(n=>n.kind==='mrow'&&n.style?.includes('border'));
      assert.ok(box(m).rect[2]>box(before).rect[2]);assert.ok(box(m).rect[2]<m.parentWidth);
    }
  })),
  ...['顶线','底线','上划线 A','上划线 ABC','上划线 x⊕y'].map((name,i)=>({
    id:i<2?'O044':'O045',name,scroll:i===4,fill:['h+i+j+k'],
    verify:m=>{assert.ok(has(m,i===1?'munder':'mover'));assert.ok(m.slots[0].rect[2]>20);assert.ok(m.nodes.find(n=>n.kind==='mo'&&n.stretchy==='true').rect[2]+1>=m.slots[0].rect[2])}
  })),
]);


export const eqSparse=c=>family(c,'eq-sparse','矩阵',[
  ...[...'⋯…⋮⋱⋰'].map(dot=>({id:'O052',name:'2×2',
    enter:async d=>{
      await d.type(0,'a');await d.enter(0);await d.begin('矩阵');
      const n=await d.depth();await d.pick(dot);await d.wait(n+1);
    },
    verify:m=>{assert.equal(m.slots[0].text,dot);assert.equal(m.nodes.find(n=>n.kind==='mtd')?.text,dot)}
  })),
  ...['零2','空2','零3','空3'].map(name=>({id:'O053',name,fill:{1:'8'},
    verify:(m,before)=>{
      const k=+name[1],z=name[0]==='零'?'0':'□';
      assert.equal(m.slots.length,k*k+1);
      before.slots.slice(0,-1).forEach(({text},i)=>{
        assert.equal(text,i%(k+1)?z:'1');assert.equal(m.slots[i].text,i===1?'8':text);
      });
    }
  })),
  ...['()','[]','||','‖‖'].map(pair=>({id:'O054',name:'矩阵 '+pair,enter:innerFraction,fill:['a','b'],scroll:true,
    verify:m=>{
      const table=m.nodes.find(n=>n.kind==='mtable'),fences=m.nodes.filter(n=>n.stretchy==='true');
      assert.equal(fences.map(n=>n.text).join(''),pair);assert.ok(fences.every(n=>height(n)>=height(table)-1));
    }
  })),
  ...['稀疏对角阵','稀疏反对角阵'].map((name,i)=>({id:'O055',name,fill:i?{2:'A',6:'B'}:{0:'A',8:'B'},scroll:true,
    verify:m=>assert.equal(m.slots.slice(0,-1).map(s=>s.text).join(''),i?'□⋯A⋮⋰⋮B⋯□':'A⋯□⋮⋱⋮□⋯B')
  })),
]);


import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
async function symbols(context,key,groups){
  const d=await scene(context,key),base=stable(d.original,ratio);
  const clip=await installMemoryClipboard(context);
  try{
    for(const [id,group,symbols] of groups){
      for(const [i,glyph] of [...symbols].entries()){
        const tag=id+'-'+i;
        await d.enter(0);await d.begin(group,!i?tag:undefined);
        const prev=(await d.state()).slots[0].text;
        await d.change(tag,()=>d.pick(glyph),async w=>{
          const m=await d.state();assert.deepEqual(m.slots.map(s=>s.text),[prev+glyph,'2']);
          assert.equal(stable(w,ratio).surrounding,base.surrounding);
          d.note(tag,{m,glyph});await d.shot(tag);
        });
        if(id==='O017'){
          await d.enter(0);await d.begin(group);await d.pick('复制当前公式项');
          const data=await clip.read();d.note(tag+'-copied',data);assert.equal(data['text/plain'],prev+glyph);
        }
        if(id==='O021'){
          await d.enter(0);await d.change(tag+'-erase',()=>d.keypress('Backspace',8),async()=>{
            assert.equal((await d.state()).slots[0].text,prev);
          });
          await d.enter(0);await d.begin(group);const n=await d.depth();await d.pick(glyph);await d.wait(n+1);
        }
      }
      if(id==='O019'){
        const snap0=snap(await d.word()),n=await d.depth();
        await d.enter(0);await d.begin(group);await d.keypress('Escape',27);
        assert.equal(await d.depth(),n);assert.equal(snap(await d.word()),snap0);
        assert.equal(await context.evaluate('!!document.querySelector('+q(panel)+')'),false);d.note('O019-escape',{snap0});
      }
      if(['O018','O020','O023'].includes(id)){
        const current=(await d.state()).slots[0].text;
        const m=await d.type(0,current+'z');
        d.note(id+'-continued',{m});await d.shot(id+'-continued');
        if(id==='O018'){
          const idx=m.nodes.findIndex(n=>n.kind==='mo'&&n.text==='±'),nodes=m.nodes;
          const gaps=[nodes[idx].rect[0]-nodes[idx-1].rect[0]-nodes[idx-1].rect[2],nodes[idx+1].rect[0]-nodes[idx].rect[0]-nodes[idx].rect[2]];
          d.note('gaps',{gaps});assert.ok(gaps.every(g=>g>=-0.05));
          await d.enter(0);await d.begin('运算符结构','O018-structure');await d.keypress('Escape',27);
        }
      }
    }
    await d.cold('all');d.finish(...groups.map(g=>g[0]));
  }finally{await clip.dispose()}
}
export const eqSymbols=c=>symbols(c,'eq-symbols',[
  ['O018','运算符','±'],['O016','基础数学','∂∞'],['O017','字母类符号','ℂℕ'],['O019','箭头','←⇔→']
]);
export const eqGreek=c=>symbols(c,'eq-greek',[
  ['O020','希腊字母','αΓϕ'],['O021','求反运算符','≠'],['O022','手写体','𝒜'],['O023','几何学','∠∥']
]);


export async function eqFormats(context){
  const d=await scene(context,'eq-formats');
  const font='Times New Roman',dlg='dialog.word-settings[open][aria-label="公式设置"]',select=dlg+' select[name=font]';
  const families=()=>d.check((r,p)=>{
    const frame=document.querySelector(r),body=document.querySelector(p);
    const family=n=>getComputedStyle(n).fontFamily;
    return {equation:family(frame.querySelector('math')),surrounding:family(body),
      nodes:[...frame.querySelectorAll('mo,mfrac')].map(n=>[n.localName,n.textContent,family(n)])};
  },d.row,d.p);
  const cancel=async tag=>{
    await d.observe(select);const value=await d.check(s=>document.querySelector(s).value,select);
    await d.shot(tag);await d.click(dlg+' '+button('取消'));
    const focus=await context.until(async()=>{const current=await d.focus();return current.slot&&current},'selected term refocused');
    d.note(tag,{value,focus});return value;
  };
  const slot=(await d.state()).slots[0];
  await d.enter(0);const n=await d.depth();
  await d.click(ribbon+button('公式设置')+'.word-settings-launcher');
  const initial=await cancel('launcher');assert.equal((await d.focus()).slot,slot.path);
  assert.equal(await d.depth(),n);assert.deepEqual(stable(await d.word(),ratio),stable(d.original,ratio));
  await d.enter(0);await d.begin('括号');await d.pick('()');await d.wait(n+1);
  await d.type(0,'u+v');await d.enter(0);
  const prev=await families();
  await d.command('公式格式选项');await d.click(menu('公式字体'));await d.observe(menu(font));await d.shot('choices');
  assert.notEqual(initial,font);
  await d.change('font',()=>d.click(menu(font)),async w=>{
    const styles=await families(),m=await d.state();d.note('font',{m,styles,prev});
    assert.equal(styles.surrounding,prev.surrounding);assert.ok(styles.equation.includes(font));
    assert.ok(m.nodes.some(n=>n.kind==='mo'&&n.text==='+'));assert.ok(m.nodes.filter(n=>n.stretchy==='true').length>=2);
    assert.ok(styles.nodes.every(n=>n[2].includes(font)));assert.ok(has(m,'mfrac'));await d.shot('applied');
    assert.equal(stable(w,ratio).surrounding,stable(d.original,ratio).surrounding);
  });
  const sig=snap(await d.word());
  await d.enter(0);await d.command('公式格式选项');await d.click(menu('更多设置'));
  assert.equal(await cancel('more'),font);assert.equal(snap(await d.word()),sig);
  const {xml}=await d.cold('font');assert.ok(xml.includes(font));d.finish('O010','O013','O015');
}
export async function eqRecipes(context){
  const d=await scene(context,'eq-recipes');
  const group=async name=>{
    await d.enter(0);await d.command('常用公式');await d.observe(menu(name));
    assert.equal(await d.check(s=>document.querySelector(s).getAttribute('aria-haspopup'),menu(name)),'menu');
    await d.click(menu(name));
  };
  const dismiss=async()=>{
    for(let i=0;i<2&&await context.evaluate('!!document.querySelector(".menu[role=menu]")');i++)await d.keypress('Escape',27);
    assert.equal(snap(await d.word()),snap(d.original));
  };
  await group('我的收藏');await d.observe(menu('暂无收藏')+':disabled');await d.shot('empty');await dismiss();
  await group('管理收藏');await d.click(menu('勾股定理')+'[role=menuitemcheckbox]');
  await group('我的收藏');await d.observe(menu('勾股定理'));await d.shot('favorite');await dismiss();
  d.note('favorites',{unchanged:true});
  for(const [name,template,tag,values] of [
    ['数学公式','勾股定理','O005',{0:'m',3:'n',6:'p'}],
    ['物理公式','匀加速度','O006',{1:'u',2:'1',4:'t',5:'−2'}],
    ['化学公式','水的合成','O007',{0:'4',2:'3',5:'6'}],
  ]){
    await group(name);await d.observe(menu(template));await d.shot(tag+'-choose');
    const added=await d.change(tag,()=>d.click(menu(template)),async w=>{
      const before=await d.state();d.note(tag+'-added',{before});return stable(w,ratio);
    });
    for(const [index,text] of Object.entries(values))await d.type(+index,text);
    const m=await d.state();d.note(tag+'-edited',{m});await d.shot(tag+'-edited');
    assert.equal(m.slots.at(-1).text,'2');assert.equal(stable(await d.word(),ratio).surrounding,stable(d.original,ratio).surrounding);
    if(tag==='O005')assert.equal(m.nodes.filter(n=>n.kind==='msup').length,3);
    if(tag==='O006')assert.ok(has(m,'msub')&&has(m,'msup')&&m.text.includes('m·'));
    if(tag==='O007')assert.ok(m.nodes.some(n=>n.text==='→'&&n.kind==='mo')&&m.nodes.filter(n=>n.kind==='msub').length===3);
    if(tag!=='O007'){
      await context.saveDocument();
      for(let cursor=await d.depth();cursor>added.n;cursor--){await d.history('撤销');await d.wait(cursor-1)}
    }
  }
  await d.cold('chemistry');d.finish('O005','O006','O007','O008');
}


export async function eqNumber(context){
  const d=await scene(context,'eq-number'),baseline=stable(d.original,ratio);
  const frame=i=>d.p+' [data-word-equation-ordinal="'+i+'"]';
  const inspect=async(tag,count,total,w)=>{
    const result=stable(w,ratio);
    const fields=w.fields.filter(f=>String(f.instruction).includes('MokrewEquation'));
    const layout=await d.check(p=>{
      const paragraph=document.querySelector(p);
      return [...paragraph.querySelectorAll('[data-word-equation-ordinal]')].map(frame=>{
        const f=frame.getBoundingClientRect(),next=frame.nextElementSibling,b=next?.getBoundingClientRect();
        return {term:frame.querySelector('math').textContent,next:next?.textContent,gap:b?b.left-f.right:null,top:f.top,bottom:f.bottom,mid:b?.top+b?.height/2};
      });
    },d.p);
    d.note(tag,{result,layout,fields});await d.shot(tag);
    assert.equal(result.expressions.length,total);assert.equal(fields.length,count);
    assert.deepEqual(result.surrounding.match(/\(\d+\)/g)??[],Array.from({length:count},(_,i)=>'('+(i+1)+')'));
    assert.equal(result.surrounding.replace(/\u202f?\(\d+\)/g,''),baseline.surrounding);
    assert.equal(layout.length,total);
    const numbers=layout.filter(item=>/\(\d+\)/.test(item.next));
    assert.equal(numbers.length,count);
    for(const item of numbers){
      assert.ok(item.mid>item.top && item.mid<item.bottom);
      assert.ok(Math.abs(item.gap)<1);
    }
    assert.deepEqual(result.expressions.at(-1),baseline.expressions[0]);
    return result;
  };
  const toggle=async(i,count,total,tag)=>{
    await new Promise(ok=>setTimeout(ok,700));
    await d.enter(0,frame(i));await d.command('公式格式选项');await d.observe(menu('公式编号'));if(tag==='first')await d.shot(tag+'-menu');
    await d.change(tag,()=>d.click(menu('公式编号')),w=>inspect(tag,count,total,w));
  };
  const insert=async(at,text)=>{
    await d.clickGlyph(d.p,1);await d.select(d.p,d.p,at,at);
    await d.click(tab('insert'));await d.command('插入公式选项');
    await d.click(menu('线性输入'));const expr='.form-popover input[aria-label="数学表达式"]';
    await d.observe(expr);await d.click(expr);await d.typing(text);
    await d.change('add-'+text,()=>d.click('.form-popover button[type=submit]'));
  };
  await toggle(0,1,1,'first');
  await insert(2,'A');await toggle(0,2,2,'preceding');
  await insert(1,'B');await toggle(0,3,3,'again');
  await toggle(1,2,3,'unassign');await toggle(1,3,3,'restore');
  await d.enter(0,frame(1));await d.click(frame(1)+' '+button('选择整式'));
  await d.change('delete',()=>d.keypress('Delete',46),w=>inspect('deleted',2,2,w));
  const {xml}=await d.cold('number');assert.equal(xml.match(/SEQ MokrewEquation/g)?.length,2);
  d.finish('O014');
}

export async function eqPlacement(c) {
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const repair=key==='eqRepair',id=repair?'33000007':'E0000004';
  const d=await scene(c,key,repair?flow:book,id);
  const original=stable(d.original,id);
  const unchanged=async()=>{
    assert.equal(await d.depth(),0);
    assert.equal(snap(await d.word()),snap(d.original));
  };
  const point=async()=>{
    await d.clickGlyph(d.p,3);
    await d.select(d.p,d.p,3,3);
  };
  const options=async name=>{
    await point();await d.click(tab('insert'));await d.command('插入公式选项');
    await d.click(menu(name));
  };
  const checkOther=async(tag,ids)=>{
    const {word}=await d.cold(tag);
    for(const other of ids)assert.deepEqual(stable(word,other),stable(d.original,other));
    const current=stable(word,id);
    assert.equal(current.surrounding,original.surrounding);
    assert.equal(current.expressions.length,1);
    d.note('preserved',{ids,original:ids.map(i=>stable(word,i))});
  };
  if(repair){
    const input=d.row+' input.word-equation-linear';
    const field=()=>d.check(s=>document.querySelector(s).value,input);
    const open=async()=>{
      await d.enter(0);await d.command('线性输入');await d.observe(input);
      const value=await field();
      assert.equal(value,'(volume)^3" + "(volume)^3');
      return value;
    };
    const source=await open();
    const changed=source.replace('volume','flow'),invalid=changed.replace(')','');
    for(const action of ['cancel','correct']){
      if(action==='correct')assert.equal(await open(),source);
      await d.selectAll(input);await d.typing(invalid);
      await d.keypress('Enter',13);await d.observe(input+'[aria-invalid=true]');
      assert.equal(await field(),invalid);await unchanged();
      await d.shot('invalid-'+action);d.note('invalid-'+action,{source,invalid,depth:await d.depth()});
      if(action==='cancel'){
        await d.click(input);await d.keypress('Escape',27);
        await d.observe(d.row+' msup');await unchanged();await d.shot('original');
      }
    }
    await d.selectAll(input);await d.typing(changed);
    await d.change('correct',()=>d.keypress('Enter',13),async()=>{
      await d.observe(d.row+' msup');const m=await d.state();
      assert.equal(m.nodes.filter(n=>n.kind==='msup').length,2);
      assert.equal(m.slots[0].text,'flow');
      await d.enter(0);
      for(const leaf of m.slots.slice(1)){
        await d.keypress('Tab',9);
        assert.equal((await d.focus()).slot,leaf.path);
      }
      await d.shot('corrected');return m;
    });
    await checkOther('linear',['33000001','33000002','33000003','33000004','33000005','33000006']);
    d.finish('J078');return;
  }
  const tex=async invoke=>{
    const modal='dialog.word-settings[open] ',input=modal+'input[name=tex]',submit=modal+'button[type=submit]';
    const preview=async(tag,value,disabled=false)=>{
      await d.observe(input);await d.selectAll(input);await d.typing(value);
      await d.observe(submit+(disabled?':disabled':':enabled'));
      const text=await d.text(modal+'.word-settings-preview');
      assert.ok(disabled?text.includes('成对花括号'):text.includes('UnicodeMath'));
      d.note(tag,{value,text,disabled});await d.shot(tag);
    };
    const native=!!invoke;
    const open=async()=>native?invoke('插入菜单','LaTeX 公式…'):options('插入LaTeX');
    const value=native?'\\frac{x}{y}': 'x^{2}';
    await point();await open();await preview('cancel',value);
    await d.keypress('Escape',27);await unchanged();await open();
    await preview('invalid',value.slice(0,-1),true);
    await preview('valid',value);
    await d.change('insert',()=>d.click(submit),async w=>{
      await d.observe(d.row+(native?' mfrac':' msup'));
      const m=await d.state();assert.equal(m.slots.map(s=>s.text).join(''),native?'xy':'x2');
      await d.shot('inserted');return {m,original:stable(w,ratio)};
    });
    await d.change('edit-term',()=>d.type(1,native?'den':'3'));
    if(!native){
      await d.enter(0);await d.command('LaTeX 输入');await d.observe(input);
      const edited=await d.check(s=>document.querySelector(s).value,input);
      assert.match(edited,/x\}?\^\{3\}/u);
      await preview('pair','x^{2}+y^{2}');
      await d.change('confirmed',()=>d.click(submit),async()=>{
        const m=await d.state();
        assert.equal(m.nodes.filter(n=>n.kind==='msup').length,2);
        for(const [base,exponent] of [[0,1],[3,4]])assert.ok(m.slots[exponent].rect[1]<m.slots[base].rect[1]);
        return m;
      });
      await d.enter(0);await d.command('LaTeX 输入');await d.observe(input);
      const formula=await d.check(s=>document.querySelector(s).value,input);
      assert.match(formula,/x\}?\^\{2\}\+\{?y\}?\^\{2\}/u);d.note('again',{formula});
      await d.shot('again');await d.keypress('Escape',27);
      const signature=snap(await d.word()),depth=await d.depth();
      await open();await preview('second','x^{2}');await d.keypress('Escape',27);
      assert.equal(await d.depth(),depth);assert.equal(snap(await d.word()),signature);
    }
    await checkOther('latex',[ratio]);
  };
  if(key==='eqTexPair'){
    const input='dialog.word-settings[open] input[name=tex]';
    await options('插入LaTeX');await d.observe(input);
    await d.click(input);await d.typing('x^{2}+y^{2}');await d.shot('input');
    await d.change('new-pair',()=>d.click('dialog.word-settings[open] button[type=submit]'),async()=>{
      await d.observe(d.row+' msup');
      const m=await d.state();assert.equal(m.nodes.filter(n=>n.kind==='msup').length,2);
      assert.equal(m.text,'x2+y2');
      for(const [base,exponent] of [[0,1],[3,4]])assert.ok(m.slots[exponent].rect[1]<m.slots[base].rect[1]);
      return m;
    });
    await d.enter(0);await d.command('LaTeX 输入');await d.observe(input);
    const value=await d.check(s=>document.querySelector(s).value,input);
    assert.equal(value,'{x}^{2}+{y}^{2}');await d.shot('reedit');await d.keypress('Escape',27);
    const revision=await d.depth(),signature=snap(await d.word());
    await options('插入LaTeX');await d.click(input);await d.typing('x^{2}+y^{2}');
    await d.keypress('Escape',27);assert.equal(await d.depth(),revision);
    assert.equal(snap(await d.word()),signature);await checkOther('pair',[ratio]);d.finish('I110');return;
  }
  if(key==='eqTex'){
    await tex();d.finish('I110','I116');return;
  }
  if(key.startsWith('nativeInsert')||key==='eqBlank'){
    const verify=async invoke=>{
      if(key==='nativeInsertTex'){await tex(invoke);return}
      await point();await d.select(d.p,d.p,0,original.text.length,true);
      await d.change('empty',()=>d.keypress('Backspace',8),async w=>assert.equal(stable(w,id).text,''));
      await d.click(d.p);
      await d.change('insert',()=>invoke('插入菜单','公式'),async()=>{
        await d.observe(d.row+' mfrac');
        const {slots}=await d.state();assert.equal(slots.length,2);assert.ok(slots.every(s=>s.blank));
        assert.equal((await d.focus()).slot,slots[0].path);
        await d.keypress('Tab',9);assert.equal((await d.focus()).slot,slots[1].path);
        await d.keypress('Tab',9,8);assert.equal((await d.focus()).slot,slots[0].path);
        await d.shot('empty-fraction');return slots;
      });
      await d.change('num',()=>d.type(0,'A'));
      await d.change('den',()=>d.type(1,'B'));
      await d.enter(1);await d.keypress('Tab',9);
      const cursor=await d.cursor();
      d.note('outside',{cursor,active:await d.focus(),selection:await d.check(()=>{
        const s=getSelection(),f=s.focusNode;
        return {ranges:s.rangeCount,collapsed:s.isCollapsed,focus:f?.nodeName,offset:s.focusOffset,
          node:(f?.outerHTML??f?.parentElement?.outerHTML)?.slice(0,240)};
      })});
      assert.equal(cursor?.id,'word:para:'+id);
      await d.change('body',()=>d.typing('文'),async w=>assert.equal(stable(w,id).text,'AB文'));
      await d.change('reenter',()=>d.type(1,'C'));
      const {word}=await d.cold('fraction');assert.equal(stable(word,id).text,'AC文');
      assert.deepEqual(stable(word,ratio),stable(d.original,ratio));
    };
    if(key==='eqBlank'){
      await verify(async()=>{await d.click(tab('insert'));await d.command('分式')});
      d.finish('I109');return;
    }
    const {runNativeMenu}=await import('./check-docx-menu-pages-desktop.mjs');
    await runNativeMenu(c,key,verify);
    d.finish(key==='nativeInsertTex'?'N081':'N080');return;
  }
  const [group,name,view,replacement,expected,code]={
    eqScience:['数学公式','差的平方','(xᵢ−yᵢ)²','u','(ui−yi)2','I112'],
    eqPhysics:['物理公式','匀加速度','v=v₀+at (m·s⁻¹)','u','v=u0+at (m·s−1)','I113'],
    eqChemistry:['化学公式','水的合成','2H₂+O₂→2H₂O','4','4H2+O2→2H2O','I114'],
  }[key];
  const groupPreview=async(label,tag)=>{
    await options(label);await d.observe(menu(name));
    const text=await d.text(menu(name));
    assert.ok(text.includes(view),text);d.note(tag,{label,text});await d.shot(tag);
  };
  const dismiss=async()=>{
    for(let i=0;i<2&&await c.evaluate('!!document.querySelector(".menu[role=menu]")');i++)await d.keypress('Escape',27);
    await unchanged();
  };
  if(key==='eqScience'){
    await options('我的收藏');await d.observe(menu('暂无收藏')+':disabled');await d.shot('empty');await dismiss();
    await options('管理收藏');await d.click(menu(name)+'[role=menuitemcheckbox]');await unchanged();
    await groupPreview('我的收藏','favorite');await dismiss();
    await groupPreview('我的收藏','retained');await dismiss();
  }
  await groupPreview(group,'choice');
  await d.change('chosen',()=>d.click(menu(name)),async()=>{
    const m=await d.state();d.note('tree',{m});await d.shot('chosen');return m;
  });
  await d.change('modified',()=>d.type(key==='eqPhysics'?1:0,replacement),async()=>{
    const m=await d.state();d.note('revised',{m});
    assert.equal(m.text,expected);
    assert.equal(m.nodes.filter(n=>n.kind==='msub').length,key==='eqChemistry'?3:key==='eqScience'?2:1);
    if(key==='eqChemistry')assert.ok(m.nodes.some(n=>n.kind==='mo'&&n.text==='→'));
    else assert.equal(m.nodes.filter(n=>n.kind==='msup').length,1);
    await d.shot('modified');return m;
  });
  await checkOther('science',[ratio]);d.finish(code,...(key==='eqScience'?['I115']:[]));
}
