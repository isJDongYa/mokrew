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
import {strFromU8} from 'fflate';
import {book,open,ribbon,q,action} from './check-docx-story-paper-desktop.mjs';
import {chooseWorkbenchTheme} from './check-docx-visual-desktop.mjs';
export {book};
const dialog='dialog.word-font-dialog[open]',sample=dialog+' .word-font-sample',defaultDialog=dialog+' .word-font-default[open]';
const popup=dialog+' .word-font-field-popup:popover-open';
const btn=name=>'button[aria-label='+q(name)+']';
const field=k=>dialog+' [name='+q(k)+']';
const tab=label=>dialog+' [role=tab][aria-label='+q(label)+']';
const historyTitle='字体设置';
const replaced='甲中，aBc 123 العربية 乙';
const prepare=xml=>xml.replace(/(<w:t>)这份测试手册[^<]+/u,'$1'+replaced);
const attrs=['text','asciiFont','highAnsiFont','eastAsiaFont','complexScriptFont','fontSize','complexScriptFontSize','bold','italic','complexBold','complexItalic',
  'color','themeColor','themeTint','themeShade','highlightName','highlight','shading','underlineStyle','underlineColor','emphasis','verticalAlign','strike','doubleStrike','capitalization','characterSpacing','scaling','position','hidden','fontReferences'];
const partial=(r,props=attrs)=>Object.fromEntries(props.map(k=>[k,r[k]]).filter(([,v])=>v!==undefined));
const runs=p=>p.runs.map(r=>partial(r));
const chars=p=>p.runs.flatMap(r=>r.text.split('').map(text=>partial({...r,text})));
const pageFmt=key=>ribbon+' input[aria-label='+q(key)+']';
const pick=(key,value)=>popup+' [data-'+key+'='+q(value)+']';
const layout=selector=>{
  const root=document.querySelector(selector);
  if(!root)throw new Error('Missing target '+selector);
  const walker=document.createTreeWalker(root,NodeFilter.SHOW_TEXT),glyphs=[];
  while(walker.nextNode()){
    const n=walker.currentNode,e=n.parentElement;
    if(e.closest('button,[hidden],[aria-hidden=true],rt'))continue;
    const s=getComputedStyle(e),p=e.closest('[data-word-font-role]');
    for(let i=0;i<n.length;i++){
      const r=new Range();r.setStart(n,i);r.setEnd(n,i+1);
      const rect=r.getBoundingClientRect();
      glyphs.push({t:n.data[i],role:p?.dataset.wordFontRole,name:p?.dataset.wordDeclaredFont,
        font:s.fontFamily,weight:s.fontWeight,style:s.fontStyle,size:parseFloat(s.fontSize),color:s.color,
        caps:s.fontVariantCaps,transform:s.textTransform,y:rect.y,h:rect.height});
    }
  }
  return {height:root.getBoundingClientRect().height,glyphs};
};
const query=(s,prop)=>'document.querySelector('+q(s)+')?.'+prop;
async function init(ctx,label,derive=prepare,block=1){
  const t=await open(ctx,book[0],label,derive??undefined);
  const {d,idle,click,word,button,log,save,edit,round}=t,{evaluate,until,shot}=ctx;
  const p=word.blocks[block],paper=d.line(p.id.split(':').at(-1)),initial=await d.status();
  if(derive===prepare)assert.equal(p.text,replaced);
  const prop=(s,k)=>evaluate(query(s,k));
  const value=k=>prop(field(k),'value');
  const look=async(s=paper)=>{await idle();return evaluate('('+layout.toString()+')('+q(s)+')')};
  const press=async(key,code)=>{await d.press(key,key,code);await idle()};
  const select=async(a=1,b=p.text.length-1)=>{
    const chosen=await d.select(paper,paper,a,b,true);
    const original=p.text.slice(a,b);
    const raw=await evaluate('getSelection().getRangeAt(0).toString()');
    assert.equal(raw,original);
    if(chosen!==raw){
      assert.equal(chosen,raw.toUpperCase());
      assert.ok(chars(await current()).slice(a,b).every(r=>r.capitalization==='uppercase'));
    }
    await idle();return raw;
  };
  const enter=async(a=1,b=p.text.length-1)=>{
    const selected=await select(a,b);
    await button(historyTitle);await d.observe(sample);await idle();
    assert.equal(await prop(dialog,'scrollWidth'),await prop(dialog,'clientWidth'));
    assert.equal(await prop(sample,'textContent'),selected.trim());
    return selected;
  };
  const set=async(k,v)=>{await d.fill(k,v);await idle();assert.equal(await value(k),v)};
  const hit=async s=>{
    await d.observe(s);
    await evaluate(query(s,'scrollIntoView({block:"nearest",inline:"nearest"})'));await idle();await click(s);
  };
  const toggle=async (key,on)=>{
    await hit(field(key));
    assert.equal(await prop(field(key),'checked'),on,key);
  };
  const list=async k=>{
    await hit(field(k)+' + button:enabled');await d.observe(popup+' [role=option]');
    assert.equal(await prop(popup,'dataset.fontField'),k);
  };
  async function choose(k,v,attr='value'){
    await list(k);await hit(pick(attr,v));
    await until(()=>evaluate('!document.querySelector('+q(popup)+')'),'picked '+k+': '+v);
  }
  const unchanged=async()=>{
    const now=await d.status();
    assert.equal(now.revision,initial.revision);assert.equal(now.cursor,initial.cursor);
    assert.deepEqual((await d.word()).blocks,word.blocks);assert.deepEqual((await d.word()).styles,word.styles);
  };
  const exit=async(cancel=true)=>{
    if(cancel)await hit(dialog+' .word-settings-footer > '+btn('取消'));
    else await press('Escape',27);
    await until(()=>evaluate('!document.querySelector('+q(dialog)+')'),'leave font dialog');await idle();
  };
  const confirm=async()=>{await edit(()=>hit(dialog+' button[type=submit]'));await idle()};
  const current=async()=>(await d.word()).blocks[block];
  const checkScope=async (stage,first=1,last=p.text.length-1)=>{
    const a=chars(p),b=chars(await current());
    assert.deepEqual(b.map(r=>r.text),a.map(r=>r.text));assert.deepEqual(b.slice(0,first),a.slice(0,first));
    assert.deepEqual(b.slice(last),a.slice(last));log(stage,{runs:runs(await current())});return b.slice(first,last);
  };
  let previous=runs(p);
  const cycle=async (label,test,index=1)=>{
    const after=runs(await current());
    await test(await current());
    const before=previous;
    await round(async(stage,which)=>{
      const actual=await current();
      if(which===index)assert.deepEqual(runs(actual),after);
      else assert.deepEqual(runs(actual),before);
      log(label+' '+stage,{runs:runs(actual)});
    },index);
    previous=after;await test(await current());await shot(label+'-applied');return after;
  };
  const cold=async(label,expected,parts=['word/document.xml'])=>{
    const result=await save();assert.deepEqual(result.changed,parts);
    const actual=await current();assert.deepEqual(runs(actual),expected);
    log(label+' cold',{runs:runs(actual)});await shot(label+'-cold');
    await click('button.document-mode[aria-label="编辑"]');await d.observe(ribbon);await idle();
    return result;
  };
  return {...t,p,paper,prop,value,look,press,select,enter,set,hit,toggle,list,choose,unchanged,exit,confirm,current,checkScope,cycle,cold};
}


export async function checkDraft(ctx){
  const {evaluate,shot,passed}=ctx;
  const {p,enter,exit,set,toggle,hit,prop,value,choose,look,press,log,unchanged,d,idle}=await init(ctx,'font-dialog-draft');
  const start=await enter();
  const font=tab('字体'),spacing=tab('字符间距');
  assert.equal(await prop(font,'ariaSelected'),'true');
  const first=await look(sample);
  await set('fontSize','18');
  const size=await look(sample);assert.ok(size.glyphs[0].size>first.glyphs[0].size);
  await set('face','both');
  const face=await look(sample);assert.ok(face.glyphs[0].weight==='700'&&face.glyphs[0].style==='italic');
  await choose('color','#C00000');const red=await look(sample);
  assert.equal(red.glyphs[0].color,'rgb(192, 0, 0)');
  await shot('font-preview');
  await hit(spacing);assert.equal(await prop(spacing,'ariaSelected'),'true');
  await set('spacingMode','expanded');await set('characterSpacing','1.5');
  await shot('font-spacing-draft');
  await hit(font);assert.ok(await prop(font,'matches(":focus")'));
  assert.equal(await value('fontSize'),'18');assert.equal(await value('face'),'both');
  const result=await look(sample);
  assert.deepEqual(result.glyphs.map(({t,size,color,weight,style})=>[t,size,color,weight,style]),
    red.glyphs.map(({t,size,color,weight,style})=>[t,size,color,weight,style]));
  await hit(dialog+' '+btn('文本效果…'));
  const child='dialog[aria-label="设置文本效果格式"][open]';
  await d.observe(child);
  await hit(child+' [role=tab]:nth-child(2)');
  await hit(child+' [name="glyphShadow"]');await shot('font-child');
  await press('Escape',27);await ctx.until(()=>evaluate('!document.querySelector('+q(child)+')'),'return from effects');
  assert.equal(await value('fontSize'),'18');assert.equal(await value('face'),'both');
  assert.deepEqual((await look(sample)).glyphs.map(g=>g.t),[...start.trim()]);
  await hit(spacing);assert.equal(await value('characterSpacing'),'1.5');
  await unchanged();await exit();await unchanged();
  assert.equal(await evaluate('getSelection().toString()'),start);
  await enter();assert.equal(await value('fontSize'),'11');
  await toggle('allCaps',true);await set('fontSize','34');await exit(false);
  await unchanged();assert.equal(await evaluate('getSelection().toString()'),start);
  log('draft',{start,range:[1,p.text.length-1],values:[first,size,face,red,result].map(x=>x.glyphs[0]),
    returns:['字体','字符间距','字体','文本效果…','字符间距'],history:await d.status().then(x=>x.cursor)});
  await idle();await shot('font-draft-cancelled');passed('UI-H123','UI-H142','UI-H144','UI-H145');
}

export async function checkDefault(ctx){
  const {shot,passed,evaluate}=ctx;
  const {word,enter,set,hit,prop,unchanged,value,exit,log,d,edit,round,save,idle}=await init(ctx,'font-dialog-default',null);
  const reset=dialog+' .word-settings-footer > '+btn('默认…');
  const text=await enter(1,6);
  assert.ok(await prop(reset,'disabled'));await set('fontSize','17');
  await hit(reset+':enabled');await d.observe(defaultDialog);
  const message=await prop(defaultDialog,'textContent');assert.match(message,/默认段落样式/u);assert.match(message,/仅此文档/u);
  await shot('font-default-scope');
  await hit(defaultDialog+' '+btn('取消'));await unchanged();assert.equal(await value('fontSize'),'17');
  await exit();assert.equal(await evaluate('getSelection().toString()'),text);
  await unchanged();await enter(1,6);assert.equal(await value('fontSize'),'11');
  await set('fontSize','17');await hit(reset);await edit(()=>hit(defaultDialog+' '+btn('仅此文档')));
  const summary=w=>w.styles.find(s=>s.default&&s.type==='paragraph');
  const before=summary(word),after=summary(await d.word());
  assert.equal(before.id,after.id);
  const inspect=async(stage,n)=>{
    const w=await d.word();assert.deepEqual(summary(w),n?after:before);
    assert.deepEqual(w.blocks.map(b=>b.text),word.blocks.map(b=>b.text));
    assert.equal(w.blocks[1].runs[0].fontSize,n?17:11);
    log(stage,{name:after.id,n,size:w.blocks[1].runs[0].fontSize,message});
  };
  await inspect('approved',1);await round(inspect);
  const {changed,b}=await save();assert.ok(changed.includes('word/styles.xml'));
  assert.ok(changed.every(k=>['word/styles.xml','word/stylesWithEffects.xml'].includes(k)));
  assert.match(strFromU8(b['word/styles.xml']),/w:sz w:val="34"/u);
  await inspect('cold',1);await idle();await shot('font-default-saved');passed('UI-H143');
}


function glyph(layout,t){
  const g=layout.glyphs.find(g=>g.t===t);
  assert.ok(g,JSON.stringify(layout).slice(0,500));return g;
}
function family(layout,letters,font){
  for(const letter of letters){
    const g=glyph(layout,letter);
    assert.equal(g.name,font,JSON.stringify(g));
  }
}
export async function checkScript(ctx){
  const {enter,choose,look,confirm,checkScope,cycle,log,cold,value,exit}=await init(ctx,'font-dialog-script');
  const familyState=async (latin,s=undefined)=>{
    const layout=await look(s);
    family(layout,'中，','苹方-简');family(layout,'aBc123',latin);family(layout,'العربية','Arial');
    if(!s)family(layout,'甲乙','Arial Unicode MS');
    log('script paint',{latin,s,example:[...'中，a2ع'].map(c=>glyph(layout,c))});
  };
  await enter();
  assert.equal(await value('eastAsiaFont'),'Arial Unicode MS');assert.equal(await value('asciiFont'),'Arial');
  await choose('eastAsiaFont','苹方-简');await familyState('Arial',sample);await ctx.shot('font-han');await confirm();
  const inspect=async latin=>{
    for(const r of await checkScope(latin)){
      assert.equal(r.eastAsiaFont,'苹方-简');assert.equal(r.asciiFont,latin);
      assert.equal(r.highAnsiFont,latin);assert.equal(r.complexScriptFont,'Arial');
    }
    await familyState(latin);
  };
  await cycle('han',()=>inspect('Arial'));
  await enter();await choose('asciiFont','Georgia');await familyState('Georgia',sample);await confirm();
  const expected=await cycle('latin',()=>inspect('Georgia'),2);
  const {b}=await cold('latin',expected);
  assert.match(strFromU8(b['word/document.xml']),/w:eastAsia="苹方-简"/u);
  await inspect('Georgia');await enter();assert.equal(await value('asciiFont'),'Georgia');
  assert.equal(await value('eastAsiaFont'),'苹方-简');await ctx.shot('font-reread');await exit();
  ctx.passed('UI-H124','UI-H125');
}

export async function checkFace(ctx){
  const {enter,set,look,confirm,checkScope,select,prop,cycle,log,cold}=await init(ctx,'font-dialog-face');
  let expected,index=0;
  for(const [face,bold,italic] of [['bold',true,false],['italic',false,true],['both',true,true]]){
    const paint=async s=>{
      const layout=await look(s);
      for(const c of ['中','B','1','ع']){
        const g=glyph(layout,c),regular=c==='ع';
        assert.equal(g.weight,!regular&&bold?'700':'400',JSON.stringify(g));
        assert.equal(g.style,!regular&&italic?'italic':'normal',JSON.stringify(g));
      }
      log('face paint',{face,s,examples:['中','B','ع'].map(t=>glyph(layout,t))});
    };
    await enter();await set('face',face);await paint(sample);await ctx.shot('font-face-'+face);await confirm();
    expected=await cycle(face,async()=>{
      const r=await checkScope(face);
      assert.ok(r.every(x=>!!x.bold===bold&&!!x.italic===italic&&!x.complexBold&&!x.complexItalic));
      await paint();await select();
      for(const [label,state] of [['加粗',bold],['斜体',italic]]){
        assert.equal(await prop(action(label),'ariaPressed'),String(state),label);
      }
    },++index);
  }
  await cold('combined-face',expected);ctx.passed('UI-H126');
}

async function decoration(ctx,root,line,style,color){
  const result=await ctx.evaluate('('+function(root,line){
    return [...document.querySelector(root).querySelectorAll('span')].filter(e=>e.style.textDecorationLine.includes(line)).map(e=>{
      const s=getComputedStyle(e);
      return {style:s.textDecorationStyle,color:s.textDecorationColor,line:s.textDecorationLine,text:e.textContent};
    });
  }.toString()+')('+q(root)+','+q(line)+')');
  if(!style)assert.deepEqual(result,[]);
  else{
    assert.ok(result.length&&result.every(r=>r.style===style&&(!color||r.color===color)),JSON.stringify(result));
    assert.equal(result.map(r=>r.text).join(''),replaced.slice(1,-1).trimEnd()+(root===sample?'':' '));
  }
  return result;
}
export async function checkColor(ctx){
  const {enter,paper,choose,set,prop,value,look,log,confirm,checkScope,cycle,cold}=await init(ctx,'font-dialog-color');
  await enter();assert.ok(await prop(field('underlineColor'),'disabled'));
  await choose('color','accent1','theme');
  assert.equal(await value('color'),'#4f81bd');await set('underlineStyle','double');
  assert.equal(await prop(field('underlineColor'),'disabled'),false);
  await choose('underlineColor','#C00000');
  assert.equal(await value('color'),'#4f81bd');assert.equal(await value('underlineColor'),'#c00000');
  const inspect=async(enabled,root=paper)=>{
    const glyphs=await look(root),g=glyph(glyphs,'B');
    assert.equal(g.color,enabled?'rgb(79, 129, 189)':'rgb(32, 33, 38)');
    const lines=await decoration(ctx,root,'underline',enabled?'double':null,'rgb(192, 0, 0)');
    log(enabled?'theme':'automatic',{root,g,lines});
    if(root!==sample){
      const r=await checkScope(enabled?'accent1':'auto');
      assert.ok(r.every(x=>enabled?x.themeColor==='accent1'&&x.color==='#4F81BD'&&x.underlineStyle==='double'&&x.underlineColor==='#C00000'
        :!x.themeColor&&!x.color&&x.underlineStyle==='none'));
    }
  };
  await inspect(true,sample);await ctx.shot('font-colors');await confirm();
  await cycle('accent',()=>inspect(true));
  await enter();assert.equal(await value('underlineStyle'),'double');assert.equal(await value('underlineColor'),'#c00000');
  await choose('color','auto');await set('underlineStyle','none');assert.ok(await prop(field('underlineColor'),'disabled'));
  await inspect(false,sample);await ctx.shot('font-auto');await confirm();
  const expected=await cycle('auto',()=>inspect(false),2);
  const {b}=await cold('automatic',expected);await inspect(false);
  const xml=strFromU8(b['word/document.xml']);
  assert.match(xml,/<w:color [^>]*w:val="auto"/u);
  ctx.passed('UI-H131','UI-H132','UI-H133','UI-H146');
}
export async function checkEffects(ctx){
  const {enter,paper,toggle,prop,log,confirm,cycle,checkScope,cold}=await init(ctx,'font-dialog-effects');
  let expected,index=0;
  for(const key of ['strike','doubleStrike']){
    const double=key==='doubleStrike';
    await enter();assert.equal(await prop(field('strike'),'checked'),double);
    await toggle(key,true);assert.equal(await prop(field(double?'strike':'doubleStrike'),'checked'),false);
    const paint=async root=>log(key,{root,lines:await decoration(ctx,root,'line-through',double?'double':'solid')});
    await paint(sample);await ctx.shot('font-'+key);await confirm();
    expected=await cycle(key,async()=>{
      const r=await checkScope(key);assert.ok(r.every(x=>!!x.doubleStrike===double&&!!x.strike===!double),JSON.stringify(r[0]));
      await paint(paper);
    },++index);
  }
  const {b}=await cold('double-strike',expected);
  assert.match(strFromU8(b['word/document.xml']),/<w:dstrike\b/u);ctx.passed('UI-H135','UI-H136');
}

export async function checkCase(ctx){
  const {p,enter,confirm,look,toggle,prop,checkScope,log,cycle,cold}=await init(ctx,'font-dialog-case');
  let index=0,expected;
  for(const [key,on] of [['smallCaps',true],['allCaps',true],['allCaps',false]]){
    const small=key==='smallCaps',label=key+(on?'On':'Off');
    const inspect=async s=>{
      const layout=await look(s),g=glyph(layout,'a');
      assert.equal(g.caps,small?'small-caps':'normal');assert.equal(g.transform,!small&&on?'uppercase':'none');
      log(label+' paint',{s,g});
    };
    await enter(3,6);await toggle(key,on);
    assert.equal(await prop(field(small?'allCaps':'smallCaps'),'checked'),false);
    await inspect(sample);await ctx.shot('font-'+label);await confirm();
    expected=await cycle(label,async b=>{
      assert.equal(b.text,p.text);const r=await checkScope(label,3,6);
      assert.ok(r.every(x=>on?x.capitalization===(small?'small-caps':'uppercase'):!['small-caps','uppercase'].includes(x.capitalization)));
      await inspect();
    },++index);
  }
  await cold('case',expected);ctx.passed('UI-H139','UI-H140');
}
export async function checkBaseline(ctx){
  const {d,p,paper,enter,confirm,look,toggle,prop,checkScope,log,cycle,edit,current,cold,idle}=await init(ctx,'font-dialog-baseline');
  let index=0;
  for(const [key,on] of [['superscript',true],['subscript',true],['subscript',false]]){
    const up=key==='superscript',label=key+(on?'On':'Off');
    await enter(4,5);await toggle(key,on);
    assert.equal(await prop(field(up?'subscript':'superscript'),'checked'),false);
    const preview=glyph(await look(sample),'B');await ctx.shot('font-'+label);await confirm();
    await cycle(label,async()=>{
      const r=await checkScope(label,4,5);
      assert.ok(r.every(x=>on?x.verticalAlign===key:!['subscript','superscript'].includes(x.verticalAlign)));
      const layout=await look(),g=glyph(layout,'B'),ref=glyph(layout,'a');
      log(label+' paint',{g,ref,preview});
      assert.ok(Math.abs(g.size/ref.size-(on ? .75 : 1))<.01);
      const middle=g.y+g.h/2-(ref.y+ref.h/2);
      assert.ok(!on?Math.abs(middle)<.6:up ? middle < -.5 : middle > .5,JSON.stringify({g,ref}));
    },++index);
  }
  await d.clickGlyph(paper,5);await idle();await edit(()=>d.typing('X'));
  const expected=await cycle('normal-input',async()=>{
    const b=await current();assert.equal(b.text,p.text.slice(0,5)+'X'+p.text.slice(5));
    const layout=await look(),g=glyph(layout,'X'),ref=glyph(layout,'a');
    assert.equal(g.size,ref.size);assert.equal(g.y,ref.y);
    assert.ok(!['superscript','subscript'].includes(chars(b)[5].verticalAlign));log('typed',{g,ref});
  },++index);
  await cold('normal-input',expected);ctx.passed('UI-H137','UI-H138');
}

const atSize=(g,pt)=>assert.ok(Math.abs(g.size-pt*4/3)<.03,JSON.stringify({g,pt}));
export async function checkSize(ctx){
  const {enter,set,choose,look,confirm,log,checkScope,select,prop,cycle,cold}=await init(ctx,'font-dialog-size');
  const combo=pageFmt('字号');
  let before=await look(),index=0,expected;
  for(const pt of [16.5,24]){
    await enter();if(index)await choose('fontSize',String(pt));else await set('fontSize',String(pt));
    atSize(glyph(await look(sample),'B'),pt);await ctx.shot('font-preview-size-'+pt);await confirm();
    expected=await cycle('size-'+pt,async()=>{
      const r=await checkScope('size');assert.ok(r.every(x=>x.fontSize===pt&&x.complexScriptFontSize===11));
      const layout=await look();assert.ok(layout.height>before.height);
      atSize(glyph(layout,'中'),pt);atSize(glyph(layout,'ع'),11);
      await select();const display=await prop(combo,'value');
      log('size paint',{pt,display,height:layout.height,previous:before.height});
      assert.equal(display,pt===24?'小一':'16.5');
    },++index);
    before=await look();
  }
  const {b}=await cold('size',expected);assert.match(strFromU8(b['word/document.xml']),/w:sz w:val="48"/u);
  ctx.passed('UI-H127');
}

export async function checkSizeMenu(ctx){
  const {d,select,look,paper,click,prop,press,edit,cycle,cold,idle,checkScope,log,current}=await init(ctx,'font-ribbon-size',null);
  const combo=pageFmt('字号'),menu='.word-font-combo-menu',query=menu+' input[aria-label="输入字号"]',opt=menu+' [role=option]';
  const list=async()=>{
    await select(2,15);await click(combo);await d.observe(query);await idle();
  };
  const before=await look(),display=()=>prop(combo,'value');
  const points=async(pt,label)=>{
    const r=await checkScope('size '+pt,2,15);assert.ok(r.every(c=>c.fontSize===pt));
    const height=(await look()).height;
    await d.clickGlyph(paper,6);
    await ctx.until(async()=>await display()===label,'insertion size '+label);
    assert.ok(await ctx.evaluate('getSelection().isCollapsed'));
    await d.clickGlyph(paper,1);await ctx.until(async()=>await display()==='11','unformatted neighbor');
    log('cursor and height',{pt,label,height,original:before.height});
    if(pt>11)assert.ok(height>before.height);
  };
  await list();
  const all=await ctx.evaluate('Array.from(document.querySelectorAll('+q(opt)+'),o=>o.textContent.trim().replace(/\\s+/gu,""))');
  assert.deepEqual(all.slice(9,16),['小四·12磅','五号·10.5磅','小五·9磅','六号·7.5磅','小六·6.5磅','七号·5.5磅','八号·5磅']);
  assert.equal(await prop(opt+'[aria-selected="true"]','textContent'),'11');log('options',{all});
  const down=()=>press('ArrowDown',40);
  await press('Home',36);for(let i=0;i<9;i++)await down();
  const top=await prop(opt,'parentElement.scrollTop');assert.ok(top>0,String(top));
  await ctx.shot('font-menu-xiaosi');await edit(()=>press('Enter',13));
  await cycle('xiaosi',()=>points(12,'小四'));
  await list();const n=all.indexOf('10.5')+1;
  assert.ok(n>16);
  const decimal=opt+':nth-of-type('+n+')';
  assert.equal(await prop(decimal,'textContent'),'10.5');
  await ctx.evaluate(queryScroll(decimal));await idle();await ctx.shot('font-menu-decimal');await edit(()=>click(decimal));
  await cycle('wuhao',()=>points(10.5,'五号'),2);
  const stable=runs(await current()),status=await d.status();
  for(const value of ['21.5','17.3','1639']){
    await list();await d.typing(value);
    if(value==='21.5')await press('Tab',9);
    else{
      await press('Enter',13);
      if(value==='17.3')assert.equal(await prop(query,'ariaInvalid'),'true');
      else await d.observe('dialog.word-size-limit[open]');
      await ctx.shot('font-menu-invalid-'+value);await press('Escape',27);
    }
    assert.deepEqual(runs(await current()),stable);
    assert.equal((await d.status()).cursor,status.cursor);
    log('not submitted',{value,cursor:status.cursor});
  }
  await list();await d.typing('15.5');await edit(()=>press('Enter',13));
  const expected=await cycle('custom',()=>points(15.5,'15.5'),3);
  await cold('decimal',expected);await points(15.5,'15.5');ctx.passed('UI-H121','UI-H122');
}
const queryScroll=s=>query(s,'scrollIntoView({block:"nearest"})');

export async function checkBidi(ctx){
  const {enter,look,choose,set,checkScope,cycle,cold,log,value,confirm,exit}=await init(ctx,'font-dialog-bidi');
  const before=await look();await enter();
  await choose('complexScriptFont','Times New Roman');await set('complexFace','both');await choose('complexScriptFontSize','20');
  const paint=async s=>{
    const layout=await look(s);
    family(layout,'中，','Arial Unicode MS');family(layout,'aBc123','Arial');family(layout,'العربية','Times New Roman');
    const a=glyph(layout,'a'),ar=glyph(layout,'ع');
    assert.equal(a.weight,'400');assert.equal(a.style,'normal');atSize(a,11);
    assert.equal(ar.weight,'700');assert.equal(ar.style,'italic');atSize(ar,20);
    const cluster=layout.glyphs.filter(g=>g.role==='complex');
    assert.equal(cluster.map(g=>g.t).join('').trim(),'العربية');
    assert.equal(new Set(cluster.map(g=>g.y)).size,1);
    if(!s){
      assert.ok(layout.height>before.height);
      assert.ok(ar.y<a.y&&ar.y+ar.h>=a.y+a.h-.5,JSON.stringify({a,ar}));
    }
    log('bidi',{s,a,ar,cluster:cluster.map(g=>g.t),height:layout.height,original:before.height});
  };
  await paint(sample);await ctx.shot('font-arabic');await confirm();
  const expected=await cycle('bidi',async()=>{
    const r=await checkScope('bidi');assert.ok(r.every(g=>g.complexScriptFont==='Times New Roman'&&g.complexBold&&g.complexItalic&&
      g.complexScriptFontSize===20&&g.asciiFont==='Arial'&&g.fontSize===11&&!g.bold&&!g.italic));
    await paint();
  });
  const {b}=await cold('bidi',expected);
  const xml=strFromU8(b['word/document.xml']);
  for(const attr of ['w:cs="Times New Roman"','<w:bCs','<w:iCs','<w:szCs w:val="40"'])assert.ok(xml.includes(attr),attr);
  await paint();await enter();assert.equal(await value('complexFace'),'both');assert.equal(await value('complexScriptFontSize'),'20');
  assert.equal(await value('complexScriptFont'),'Times New Roman');await exit();ctx.passed('UI-H128','UI-H129','UI-H130');
}

export async function checkHidden(ctx){
  const {enter,toggle,confirm,paper,log,checkScope,cycle,prop,cold,button,click,d,edit,round,hit,current}=await init(ctx,'font-dialog-hidden');
  const marks=action('显示格式标记'),run=' [data-word-hidden-run]',preview='.word-print-preview[open]';
  const sheet=preview+' .word-print-sheets .word-print-paper p[data-paragraph="word:para:E0000001"]';
  const inspect=async (root,on,editing=false)=>{
    const measure=()=>ctx.evaluate('('+function(s){
      const n=document.querySelector(s);
      return n&&{width:n.getBoundingClientRect().width,hidden:n.hidden,text:n.textContent,border:getComputedStyle(n).borderBottomStyle};
    }.toString()+')('+q(root+run)+')');
    const state=await ctx.until(async()=>{
      const m=await measure();return m&&m.hidden!==on&&(m.width>0)===on&&m;
    },'visibility '+on+' for '+root);
    assert.equal(state.text,'aBc');assert.equal(state.border,on&&editing?'dotted':'none');
    log('hidden visibility',{root,on,editing,state});
  };
  assert.equal(await prop(marks,'ariaPressed'),'false');
  await enter(3,6);await toggle('hidden',true);await confirm();
  const expected=await cycle('hidden',async()=>{
    const r=await checkScope('hidden',3,6);assert.ok(r.every(x=>x.hidden));await inspect(paper,false,true);
  });
  const history=(await d.status()).cursor;
  const reveal=async on=>{
    if(await prop(marks,'ariaPressed')!==String(on))await button('显示格式标记');
    await inspect(paper,on,true);
  };
  for(const v of [true,false,true])await reveal(v);
  await ctx.shot('hidden-marks');
  await button('打印预览');await d.observe(sheet);
  const include=preview+' input[data-word-print-option="hidden"]';
  for(const [i,on] of [false,true,false].entries()){
    if(i)await hit(include);
    assert.equal(await prop(include,'checked'),on);await inspect(sheet,on);await ctx.shot('hidden-print-'+i);
  }
  await click(preview+' '+btn('关闭'));assert.equal((await d.status()).cursor,history);
  const {b}=await cold('hidden',expected);
  assert.match(strFromU8(b['word/document.xml']),/<w:vanish\b/u);
  await reveal(true);await enter(3,6);await toggle('hidden',false);await confirm();
  const restored=async on=>{
    const r=await checkScope('restore',3,6);assert.ok(r.every(c=>!!c.hidden!==on));
    if(on)assert.equal(await prop(paper+run,'hidden'),undefined);
  };
  await restored(true);await round((_,n)=>restored(!!n));
  await ctx.shot('hidden-removed');ctx.passed('UI-H141');
}

export async function checkMark(ctx){
  const content='甲'+('检验中文，检查标点。'.repeat(8))+'乙';
  const {enter,set,confirm,look,paper,log,cycle,checkScope,cold}=await init(ctx,'font-dialog-emphasis',
    xml=>prepare(xml).replace(replaced,content));
  let expected,index=0;
  for(const mark of ['underDot','none']){
    await enter();await set('emphasis',mark);await ctx.shot('emphasis-'+mark);await confirm();
    expected=await cycle(mark,async()=>{
      const on=mark==='underDot';
      const r=await checkScope(mark);assert.ok(r.every(x=>on?x.emphasis===mark:!x.emphasis||x.emphasis==='none'));
      const css=await ctx.evaluate('('+function(s){
        return Array.from(document.querySelector(s).querySelectorAll('span'),e=>{
          if(e.childElementCount)return;
          const t=getComputedStyle(e);return [e.textContent,t.textEmphasisStyle,t.textEmphasisPosition];
        }).filter(Boolean);
      }.toString()+')('+q(paper)+')');
      const layout=await look(),glyphs=layout.glyphs,ys=[...new Set(glyphs.map(g=>g.y))];
      log('emphasis paint',{mark,css,ys,wrap:ys.map(y=>glyphs.filter(g=>g.y===y).map(g=>g.t).join(''))});
      assert.ok(ys.length>1);
      if(on){
        assert.equal(css.filter(([t,style,pos])=>style.includes('dot')&&pos.includes('under')).map(row=>row[0]).join(''),content.slice(1,-1));
        for(const y of ys)assert.ok(!'，。'.includes(glyphs.find(g=>g.y===y).t));
      }else assert.ok(css.every(row=>row[1]==='none'));
    },++index);
  }
  await cold('emphasis-reset',expected);ctx.passed('UI-H134');
}

export async function checkParagraphMarks(ctx){
  const {word,paper,button,click,log,d,idle,unchanged}=await init(ctx,'font-paragraph-marks',xml=>
    xml.replace(/(<w:t>)这份测试手册[^<]+/u,'$1'));
  assert.equal(word.blocks[1].text,'');
  const sheet='.word-print-preview[open] .word-print-sheets .word-print-paper';
  const mark='.document-body .word-format-marks [data-word-format-mark="paragraph"]';
  const geometry=async root=>ctx.evaluate('('+function(root){
    return [...document.querySelectorAll(root)].map(e=>[e.dataset.documentPage,e.innerText,e.offsetWidth,e.offsetHeight,
      e.querySelectorAll('.word-format-mark').length]);
  }.toString()+')('+q(root)+')');
  const preview=async on=>{
    await button('打印预览');await d.observe(sheet);await idle();
    const print=await geometry(sheet);assert.ok(print.length>0&&print.every(row=>!row[4]));
    await ctx.shot('mark-print-'+on);
    await click('.word-print-preview[open] '+btn('关闭'));await idle();
    return print;
  };
  const base=await geometry('.document-body .office-page'),before=await preview(false);
  const matches=()=>ctx.evaluate('('+function(mark,paper){
    const blank=document.querySelector(paper).getBoundingClientRect();
    const rects=[...document.querySelectorAll(mark)].map(n=>{
      const r=n.getBoundingClientRect();return {x:r.left,y:r.top+r.height/2,label:n.textContent};
    });
    return {blank:blank.toJSON(),rects,inside:rects.some(n=>n.y>=blank.top-2&&n.y<=blank.bottom+2&&
      Math.abs(n.x-blank.left)<16&&n.label==='¶')};
  }.toString()+')('+q(mark)+','+q(paper)+')');
  const toggle=async on=>{
    await button('编辑标记选项');await click('[role=menuitemradio][aria-label="段落标记"]');
    await ctx.until(async()=>((await matches()).rects.length>0)===on,'paragraph marks '+on);
    const result=await matches();log('marks',{on,...result});await ctx.shot('paragraph-marks-'+on);
    if(on)assert.ok(result.inside&&result.rects.length>=2,JSON.stringify(result).slice(0,500));
    assert.deepEqual(await geometry('.document-body .office-page'),base);
    assert.deepEqual((await d.word()).revisions,word.revisions);await unchanged();
  };
  await toggle(true);assert.deepEqual(await preview(true),before);await toggle(false);
  log('unchanged',{pages:base.length,print:before.map(row=>[row[1].length,...row.slice(2)])});
  ctx.passed('UI-H048');
}

export async function checkTheme(ctx){
  const derive=xml=>prepare(xml).replace(replaced,'甲中A文B乙');
  const {d,select,click,button,log,look,edit,cycle,cold,current,checkScope,prop,press}=await init(ctx,'font-ribbon-theme',derive);
  const menu='.word-font-picker',picker=pageFmt('字体'),option=slot=>menu+' [data-word-font-theme='+q(slot)+']';
  const show=async(a,b)=>{
    await select(a,b);await click(picker);await d.observe(menu+' [data-word-font-ready]');
    return ctx.evaluate('Array.from(document.querySelectorAll('+q(menu+' [data-word-font-theme]')+'),e=>[e.dataset.wordFontTheme,e.textContent,e.ariaSelected])');
  };
  const base=[['majorLatin','Calibri'],['minorLatin','Cambria'],['majorEastAsia','宋体'],['minorEastAsia','宋体']];
  const inspect=async(n)=>{
    const b=await current(),flat=chars(b);
    await checkScope('theme step '+n,1,5);
    const after=n===5;
    const a=n>=1?(after?'Georgia':'Calibri'):'Arial',c=n>=2?(after?'微软雅黑':'宋体'):'Arial Unicode MS';
    const d=n>=3?(after?'Arial':'Cambria'):'Arial',e=n>=4?c:'Arial Unicode MS';
    assert.deepEqual(flat.slice(1,5).map(x=>[x.asciiFont,x.highAnsiFont,x.eastAsiaFont,x.complexScriptFont]),
      [[a,a,c,'Arial'],[a,a,c,'Arial'],[d,d,e,'Arial'],[d,d,e,'Arial']]);
    const g=await look();family(g,'中',c);family(g,'文',e);family(g,'A',a);family(g,'B',d);
    log('theme paint',{n,examples:[...'中A文B'].map(t=>glyph(g,t))});
  };
  let i=0;
  for(const slot of ['majorLatin','majorEastAsia','minorLatin','minorEastAsia']){
    const from=slot.startsWith('major')?1:3;
    const options=await show(from,from+2);
    log('choose',{slot,from,options});
    assert.equal(options.length,4);
    base.forEach(([id,name],j)=>{assert.equal(options[j][0],id);assert.ok(options[j][1].startsWith(name))});
    await ctx.shot('theme-menu-'+slot);
    await edit(()=>click(option(slot)));i++;
    await cycle('theme-'+slot,()=>inspect(i),i);
  }
  await click(ribbon+' [data-office-tab="design"]');
  await button('文档主题');await edit(()=>click('.menu button[aria-label="山林"]'));
  const expected=await cycle('theme-forest',()=>inspect(5),5);
  const {b}=await cold('theme-forest',expected,['word/document.xml','word/theme/theme1.xml']);
  const xml=strFromU8(b['word/document.xml']);
  for(const scheme of ['major','minor'])for(const key of ['Ascii','HAnsi','EastAsia']){
    const attr='w:'+key[0].toLowerCase()+key.slice(1)+'Theme="'+scheme+key+'"';
    assert.ok(xml.includes(attr),attr);
  }
  await inspect(5);await click(ribbon+' [data-office-tab="home"]');
  for(const [from,scheme] of [[1,'major'],[3,'minor']]){
    const options=await show(from,from+2);
    assert.ok(options.find(([id])=>id===scheme+'Latin')[2]==='true');
    await press('Escape',27);
  }
  ctx.passed('UI-H115');
}

const menuItem=name=>'[role^=menuitem][aria-label='+q(name)+']';
const palette='.word-font-palette[aria-label="字体颜色"]';
const underPalette='.word-font-palette[aria-label="下划线颜色"]';
const inkAction='字体颜色选项';
const modifier=process.platform==='darwin'?4:2;
const menuLine='下划线样式';
export async function checkUnderline(ctx){
  const {button,select,click,edit,cycle,checkScope,cold,log,paper}=await init(ctx,'font-ribbon-underline',null);
  const styles=['single','double','thick','dotted','dash','dotDash','dotDotDash','wave','none','wave'];
  const labels=['单线','双线','粗线','点线','虚线','点划线','双点划线','波浪线'];
  let expected;
  for(const [i,style] of styles.entries()){
    await select(2,8);
    if(i<8){
      await button(menuLine);
      assert.equal(await ctx.evaluate('document.querySelectorAll(".word-underline-sample").length'),8);
      if(!i)await ctx.shot('underline-selection');
      await edit(()=>click(menuItem(labels[i])));
    }else await edit(()=>button('下划线'));
    expected=await cycle('underline-'+i,async()=>{
      const r=await checkScope(style,2,8);
      assert.ok(r.every(x=>x.underlineStyle===style||style==='none'&&!x.underlineStyle));
      const spans=await ctx.evaluate('Array.from(document.querySelectorAll('+q(paper+' span')+'),e=>[e.textContent,e.style.textDecorationLine,e.style.textDecorationStyle,e.style.backgroundImage]).filter(n=>n[1]||n[3])');
      log('paint',{style,spans});
      if(style==='none')assert.deepEqual(spans,[]);
      else assert.ok(spans.some(([t,line,,bg])=>t===r.map(x=>x.text).join('')&&(style.includes('Dot')||style==='dotDash'?bg.includes('gradient'):line==='underline')));
    },i+1);
  }
  await cold('underline',expected);ctx.passed('UI-H010');
}

export async function checkLineColor(ctx){
  const {button,click,edit,look,paper,select,cycle,cold,checkScope,prop,value,exit,set,log,current}=await init(ctx,'font-ribbon-line-color');
  const target=()=>select(1,6);
  const choose=async label=>{await target();await button(menuLine);await click(menuItem(label))};
  await edit(()=>choose('双线'));
  await cycle('double',async()=>assert.ok((await checkScope('double',1,6)).every(x=>x.underlineStyle==='double')));
  const stable=runs(await current());
  await choose('其他下划线…');
  assert.equal(await value('underlineStyle'),'double');assert.ok(await prop(field('underlineStyle'),'matches(":focus")'));
  assert.equal(await prop(sample+' > span','style.textDecorationStyle'),'double');
  await set('underlineStyle','wave');await ctx.shot('more-line-preview');await exit();
  assert.deepEqual(runs(await current()),stable);
  await choose('其他下划线…');assert.equal(await value('underlineStyle'),'double');await exit(false);
  await choose('下划线颜色');await ctx.shot('line-colors');
  await edit(()=>click(underPalette+' [aria-label="#FF0000"]'));
  const inspect=async color=>{
    const r=await checkScope('line color',1,6);
    assert.ok(r.every(x=>x.underlineColor==='#FF0000'&&x.underlineStyle==='double'&&x.color===color));
    const g=glyph(await look(),'B');
    const line=await prop(paper+' span[style*="text-decoration-color"]','style.textDecorationColor');
    assert.equal(line,'rgb(255, 0, 0)');log('line and font',{g,line});
  };
  await cycle('redline',()=>inspect('#263843'),2);
  await target();await button(inkAction);
  await edit(()=>click(palette+' [aria-label="#0070C0"]'));
  const expected=await cycle('bluetext',()=>inspect('#0070C0'),3);
  await cold('colored-line',expected);await inspect('#0070C0');ctx.passed('UI-H011','UI-H012');
}

export async function checkStrike(ctx){
  const derived=xml=>prepare(xml).replace('<w:t>'+replaced+'</w:t>','<w:t>甲</w:t></w:r><w:r><w:rPr><w:strike/></w:rPr><w:t>中文</w:t></w:r><w:r><w:t>，Aa乙</w:t>');
  const {d,p,button,click,select,edit,cycle,checkScope,prop,cold,paper,log}=await init(ctx,'font-ribbon-strike',derived);
  assert.equal(p.text,'甲中文，Aa乙');assert.ok(chars(p)[1].strike&&!chars(p)[3].strike);
  await select(1,6);assert.equal(await prop(action('删除线'),'ariaPressed'),'mixed');
  await button('删除线选项');await ctx.shot('strike-mixed');await edit(()=>click(menuItem('单删除线')));
  await cycle('strike-on',async()=>assert.ok((await checkScope('single',1,6)).every(r=>r.strike&&!r.doubleStrike)));
  await select(1,6);await edit(()=>d.press('X','KeyX',88,modifier+8));
  await cycle('strike-off',async()=>assert.ok((await checkScope('off',1,6)).every(r=>!r.strike&&!r.doubleStrike)),2);
  let expected;
  for(const [index,on] of [[3,true],[4,false]]){
    await select(1,3);await button('删除线选项');await edit(()=>click(menuItem('着重号')));
    expected=await cycle('mark-'+index,async b=>{
      const r=chars(b);
      assert.ok(r.every((x,j)=>!x.strike&&!x.doubleStrike&&(x.emphasis==='underDot')===(on&&j>=1&&j<3)));
      const ink=await ctx.evaluate('Array.from(document.querySelectorAll('+q(paper+' span')+'),e=>[e.textContent,e.style.textEmphasisStyle,e.style.textEmphasisPosition]).filter(a=>a[1].includes("dot"))');
      if(on)assert.ok(ink.length===1&&ink[0][0]==='中文'&&ink[0][2].includes('under'));
      else assert.equal(ink.length,0);log('ink',{ink});
    },index);
  }
  await cold('emphasis',expected);ctx.passed('UI-H013','UI-H014');
}

export async function checkPosition(ctx){
  const {d,select,button,paper,click,log,edit,cycle,cold,look,prop,checkScope,p,idle}=await init(ctx,'font-ribbon-script');
  const inspect=async position=>{
    const r=await checkScope(position,4,5);
    const layout=await look(),g=glyph(layout,'B'),ref=glyph(layout,'a');
    const delta=g.y+g.h/2-(ref.y+ref.h/2);log('baseline',{position,g,ref,delta});
    assert.ok(r.every(x=>x.verticalAlign===position));
    if(position==='baseline')assert.equal(delta,0);
    else{
      assert.ok(position==='superscript'?delta<0:delta>0);assert.ok(g.size<ref.size);
      await select(4,5);const label=position==='superscript'?'上标':'下标';
      assert.equal(await prop(action(label),'ariaPressed'),'true');
    }
  };
  let i=0;
  for(const [key,name] of [['superscript','上标'],['subscript','下标'],['baseline','下标']]){
    await select(4,5);
    if(i<2){
      await button('上下标选项');await ctx.shot('ribbon-script-'+i);await edit(()=>click(menuItem(name)));
    }else await edit(()=>button(name));
    await cycle('ribbon-'+key,()=>inspect(key),++i);
  }
  for(const [key,shift] of [['superscript',8],['subscript',0],['baseline',0]]){
    await select(4,5);await edit(()=>d.press(shift?'+':'=','Equal',187,modifier+shift));
    await cycle('keyboard-'+key,()=>inspect(key),++i);
  }
  await d.clickGlyph(paper,6);await idle();await edit(()=>d.typing('Y'));
  const expected=await cycle('ribbon-plain',async b=>{
    assert.equal(b.text,p.text.slice(0,6)+'Y'+p.text.slice(6));
    const l=await look();assert.equal(glyph(l,'Y').y,glyph(l,'a').y);atSize(glyph(l,'Y'),11);
  },++i);
  await cold('ribbon-plain',expected);ctx.passed('UI-H015','UI-H016');
}

export async function checkMarker(ctx){
  const derive=xml=>xml.replace('<w:pStyle w:val="Title"/></w:pPr><w:r><w:t>',
    '<w:pStyle w:val="Title"/><w:shd w:val="clear" w:fill="E5F0F1"/></w:pPr><w:r>'+
    '<w:rPr><w:color w:val="0070C0"/><w:shd w:val="clear" w:fill="F2E6D2"/></w:rPr><w:t>');
  const {p,select,button,click,edit,cycle,cold,checkScope,log,prop}=await init(ctx,'font-ribbon-marker',derive,0);
  assert.equal(p.runs[0].shading.fill?.toUpperCase().replace('#',''),'F2E6D2');
  assert.ok(p.paragraphFormat.shading);
  let index=0,expected;
  for(const [name,key,rgb] of [['深蓝','darkBlue','#000080'],['黄色','yellow','#FFFF00'],['无高亮','none','transparent'],['黄色','yellow','#FFFF00'],[null,'yellow','#FFFF00'],['无高亮','none','transparent']]){
    const end=index>=4?8:5;
    await select(1,end);
    if(name){
      await button('文字高亮选项');
      const chips=await ctx.evaluate('Array.from(document.querySelectorAll(".word-highlight-chip"),e=>e.dataset.wordHighlight)');
      assert.equal(chips.filter(x=>!['none','white'].includes(x)).length,15);
      if(!index)await ctx.shot('marker-options');
      await edit(()=>click(menuItem(name)));
    }else await edit(()=>button('文字高亮'));
    expected=await cycle('marker-'+index,async b=>{
      assert.deepEqual(b.paragraphFormat.shading,p.paragraphFormat.shading);
      const r=await checkScope('marker',1,end);
      for(const x of r){
        assert.deepEqual(x.shading,p.runs[0].shading);assert.equal(x.color,'#0070C0');
        if(key==='none')assert.ok(!x.highlight);
        else{assert.equal(x.highlightName,key);assert.equal(x.highlight?.toUpperCase(),rgb)}
      }
      const strip=await prop(action('文字高亮'),'style.getPropertyValue("--word-marker-color")');
      log('color bar',{strip,key});assert.equal(strip.toUpperCase(),rgb.toUpperCase());
    },++index);
  }
  await cold('marker-reset',expected);ctx.passed('UI-H024','UI-H025');
}

export async function checkInk(ctx){
  const {p,d,select,button,look,click,edit,cycle,cold,log,prop,current,idle,hit}=await init(ctx,'font-ribbon-ink');
  const standard=palette+' .word-palette-swatches:nth-of-type(2) ';
  const theme=palette+' .word-palette-swatches:first-of-type ';
  const changes=[
    [1,standard+btn('#FF0000'),'#FF0000'],
    [2,standard+btn('#0070C0'),'#0070C0'],
    [3,standard+btn('#FF0000'),'#FF0000'],
    [3,palette+' '+btn('自动'),undefined],
    [4,theme+'[data-word-theme-color=accent1]:not([data-word-shade],[data-word-tint])','#4F81BD','accent1'],
    [5,theme+'[data-word-theme-color=accent1][data-word-tint="99"]','#95B3D7','accent1','99'],
    [7,'custom','#A3366C'],
  ];
  const expect=new Map();
  const text=b=>chars(b).map(x=>x.text).join('');
  let index=0;
  const paint=async(stage,switched=false)=>{
    const b=await current();assert.equal(text(b),p.text);
    const vals=chars(b);
    for(const [i,r] of vals.entries()){
      const [color,token,tint]=expect.get(i)??['#263843'];
      assert.equal(r.themeColor,token);assert.equal(r.themeTint,tint);
      if(switched&&token){
        if(tint)assert.notEqual(r.color,color);else assert.equal(r.color,'#266847');
      }else assert.equal(r.color?.toUpperCase(),color,JSON.stringify({stage,i,r}));
    }
    const layout=await look();
    const selected=layout.glyphs.slice(1,8);
    for(const [i,g] of selected.entries()){
      const rgb=vals[i+1].color??'#202126';
      assert.equal(g.color,'rgb('+[1,3,5].map(k=>parseInt(rgb.slice(k,k+2),16)).join(', ')+')');
    }
    log(stage,{switched,colors:selected.map(g=>g.color)});
  };
  const custom='.word-more-colors',field=custom+' input[aria-label="十六进制颜色"]';
  for(const [at,s,color,token,tint] of changes){
    await select(at,at+1);await button(inkAction);
    if(!index){
      const count=await ctx.evaluate('document.querySelectorAll('+q(theme+'[data-word-theme-color]')+').length');
      assert.equal(count,62);
      await ctx.evaluate('Promise.all(document.getAnimations().filter(a=>a.animationName==="popup-in").map(a=>a.finished)).then(()=>true)');
      await idle();await ctx.shot('ink-palette');
    }
    if(s==='custom'){
      await hit(palette+' '+btn('更多颜色'));await d.typing('#A3366C');await idle();
      await ctx.shot('ink-custom');await edit(()=>hit(custom+' '+btn('确定')));
    }else await edit(()=>hit(s));
    expect.set(at,[color,token,tint]);
    await cycle('ink-'+index,async()=>{
      await paint('ink '+index);
      if(color){
        const strip=await prop(action('字体颜色'),'style.getPropertyValue("--office-swatch")');
        assert.equal(strip.toUpperCase(),color);
      }
    },++index);
  }
  await select(7,8);await button(inkAction);await hit(palette+' '+btn('更多颜色'));
  assert.equal((await prop(field,'value')).toUpperCase(),'#A3366C');
  const before=await d.status();await d.typing('#DEADBE');await hit(custom+' '+btn('取消'));
  assert.equal((await d.status()).cursor,before.cursor);await paint('custom cancelled');
  for(const ui of ['light','dark']){
    await chooseWorkbenchTheme(ctx,ui);await idle();await paint(ui);
    assert.equal((await d.status()).revision,before.revision);await ctx.shot('automatic-'+ui);
  }
  await click(ribbon+' [data-office-tab=design]');await button('文档主题');
  await edit(()=>click('.menu button[aria-label="山林"]'));
  const expected=await cycle('ink-forest',()=>paint('forest',true),++index);
  const {b}=await cold('ink',expected,['word/document.xml','word/theme/theme1.xml']);await paint('cold',true);
  const xml=strFromU8(b['word/document.xml']);
  assert.match(xml,/<w:color\b[^>]*w:val="auto"/u);assert.match(xml,/<w:color\b[^>]*w:themeTint="99"/u);
  ctx.passed('UI-H026','UI-H027','UI-H028','UI-H031');
}
