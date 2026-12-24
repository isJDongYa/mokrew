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
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { setup, transferFixtures } from './check-docx-paper-boundaries-desktop.mjs';
import { assertTestCopy, paragraphView, styleByChar } from './check-docx-t021-desktop.mjs';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const cutFixtures=transferFixtures;
export const styleFixtures=[...cutFixtures,'docx-46-cedar-well-clipboard-source.docx'];
const ribbon='.document-ribbon:not([hidden])';
const action=name=>ribbon+' button[aria-label="'+name+'"]:enabled';
const target=p=>'.document-body[data-word-paper-editor] p[data-paragraph="'+p.id+'"]';
const text=w=>w.blocks.map(p=>p.text);
const styleXml=zip=>strFromU8(zip['word/styles.xml']);
const xml=zip=>strFromU8(zip['word/document.xml']);
const named='Cross-document label';
async function paste(context,d,label) {
  const cursor=(await d.status()).cursor;
  if(label) {
    await context.mouseClick(ribbon+' .word-paste-split button[aria-label="粘贴选项"]');
    const item='.overlay-layer [role=menuitem][aria-label="'+label+'"]:enabled';
    await d.observe(item);
    await context.mouseClick(item);
  } else await context.mouseClick(action('粘贴'));
  await context.until(async()=> (await d.status()).cursor===cursor+1,'paste as one step');
  await d.idle();
}
async function isolate(context,test) {
  const {project}=context;
  const dst=assertTestCopy(project,cutFixtures[0]);
  const clip=await installMemoryClipboard(context);
  try { await test(clip); }
  finally { await clip.dispose(); }
  dst.check();
}

export async function checkCutRange(context) {
  const { mouseClick,shot,passed,until,evaluate }=context;
  await isolate(context,async clip=>{
    const d=await setup(context,cutFixtures,'cut-range');
    const {original,baseline,select,capture,clickGlyph,replay,reopen}=d;
    const a=original.blocks.findIndex(p=>p.text==='Upper transfer');
    const [left,right]=original.blocks.slice(a,a+2);
    const i=6,j=5;
    assert.equal(right.text,'Lower transfer');
    const first=left.text.slice(i),second=right.text.slice(0,j);
    const combined=left.text.slice(0,i)+right.text.slice(j);
    await clickGlyph(target(left),i);
    await select(target(left),target(right),i,j);
    await mouseClick(action('剪切'));
    await until(async()=> (await d.status()).cursor===baseline+1,'two paragraphs cut once');
    const data=await clip.read();
    assert.equal(data['text/plain'].replaceAll('\r\n','\n'),first+'\n'+second);
    const pieces=await evaluate('('+function(html) {
      const doc=new DOMParser().parseFromString(html,'text/html');
      return [...doc.querySelector('[data-echo-word-selection]').children].map(p=>p.textContent);
    }+')('+JSON.stringify(data['text/html'])+')');
    assert.deepEqual(pieces,[first,second]);
    const cut=await capture('cut',{plain:data['text/plain'],pieces});
    const wanted=text(original);
    wanted.splice(a,2,combined);
    assert.deepEqual(text(cut),wanted);
    assert.deepEqual(styleByChar(cut.blocks[a]),styleByChar(left).slice(0,i).concat(styleByChar(right).slice(j)));
    await shot('cut-range-joined');
    const at=wanted.indexOf('Alpha bravo charlie delta');
    const dest=cut.blocks[at],offset=6;
    await clickGlyph(target(dest),offset);
    await paste(context,d,'保留源格式');
    const pasted=await capture('paste');
    const check=doc=>{
      const expected=wanted.slice();
      expected.splice(at,1,dest.text.slice(0,offset)+first,second+dest.text.slice(offset));
      assert.deepEqual(text(doc),expected);
      assert.deepEqual(styleByChar(doc.blocks[at]),styleByChar(dest).slice(0,offset).concat(styleByChar(left).slice(i)));
      assert.deepEqual(styleByChar(doc.blocks[at+1]),styleByChar(right).slice(0,j).concat(styleByChar(dest).slice(offset)));
      assert.deepEqual(styleByChar(doc.blocks[a+1]),styleByChar(cut.blocks[a]));
    };
    check(pasted);
    await capture('check',{runs:[at,at+1,a+1].map(n=>paragraphView(pasted.blocks[n]))});
    await shot('cut-range-pasted');
    await replay('撤销',cut);
    await replay('撤销',original);
    await replay('重做',cut);
    await replay('重做',pasted);
    await reopen(pasted,target(dest));
    check(await d.word());
    assert.deepEqual(await clip.read(),data);
  });
  passed('UI-E045');
}

async function fromDocument(context,clip,label) {
  const {mouseClick,project,resize,shot,toggleMax,until}=context;
  const src=styleFixtures[1],source=assertTestCopy(project,src);
  const driver=localDocxDriver(context);
  await resize(1530,965);
  await driver.scenario(src);
  const first=(await driver.word()).blocks[1];
  assert.equal(first.text,named);
  const cursor=(await driver.status()).cursor;
  await driver.clickGlyph(target(first),2);
  await driver.select(target(first),target(first),0,named.length,true);
  await mouseClick(action('复制'));
  const data=await until(async()=>{const data=await clip.read();return data['text/html'] && data},'named character style');
  assert.equal(data['text/plain'],named);
  assert.match(data['text/html'],/data-echo-word-style/u);
  assert.equal((await driver.status()).cursor,cursor);
  await shot(label+'-source');
  await toggleMax(false);
  const d=await setup(context,cutFixtures,label);
  await d.capture('copy',{source:paragraphView(first)});
  assert.equal(source.check(),source.hash);
  return {d,first};
}

async function visual(context,p) {
  return context.evaluate('('+function(selector) {
    const node=document.querySelector(selector).querySelector('span');
    const style=getComputedStyle(node);
    return {text:node.textContent,ink:style.color,bold:Number(style.fontWeight)>=600,family:style.fontFamily,
      size:node.style.getPropertyValue('--run-size'),style:node.dataset.echoWordStyle&&JSON.parse(node.dataset.echoWordStyle).name};
  }+')('+JSON.stringify(target(p))+')');
}

export async function checkStyleTransfer(context) {
  const {mouseClick,shot,passed,evaluate}=context;
  await isolate(context,async clip=>{
    const {d,first}=await fromDocument(context,clip,'style-transfer');
    const {original,clickGlyph,select,replay,reopen,capture}=d;
    const i=original.blocks.findIndex(p=>p.text.startsWith('Source style insertion'));
    const dst=original.blocks[i];
    const originalLocal=original.blocks.at(-1);
    assert.match(originalLocal.text,/retain destination definition/u);
    const runStyles=w=>w.styleSheet.styles.filter(s=>s.type==='character' && s.name.startsWith('Intake Label'));
    const check=async w=>{
      const [p,local]=[w.blocks[i],w.blocks.at(-1)];
      const expected=text(original);
      expected[i]=named+dst.text;
      assert.deepEqual(text(w),expected);
      assert.deepEqual(styleByChar(p).slice(0,named.length),styleByChar(first));
      assert.deepEqual(styleByChar(p).slice(named.length),styleByChar(dst));
      assert.deepEqual(paragraphView(local),paragraphView(originalLocal));
      assert.equal(local.runs.at(-1).styleId,'IntakeLabel');
      assert.equal(p.runs[0].styleId,'IntakeLabel2');
      const style=await visual(context,p);
      assert.equal(style.style,'Intake Label (2)');
      assert.equal(style.ink,'rgb(135, 61, 116)');
      assert.equal(style.bold,true);
      assert.deepEqual(runStyles(w).map(s=>s.id).sort(),['IntakeLabel','IntakeLabel2']);
      return style;
    };
    await clickGlyph(target(dst),0);
    await paste(context,d,'保留源格式');
    const result=await capture('retained');
    await capture('verified',{style:await check(result),local:paragraphView(result.blocks.at(-1)),definitions:runStyles(result)});
    await shot('style-transfer-new');
    await replay('撤销',original);
    assert.equal(runStyles(await d.word()).length,1);
    await replay('重做',result);
    const saved=await reopen(result,target(dst),['word/numbering.xml']);
    assert.match(styleXml(saved),/<w:style\b[^>]*w:styleId="IntakeLabel2"[^>]*>[\s\S]*?w:val="Intake Label \(2\)"[\s\S]*?w:val="873D74"/u);
    assert.match(xml(saved),/w:rStyle w:val="IntakeLabel2"[\s\S]*?Cross-document label/u);
    await mouseClick('button.document-mode[aria-label="编辑"]');
    await d.observe(target(dst));
    await check(await d.word());
    const p=original.blocks[1];
    await clickGlyph(target(p),3);
    await select(target(p),target(p),0,5);
    const styleButton=ribbon+' [data-word-style-tile="IntakeLabel2"]:enabled';
    const available=()=>evaluate('!!document.querySelector('+JSON.stringify(styleButton)+')');
    const next=action('下一组样式');
    for(let n=0;n<40 && !await available();n++) {
      if(!await evaluate('!!document.querySelector('+JSON.stringify(next)+')')) break;
      await mouseClick(next);
    }
    assert.ok(await available(),'pasted character style appears in quick styles for reuse');
    await shot('style-transfer-available');
    await mouseClick(styleButton);
    await context.until(async()=> (await d.word()).blocks[1].runs[0].styleId==='IntakeLabel2','reuse named style');
    const applied=await capture('reuse');
    assert.equal(applied.blocks[1].runs[0].text,'Alpha');
    assert.deepEqual(styleByChar(applied.blocks[1]).slice(0,5),styleByChar(first).slice(0,5));
    await replay('撤销',result);
    await replay('重做',applied);
    await reopen(applied,target(p),['word/numbering.xml'],'reused');
    assert.equal((await d.word()).blocks[1].runs[0].styleId,'IntakeLabel2');
  });
  passed('UI-E046');
}

export async function checkStyleDestinations(context) {
  await isolate(context,async clip=>{
    const {d}=await fromDocument(context,clip,'style-destinations');
    const {original,clickGlyph,replay,reopen,capture}=d;
    const i=original.blocks.findIndex(p=>p.text.startsWith('Destination style insertion'));
    const expected=text(original);
    const defs=w=>w.styleSheet.styles.map(s=>s.id);
    const check=(w,index,bold)=>{
      const dst=original.blocks[index],p=w.blocks[index];
      assert.equal(p.text,named+dst.text);
      assert.deepEqual(defs(w),defs(original));
      assert.equal(p.styleId,dst.styleId);
      assert.deepEqual(p.directParagraphFormat,dst.directParagraphFormat);
      const format=styleByChar(dst)[0].slice();
      format[7]=bold;
      assert.deepEqual(styleByChar(p).slice(0,named.length),Array(named.length).fill(format));
      assert.deepEqual(styleByChar(p).slice(named.length),styleByChar(dst));
      assert.ok(p.runs.every(r=>!r.styleId&&!r.image));
    };
    const steps=[original];
    for(const [step,index] of [['匹配目标格式',i],['仅保留文本',i+1]]) {
      const dst=original.blocks[index];
      await clickGlyph(target(dst),0);
      await paste(context,d,step);
      expected[index]=named+dst.text;
      const w=await d.word();
      const p=w.blocks[index];
      const appearance=await visual(context,p);
      await capture(step,{appearance,before:paragraphView(dst),after:paragraphView(p)});
      assert.deepEqual(text(w),expected);
      check(w,index,index===i);
      if(index===i) {
        assert.equal(appearance.ink,'rgb(35, 68, 31)');
        assert.equal(appearance.size,'15pt');
      } else assert.notEqual(appearance.ink,'rgb(135, 61, 116)');
      await context.shot('style-destinations-'+index);
      steps.push(w);
    }
    await replay('撤销',steps[1]);
    await replay('撤销',original);
    await replay('重做',steps[1]);
    await replay('重做',steps[2]);
    const saved=await reopen(steps[2],target(original.blocks[i]));
    assert.doesNotMatch(xml(saved),/IntakeLabel2/u);
    const restored=await d.word();
    check(restored,i,true);
    check(restored,i+1,false);
  });
  context.passed('UI-E047');
}

export async function checkPasteSwitch(context) {
  const {mouseClick,until,shot}=context;
  await isolate(context,async clip=>{
    const d=await setup(context,cutFixtures,'paste-switch');
    const {original,baseline,status,clickGlyph,capture,replay,reopen,observe}=d;
    const i=original.blocks.findIndex(p=>p.text.startsWith('Destination style insertion'));
    const dest=original.blocks[i];
    const added='Format test ';
    await clip.write({'text/plain':added,'text/html':'<b style="font-family:Georgia;color:#8B1266;font-size:18pt">'+added+'</b>'});
    await clickGlyph(target(dest),0);
    await paste(context,d);
    const expected=text(original);
    expected[i]=added+dest.text;
    const modes=['保留源格式','匹配目标格式','仅保留文本'];
    let last;
    for(const [n,label] of modes.entries()) {
      if(n) {
        const result='.word-paste-result button[aria-label="粘贴选项"]';
        await observe(result);
        await mouseClick(result);
        const item='[role=menuitemradio][aria-label="'+label+'"]';
        await observe(item);
        const previous=await status();
        await mouseClick(item);
        await until(async()=> (await status()).revision>previous.revision,'change paste format');
      }
      await d.idle();
      const appearance=await until(async()=>{
        const current=await visual(context,dest);
        return current.bold===(n!==2) && current.size===(n?'15pt':'18pt') && current;
      },'paper repainted for '+label);
      last=await capture(label,{appearance,run:paragraphView((await d.word()).blocks[i])});
      assert.equal((await status()).cursor,baseline+1);
      assert.deepEqual(text(last),expected);
      assert.equal(appearance.bold,n!==2);
      assert.equal(appearance.size,n?'15pt':'18pt');
      assert.equal(appearance.ink,n?'rgb(35, 68, 31)':'rgb(139, 18, 102)');
      assert.deepEqual(styleByChar(last.blocks[i]).slice(added.length),styleByChar(dest));
      await shot('paste-switch-'+n);
    }
    await replay('撤销',original);
    await replay('重做',last);
    await reopen(last,target(dest));
    assert.deepEqual(styleByChar((await d.word()).blocks[i]),styleByChar(last.blocks[i]));
  });
  context.passed('UI-E048');
}

export const localStyleFixtures=[styleFixtures[1]];
export async function checkLocalStyleReuse(context) {
  const {project,mouseClick,shot,until,passed}=context;
  const src=assertTestCopy(project,localStyleFixtures[0]);
  const clip=await installMemoryClipboard(context);
  try {
    const d=await setup(context,localStyleFixtures,'local-style-reuse');
    const {original,clickGlyph,select,capture,replay,reopen}=d;
    const first=original.blocks[1],next=original.blocks[2];
    assert.equal(first.text,named);
    await clickGlyph(target(first),1);
    await select(target(first),target(first),0,named.length);
    await mouseClick(action('复制'));
    await until(async()=> (await clip.read())['text/plain']===named,'copy within document');
    await clickGlyph(target(next),0);
    await paste(context,d,'保留源格式');
    const result=await capture('pasted');
    const check=w=>{
      const p=w.blocks[2];
      assert.equal(p.text,named+next.text);
      assert.equal(p.runs[0].styleId,'IntakeLabel');
      assert.deepEqual(styleByChar(p).slice(0,named.length),styleByChar(first));
      assert.deepEqual(styleByChar(p).slice(named.length),styleByChar(next));
      assert.deepEqual(w.styleSheet.styles,original.styleSheet.styles);
    };
    check(result);
    await shot('local-style-reuse');
    await replay('撤销',original);
    await replay('重做',result);
    await reopen(result,target(next));
    check(await d.word());
    src.check();
  } finally { await clip.dispose(); }
  passed('UI-E046-reuse-original-definition');
}

export async function checkSpecialCancel(context) {
  const {mouseClick,evaluate,until,shot,passed}=context;
  await isolate(context,async clip=>{
    const d=await setup(context,cutFixtures,'special-cancel');
    const {original,baseline,clickGlyph,select,observe,press,status,cursor,capture}=d;
    const p=target(original.blocks[1]),menu='.overlay-layer [role=menu]';
    const rich='带格式文本（HTML）',plain='无格式文本';
    const formats=()=>evaluate('[...document.querySelectorAll("'+menu+' [role=menuitem]")].map(n=>n.ariaLabel)');
    const mark=()=>evaluate('(()=>{const s=getSelection();return [s.toString(),s.direction,s.isCollapsed]})()');
    const option=label=>menu+' [role=menuitem][aria-label="'+label+'"]:enabled';
    for(const [n,data] of [
      {'text/plain':'Cedar','text/html':'<b>Cedar</b>'},
      {'text/plain':'Plain'},
    ].entries()) {
      await clip.write(data);
      await clickGlyph(p,7);
      if(!n) await select(p,p,6,11,true);
      const initial=await mark(),at=await cursor();
      if(!n) assert.deepEqual(initial,['bravo','backward',false]);
      else assert.equal(at.offset,7);
      await mouseClick(ribbon+' .word-paste-split button[aria-label="粘贴选项"]');
      await observe(option('选择性粘贴'));
      await mouseClick(option('选择性粘贴'));
      await observe(option(plain));
      const items=await formats();
      assert.deepEqual(items,n?[plain]:[rich,'匹配目标格式',plain]);
      if(!n) {
        await press('ArrowDown','ArrowDown',40);
        await press('ArrowDown','ArrowDown',40);
        const focused=await evaluate('document.activeElement?.ariaLabel');
        assert.ok(items.slice(1).includes(focused),'active paste format '+focused);
      }
      await shot('special-options-'+n);
      await press('Escape','Escape',27);
      await until(()=>evaluate('!document.querySelector("'+menu+'")'),'close paste menu');
      await until(async()=>JSON.stringify(await mark())===JSON.stringify(initial),'restore original selection');
      assert.deepEqual(await cursor(),at);
      assert.deepEqual(await clip.read(),data);
      assert.equal((await status()).cursor,baseline);
      assert.deepEqual((await d.word()).blocks,original.blocks);
      await capture('cancel '+n,{items,initial,at});
      await shot('special-cancel-'+n);
    }
  });
  passed('UI-E049');
}

export const overlapFixtures=['docx-84-basin-noncontinuous-copy-source.docx'];
export async function checkOverlapCopy(context) {
  const {evaluate,mouseClick,until,shot,passed}=context;
  const d=await setup(context,overlapFixtures,'overlap-copy');
  const clip=await installMemoryClipboard(context);
  try {
    const first='Brass ledger',second='West route map';
    const a=d.original.blocks.find(p=>p.text.includes(first)),b=d.original.blocks.find(p=>p.text.includes(second));
    const initial=await d.status();
    const opener='.document-ribbon:not([hidden]) button[aria-label="复制选区"]';
    const menu=async label=>{
      await mouseClick(opener);
      const option='[role=menuitem][aria-label="'+label+'"]:enabled';
      await d.observe(option);
      await mouseClick(option);
    };
    const selected=()=>evaluate('Array.from(CSS.highlights.get("word-copy-selection")??[],r=>r.toString())');
    const collect=async(p,part,ranges,reverse=false)=>{
      const start=p.text.indexOf(part);
      const selector='.document-body .office-page p[data-paragraph="'+p.id+'"]';
      assert.ok(start>=0);
      await d.clickGlyph(selector,start+1);
      await d.select(selector,selector,start,start+part.length,reverse);
      await menu('收集当前选区');
      assert.deepEqual(await selected(),ranges);
      const state=await evaluate('('+function(selector) {
        const node=document.querySelector(selector),selection=getSelection();
        const r=new Range();
        r.selectNodeContents(node);
        r.setEnd(selection.focusNode,selection.focusOffset);
        return {active:r.toString().length,direction:selection.direction,range:selection.toString(),
          summary:document.querySelector('.word-collected-status').textContent};
      }+')('+JSON.stringify(selector)+')');
      await d.capture('collect',{...state,ranges});
      assert.equal(state.active,reverse?start:start+part.length);
      assert.equal(state.direction,reverse?'backward':'forward');
      assert.equal(state.range,part);
      assert.match(state.summary,new RegExp('· '+ranges.length+' · 字数 '+(ranges.length===1?2:5)+'$','u'));
    };
    await mouseClick('[role=tab][aria-label="审阅"]');
    await collect(a,first,[first]);
    await collect(b,second,[first,second]);
    await collect(a,'ass led',[first,second],true);
    await shot('overlap-copy-ranges');
    await menu('复制已收集选区');
    const expected=first+'\n'+second;
    const data=await until(async()=>{const data=await clip.read();return data['text/plain']&&data},'window-local plain and html');
    assert.equal(data['text/plain'].replaceAll('\r\n','\n'),expected);
    const paragraphs=await evaluate('('+function(html) {
      const el=document.createElement('template');
      el.innerHTML=html;
      return Array.from(el.content.querySelectorAll('[data-echo-word-selection] > div'),p=>p.textContent);
    }+')('+JSON.stringify(data['text/html'])+')');
    assert.deepEqual(paragraphs,[first,second]);
    assert.deepEqual(await selected(),[]);
    await collect(a,first,[first]);
    await menu('清空已收集选区');
    assert.deepEqual(await selected(),[]);
    const selector='.document-body .office-page p[data-paragraph="'+b.id+'"]';
    await d.clickGlyph(selector,2);
    await d.select(selector,selector,0,4);
    assert.equal(await evaluate('getSelection().toString()'),'Back');
    assert.equal(await evaluate('document.querySelector(".word-collected-status").hidden'),true);
    await d.capture('ordinary selection',{plain:expected,paragraphs,active:'Back'});
    await shot('overlap-copy-cleared');
    const end=await d.status();
    assert.equal(end.revision,initial.revision);
    assert.equal(end.cursor,initial.cursor);
    assert.equal(end.dirty,false);
    passed('UI-E034');
  } finally {await clip.dispose()}
}
