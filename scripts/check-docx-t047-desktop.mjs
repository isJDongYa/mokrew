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
import {readFileSync,statSync} from 'node:fs';
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {paperTextDrag} from './docx-paper-drag.mjs';

export const t047Fixtures=['docx-04-multilingual-formatting.docx','docx-17-paragraph-surfaces-and-tabs.docx'];
const ribbon='.document-ribbon:not([hidden])';
const marker=ribbon+' button[aria-label="文字高亮"]';
const menu=ribbon+' button[aria-label="文字高亮选项"]';
const color=name=>'.overlay-layer [role=menuitem][aria-label="'+name+'"]';
const hash=file=>createHash('sha256').update(readFileSync(file)).digest('hex');
const ink=paragraph=>paragraph.runs.flatMap(r=>Array.from(r.text,()=>r.highlight?.toUpperCase()??null));
const protectedStyle=paragraph=>({shading:paragraph.paragraphFormat?.shading,
  content:paragraph.runs.flatMap(r=>Array.from(r.text,letter=>[letter,r.color,r.fontFamily,r.fontSize,!!r.bold,!!r.italic,r.shading]))});

export async function checkDocxT047(context) {
  const {call,evaluate,mouseClick,passed,project,mediaFixture,reopenSavedOffice,saveDocument,shot,until,resize,toggleMax,ui}=context;
  const {scenario,word,press,clickGlyph,line,select,record,status,observe,history}=localDocxDriver(context);
  const drag=paperTextDrag(call,evaluate);
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async selector=>{await observe(selector);await mouseClick(selector);await idle()};
  const mode=()=>evaluate(`(()=>{
    const btn=${ui(marker)};
    return {brush:document.querySelector('.document-body').dataset.wordFormatBrush??null,
      pressed:btn.ariaPressed,swatch:getComputedStyle(btn,'::after').backgroundColor};
  })()`);
  await resize(1760,980);
  for(const [i,name] of t047Fixtures.entries()){
    const code=i?'17':'04', source=join(mediaFixture,'__echoink_document_fixtures__','docx',name),copy=join(project,name);
    const original=hash(source);
    assert.notEqual(statSync(source).ino,statSync(copy).ino);
    assert.equal(hash(copy),original);
    if(i)await toggleMax(false);
    await scenario(name);
    const current=await word(), index=i?8:1, base=current.blocks[index];
    const p=line(base.id.split(':').at(-1)), target=w=>w.blocks[index];
    const baseline=(await status()).cursor, steps=[];
    if(i)assert.equal(base.paragraphFormat.shading.fill,'#E8F7F9');
    const begin=i?0:2, end=i?8:6;
    await clickGlyph(p,2);
    await click(ribbon+' [data-office-tab=home]');
    const unchanged=w=>assert.deepEqual(protectedStyle(target(w)),protectedStyle(base));
    const recordMode=async phase=>{
      const m=await mode();
      steps.push({phase,...m});
      console.log(code,phase,JSON.stringify(m));
      await shot('t047-'+code+'-'+phase);
      return m;
    };
    const menuState=async()=>{
      await click(menu);
      await observe(color('黄色'));
      const swatches=await evaluate(`[...document.querySelectorAll('.menu .word-highlight-chip')].map(el=>{
        const r=el.getBoundingClientRect();
        return {key:el.dataset.wordHighlight,title:el.parentElement.ariaLabel,ink:getComputedStyle(el).backgroundColor,
          current:el.hasAttribute('data-current'),left:r.left,top:r.top,hit:el.parentElement.contains(document.elementFromPoint(r.left+r.width/2,r.top+r.height/2))};
      })`);
      assert.equal(swatches.length,17);
      assert.equal(new Set(swatches.map(s=>s.key)).size,17);
      const palette = swatches.slice(1,16);
      assert.deepEqual(swatches.map(s=>s.key), ['none', 'yellow','green','cyan','magenta','blue',
        'red','darkBlue','darkCyan','darkGreen','darkMagenta','darkRed','darkYellow','darkGray','lightGray','black','white']);
      assert.equal(new Set(palette.map(s=>s.left)).size,5);
      assert.equal(new Set(palette.map(s=>s.top)).size,3);
      assert.ok(swatches[16].top > palette.at(-1).top);
      assert.equal(swatches.find(s=>s.key==='green').ink,'rgb(0, 255, 0)');
      assert.equal(swatches.find(s=>s.key==='darkGray').ink,'rgb(128, 128, 128)');
      assert.ok(swatches.every(s=>s.hit));
      steps.push({swatches});
      return swatches;
    };
    const changed=async (expected,count)=>{
      await until(async()=>(await status()).cursor===baseline+count,'one highlight history step '+count);
      const w=await word();
      assert.deepEqual(ink(target(w)),expected);
      unchanged(w);
      assert.equal(hash(copy),original);
      await idle();
    };
    const start=ink(base), first=start.map((v,j)=>j>=begin && j<end?(i?'#00FF00':'#FFFF00'):v);
    let final;
    if(!i){
      await menuState();
      await shot('t047-04-palette');
      await click(color('黄色'));
      await clickGlyph(p,1);
      await click(marker);
      const armed=await recordMode('start');
      assert.deepEqual(armed,{brush:'persistent',pressed:'true',swatch:'rgb(255, 255, 0)'});
      await drag(p,begin,end,false);
      await changed(first,1);
      assert.equal((await recordMode('one')).brush,'persistent');
      await drag(p,7,11,true);
      final=first.map((v,j)=>j>=7&&j<11?'#FFFF00':v);
      await changed(final,2);
      assert.equal((await recordMode('two')).brush,'persistent');
      await click(marker);
      assert.equal((await recordMode('off')).brush,null);
      await clickGlyph(p,1);
      await click(marker);
      await press('Escape','Escape',27);
      await idle();
      assert.equal((await recordMode('escape')).brush,null);
      await drag(p,12,15,false);
      await changed(final,2);
    }else{
      await select(p,p,begin,end,true);
      await menuState();
      await shot('t047-17-palette');
      await click(color('绿色'));
      assert.equal((await mode()).swatch,'rgb(0, 255, 0)');
      await changed(first,1);
      assert.equal((await recordMode('highlight')).swatch,'rgb(0, 255, 0)');
      await select(p,p,begin,end,true);
      const colors=await menuState();
      assert.deepEqual(colors.filter(s=>s.current).map(s=>s.key),['green']);
      await shot('t047-17-current');
      await click(color('无高亮'));
      assert.equal((await mode()).swatch,'rgba(0, 0, 0, 0)');
      final=start;
      await changed(final,2);
      await recordMode('clear');
    }
    for(const [action,expected,count] of [['撤销',first,1],['撤销',start,0],['重做',first,1],['重做',final,2]]){
      await history(action);
      await changed(expected,count);
    }
    await saveDocument();await reopenSavedOffice(name,p);
    const reopened=await word();
    unchanged(reopened);
    assert.deepEqual(ink(target(reopened)),final);
    assert.deepEqual(reopened.blocks.map(b=>b.text),current.blocks.map(b=>b.text));
    assert.equal(hash(source),original);
    await evaluate(ui(p)+'.scrollIntoView({block:"center"})');
    await shot('t047-'+code+'-reopened');
    record('t047-'+code,name,{original,steps,first,final,shading:target(reopened).paragraphFormat?.shading});
  }
  passed('DOCX-T-047','DOCX-T-048');
}
