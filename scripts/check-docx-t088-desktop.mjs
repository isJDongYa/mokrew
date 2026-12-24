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

export const t088Fixtures=['docx-17-paragraph-surfaces-and-tabs.docx','docx-15-paragraph-pagination.docx'];
const ribbon='.document-ribbon:not([hidden])', dialog='dialog.word-settings[open][aria-label="段落设置"]';
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const action=label=>ribbon+' button[aria-label="'+label+'"]:enabled';
const hash=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
const field=k=>dialog+' [name="'+k+'"]';

export async function checkDocxT088(context) {
  const {evaluate,mouseClick,passed,project,mediaFixture,shot,until,resize,toggleMax,ui,saveDocument,reopenSavedOffice}=context;
  const {scenario,word,clickGlyph,line,record,status,observe,history,fill,submit,cursor,press}=localDocxDriver(context);
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async sel=>{await observe(sel);await mouseClick(sel);await idle()};
  const sample=()=>evaluate(`(()=>{
    const n=${ui(dialog+' .word-settings-preview')},c=getComputedStyle(n);
    return {indent:c.textIndent,spacing:c.lineHeight,left:c.paddingInlineStart,right:c.paddingInlineEnd,
      rule:${ui(field('lineRule'))}.value,disabled:${ui(field('lineSpacing'))}.disabled,value:${ui(field('lineSpacing'))}.value};
  })()`);
  const paper=sel=>evaluate(`(()=>{
    const nodes=[...document.querySelectorAll(${JSON.stringify(sel)})];
    const parts=nodes.map(n=>{
      const b=n.getBoundingClientRect(),s=getComputedStyle(n),page=n.closest('[data-document-page]');
      const r=new Range();r.selectNodeContents(n);
      return {page:Number(page.dataset.documentPage),top:b.top-page.getBoundingClientRect().top,
        indent:s.textIndent,spacing:s.lineHeight,width:b.width,height:b.height,
        lines:new Set([...r.getClientRects()].filter(r=>r.width>0).map(r=>Math.round(r.top))).size};
    });
    const ruler=[...document.querySelectorAll('.word-ruler-x [data-word-indent]')].map(n=>[n.dataset.wordIndent,n.ariaValueNow,n.hidden,n.style.left]);
    return {parts,ruler};
  })()`);
  await resize(1760,980);
  for(const [i,name] of t088Fixtures.entries()){
    const code=name.slice(5,7), source=join(mediaFixture,'__echoink_document_fixtures__','docx',name),copy=join(project,name);
    const original=hash(source);
    assert.notEqual(statSync(source).ino,statSync(copy).ino);
    if(i)await toggleMax(false);
    await scenario(name);
    const initial=await word(), base=await status(), steps=[];
    await click(tab('view'));
    if(await evaluate(ui(action('标尺'))+'.ariaPressed!=="true"'))await click(action('标尺'));
    await click(tab('home'));
    const selector=index=>line(initial.blocks[index].id.split(':').at(-1));
    const fmt=(w,index)=>w.blocks[index].paragraphFormat;
    const launch=async(index,page=false)=>{
      const p=selector(index);
      await idle();
      await evaluate(ui(p)+'.scrollIntoView({block:"center"})');
      await idle();
      const point=await clickGlyph(p,2);
      await idle();
      const position=await cursor(), rendered=await paper(p);
      console.log('focus',code,index,JSON.stringify({position,point}));
      assert.equal(position?.id,initial.blocks[index].id);
      assert.equal(position?.offset,2);
      await click(action('段落设置'));
      await observe(dialog);
      if(page)await click(dialog+' [role=tab][aria-label="换行和分页"]');
      return {position,rendered};
    };
    const update=async(index,key,values,test,page=false)=>{
      const p=selector(index), prior=(await status()).cursor, before=fmt(await word(),index);
      const {position,rendered}=await launch(index,page);
      for(const [field,value] of Object.entries(values))await fill(field,value);
      const preview=await sample();
      if (values.lineRule)assert.equal(preview.disabled,['single','oneAndHalf','double'].includes(values.lineRule));
      console.log(code,key,'draft',JSON.stringify(preview));
      await shot('t088-'+code+'-'+key+'-draft');
      assert.equal((await status()).cursor,prior);
      await submit();await idle();
      const selection=await cursor(), after=fmt(await word(),index), paint=await paper(p);
      console.log(code,key,'applied',JSON.stringify({after,selection,paint}));
      assert.equal(selection?.id,position.id);
      assert.equal(selection?.offset,position.offset);
      assert.ok(test(after),key+' saved fields');
      assert.equal((await status()).cursor,prior+1);
      await shot('t088-'+code+'-'+key+'-paper');
      for(const [command,expected,count] of [['撤销',before,prior],['重做',after,prior+1]]){
        await history(command);
        await until(async()=>(await status()).cursor===count,'history '+command);
        assert.deepEqual(fmt(await word(),index),expected);
      }
      assert.equal(hash(copy),original);
      steps.push({index,key,values,before,position,rendered,preview,after,selection,paint});
      record('t088-'+code,name,{original,steps});
    };
    const idx=i?10:2;
    await launch(idx);
    const rules=[];
    for(const [key,locked] of [['single',true],['auto',false],['exact',false],['atLeast',false]]){
      await fill('lineRule',key);
      const s=await sample();
      assert.equal(s.disabled,locked);
      rules.push(s);
    }
    assert.ok(Number(rules[2].value)>5 && Number(rules[1].value)<=2,'do not treat points as a multiplier');
    await fill('lineRule','auto');await fill('lineSpacing',1.65);
    await fill('lineRule','exact');await fill('lineSpacing',19);
    await fill('lineRule','auto');
    assert.equal((await sample()).value,'1.65');
    await fill('lineRule','atLeast');
    assert.equal((await sample()).value,'19');
    await press('Escape','Escape',27);await until(()=>evaluate('!'+ui(dialog)),'discard rule draft');
    assert.deepEqual(await word(),initial);
    assert.equal((await status()).cursor,base.cursor);
    if(!i){
      await update(2,'first',{special:'firstLineIndent',indentUnit:'chars',amount:2},f=>f.firstLineChars===2);
      await update(2,'hanging',{special:'hangingIndent',indentUnit:'chars',amount:2,leftIndentUnit:'pt',leftIndent:24,rightIndentUnit:'pt',rightIndent:8,adjustRightIndent:false},
        f=>f.hangingChars===2&&!f.firstLineChars&&f.leftIndent===24&&f.rightIndent===8&&f.adjustRightIndent===false);
      assert.ok(parseFloat(steps[0].preview.indent)>0 && parseFloat(steps[1].preview.indent)<0);
      for (const s of steps.slice(0,2)) {
        assert.ok(Math.abs(parseFloat(s.preview.indent)-parseFloat(s.paint.parts[0].indent))<0.01);
        const first=s.paint.ruler.find(([kind])=>kind==='first');
        assert.ok(!first[2] && Number.isFinite(Number(first[1])));
      }
    }
    await update(idx,'single',{spaceBeforeUnit:'lines',spaceBefore:1.5,spaceAfterUnit:'pt',spaceAfter:9,snapToGrid:false,lineRule:'single'},
      f=>f.spaceBeforeLines===1.5 && f.spaceAfter===9 && f.snapToGrid===false && f.lineSpacing===1);
    await update(idx,'multiple',{lineRule:'auto',lineSpacing:1.75},f=>f.lineSpacing===1.75 && f.lineRule==='auto');
    await update(idx,'fixed',{lineRule:'exact',lineSpacing:17},f=>f.lineSpacing===17 && f.lineRule==='exact');
    await update(idx,'minimum',{lineRule:'atLeast',lineSpacing:16,snapToGrid:true},f=>f.lineSpacing===16 && f.lineRule==='atLeast' && f.snapToGrid===true);
    if(i){
      for(const [index,key,value] of [[39,'widowControl',false],[50,'keepLines',false],[10,'keepWithNext',true],[10,'pageBreakBefore',true]]){
        await update(index,key,{[key]:value},f=>f[key]===value,true);
      }
      const last=steps.at(-1);
      assert.ok(last.paint.parts[0].page>last.rendered.parts[0].page);
    }
    const edited=await word();
    assert.equal((await status()).cursor,base.cursor+steps.length);
    await saveDocument();await reopenSavedOffice(name,selector(idx));
    const saved=await word();
    for(const n of new Set(steps.map(s=>s.index)))assert.deepEqual(fmt(saved,n),fmt(edited,n));
    assert.deepEqual(saved.blocks.map(b=>b.text),initial.blocks.map(b=>b.text));
    assert.equal(hash(source),original);
    await shot('t088-'+code+'-opened');
    record('t088-'+code,name,{original,compiled:hash(copy),rules,steps});
  }
  passed('DOCX-T-088','DOCX-T-089','DOCX-T-090');
}
