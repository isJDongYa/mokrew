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
import {copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';

export const handbook=['docx-01-operations-handbook.docx'];
export const typography=['docx-53-cedar-well-east-asian-typography.docx'];
export const multilingual=['docx-04-multilingual-formatting.docx'];
const home='.document-ribbon:not([hidden]) [data-office-tab="home"]';
export const menuItem=label=>'.menu [role^=menuitem][aria-label="'+label+'"]';

export async function characters(c,key,name=handbook[0],paragraph=0){
  const evaluate=expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ?'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr);
  const t=probe(c,name),d=pictures({...c,evaluate});
  const events=[];
  const note=(step,payload)=>{
    console.log(step,JSON.stringify(payload).slice(0,145));
    events.push({step,...payload});t.report('characters',{key,name,events});
  };
  copyFileSync(join(c.project,name),join(c.savedChecklistSamples,'input-'+name));
  await t.open();
  const body=await t.read({scope:'body',limit:60});
  const id=body.items[paragraph].id;
  // A nodeRef identifies a specific revision and must expire after undo.
  const read=async(target=id)=>{
    const {nodeRef,...content}=await t.read({scope:'paragraph',id:target,explainFormat:true});
    assert.ok(nodeRef);return content;
  };
  const original=await read();
  const selector='.document-body .office-page p[data-paragraph="'+id+'"]';
  const relax=async()=>{await d.idle();await d.idle()};
  const select=async(start,end)=>{
    await d.observe(selector);
    await d.node(selector,'n.scrollIntoView({block:"center",behavior:"instant"})');
    await d.clickGlyph(selector,1);await relax();
    if(!await d.node(home,'n.ariaSelected==="true"'))await d.click(home);
    const selected=await d.select(selector,selector,start,end,true);
    await relax();return selected;
  };
  const measure=async()=>d.node(selector,`(()=>{
    const marks=[],runs=[...n.querySelectorAll('.word-run')].map(r=>{
      const walker=document.createTreeWalker(r,NodeFilter.SHOW_TEXT);
      const range=document.createRange();
      for(let text=walker.nextNode();text;text=walker.nextNode()){
        if(text.parentElement.closest('rt,button,[hidden],[aria-hidden=true]'))continue;
        for(let j=0;j<text.length;j++){
          range.setStart(text,j);range.setEnd(text,j+1);
          const b=range.getBoundingClientRect();
          marks.push([text.data[j],b.left,b.top,b.width,b.height]);
        }
      }
      const s=getComputedStyle(r);
      return {text:r.textContent,border:s.border,outline:s.outline,rects:[...r.getClientRects()].map(q=>q.toJSON())};
    });
    const b=n.getBoundingClientRect();
    return {runs,marks,top:b.top,width:b.width,bottom:getComputedStyle(n).borderBottom,lines:new Set(marks.map(a=>Math.round(a[2]))).size};
  })()`);
  const wait=depth=>c.until(async()=>(await d.status()).cursor===depth,'character action depth '+depth);
  const action=async(label,run)=>{
    const prior=await read(),depth=(await d.status()).cursor;
    await run();await wait(depth+1);await relax();
    const after=await read(),paper=await measure();
    note(label,{after,paper});
    await c.shot(key+'-'+label);
    await d.history('撤销');await wait(depth);assert.deepEqual(await read(),prior);
    await d.history('重做');await wait(depth+1);assert.deepEqual(await read(),after);
    await relax();return {after,paper};
  };
  const reopen=async()=>{
    const saved=await read();
    await t.pages('before-save');
    await t.reopen();await d.observe(selector);
    const cold=await read();assert.deepEqual(cold,saved);
    await t.pages('after-reopen');
    await d.node(selector,'n.scrollIntoView({block:"center",behavior:"instant"})');await relax();
    const paper=await measure();
    note('reopened',{cold,paper});await c.shot(key+'-reopened');return {cold,paper};
  };
  const menus=new Set();
  const menu=async(button,label)=>{
    await d.tool(button);
    if(!menus.has(button)){
      const reading=button==='拼音指南选项';
      const items=await d.node(menuItem(label),`[...n.closest('.menu').querySelectorAll('[role^=menuitem]')].slice(0,3)
        .map(item=>[item.ariaLabel,item.querySelector('.word-character-icon')?.textContent])`);
      assert.deepEqual(items,reading?[['拼音指南…','wén\n文'],['更改大小写…','Aa'],['带圈字符…','ⓐ']]
        :[['合并字符…','ab\ncd'],['双行合一…','[=]'],['调整宽度…','↔']]);
      note('menu',{button,items});await c.shot(key+'-menu-'+(reading?'reading':'typography'));
      // The initial font inventory can refresh the ribbon while the
      // screenshot is being encoded. Open the same menu again if it closed.
      if(!await d.node(menuItem(label),'!!n')){
        await d.tool(button);await c.shot(key+'-menu-repeat');
      }
      menus.add(button);
    }
    await d.click(menuItem(label)+':enabled');
  };
  note('original',{original,paper:await measure()});
  return {d,t,note,select,action,reopen,read,measure,menu,original,id,selector,relax,body};
}

export async function titleScale(c){
  const {d,action,select,menu,measure,original,reopen,note}=await characters(c,'title-scale');
  const before=await measure();
  const pick=async(current,value)=>{
    await select(0,3);await menu('中文版式选项','字符缩放');
    await d.observe(menuItem('100%'));
    const options=await c.evaluate(`Array.from(document.querySelectorAll('.menu [role^=menuitem]'),n=>[n.ariaLabel,n.ariaChecked]).filter(([v])=>v.endsWith('%'))`);
    note('options-'+current,{options});
    assert.deepEqual(options.map(p=>p[0]),['200%','150%','100%','90%','80%','66%','50%','33%']);
    assert.equal(options.filter(p=>p[1]==='true').map(p=>p[0]).join(),current+'%');
    await d.click(menuItem(value+'%'));
  };
  for(const [prior,next] of [[100,80],[80,100]]){
    const {after,paper}=await action('scale-'+next,()=>pick(prior,next));
    assert.equal(after.text,original.text);assert.equal(after.runs[0].scaling??100,next);
    assert.ok(Math.abs(paper.marks[0][3]/before.marks[0][3]-next/100)<.025);
    assert.equal(paper.lines,before.lines);
    if(next===100)assert.ok(Math.abs(paper.marks.at(-1)[1]-before.marks.at(-1)[1])<1);
  }
  const {paper}=await reopen();assert.equal(paper.lines,before.lines);
  c.passed('UI-H047');
}

export async function titleFit(c){
  const {d,t,action,select,menu,measure,original,reopen,id}=await characters(c,'title-fit');
  const first=original.runs[0],size=first.fontSize;
  const fmt={characterSpacing:1.25,scaling:80};
  const focus=()=>select(0,3);
  const portion=paper=>paper.marks[2][1]+paper.marks[2][3]-paper.marks[0][1];
  const same=(after,fit)=>{
    assert.equal(after.text,original.text);
    assert.equal(after.paragraphFormat.leftIndent,original.paragraphFormat.leftIndent);
    assert.equal(after.runs[0].text,'北湾观');assert.equal(after.runs[0].fontSize,size);
    assert.equal(after.runs[0].fitWidth,fit);
    assert.equal(after.runs[0].characterSpacing,1.25);assert.equal(after.runs[0].scaling,80);
    assert.equal(after.runs[1].fontSize,size);assert.equal(after.runs[1].characterSpacing,first.characterSpacing);
    assert.equal(after.runs[1].scaling,first.scaling);assert.equal(after.runs[1].fitWidth,undefined);
  };
  const prepare=await action('spacing',async()=>{
    await t.edit({kind:'word.setRunFormat',paragraphId:id,startOffset:0,endOffset:3,format:fmt});
    await d.observe('.office-page [data-word-scale="80"]');
  });
  same(prepare.after);
  const apply=async remove=>{
    await focus();await menu('中文版式选项','调整宽度…');
    await d.observe(d.modal+' [name=chars]');
    if(remove)await d.fill('remove',true);
    else await d.fill('chars',4);
    await c.shot('title-fit-dialog-'+(remove?'clear':'apply'));
    await d.submit();
  };
  const fit=await action('fit',()=>apply(false));same(fit.after,size*4);
  assert.ok(Math.abs(portion(fit.paper)-size*4*4/3)<3);
  assert.equal(fit.paper.lines,prepare.paper.lines);
  await t.pages('fit-pages');
  const cleared=await action('remove',()=>apply(true));same(cleared.after);
  assert.ok(Math.abs(portion(await measure())-portion(prepare.paper))<1);
  const {cold,paper}=await reopen();
  same(cold);assert.ok(Math.abs(portion(paper)-portion(prepare.paper))<1);
  c.passed('UI-H046','FL-03');
}

export async function titleBorder(c){
  const {d,t,action,select,menu,measure,original,reopen,id}=await characters(c,'title-border');
  const originalBox=await measure();
  const border=async()=>{
    assert.equal(await select(1,8),'湾观测站运行手');
    await menu('拼音指南选项','字符边框');
  };
  const check=({after,paper},expected)=>{
    assert.equal(after.text,original.text);
    assert.deepEqual(after.paragraphFormat.borders,original.paragraphFormat.borders);
    assert.equal(paper.bottom,originalBox.bottom);
    assert.deepEqual(after.runs.filter(r=>r.directFormat.border).map(r=>r.text),expected?['湾观测站运行手']:[]);
    if(expected)assert.equal(after.runs.find(r=>r.directFormat.border).directFormat.border.style,'single');
  };
  const added=await action('border',border);check(added,true);
  const width=originalBox.width*.75-original.runs[0].fontSize*4.5;
  const wrapped=await action('wrap',async()=>{
    await t.edit({kind:'word.setParagraphFormat',paragraphId:id,paragraphFormat:{rightIndent:Math.round(width)}});
    await c.until(async()=>(await measure()).lines>added.paper.lines,'title wraps after changing right indent');
  });
  check(wrapped,true);
  assert.ok(wrapped.paper.lines>added.paper.lines);
  assert.ok(wrapped.paper.runs.find(r=>r.text==='湾观测站运行手')?.rects.length>1);
  check(await action('clear',border),false);
  const {cold,paper}=await reopen();
  check({after:cold,paper},false);
  assert.equal(paper.lines,wrapped.paper.lines);
  c.passed('UI-H009');
}

async function reading(c,mixed){
  const key=mixed?'mixed-reading':'title-reading';
  const {t,d,original,note,select,read,action,menu,selector,reopen,relax,id}=await characters(c,key,
    mixed?typography[0]:handbook[0],mixed?2:0);
  const form='.form-popover form',preview=form+' .word-phonetic-preview';
  const field=label=>form+' [aria-label="'+label+'"]';
  const button='.document-ribbon:not([hidden]) button[aria-label="拼音指南"]';
  const base=mixed?'银行':'北湾';
  const a=mixed?'yín xíng':'bèi wān',b=mixed?'yín háng':'běi wān';
  const selectRuby=async()=>{
    await d.observe(selector+' ruby');
    await d.node(selector,`(()=>{
      const leaf=n.querySelector("ruby").closest("[data-word-inline-length]");
      n.closest(".document-body").focus();
      const range=document.createRange(),selection=getSelection();
      range.selectNode(leaf);selection.removeAllRanges();selection.addRange(range);
      leaf.dispatchEvent(new PointerEvent("pointerup",{bubbles:true}));
    })()`);
    await relax();
  };
  const open=async(existing=false)=>{
    if(existing)await selectRuby();
    else assert.equal(await select(0,2),base);
    await menu('拼音指南选项','拼音指南…');
    await d.observe(preview);
    assert.equal(await d.node(preview+' ruby span','n.textContent'),base);
    assert.equal(await d.node(field('读音'),'n.value'),existing?a:'');
  };
  const fill=async(text,alignment,size,stage)=>{
    await d.node(field('读音'),'(n.focus(),n.select())');await c.call('Input.insertText',{text});
    await d.change(field('注音对齐'),alignment);await d.change(field('读音字号（pt）'),size);
    const witness=await d.node(preview,`({base:n.querySelector("span").textContent,reading:n.querySelector("rt").textContent,
      align:n.querySelector("ruby").style.getPropertyValue("ruby-align"),fontSize:n.querySelector("rt").style.fontSize})`);
    assert.equal(witness.reading,text);assert.equal(witness.base,base);
    assert.equal(witness.align,alignment==='left'?'start':alignment==='distributeSpace'?'space-around':'center');
    assert.equal(witness.fontSize,size+'pt');note('preview-'+stage,{witness});
    await c.shot(key+'-preview-'+stage);
  };
  const submit=()=>d.click(form+' button[type=submit]:enabled');
  if(mixed){
    await action('prepare',async()=>{
      await t.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:0,endOffset:0,text:'银行 A7'});
      await c.until(()=>d.node(selector,'n.textContent.startsWith("银行 A7")'),'mixed reading prefix');
    });
    for(const [from,to,disabled] of [[0,0,true],[3,5,true],[0,4,false],[0,2,false]]){
      await select(from,to);
      assert.equal(await d.node(button,'n.disabled'),disabled);
      note('availability',{from,to,disabled});
    }
  }
  const baseline=await read(),depth=(await d.status()).cursor;
  await open();await fill(a,'left',8,'cancel');await d.press('Escape','Escape',27);
  await c.until(()=>d.node(form,'!n'),'dismiss reading preview');
  assert.equal((await d.status()).cursor,depth);assert.deepEqual(await read(),baseline);
  const one=await action('apply',async()=>{await open();await fill(a,'left',8,'first');await submit()});
  assert.equal(one.after.text,baseline.text);assert.equal(one.after.runs[0].ruby.annotation,a);
  const changed=await action('revise',async()=>{await open(true);await fill(b,'distributeSpace',9,'revised');await submit()});
  const witness=changed.after.runs.filter(r=>r.ruby);
  assert.equal(witness.length,1);assert.equal(witness[0].text,base);
  assert.equal(witness[0].ruby.fontSize,9);assert.equal(witness[0].ruby.alignment,'distributeSpace');
  assert.equal(witness[0].ruby.annotation,b);
  assert.equal(await d.node(selector+' ruby rt','n.textContent'),b);
  if(mixed){
    const moved=await action('move',async()=>{
      await t.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:0,endOffset:0,expectedLength:baseline.text.length,text:'先到'});
      await c.until(()=>d.node(selector,'n.textContent.startsWith("先到银行")'),'move annotated word');
    });
    assert.equal(moved.after.runs.find(r=>r.ruby).startOffset,2);
    assert.equal(moved.after.runs.find(r=>r.ruby).ruby.annotation,b);
    await action('remove',async()=>{
      await selectRuby();await menu('拼音指南选项','拼音指南…');
      assert.equal(await d.node(field('读音'),'n.value'),b);
      await d.change(field('操作'),'remove');assert.equal(await d.node(preview+' rt','n.hidden'),true);
      await c.shot(key+'-remove-preview');await submit();
    });
    const {cold}=await reopen();assert.ok(!cold.runs.some(r=>r.ruby));
    assert.equal(cold.text,'先到银行 A7'+original.text);
    c.passed('UI-T035','UI-T093');
  }else{
    const {cold}=await reopen();assert.deepEqual(cold,changed.after);
    assert.equal(await d.node(selector+' ruby rt','n.textContent'),b);
    c.passed('UI-H006');
  }
}

export const titleReading=c=>reading(c,false);
export const mixedReading=c=>reading(c,true);

async function convert(c,mixed) {
  const key=mixed?'mixed-case':'title-case';
  const {t,d,original,select,action,menu,selector,reopen,id,read,body}=await characters(c,key,
    mixed?multilingual[0]:handbook[0],mixed?3:0);
  const href='https://example.org/observatory?route=A7';
  const inserted=[{text:'mOkReW',href,format:{bold:true,color:'8C193D'}},{text:' Q9 北湾. rIvEr 42! ',format:{italic:true}}];
  const prefix=inserted.map(r=>r.text).join('');
  const neighbor=body.items[mixed?4:1].id;
  const adjacent=await read(neighbor);
  const setup=await action('prepare',async()=>{
    await t.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:0,endOffset:0,styleMode:'source',runs:inserted});
    await c.until(()=>d.node(selector,'n.textContent.startsWith("mOkReW")'),'styled prefix with link');
  });
  assert.equal(setup.after.runs[0].href,href);
  const appearance=p=>p.runs.map(({text,...format})=>format);
  const all=[
    ['upper','MOKREW Q9 北湾. RIVER 42! '],['lower','mokrew q9 北湾. river 42! '],
    ['sentence','Mokrew q9 北湾. River 42! '],
    ['fullWidth','Ｍｏｋｒｅｗ　ｑ９　北湾．　Ｒｉｖｅｒ　４２！　'],['halfWidth','Mokrew q9 北湾. River 42! '],
  ];
  let prior=prefix;
  for(const [kind,value] of all.slice(0,mixed?5:3)){
    const {after}=await action(kind,async()=>{
      assert.equal(await select(0,prefix.length),prior);
      if(mixed)await d.command('文字转换');
      else await menu('拼音指南选项','更改大小写…');
      await d.observe(d.modal+' [name=scope]');
      assert.equal(await d.node(d.modal+' [name=scope]','n.value'),'selection');
      await d.fill('action',kind);
      await c.shot(key+'-dialog-'+kind);
      await d.submit();
    });
    assert.equal(after.text,value+original.text);
    assert.deepEqual(appearance(after),appearance(setup.after));
    assert.deepEqual(after.paragraphFormat,original.paragraphFormat);
    assert.deepEqual(await read(neighbor),adjacent);
    prior=value;
  }
  const {cold}=await reopen();
  assert.equal(cold.text,prior+original.text);assert.equal(cold.runs[0].href,href);
  assert.deepEqual(await read(neighbor),adjacent);
  c.passed(mixed?'UI-T096':'UI-H007');
}
export const titleCase=c=>convert(c,false);
export const mixedCase=c=>convert(c,true);
