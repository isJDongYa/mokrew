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
    return {runs,marks,width:b.width,bottom:getComputedStyle(n).borderBottom,lines:new Set(marks.map(a=>Math.round(a[2]))).size};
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
  const menu=async(button,label)=>{await d.tool(button);await d.click(menuItem(label)+':enabled')};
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
    await focus();await menu('中文版式选项','调整宽度');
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
