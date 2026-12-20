import assert from 'node:assert/strict';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {session} from './check-docx-shape-drawing-desktop.mjs';
import {proofingFixtures} from './check-docx-proofing-desktop.mjs';

export const samples=[...proofingFixtures,'docx-88-spillway-translation-review.docx'];
const modal='.word-spelling-dialog ',check=modal+'select[aria-label="检查范围"]';
const button=label=>modal+'button[aria-label="'+label+'"]:enabled';
const command=label=>'.menu [role=menuitem][aria-label="'+label+'"]';
const line=id=>'.office-page p[data-paragraph="'+id+'"]';
const routes={
  toolsSpell:['拼写检查','speling','spelling','speling'],
  toolsGrammar:['语法检查','is checks','is checked','the relay is checks twice'],
  toolsSpacing:['格式检查','   ',' ','the   relay is checks twice'],
};
const query=()=> {
  const s=getSelection();
  const edge=(element,offset)=>{
    const owner=element?.parentElement?.closest('[data-paragraph]');
    if(!owner)return;
    const range=document.createRange();range.selectNodeContents(owner);range.setEnd(element,offset);
    return [owner.dataset.paragraph,range.toString().length];
  };
  return {text:s.toString(),start:edge(s.anchorNode,s.anchorOffset),end:edge(s.focusNode,s.focusOffset)};
};

export async function toolsProofing(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,spell=key==='toolsSpell',name=samples[spell?0:1];
  const [type,bad,good,selected]=routes[key==='toolsShift'?'toolsGrammar':key];
  if(key==='toolsShift')probe(c,name).prepare(xml=>xml.replace(/<w:p w14:paraId="00008802">.*?<\/w:p>/su,
    node=>node+node.replace('00008802','D2004411')));
  if(key==='toolsSpacing')probe(c,name).prepare(xml=>xml.replace('the relay is checks twice',selected));
  const {d,t,history,wait,note}=await session(c,key,name);
  await c.resize(1920,1000);await d.idle();
  const target=(await t.read({scope:'body',limit:4})).items[1].id;
  const read=async()=>{
    const {text,runs}=await t.read({scope:'paragraph',id:target});
    return {text,runs:runs.map(r=>({text:r.text,bold:r.bold,color:r.color,language:r.language,italic:r.italic}))};
  };
  const before=await read(),depth=(await d.status()).cursor;
  const first=before.text.indexOf(selected),offset=before.text.indexOf(bad);
  assert.ok(first>=0&&offset>=first);
  const selection=()=>c.evaluate('('+query+')()');
  const languages=await c.evaluate('window.mokrew.wordDictionaries()');
  note('original',{target,before,first,offset,languages});assert.ok(languages.some(tag=>tag==='en'||tag.startsWith('en-')));
  const select=async()=>{
    await d.clickGlyph(line(target),first+1);await d.idle();
    await d.select(line(target),line(target),first,first+selected.length);await d.idle();
    const start=await selection();assert.equal(start.text,selected);return start;
  };
  const open=async tab=>{
    await d.click('.document-ribbon:not([hidden]) [data-office-tab="'+tab+'"]');
    await d.tool('文档校对');await d.observe(command(type));
    await d.click(command(type));await d.observe(modal+'output');
  };
  const mark=async(label,place=offset)=>{
    await c.until(()=>d.node(modal+'mark','n?.textContent==='+JSON.stringify(bad)),'issue '+bad);
    await d.observe(button('忽略'));
    const result=await d.node(modal.trim(),`({
      issue:n.querySelector('mark').textContent,
      info:n.querySelector('output').textContent,
      scope:n.querySelector('[aria-label=检查范围]')?.value,
      suggestions:Array.from(n.querySelector('[aria-label=更改建议]').options,o=>o.value)
    })`);
    const at=await selection();note(label,{at,result});
    assert.deepEqual(at,{text:bad,start:[target,place],end:[target,place+bad.length]});
    assert.ok(result.suggestions.includes(good));await c.shot(label);
    return result;
  };
  const escape=async initial=>{
    await d.press('Escape','Escape',27);await d.idle();
    await c.until(()=>d.node(modal.trim(),'!n'),'panel closed');
    assert.deepEqual(await selection(),initial);
  };
  if(key==='toolsShift'){
    const twin=async()=>(await t.read({scope:'paragraph',id:'word:para:D2004411'})).text;
    assert.equal(await twin(),before.text);
    await select();await open('tools');await mark('before-agent');
    const prefix='The upstream inspection has been logged. '.repeat(5);
    await t.edit({kind:'word.editTextSelection',paragraphId:target,startOffset:0,endOffset:0,text:prefix});
    await wait(depth+1);await d.idle();
    const shifted=await read();assert.equal(shifted.text,prefix+before.text);
    await c.until(()=>d.node(modal.trim(),'!n'),'Agent change closes the old proofing results');
    assert.deepEqual(await read(),shifted);
    assert.equal((await d.status()).cursor,depth+1);
    await t.pages('shifted');await c.shot('shifted');
    await history('撤销',depth);assert.deepEqual(await read(),before);
    await history('重做',depth+1);assert.deepEqual(await read(),shifted);
    await d.clickGlyph(line(target),3);await d.idle();await open('review');
    note('shifted',{prefix,shifted});await mark('relocated',offset+prefix.length);
    await d.click(button('更改'));await wait(depth+2);await d.idle();
    const after=await read();note('correction',{after,twin:await twin()});assert.equal(after.text,shifted.text.replace(bad,good));
    assert.equal(await twin(),before.text);
    await history('撤销',depth+1);assert.deepEqual(await read(),shifted);
    await history('重做',depth+2);assert.deepEqual(await read(),after);
    await t.pages('live');await t.reopen();await t.pages('reopened');
    assert.deepEqual(await read(),after);assert.equal(await twin(),before.text);await c.shot('reopened');
    c.passed('UI-R012',key);return;
  }
  const observations=[];
  for(const tab of ['tools','review']){
    const prior=await select();await open(tab);
    const entry=await mark(tab+'-selected');assert.equal(entry.scope,'selection');assert.match(entry.info,/1 \/ 1/u);
    await d.change(check,'document');
    const all=await mark(tab+'-all');
    if(spell)assert.match(all.info,/1 \/ 2/u);
    observations.push({entry,all});
    await d.click(button('忽略'));
    if(spell)await mark(tab+'-next',before.text.lastIndexOf(bad));
    else {
      await c.until(()=>d.node(modal+'output','n.textContent.includes("检查完毕")'),'ignore completes check');
      await c.shot(tab+'-ignored');
    }
    await d.click(button('撤销忽略'));await mark(tab+'-undo-ignore');
    await escape(prior);
    assert.equal((await d.status()).cursor,depth);
    assert.deepEqual(await read(),before);
  }
  assert.deepEqual(observations[0],observations[1]);
  await select();await open('tools');await mark('confirm');
  await d.change(modal+'select[aria-label="更改建议"]',good);
  await d.click(button('更改'));await wait(depth+1);await d.idle();
  const after=await read();note('changed',{after});
  assert.equal(after.text,before.text.replace(bad,good));
  assert.ok(after.runs.some(r=>r.text.includes(good)&&r.bold&&r.color===before.runs.find(r=>r.bold).color));
  await t.pages('live');await c.shot('after');await history('撤销',depth);assert.deepEqual(await read(),before);
  await history('重做',depth+1);assert.deepEqual(await read(),after);
  await d.clickGlyph(line(target),2);await d.idle();
  const inserted=await selection();
  await open('review');
  if(spell)await mark('remaining',after.text.lastIndexOf(bad));
  else await c.until(()=>d.node(modal+'output','n.textContent.includes("检查完毕")'),'old result is gone');
  await escape(inserted);
  await t.reopen();await t.pages('reopened');
  const reopened=await read();note('reopen',{reopened});assert.deepEqual(reopened,after);
  await c.shot('reopened');c.passed('UI-T302 V041 V066 R012',key);
}
