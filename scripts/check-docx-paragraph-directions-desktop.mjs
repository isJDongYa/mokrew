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
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {session} from './check-docx-shape-drawing-desktop.mjs';

export const mixed=['docx-04-multilingual-formatting.docx'];
const modal='dialog.word-settings[open] ';
const paper=id=>'.office-page p[data-paragraph="'+id+'"]';
const sample='فحص ضغط (123) Gate 测站، مستوى 45.6 kPa';
const paragraph=i=>'<w:p w14:paraId="D200087'+i+'"><w:pPr><w:spacing w:before="120" w:after="180"/>'+
  (i?'<w:jc w:val="center"/>':'')+'</w:pPr><w:r><w:t>'+sample+'</w:t></w:r></w:p>';
const seed=xml=>xml.replace('</w:p>','</w:p>'+paragraph(0)+paragraph(1));
const copy=()=> {
  const data=new DataTransfer();
  document.dispatchEvent(new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true}));
  return data.getData('text/plain');
};
function boxes(n){
  const rect=n.getBoundingClientRect(),style=getComputedStyle(n);
  const range=document.createRange(),walker=document.createTreeWalker(n,NodeFilter.SHOW_TEXT),glyphs=[];
  while(walker.nextNode()){
    const node=walker.currentNode;
    if(node.parentElement.closest('button,[aria-hidden=true]'))continue;
    for(let k=0;k<node.length;k++){
      range.setStart(node,k);range.setEnd(node,k+1);
      const g=range.getBoundingClientRect();
      glyphs.push({c:node.data[k],left:g.left-rect.left,right:rect.right-g.right,top:g.top-rect.top});
    }
  }
  return {direction:style.direction,alignment:style.textAlign,width:rect.width,glyphs,
    left:Math.min(...glyphs.map(g=>g.left)),right:Math.min(...glyphs.map(g=>g.right))};
}

export async function mixedDirections(c){
  const name=mixed[0];probe(c,name).prepare(seed);
  const {t,d,history,note,wait}=await session(c,'mixedDirections',name);
  await c.resize(1770,990);await d.click('.document-ribbon:not([hidden]) [data-office-tab=home]');
  const ids=['word:para:D2000870','word:para:D2000871'];
  const read=async()=>Promise.all(ids.map(async id=>{
    const {text,paragraphFormat,runs}=await t.read({scope:'paragraph',id});
    return {id,text,paragraphFormat,runs:runs.map(r=>[r.text,r.language,r.fontFamily,r.bold])};
  }));
  let state=await read(),depth=(await d.status()).cursor;
  const initial=state;note('original',{initial});assert.equal(initial[0].text,sample);
  const inspect=async(i,direction,label)=>{
    const p=paper(ids[i]),g=await d.node(p,'('+boxes+')(n)');
    note(label,{g});
    assert.equal(g.direction,direction);
    assert.equal(g.glyphs.map(a=>a.c).join(''),sample);
    if(i)assert.ok(Math.abs(g.left-g.right)<2);
    else assert.ok((direction==='rtl'?g.right:g.left)<2);
    assert.ok(g.glyphs[1].left<g.glyphs[0].left);
    for(const digits of ['123','45.6']){
      const index=sample.indexOf(digits),part=g.glyphs.slice(index,index+digits.length);
      assert.ok(part.slice(1).every((x,i)=>x.left>part[i].left));
    }
  };
  const edit=async(i,dir)=>{
    const p=paper(ids[i]),label=(i?'explicit':'implicit')+'-'+dir,before=state;
    await d.clickGlyph(p,2);await d.idle();await d.tool('段落设置');await d.observe(modal+'[name=bidi]');
    await d.click(modal+'input[name=paragraphDirection][value='+dir+']');
    const preview=await d.node(modal.trim(),`(()=>{
      const get=k=>n.querySelector('[name='+k+']');
      const sample=getComputedStyle(n.querySelector('.word-settings-preview'));
      return {alignment:get('alignment').value,dir:sample.direction,preview:sample.textAlign,
        spacing:['spaceBefore','spaceAfter'].map(key=>[get(key).ariaLabel,get(key).value,get(key+'Unit').value])};
    })()`);
    note('preview-'+label,{preview});assert.equal(preview.alignment,i?'center':dir==='rtl'?'right':'left');
    assert.equal(preview.preview,preview.alignment);assert.equal(preview.dir,dir);
    assert.deepEqual(preview.spacing,[['段前','6','pt'],['段后','9','pt']]);
    await c.shot('preview-'+label);await d.click(modal+'button[type=submit]');await wait(depth+1);await d.idle();
    state=await read();note(label,{state});assert.deepEqual(state[1-i],before[1-i]);
    const {bidi,...rest}=state[i].paragraphFormat;
    assert.equal(bidi,dir==='rtl');assert.deepEqual(rest,initial[i].paragraphFormat);
    assert.deepEqual(state[i].runs,initial[i].runs);
    await inspect(i,dir,'glyphs-'+label);
    await d.clickGlyph(p,2);await d.idle();
    const route=[(await d.cursor()).offset];
    for(const [name,n] of [['ArrowLeft',37],['ArrowRight',39]]){
      await d.press(name,name,n);await d.idle();route.push((await d.cursor()).offset);
    }
    note('caret-'+label,{route});assert.deepEqual(route,[2,3,2]);
    const end=sample.indexOf(' kPa');
    await d.select(p,p,1,end);await d.idle();
    const forward=await c.evaluate('('+copy+')()');
    await d.select(p,p,1,end,true);await d.idle();
    const backward=await c.evaluate('('+copy+')()');
    note('copy-'+label,{forward,backward});
    assert.equal(forward,sample.slice(1,end));assert.equal(backward,forward);
    await c.shot('selected-'+label);await history('撤销',depth);assert.deepEqual(await read(),before);
    await history('重做',++depth);assert.deepEqual(await read(),state);
  };
  await edit(0,'rtl');await edit(0,'ltr');await edit(1,'rtl');
  await t.pages('live');await t.reopen();await t.pages('reopened');
  assert.deepEqual(await read(),state);await inspect(0,'ltr','cold-left');await inspect(1,'rtl','cold-center');
  await c.shot('reopen');c.passed('UI-T087','FL-07');
}
