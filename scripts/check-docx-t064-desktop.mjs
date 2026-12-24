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
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t064Fixtures=['docx-19-operating-procedures-numbering.docx'];
const [name]=t064Fixtures;
const action='.document-ribbon:not([hidden]) button[aria-label="多级编号"]';
const gallery='.overlay-layer .word-numbering-menu';
const chapter=gallery+' button[aria-label="章节条编号"]';
const paragraph=b=>'.document-body .office-page p[data-paragraph="'+b.id+'"]';
const hash=file=>createHash('sha256').update(readFileSync(file)).digest('hex');
const group=(w,start)=>w.blocks.slice(start,start===4?12:27);
const outline=(w,start)=>group(w,start).map(b=>({
  text:b.text,style:b.styleId,id:b.numberingId,level:b.numberingLevel,
  marker:b.listMarker?.text,counters:b.listMarker?.fieldCounters,
  pattern:b.numberingDefinition?.levelText,indent:b.paragraphFormat?.leftIndent,hanging:b.paragraphFormat?.hangingIndent,
}));
const key=(w,start)=>JSON.stringify(outline(w,start));
function visual(ids) {
  return ids.map(id=>{
    const p=document.querySelector('.document-body .office-page p[data-paragraph="'+id+'"]');
    const marker=p?.querySelector('.word-list-marker');
    if (!marker) return;
    return {text:p.textContent,left:p.style.marginLeft,first:p.style.textIndent,
      label:marker.dataset.listMarker,drawn:getComputedStyle(marker,'::before').content,visible:marker.offsetWidth>0};
  });
}

export async function checkDocxT064(context) {
  const {resize, call, mouseClick, evaluate, ui, shot, until, saveDocument, reopenSavedOffice, project, mediaFixture, toggleMax, passed}=context;
  const {scenario,word,clickGlyph,observe,status,cursor,select,press,roundtrip,record}=localDocxDriver(context);
  const clipboard=await installMemoryClipboard(context);
  const click=async selector=>{await observe(selector);await mouseClick(selector)};
  const source=join(mediaFixture,'__echoink_document_fixtures__','docx',name),digest=hash(source);
  const expected=['第1章','第1.1节','第1.1.1条','第1.1.2条','第1.2节','第2章','第2.1节','第2.1.1条'];
  const examples=expected.slice(0,3);
  const evidence=[];
  const open=async start=>{
    const items=group(await word(),start);
    const first=paragraph(items[0]),last=paragraph(items.at(-1));
    await clickGlyph(first,2);
    await select(first,last,0,5,true);
    await click(action);
    await observe(chapter);
    await until(()=>evaluate('getComputedStyle('+ui(gallery)+').opacity==="1"'),'multilevel gallery ready');
    const samples=selector=>evaluate('Array.from('+ui(selector)+'.querySelectorAll(".word-numbering-preview"),r=>({label:r.textContent,pad:parseFloat(r.style.paddingInlineStart)}))');
    const rows=await samples(chapter);
    assert.deepEqual(rows.map(r=>r.label),examples);
    assert.ok(rows[0].pad<rows[1].pad && rows[1].pad<rows[2].pad);
    const decimal=await samples(gallery+' button[aria-label="多级编号"]');
    assert.deepEqual(decimal.map(r=>r.label),['1','1.1','1.1.1']);
    return rows;
  };
  const check=async(start,labels)=>{
    const model=await word(),items=outline(model,start);
    assert.deepEqual(items.map(d=>d.marker),labels);
    assert.ok(items[0].id && items.every(d=>d.id===items[0].id));
    const ids=group(model,start).map(b=>b.id);
    const result=await until(async()=>{
      const rows=await evaluate('('+visual.toString()+')('+JSON.stringify(ids)+')');
      return rows.every((r,i)=>r?.visible && r.label===labels[i]) && rows;
    },'paper chapter, section and article markers');
    for(const [i,item] of items.entries()) {
      const level=item.level,row=result[i];
      assert.ok([0,1,2].includes(level));
      assert.equal(item.pattern,['第%1章','第%1.%2节','第%1.%2.%3条'][level]);
      assert.equal(item.marker,'第'+item.counters.slice(0,level+1).join('.')+'章节条'[level]);
      // Draft note Alpha has a direct 7 pt left indent which overrides the level default.
      assert.equal(item.indent,start===24 && i===0 ? 7 : [36,60,84][level]);
      assert.equal(item.hanging,[36,42,48][level]);
      assert.equal(row.text,item.text);
      assert.equal(row.left,item.indent+'pt');
      assert.equal(row.first,-item.hanging+'pt');
      assert.equal(JSON.parse(row.drawn),item.marker);
    }
    return {items,paint:result};
  };
  const edit=async(title,start,action,labels)=>{
    const before=key(await word(),start), prior=(await status()).cursor;
    await action();
    await until(async()=>(await status()).cursor===prior+1,'one AST command for '+title);
    const changed=await check(start,labels),after=key(await word(),start);
    assert.notEqual(before,after);
    await shot('t064-'+title);
    await roundtrip(w=>key(w,start)===before,w=>key(w,start)===after);
    assert.deepEqual(await check(start,labels),changed);
    evidence.push({title,...changed});
  };
  const demote=async index=>{
    const b=(await word()).blocks[index],selector=paragraph(b);
    await clickGlyph(selector,2);
    await select(selector,selector,0,0);
    await until(async()=>{const c=await cursor();return c?.id===b.id && c.offset===0},'list item start');
    await press('Tab','Tab',9);
  };
  try {
    await resize(1860,1002);
    await scenario(name);
    assert.equal(hash(join(project,name)),digest);
    await click('.document-ribbon:not([hidden]) [data-office-tab=home]');
    const original=await word(),base=(await status()).cursor;
    assert.ok(group(original,4).every(b=>b.numberingId==='201'));
    assert.equal(original.blocks[24].paragraphFormat.leftIndent,7);
    const rows=await open(4);
    await shot('t064-gallery');
    await press('Escape','Escape',27);
    await until(()=>evaluate('!'+ui(gallery)),'close unchanged gallery');
    assert.equal((await status()).cursor,base);
    await open(4);
    await edit('existing',4,()=>click(chapter),expected);
    await open(4);
    await observe(chapter+'[aria-checked=true]');
    await shot('t064-active');
    await press('Escape','Escape',27);
    await until(()=>evaluate('!'+ui(gallery)),'close active gallery');
    const section=original.blocks[3],toggle='[data-word-paper-heading-toggle="'+section.id+'"]';
    const revision=(await status()).cursor,expanded=outline(await word(),4);
    const point=await clickGlyph(paragraph(section),3);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
    await until(()=>evaluate('getComputedStyle('+ui(toggle)+').opacity==="1"'),'heading disclosure');
    await click(toggle);
    await observe(toggle+'[aria-expanded=false]');
    await until(()=>evaluate('!'+ui(paragraph(original.blocks[4]))),'hide complete list');
    assert.deepEqual(outline(await word(),4),expanded);
    await shot('t064-folded');
    await click(toggle);
    await observe(toggle+'[aria-expanded=true]');
    await check(4,expected);
    assert.equal((await status()).cursor,revision);
    await shot('t064-expanded');
    await open(24);
    await edit('chapters',24,()=>click(chapter),['第1章','第2章','第3章']);
    await edit('section',24,()=>demote(25),['第1章','第1.1节','第2章']);
    await edit('second-section',24,()=>demote(26),['第1章','第1.1节','第1.2节']);
    await edit('article',24,()=>demote(26),examples);
    const before=await word();
    assert.notEqual(before.blocks[4].numberingId,before.blocks[24].numberingId);
    assert.equal(before.blocks[13].listMarker.text,'3.');
    await saveDocument();
    await reopenSavedOffice(name,'.office-page');
    const final=await word();
    for(const start of [4,24]) {
      assert.deepEqual(outline(final,start),outline(before,start));
      const id=final.blocks[start].numberingId;
      const levels=w=>w.numbering.instances.find(q=>q.id===id).levels;
      assert.deepEqual(levels(final),levels(before));
    }
    assert.deepEqual(final.blocks.map(b=>[b.text,b.styleId]),original.blocks.map(b=>[b.text,b.styleId]));
    // The unselected continuation gets its own start at 3. It no longer inherits the
    // old third-level counter from the eight paragraphs moved to the chapter list.
    assert.deepEqual(final.blocks[13].listMarker,{...original.blocks[13].listMarker,fieldCounters:[3]});
    assert.deepEqual(final.blocks[13].listMarker,before.blocks[13].listMarker);
    for(const index of [15,16,18,19,20,29,30]) assert.deepEqual(final.blocks[index].listMarker,original.blocks[index].listMarker);
    const existing=await check(4,expected);
    await shot('t064-reopen');
    await evaluate(ui(paragraph(final.blocks[24]))+'.scrollIntoView({block:"center"})');
    const authored=await check(24,examples);
    await shot('t064-reopen-authored');
    assert.equal(hash(source),digest);
    assert.deepEqual(await clipboard.read(),{});
    record('t064',name,{name,digest,rows,evidence,existing,authored});
    passed('DOCX-T-064');
    await toggleMax(false);
  } finally {await clipboard.dispose()}
}
