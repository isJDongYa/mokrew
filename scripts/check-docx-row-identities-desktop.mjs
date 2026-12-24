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
import {open} from './check-docx-story-paper-desktop.mjs';
import {files,identitySample,source} from './docx-row-identity-sample.mjs';
export {files};
const valid=id=>/^[0-7][\da-f]{7}$/iu.test(id)&&id!=='00000000';
const tables=w=>w.blocks.filter(b=>b.type==='table');
const rows=w=>tables(w).flatMap(t=>t.rows);
const first=r=>r.cells[0].blocks[0];
const selector=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
async function verify(c,collision){
  const key=collision?'row-conflict':'row-copy';
  const t=await open(c,files[0],key,identitySample(collision));
  const {word,clickGlyph,typing}=t.d;
  const header=t.word.blocks[0],table=t.word.blocks[1],row=table.rows[1],para=first(row);
  assert.equal(para.id,'word:para:'+source);
  const apply=command=>t.edit(()=>t.test.edit(command));
  const read=async stage=>{
    const model=await word();
    const grid=await t.test.read({scope:'table',id:table.id,limit:8});
    const p=await t.test.read({scope:'paragraph',id:para.id});
    const ids=grid.items.map(r=>({id:r.id,paraId:r.paraId,textId:r.textId,cell:r.cells[0].id,paragraph:r.cells[0].firstBlock.id}));
    t.log(stage,{ids,paraId:p.paraId,version:p.textId,text:p.text,body:model.blocks.map(b=>[b.type,b.id,b.listMarker?.text])});
    assert.equal(p.paraId,source);
    assert.equal(ids[1].id,row.id);assert.equal(ids[1].paraId,'70600002');
    assert.equal(ids[1].paragraph,p.id);assert.equal(ids[1].cell,row.cells[0].id);
    assert.equal(model.blocks[0].id,header.id);
    if(stage!=='initial'){
      assert.notEqual(ids[0].paraId,source);
      if(!collision)assert.equal(ids[0].paraId,'70600001');
    }
    return {model,ids,p};
  };
  const original=await read('initial');
  assert.equal(original.ids[0].paraId===source,collision);
  const prior=await t.d.status();
  const reserved='word:para:'+row.paraId;
  await assert.rejects(t.test.edit({kind:'word.splitParagraph',paragraphId:header.id,newParagraphId:reserved,
    beforeRuns:[{text:'South reach'}],afterRuns:[{text:'inspection boundaries'}]}),/already exists/u);
  const after=await t.d.status();
  assert.equal(after.cursor,prior.cursor);assert.equal(after.revision,prior.revision);
  t.log('reject occupied row ID',{reserved,revision:after.revision,cursor:after.cursor});
  await apply({kind:'word.reorderTableBand',tableId:table.id,axis:'row',fromId:row.id,toId:table.rows[2].id,copy:true,position:'after'});
  const added=await read('duplicate row');
  assert.equal(added.ids.length,4);
  const copy=added.ids[3];
  assert.ok(valid(copy.paraId));assert.notEqual(copy.paraId,row.paraId);
  assert.ok(!copy.textId);assert.notEqual(copy.paragraph,para.id);
  await apply({kind:'word.splitTable',tableId:table.id,rowId:copy.id});
  const split=await read('split at copied row');
  assert.equal(tables(split.model)[1].rows[0].id,copy.id);
  assert.equal(first(tables(split.model)[1].rows[0]).id,copy.paragraph);
  await apply({kind:'word.pasteTable',tableId:table.id,afterParagraphId:t.word.blocks.at(-2).id});
  const pasted=await read('duplicate original table');
  assert.equal(tables(pasted.model).length,5);
  const duplicate=tables(pasted.model)[3];
  assert.equal(first(duplicate.rows[1]).text,para.text);
  await apply({kind:'word.splitParagraph',paragraphId:header.id,beforeRuns:[{text:'South reach'}],afterRuns:[{text:'inspection boundaries'}]});
  const second=(await word()).blocks[1];
  await apply({kind:'word.editList',action:'set',scope:'selected',listType:'number',startParagraphId:header.id,endParagraphId:second.id});
  await apply({kind:'word.setRunFormat',paragraphId:para.id,startOffset:0,endOffset:4,format:{color:'#114488'}});
  const formatted=await read('split, renumber and format');
  assert.deepEqual(formatted.model.blocks.slice(0,2).map(b=>b.listMarker.text),['1.','2.']);
  assert.equal(formatted.p.textId,para.textId);assert.equal(formatted.ids[1].textId,row.textId);
  const check=async(stage,changed)=>{
    const {model,ids,p}=await read(stage);
    assert.equal(p.text,(changed?'QA ':'')+para.text);
    assert.equal(p.textId!==para.textId,changed);assert.equal(ids[1].textId!==row.textId,changed);
    assert.ok(valid(p.textId)&&valid(ids[1].textId));
    assert.equal(ids[2].textId,table.rows[2].textId);
    const all=rows(model);
    for(const property of ['id','paraId'])assert.equal(new Set(all.map(b=>b[property])).size,all.length);
    assert.equal(first(all.find(r=>r.id===copy.id)).text,para.text);
    assert.equal(first(all.find(r=>r.id===duplicate.rows[1].id)).text,para.text);
    return [p.textId,ids[1].textId,ids[0].paraId];
  };
  await c.shot(key+'-split');
  await t.edit(async()=>{await clickGlyph(selector(para.id),0);await typing('QA ')});
  const versions=await check('edit original',true);
  await t.round(async(stage,n)=>{const v=await check(stage,n===1);if(n===1)assert.deepEqual(v,versions)});
  const {b}=await t.save();
  assert.deepEqual(await check('reopen',true),versions);
  const xml=strFromU8(b['word/document.xml']);
  const native=[...xml.matchAll(/<w:(?:p|tr)\b[^>]*>/gu)].map(m=>m[0]);
  const paraIds=native.flatMap(tag=>[...tag.matchAll(/w14:paraId="([^"]+)"/gu)].map(m=>m[1].toUpperCase()));
  assert.ok(paraIds.every(valid));
  assert.equal(new Set(paraIds).size,paraIds.length);
  for(const tag of native.filter(x=>x.includes('w14:textId='))){
    assert.ok(valid(tag.match(/w14:textId="([^"]+)"/u)[1]));assert.match(tag,/w14:paraId=/u);
  }
  assert.match(xml,/<w:p\b[^>]*mkid:id="E0000000"/u);assert.match(xml,/mc:Ignorable="[^"]*\bw14\b[^"]*"/u);
  assert.match(xml,/mc:Ignorable="[^"]*\bmkid\b[^"]*"/u);
  t.log('native IDs',{paraIds,owners:native.length});
  await clickGlyph(selector(copy.paragraph),2);await c.shot(key+'-reopened');c.passed('HX-09');
}
export const rowConflict=c=>verify(c,true);
export const rowCopy=c=>verify(c,false);
