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
import test from 'node:test';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { environmentBonds } from './support/raster.mjs';
import { setup, save, sha, sample, out, parse, read } from './support/runtime.mjs';

const split='pdf-returned-split-glyphs-20261218-905db4c74954.pdf';
const compact='pdf-returned-narrow-cell-20261217-b914.pdf';
assert.equal(sha(sample(split)),'905db4c74954c07aeb72ffa33850e224264e42e00693c66e1c61cd5800bc2207');
assert.equal(sha(sample(compact)),'ab3233707d609eaabefe7a6325c535d028dbfb48885017339ccca1ae9e54006a');
const options={page:1,order:'drawing'};
const measurements=entries=>entries.map(({text,x,y,width,height})=>[text,...[x,y,width,height].map(v=>Number(v.toFixed(4)))]);
const replace=(target,text,flow='preserve-position')=>({operation:'replaceText',pageNumber:1,target,text,flow});

test('PDF-K00-011 a three-operand word is one AST match with three independent editable spans',()=>setup(async({send,open,query})=>{
  const {id,path}=await open(split);
  const initial=await send('document.status',{id});
  const response=await query(id,'search',{query:'RAY'});
  const text=(await query(id,'text',options)).items;
  assert.equal(response.items.length,1);
  const [match]=response.items;
  const {page,range,parts}=match;
  assert.equal(page,1);
  assert.deepEqual(range,[6,0,8,1]);
  assert.deepEqual(parts.map(part=>part.text),['R','A','Y']);
  assert.equal(new Set(parts.map(part=>JSON.stringify([part.origin.operatorIndex,part.origin.textOperandIndex]))).size,3);
  const edits=[];
  for(const [index,part] of parts.entries()) {
    const source=text.find(item=>item.astSelection?.nodeId===part.selection.nodeId &&
      item.astSelection.textOperandIndex===part.selection.textOperandIndex);
    assert.ok(source && source.editTarget);
    assert.deepEqual(part.editTarget,source.editTarget);
    assert.deepEqual([part.start,part.end,part.source],[0,1,'native']);
    assert.equal(part.selection.revision,response.revision);
    assert.deepEqual(part.bounds,[source.x,source.y,source.width,source.height]);
    const state=await send('document.status',{id});
    const projected=await send('document.preview',{id,view:'pdf-edit-plan',revision:state.revision,edit:replace(part.editTarget,'I')});
    assert.equal(projected.content.changed,true);
    assert.equal(projected.content.canCompile,true);
    edits.push({index,proposed:'I',affectedPages:projected.content.affectedPages});
    assert.equal((await query(id,'search',{query:'RAY'})).items.length,1);
  }
  assert.deepEqual(await send('document.status',{id}),initial);
  assert.deepEqual(readFileSync(path),sample(split));
  save('split-search',{split,digest:sha(sample(split)),match,edits});
}));

test('PDF-K00-012 compact text keeps all non-target positions on undo, redo and strict reopen',()=>setup(async({send,open,query,tool})=>{
  const {id,path}=await open(compact);
  const status=()=>send('document.status',{id});
  const items=async key=>(await query(key,'text',options)).items;
  const before=await items(id),initial=await status();
  const index=before.findIndex(x=>x.text==='D');
  assert.ok(index>=0);
  const target=before[index].editTarget,original=measurements(before);
  const view=(await send('document.preview',{id,view:'workbench',page:1,textHitGeometry:true})).content.pages[0];
  const block=view.textBlocks.find(row=>row.id===target.nodeId);
  assert.equal(block.text,'DAY');
  assert.equal(block.preserveGlyphPositions,true);
  assert.equal(block.canEditInlineRanges,true);
  const pieces=view.textItems.filter(row=>row.textBlockId===block.id);
  assert.deepEqual(pieces.map(row=>[row.editTarget.textOperandIndex,row.textBlockStart,row.text]),
    [[0,0,'D'],[1,1,'A'],[2,2,'Y']]);
  assert.ok(!view.textBlocks.some(row=>row.text==='Plain BOLD Italic' && row.preserveGlyphPositions));
  const blocked=[];
  for(const flow of ['preserve-position','inline']) {
    await assert.rejects(send('document.pdfEdit',{id,revision:initial.revision,edit:replace(target,'M',flow)}),error=>{
      const c=error.conflict;
      assert.equal(error.code,'PDF_TEXT_COLLISION');
      assert.equal(c.page,1);
      if(flow==='inline'){
        assert.deepEqual([c.start,c.end,c.obstacle.kind],[2,3,'相邻文字']);
        assert.ok(c.line[1][0]>c.obstacle.quad[0][0]);
      }else{
        assert.deepEqual([c.start,c.end,c.firstOverflow],[0,1,0]);
        assert.ok(Math.abs(c.required-8.33)<.01 && Math.abs(c.available-7.22)<.01 && Math.abs(c.excess-1.11)<.01);
      }
      blocked.push({flow,reason:error.message,code:error.code,details:c});
      return true;
    });
    assert.deepEqual(await status(),initial);
    assert.deepEqual(measurements(await items(id)),original);
    assert.deepEqual(readFileSync(path),sample(compact));
  }
  await tool('document_edit',{id,revision:initial.revision,edit:replace(target,'I')});
  const edited=measurements(await items(id));
  const expected=structuredClone(original);
  expected[index][0]='I';expected[index][3]=2.78;
  assert.deepEqual(edited,expected);
  await send('document.command',{id,direction:'undo'});
  assert.deepEqual(measurements(await items(id)),original);
  await send('document.command',{id,direction:'redo'});
  assert.deepEqual(measurements(await items(id)),expected);
  await tool('document_save',{id,revision:(await status()).revision});
  const bytes=readFileSync(path);
  writeFileSync(join(out,'same-position.pdf'),bytes);
  await send('document.discard',{id});
  const raw=parse(bytes,{repairPageTree:false});
  const reopened=read(raw,{scope:'text',...options},{environmentBonds}).items;
  const fallback=tree=>measurements(read(tree,{scope:'text',...options}).items);
  const originalWithoutFonts=fallback(parse(sample(compact),{repairPageTree:false}));
  originalWithoutFonts[index][0]='I';originalWithoutFonts[index][3]=2.78;
  assert.deepEqual(fallback(raw),originalWithoutFonts);
  assert.deepEqual(measurements(reopened),expected);
  const other=await send('document.open',{path,editor:true});
  await send('document.mode',{id:other.id,edit:true});
  const fresh=await items(other.id);
  assert.deepEqual(measurements(fresh),expected);
  const changed=fresh[index].editTarget,revision=(await send('document.status',{id:other.id})).revision;
  assert.ok(changed);
  await send('document.pdfEdit',{id:other.id,revision,edit:replace(changed,'i')});
  assert.equal((await items(other.id))[index].text,'i');
  await send('document.command',{id:other.id,direction:'undo'});
  assert.deepEqual(measurements(await items(other.id)),expected);
  assert.deepEqual(readFileSync(path),bytes);
  save('compact-width',{compact,source:sha(sample(compact)),block,pieces,blocked,original,edited,
    undo:true,redo:true,reopened:measurements(reopened),editedAgain:'i',saved:sha(bytes)});
}));
