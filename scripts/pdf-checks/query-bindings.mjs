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
import { join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { setup, sample, sha, save, out } from './support/runtime.mjs';

const canal='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const styles='pdf-ui-visual-native-backgrounds-20261210.pdf';
const vertical='pdf-core-mokrew-k097-vertical-punctuation-20261214-30f6.pdf';
const review='pdf-18-annotation-review-and-measurement.pdf';
const rounded=values=>values.map(x=>Number(x.toFixed(3)));
const handle=({documentId,revision,nodeId})=>({documentId,revision,nodeId});

test('PDF-KQ-003/006 keep one live operand binding across selection, node, stream, unsaved text and reopen',()=>setup(async({open,query,send,tool})=>{
  const {id,path}=await open(canal);
  const status=()=>send('document.status',{id});
  async function inspect(key,word) {
    const rows=await query(key,'text',{page:1});
    const run=rows.items.find(x=>x.text==='UPPER '+word+' TIDE LOWER');
    assert.ok(run);
    const location=handle(run.astSelection);
    const operation=await query(key,'node',{handle:location});
    const stream=await query(key,'content-stream',{objectNumber:7,generationNumber:0,page:1});
    assert.equal(operation.node.operator,'Tj');
    assert.deepEqual(operation.node.operands,[run.text]);
    assert.equal(operation.node.index,run.contentSource.operatorIndex);
    assert.deepEqual(operation.node.editTarget,run.editTarget);
    assert.deepEqual(operation.node.handle,location);
    assert.deepEqual(stream.nodes[operation.node.index],operation.node);
    assert.equal(rows.revision,operation.revision);
    assert.equal(run.editTarget.revision,rows.revision);
    assert.deepEqual(operation.ref,{kind:'ref',objectNumber:7,generationNumber:0});
    return {text:run.text,location,node:operation.node,source:run.contentSource};
  }
  const source=await inspect(id,'RED');
  assert.equal(source.node.index,19);
  assert.deepEqual(source.node.sourceSpan,{start:188,end:213});
  const hit=(await query(id,'search',{query:'RED',page:1})).items.find(m=>m.parts[0].selection.nodeId===source.location.nodeId);
  const selected=hit.parts[0];
  assert.deepEqual(rounded(selected.rect),[68.122,214,97.676,228]);
  assert.deepEqual([selected.selection.start,selected.selection.end],[6,9]);
  assert.deepEqual(handle(selected.selection),source.location);
  const replacement={operation:'replaceText',pageNumber:1,target:source.node.editTarget,
    replacements:[{start:selected.start,end:selected.end,text:'RID'}]};
  await tool('document_edit',{id,revision:(await status()).revision,edit:replacement});
  const unsaved=await inspect(id,'RID');
  assert.notEqual(unsaved.location.revision,source.location.revision);
  assert.equal((await status()).dirty,true);
  await assert.rejects(query(id,'node',{handle:source.location}),/失效|重新定位/u);
  const savedView=await tool('document_read',{path,pdf:{scope:'text',page:1}});
  assert.ok(savedView.content.items.some(x=>x.text===source.text));
  assert.deepEqual(readFileSync(path),sample(canal));
  await send('document.command',{id,direction:'undo'});
  assert.equal((await inspect(id,'RED')).text,source.text);
  await send('document.command',{id,direction:'redo'});
  assert.equal((await inspect(id,'RID')).text,unsaved.text);
  await tool('document_save',{id,revision:(await status()).revision});
  const changed=readFileSync(path);
  await send('document.discard',{id});
  const fresh=await send('document.open',{path,editor:true});
  await send('document.mode',{id:fresh.id,edit:true});
  const reopened=await inspect(fresh.id,'RID');
  await assert.rejects(query(fresh.id,'node',{handle:unsaved.location}),/失效|重新定位/u);
  writeFileSync(join(out,'bound-text.pdf'),changed);
  save('bound-text',{canal,digest:sha(sample(canal)),source,selected,unsaved,reopened,saved:sha(changed)});
}));

test('PDF-KQ-008 partial search hits keep the selected glyphs, style boundaries, rotation and vertical origin',()=>setup(async({open,query,send})=>{
  const {id,path}=await open(styles);
  const initial=await send('document.status',{id});
  const matches=await query(id,'search',{query:'Plain BOLD'});
  assert.equal(matches.items.length,1);
  const [hit]=matches.items;
  assert.equal(hit.page,1);
  assert.deepEqual(hit.parts.map(p=>[p.text,p.selection.start,p.selection.end,p.origin.streamReference,
    p.origin.operatorIndex,p.style.fontSize,rounded(p.rect)]),[
    ['Plain ',0,6,[11,0],24,20,[50,264,100.02,284]],
    ['BOLD',0,4,[11,0],28,23,[100.02,264,165.179,287]],
  ]);
  for(const part of hit.parts) {
    const result=await query(id,'node',{handle:handle(part.selection)});
    assert.deepEqual(result.node.editTarget,part.editTarget);
    assert.equal(result.node.operands[0].slice(part.start,part.end),part.text);
  }
  assert.equal(hit.parts[0].end+hit.parts[1].end,'Plain BOLD'.length);
  const turned=(await query(id,'search',{query:'type',page:1})).items[0].parts[0];
  assert.deepEqual([turned.selection.start,turned.selection.end],[5,9]);
  assert.deepEqual(rounded(turned.bounds),[355.287,112.615,47.288,23]);
  assert.deepEqual(rounded(turned.rect),[343.441,112.615,395.821,156.685]);
  assert.deepEqual(await send('document.status',{id}),initial);
  assert.deepEqual(readFileSync(path),sample(styles));
  const column=await open(vertical);
  const glyph=(await query(column.id,'search',{query:'月',page:1})).items[0].parts[0];
  assert.deepEqual(glyph.rect,[268,300,300,332]);
  assert.deepEqual([glyph.selection.start,glyph.selection.end],[1,2]);
  assert.deepEqual(readFileSync(column.path),sample(vertical));
  save('bound-search',{styles,digest:sha(sample(styles)),vertical,verticalDigest:sha(sample(vertical)),hit,turned,glyph});
}));

test('PDF-KQ-011 reply state and appearance resolve to the right page and parent after saving',()=>setup(async({open,query,send,tool})=>{
  const {id,path}=await open(review);
  const rows=async(key,page=1)=>(await query(key,'annotations',{page})).items.map(item=>item.annotation);
  const status=()=>send('document.status',{id});
  const before=await rows(id),other=await rows(id,2),parent=before[0];
  const label='Local delivery';
  const add={operation:'addReplyAnnotation',pageNumber:1,parentAnnotationId:parent.id,text:label,
    x:170,y:580,width:20,height:20,replyType:'R',authorName:'Local reviewer'};
  await tool('document_edit',{id,revision:(await status()).revision,edit:add});
  const notes=await rows(id),reply=notes.find(item=>item.contents===label);
  assert.deepEqual([reply.inReplyToRef,reply.replyType,reply.pageNumber,reply.ref],[parent.ref,'R',1,'19:0']);
  await send('document.command',{id,direction:'undo'});assert.deepEqual(await rows(id),before);
  await send('document.command',{id,direction:'redo'});assert.deepEqual(await rows(id),notes);
  await tool('document_edit',{id,revision:(await status()).revision,edit:{
    operation:'setAnnotationState',pageNumber:1,annotationId:reply.id,stateModel:'Review',state:'Completed'}});
  async function verify(key){
    const all=await rows(key);
    assert.deepEqual(all.slice(0,2),before);
    assert.equal(all.length,3);
    const saved=all.at(-1);
    assert.deepEqual([saved.inReplyToRef,saved.ref,saved.stateModel,saved.state],[parent.ref,reply.ref,'Review','Completed']);
    const [appearance]=saved.appearance.normal;
    assert.equal(appearance.subtype,'Form');
    assert.equal(appearance.ref,'20:0');
    assert.deepEqual(saved.appearance,reply.appearance);
    const source=await query(key,'object',{objectNumber:20,path:['dictionary','Subtype']});
    assert.equal(source.value.kind,'stream');
    assert.equal(source.value.dictionary.entries.Subtype.value,'Form');
    assert.deepEqual(await rows(key,2),other);
    return saved;
  }
  const changed=await verify(id);
  await send('document.command',{id,direction:'undo'});assert.deepEqual(await rows(id),notes);
  await send('document.command',{id,direction:'redo'});assert.deepEqual(await verify(id),changed);
  assert.deepEqual(readFileSync(path),sample(review));
  await tool('document_save',{id,revision:(await status()).revision});
  const bytes=readFileSync(path);
  await send('document.discard',{id});
  const fresh=await send('document.open',{path,editor:true});
  const saved=await verify(fresh.id);
  writeFileSync(join(out,'bound-reply.pdf'),bytes);
  save('bound-reply',{review,digest:sha(sample(review)),parent,reply,changed,saved,savedDigest:sha(bytes)});
}));
