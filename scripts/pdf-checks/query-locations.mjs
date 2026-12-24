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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { out, setup, sha, sample, save, read, parse } from './support/runtime.mjs';

const labels='pdf-09-page-organization.pdf',boxes='pdf-02-page-boxes-rotation-labels.pdf';
const forms='pdf-14-form-tree-and-validation.pdf',links='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const syntax='pdf-36-lexical-objects-and-extensions.pdf',photos='pdf-57-canal-shared-image-occurrences.pdf';
const restricted='pdf-34-calibration-packet-protection.pdf';
const at=(matrix,x,y)=>[matrix[0]*x+matrix[2]*y+matrix[4],matrix[1]*x+matrix[3]*y+matrix[5]];
const versions=value=>({id:value.origin.id,documentId:value.documentId,revision:value.revision,
  version:value.origin.revision,snapshot:sha(Buffer.from(value.snapshot))});
async function run(ctx) {
  const {send,query,tool,project}=ctx;
  const limited=join(project,'restricted.pdf');
  writeFileSync(limited,sample(restricted));
  const {id:locked}=await send('document.open',{path:limited,password:'synthetic-reader-34',editor:true});
  const status=async id=>(await send('document.status',{id})).revision;
  const edit=async(id,edit)=>tool('document_edit',{id,revision:await status(id),edit});
  async function list(id,scope,options={}) {
    const whole=await query(id,scope,options);
    assert.equal(whole.origin.id,id);
    assert.equal(whole.origin.revision,await status(id));
    const values=data=>data.items??data.pages??data.section.items;
    const joined=[];
    let cursor,pages=0;
    do {
      const part=await query(id,scope,{...options,limit:1,...(cursor?{cursor}:{})});
      assert.deepEqual(versions(part),versions(whole));
      assert.ok(values(part).length<=1);
      if(part.section) assert.equal(part.section.offset,joined.length);
      joined.push(...values(part));
      pages++;
      cursor=part.nextCursor;
      assert.ok(pages<=Math.max(values(whole).length,1));
    } while(cursor);
    assert.deepEqual(joined,values(whole));
    return whole;
  }
  async function denied(id,scope,options,other) {
    await assert.rejects(query(locked,scope,options),/权限/u);
    const here=await query(id,scope,options);
    const wrong=(await query(other,'overview',{limit:1})).snapshot;
    assert.notEqual(wrong,here.snapshot);
    await assert.rejects(query(id,scope,{...options,snapshot:wrong}),/快照/u);
    await assert.rejects(query(id,scope,{...options,snapshot:here.snapshot+'old'}),/快照/u);
  }
  async function round(opened,operation,tag,inspect) {
    const {id,path}=opened,original=readFileSync(path);
    const before=await inspect(id,false);
    await edit(id,operation);
    const after=await inspect(id,true);
    assert.notEqual(before.revision,after.revision);
    assert.notEqual(before.snapshot,after.snapshot);
    await assert.rejects(query(id,tag.scope,{...tag.selector,snapshot:before.snapshot}),/快照/u);
    await send('document.command',{id,direction:'undo'});
    const undone=await inspect(id,false);
    assert.notEqual(undone.snapshot,before.snapshot);
    await send('document.command',{id,direction:'redo'});
    const redone=await inspect(id,true);
    assert.notEqual(redone.snapshot,after.snapshot);
    assert.deepEqual(readFileSync(path),original);
    await send('document.save',{id});
    await send('document.discard',{id});
    const disk=readFileSync(path);
    assert.deepEqual(disk.subarray(0,original.length),original);
    writeFileSync(join(out,tag.scope+'.pdf'),disk);
    const reopened=(await send('document.open',{path,editor:true})).id;
    const fresh=await inspect(reopened,true);
    assert.notEqual(fresh.documentId,after.documentId);
    save(tag.scope,{input:sha(original),output:sha(disk),verified:tag.proof,
      history:[before,after,undone,redone,fresh].map(versions)});
    return reopened;
  }
  return {edit,list,denied,round};
}

test('PDF-KQ-001/002 address the current labelled page and reproduce both coordinate transforms',()=>setup(async ctx=>{
  const {query}=ctx,{list,denied,round}=await run(ctx);
  const book=await ctx.open(labels),sheet=await ctx.open(boxes);
  await denied(book.id,'overview',{},sheet.id);
  await denied(sheet.id,'page',{page:2},book.id);
  const overview={scope:'overview',proof:[]};
  await round(book,{operation:'insertBlankPage',position:2,width:480,height:280},overview,async(id,added)=>{
    const view=await list(id,'overview');
    const expected=added?['i','ii','iii','DIVIDER','CAL-8','CAL-9','CAL-10']:['i','ii','DIVIDER','CAL-8','CAL-9','CAL-10'];
    assert.equal(view.pageCount,expected.length);
    assert.deepEqual(view.pages.map(page=>page.label),expected);
    assert.equal(new Set(view.pages.map(p=>p.pageId)).size,view.pageCount);
    const record=view.pages[1];
    const byId=await query(id,'page',{pageId:record.pageId});
    const byLabel=await query(id,'page',{label:record.label});
    const byHandle=await query(id,'node',{handle:byId.handle});
    assert.equal(byId.page,2);
    assert.equal(byLabel.pageId,record.pageId);
    assert.equal(byHandle.node.page,2);
    assert.deepEqual(byId.handle,byLabel.handle);
    if(added) assert.deepEqual([byId.width,byId.height],[480,280]);
    overview.proof.push(view.pages.map(p=>[p.page,p.label,p.pageId]));
    return view;
  });
  const crop=[23,19,723,519],geometry={scope:'page',selector:{page:2},proof:[]};
  await round(sheet,{operation:'setPageGeometry',pageNumber:2,rotation:270,cropBox:crop},geometry,async(id,edited)=>{
    const result=await query(id,'page',{page:2});
    const page=await query(id,'page',{label:'NB-7'});
    const byId=await query(id,'page',{pageId:result.pageId});
    assert.deepEqual(result,page);
    assert.deepEqual(result,byId);
    assert.equal(page.rotation,edited?270:90);
    const {userToPage,pageToUser,origin,unit}=page.coordinates;
    assert.deepEqual([origin,unit],['bottom-left','pt']);
    assert.deepEqual(page.boxes.CropBox.rect,edited?crop:[0,0,841.8898,595.2756]);
    assert.deepEqual([page.width,page.height],edited?[500,700]:[595.2756,841.8898]);
    if(edited) assert.deepEqual(userToPage,[0,1,-1,0,519,-23]);
    const [l,b,r,t]=page.boxes.CropBox.rect;
    const corners=[[l,b],[l,t],[r,b],[r,t]],mapped=corners.map(([x,y])=>at(userToPage,x,y));
    assert.deepEqual(mapped,edited?[[500,0],[0,0],[500,700],[0,700]]:
      [[0,841.8898],[595.2756,841.8898],[0,0],[595.2756,0]]);
    assert.deepEqual(mapped.map(([x,y])=>at(pageToUser,x,y)),corners);
    await assert.rejects(query(id,'page',{page:2,label:'NB-7'}),/一种/u);
    await assert.rejects(query(id,'page',{pageId:'missing'}),/未找到/u);
    geometry.proof.push({pageId:page.pageId,boxes:page.boxes,rotation:page.rotation,coordinates:page.coordinates,corners,mapped});
    return page;
  });
}));

test('PDF-KQ-004/010 generation-aware paths, byte provenance and shared definition with separate occurrences',()=>setup(async ctx=>{
  const {query}=ctx,{list,denied}=await run(ctx);
  const file=await ctx.open(syntax),picture=await ctx.open(photos);
  await denied(file.id,'object',{objectNumber:9,path:['data']},picture.id);
  await denied(picture.id,'objects',{page:1},file.id);
  const dictionary=await list(file.id,'object',{objectNumber:8,path:[]});
  assert.ok(dictionary.section.items.some(item=>item.key==='Harbor Call#'));
  const items=await list(file.id,'object',{objectNumber:8,path:['Array']});
  const link=items.section.items[4];
  assert.deepEqual(link,{kind:'ref',objectNumber:7,generationNumber:3});
  await assert.rejects(query(file.id,'object',{objectNumber:7,generationNumber:0,path:['Font']}),/不存在|失效/u);
  await assert.rejects(query(file.id,'object',{objectNumber:8,path:['Array',4,'Font']}),/路径/u);
  const font=await query(file.id,'object',{objectNumber:7,generationNumber:3,path:['Font','F1']});
  assert.deepEqual(font.section.items,[{kind:'ref',objectNumber:6,generationNumber:0}]);
  await assert.rejects(query(file.id,'object',{objectNumber:8,path:['Array',2],offset:1}),/游标/u);
  const eof=read(parse(sample(syntax)),{scope:'object',objectNumber:8,path:['Array',2],offset:1});
  assert.deepEqual(eof.section.items,[]);
  const stream=await list(file.id,'object',{objectNumber:9,path:['data']});
  const part=await query(file.id,'object',{objectNumber:9,path:['data'],limit:4});
  assert.ok(part.nextCursor);
  const area=await query(file.id,'object',{objectNumber:9,path:['data'],offset:4,limit:4,cursor:part.nextCursor});
  for(const entry of [stream,area]) {
    const {source,items}=entry.section;
    assert.equal(source.space,'encoded-stream');
    assert.equal(source.start,entry.section.offset);
    assert.equal(source.end-source.start,items.length);
    assert.deepEqual(Buffer.from(items),sample(syntax).subarray(source.fileSpan.start,source.fileSpan.end));
  }
  save('object',{input:sha(sample(syntax)),version:versions(dictionary),keys:dictionary.section.items.map(e=>e.key),
    path:items.section,font:font.section,encoded:stream.section.source,part:area.section.source});
  const objects=await list(picture.id,'objects',{page:1}),images=objects.items.filter(item=>item.type==='image');
  assert.ok(images.length>=2);
  const [first,second]=images;
  assert.deepEqual(first.definitionHandle,second.definitionHandle);
  assert.equal(first.definitionHandle.nodeId,'pdf:object:7:0');
  assert.notDeepEqual(first.occurrenceHandle,second.occurrenceHandle);
  assert.notEqual(first.occurrenceId,second.occurrenceId);
  assert.notEqual(first.item.instanceKey,second.item.instanceKey);
  assert.notDeepEqual(first.rect,second.rect);
  const definition=await query(picture.id,'node',{handle:second.definitionHandle});
  assert.equal(definition.node.value.kind,'stream');
  const proof=[];
  for (const item of [first,second]) {
    const operation=await query(picture.id,'node',{handle:item.occurrenceHandle});
    assert.equal(operation.node.operator,'Do');
    assert.equal(operation.node.nodeId,item.item.astSelection.nodeId);
    await assert.rejects(query(file.id,'node',{handle:item.occurrenceHandle}),/失效/u);
    proof.push({index:operation.node.index,operator:operation.node.operator,definition:item.definitionHandle,
      occurrence:item.occurrenceHandle,instance:item.item.instanceKey,rect:item.rect});
  }
  save('objects',{input:sha(sample(photos)),version:versions(objects),proof});
}));

test('PDF-KQ-012/013 shared radio state and destination identity follow editing, undo, redo and reopen',()=>setup(async ctx=>{
  const {query}=ctx,{edit,list,denied,round}=await run(ctx);
  const form=await ctx.open(forms),book=await ctx.open(links);
  await denied(form.id,'fields',{},book.id);
  await denied(book.id,'outline',{},form.id);
  const disk=await ctx.tool('document_read',{path:form.path,pdf:{scope:'fields'}});
  assert.equal(disk.content.items.length,7);
  assert.ok(disk.content.items.every(item=>item.writable===false));
  const fields={scope:'fields',proof:[]};
  await round(form,{operation:'setFormFieldValue',fieldName:'shift',value:'PM'},fields,async(id,edited)=>{
    const view=await list(id,'fields');
    const field=name=>view.items.find(item=>item.name===name);
    assert.equal(field('inspection').writeRestriction,'field-group');
    assert.equal(field('inspection.memo').writable,true);
    assert.equal(field('supervisor').writable,false);
    const radio=field('shift'),widgets=radio.widgets;
    assert.equal(radio.value,edited?'PM':'AM');
    assert.equal(radio.flags,49154);
    assert.equal(radio.writable,true);
    assert.equal(radio.editing,undefined);
    const explicit=(await query(id,'fields',{editHints:true})).items.find(item=>item.name==='shift');
    assert.ok(explicit.editing.actions.length);
    assert.deepEqual(widgets.map(w=>w.ref),['18:0','26:0']);
    assert.deepEqual(widgets.map(w=>w.parentRef),[radio.ref,radio.ref]);
    assert.deepEqual(widgets.map(w=>w.appearanceState),edited?['Off','PM']:['AM','Off']);
    assert.equal((await query(id,'node',{handle:radio.handle})).node.nodeId,'pdf:object:25:0');
    fields.proof.push({name:radio.name,value:radio.value,writable:radio.writable,
      widgets:widgets.map(w=>[w.ref,w.parentRef,w.appearanceState]),target:radio.handle});
    return view;
  });
  assert.equal((await query(book.id,'outline')).items.length,0);
  for(const [title,pageNumber] of [['Gate',3],['Quay',2]])
    await edit(book.id,{operation:'addOutlineItem',title,pageNumber,parentOutlineId:null});
  const outline={scope:'outline',proof:[]};
  await round(book,{operation:'movePage',pageNumber:3,position:1},outline,async(id,moved)=>{
    const view=await list(id,'outline');
    assert.equal(view.items.length,2);
    for(const [title,pageRef,pageNumber] of [['Gate','5:0',moved?1:3],['Quay','4:0',moved?3:2]]) {
      const entry=view.items.find(item=>item.title===title);
      assert.equal(entry.pageRef,pageRef);
      assert.equal(entry.pageNumber,pageNumber);
      assert.equal(entry.pageId,'pdf:page:'+pageRef);
      assert.equal(entry.pageHandle.nodeId,entry.pageId);
      const target=await query(id,'node',{handle:entry.pageHandle});
      assert.equal(target.node.page,pageNumber);
      assert.equal((await query(id,'node',{handle:entry.handle})).node.nodeId,'pdf:object:'+entry.ref);
    }
    outline.proof.push(view.items);
    return view;
  });
}));
