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
import { sha as digest } from './pdf-edit-cycle.mjs';

const csv=Buffer.from('Dock,Mass\nSouth,93\n');
const first='embedded-file:8:0:UF';
const mirror='embedded-file:14:0:UF';
const capture=async(query,ctx)=>{
  const {catalogResources:{collection}}=await ctx.view();
  const thumb=async p=>p.thumbnailResourceId ? digest(await ctx.resource(p.thumbnailResourceId)) : undefined;
  const attachments=[];
  for(const p of (await query('attachments')).items){
    const data=await ctx.resource(p.resourceId);
    assert.equal(data.length,p.size);
    attachments.push({...p,sha:digest(data),thumbnail:await thumb(p)});
  }
  for(const folder of collection?.folders??[])folder.thumbnail=await thumb(folder);
  return {attachments,collection};
};
const attachment=(s,id)=>s.attachments.find(p=>p.id===id);
const except=(s,id)=>s.attachments.filter(p=>p.id!==id);
const folder=(s,id)=>s.collection.folders.find(f=>f.id===id);
const preview=ctx=>ctx.sample('picture-57-clearwater.png').toString('base64');
const basic={file:44,capture};
const folderSet={file:'folders',capture};
export const cases=[
  {id:'KM4-010',...basic,edit:{operation:'addAttachment',filename:'manifest.csv',
    contentType:'text/csv',dataBase64:csv.toString('base64'),association:'Data'},
    verify(a,b) {
      assert.equal(a.attachments.length,b.attachments.length+1);
      const items=a.attachments.filter(p=>p.filename==='manifest.csv');
      assert.equal(items.length,2);
      assert.deepEqual(attachment(a,first),attachment(b,first));
      const extra=items.find(p=>p.id!==first);
      assert.equal(extra.sha,digest(csv));
      assert.notEqual(extra.sha,attachment(a,first).sha);
      assert.deepEqual(extra.associations.map(p=>p.scope),['document']);
      assert.deepEqual(except(a,extra.id),b.attachments);
    }},
  {id:'KM4-011',...basic,edit:{operation:'deleteAttachment',attachmentId:mirror},
    verify(a,b,{ast}) {
      assert.deepEqual(attachment(b,mirror).associations.map(p=>p.scope),['document']);
      assert.deepEqual(a.attachments,except(b,mirror));
      assert.deepEqual(a.pages,b.pages);
      if(ast){
        const af=ast.model.resolve(ast.model.catalog.entries.AF);
        assert.ok(af.every(ref=>ref.objectNumber!==14));
      }
    }},
  {id:'KM4-011-collection',...folderSet,
    edit:b=>({operation:'deleteAttachment',attachmentId:b.attachments[0].id}),
    verify(a,b) {
      assert.equal(b.collection.initialDocument,'<1>soundings.csv');
      assert.equal(a.collection.initialDocument,undefined);
      assert.deepEqual(a.collection.folders,b.collection.folders);
      assert.deepEqual(a.attachments,[]);
    }},
  {id:'KM4-012',file:'collections',capture,
    edit:b=>({operation:'setAttachmentCollectionValues',attachmentId:b.attachments[0].id,
      values:[{key:'Subject',value:'测深试验'}]}),
    verify(a,b) {
      const [item,next]=a.attachments;
      assert.equal(item.collectionFields[0].value,'测深试验');
      assert.equal(item.collectionFields[0].type,'S');
      assert.equal(item.sha,b.attachments[0].sha);
      assert.deepEqual(item.collectionFields[1],b.attachments[0].collectionFields[1]);
      assert.deepEqual(a.collection.sort.map(f=>f.key),['Series','Subject']);
      assert.deepEqual(a.collection,b.collection);
      assert.deepEqual(next,b.attachments[1]);
    }},
  {id:'KM4-013',...basic,
    edit:(_,ctx)=>({operation:'setAttachmentThumbnail',attachmentId:first,dataBase64:preview(ctx)}),
    verify(a,b) {
      const target=attachment(a,first);
      assert.ok(target.thumbnail);
      assert.notEqual(target.thumbnail,target.sha);
      assert.equal(target.sha,attachment(b,first).sha);
      assert.deepEqual(except(a,first),except(b,first));
    }},
  {id:'KM4-014',...folderSet,
    edit:(_,ctx)=>({operation:'setCollectionFolderThumbnail',folderId:0,dataBase64:preview(ctx)}),
    verify(a,b) {
      assert.ok(folder(a,0).thumbnail);
      assert.notEqual(folder(a,0).thumbnail,folder(b,0).thumbnail);
      assert.deepEqual(a.collection.folders.slice(1),b.collection.folders.slice(1));
      assert.deepEqual(a.attachments,b.attachments);
    }},
  {id:'KM4-015',...folderSet,
    edit:{operation:'setCollectionFolderValues',folderId:1,values:[{key:'Team',value:'东组'},{key:'Reading',value:13}]},
    verify(a,b){
      assert.deepEqual(folder(a,1).collectionFields.map(f=>[f.type,f.value]),[['S','东组'],['N',13]]);
      const hierarchy=s=>s.collection.folders.map(f=>[f.id,f.parentId,f.name,f.thumbnail]);
      assert.deepEqual(hierarchy(a),hierarchy(b));
      assert.deepEqual(a.attachments,b.attachments);
    }},
  {id:'KM4-016',...basic,
    edit:{operation:'updateAttachment',attachmentId:mirror,filename:'水深记录.csv'},
    verify(a,b) {
      assert.deepEqual(attachment(a,mirror),{...attachment(b,mirror),filename:'水深记录.csv'});
      assert.deepEqual(except(a,mirror),except(b,mirror));
      assert.deepEqual(a.pages,b.pages);
    }},
];
