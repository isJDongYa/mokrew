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
import {commands} from './support/commands.mjs';

let preview;
const prepare=ctx=>{
  preview=async()=>{
    const {id}=await ctx.status();
    return (await ctx.env.send('document.preview',{id,view:'workbench',page:1})).content;
  };
};
const capture=async()=>{
  const {documentInfo,documentMetadata,documentLanguage,objectMetadata,outputIntents}=await preview();
  return {documentInfo,documentMetadata,documentLanguage,objectMetadata,outputIntents};
};
function unchanged(a,b) {
  for(const key of ['pages','documentLanguage','objectMetadata','outputIntents'])assert.deepEqual(a[key],b[key]);
  assert.equal(a.documentInfo.Author,'Harbor registry');
  assert.equal(a.documentMetadata.author,'North Pier team');
  assert.deepEqual(a.documentMetadata.declarations,b.documentMetadata.declarations);
}
const title='卸货记录 · A&B <一号>';
const edit={operation:'setMetadata',values:{Title:title},syncXmp:true};
commands('Synchronize selected Info fields and preserve independent catalog edits',[
  {id:'KM4-025',file:43,prepare,capture,edit,
   reject:()=>[[{...edit,syncXmp:1},/boolean/],[{...edit,values:{Title:'Bad\u0001XMP'}},/XMP|control/]],
   verify(a,b) {
     assert.equal(b.documentInfo.Title,'Formally distinct document info');
     assert.equal(b.documentMetadata.title,'Harbor XMP index');
     assert.equal(a.documentInfo.Title,title);
     assert.equal(a.documentMetadata.title,title);
     assert.notEqual(a.documentMetadata.ref,b.documentMetadata.ref);
     unchanged(a,b);
   },
   followup:()=>({operation:'setMetadata',values:{Title:'Info only'},syncXmp:false}),
   verifyFollowup(a){
     assert.equal(a.documentInfo.Title,'Info only');
     assert.equal(a.documentMetadata.title,title);
     assert.equal(a.objectMetadata[0].title,'Harbor XMP index');
   }},
  {id:'KM4-023',file:43,prepare,capture,edit:{operation:'setCatalogMetadata',xmp:{title,keywords:'码头 & 海关'}},
   verify(a,b){
     assert.deepEqual(a.documentInfo,b.documentInfo);
     assert.equal(a.documentMetadata.title,title);
     assert.equal(a.documentMetadata.keywords,'码头 & 海关');
     assert.equal(a.objectMetadata[0].title,'Harbor XMP index');
     unchanged(a,b);
   }}
]);
