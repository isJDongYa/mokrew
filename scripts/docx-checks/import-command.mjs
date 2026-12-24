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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {source,sha,setup,set,kind,select,open} from '../docx-session-command.mjs';

const sources=[
  ['docx-72-berth-route.png','cdd75718e10c60486a29a81e39794471e56050cf981a59af715a19fdb1c93849'],
  ['docx-87-fallback-certificate.png','4a22ae4bb7146ec23ee176a7552b15a3051bcb027116f750174ff467c55cf444'],
];
const pictures=w=>w.blocks.flatMap(p=>p.runs?.filter(r=>r.image).map(r=>r.image)??[]);
const make=(s,i)=>{
  const w=s.ast().word,p=w.blocks[3];
  const [name,hash]=sources[i],bytes=readFileSync(join(source,name));assert.equal(sha(bytes),hash);
  setup(s,set(p,i?'Source operator':'Destination owner'));
  setup(s,kind('insertBookmark',{name:'Station',startParagraphId:p.id,endParagraphId:p.id,startOffset:1,endOffset:5}));
  setup(s,kind('insertImage',{paragraphId:w.blocks[4].id,offset:1,width:33,height:21,fileName:'Photo.png',mimeType:'image/png',base64:bytes.toString('base64')}));
};
const sourceImage='word/media/Photo.png',targetImage='word/media/import-'+sources[1][1].slice(0,32)+'.png';
select('WC-163','D011','same-names',(target,w)=>{
  const input=open('source.docx',target.serialize());
  let bytes;
  try{
    make(input,1);make(target,0);
    assert.equal(pictures(input.ast().word)[0].resourceId,sourceImage);
    assert.equal(pictures(target.ast().word)[0].resourceId,sourceImage);
    bytes=Buffer.from(input.serialize());
  }finally{input.close()}
  const command=kind('insertDocumentContent',{base64:bytes.toString('base64')});
  return {command,invalid:[{...command,base64:Buffer.from('Not a DOCX').toString('base64')}],
    parts:['[Content_Types].xml','word/_rels/document.xml.rels','word/document.xml',targetImage,'word/numbering.xml','word/styles.xml'],
    read:async({w,ui,query})=>{
      const blocks=(await query('body',{limit:100})).items;
      const bookmarks=(await query('bookmarks',{limit:10})).items;
      assert.deepEqual(blocks.map(v=>v.type),w.blocks.map(v=>v.type));
      assert.deepEqual(bookmarks.map(m=>m.name),w.bookmarks.map(m=>m.name));
      assert.deepEqual(pictures(ui).map(p=>p.resourceId),pictures(w).map(p=>p.resourceId));
      return {blocks:blocks.map(b=>[b.preview,b.styleId]),names:bookmarks.map(m=>m.name)};
    },verify(a,b){
      const n=a.w.blocks.length,list=b.w.blocks;
      assert.equal(list.length,n*2);
      assert.equal(new Set(list.map(b=>b.id??b.drawingId)).size,list.length);
      assert.equal(list[3].text,'Destination owner');assert.equal(list[n+3].text,'Source operator');
      assert.equal(list[0].styleId,'Title');assert.match(list[n].styleId,/^Import/);
      assert.ok(b.w.styles.some(x=>x.id===list[n].styleId));
      assert.equal(b.w.styles.find(x=>x.id==='Title').name,a.w.styles.find(x=>x.id==='Title').name);
      const [initial,copy]=b.w.bookmarks;
      assert.equal(initial.name,'Station');assert.match(copy.name,/^_Import/);assert.notEqual(initial.id,copy.id);
      for(const [i,m]of [initial,copy].entries()){
        assert.equal(m.startParagraphId,list[i*n+3].id);assert.equal(m.endParagraphId,m.startParagraphId);
        assert.deepEqual([m.startOffset,m.endOffset],[1,5]);
      }
      const images=pictures(b.w);
      assert.notEqual(images[0].drawingId,images[1].drawingId);
      assert.deepEqual(images.map(p=>p.resourceId),[sourceImage,targetImage]);
      return {prior:n,current:list.length,styles:[list[0].styleId,list[n].styleId],bookmarks:[initial.id,copy.id],media:[sourceImage,targetImage]};
    },inspect(disk){
      const parts=unzipSync(disk);
      assert.equal(sha(parts[sourceImage]),sources[0][1]);assert.equal(sha(parts[targetImage]),sources[1][1]);
      const dest=open('edited.docx',disk),original=open('original.docx',bytes);
      try{
        const p=dest.ast().word.blocks.find(b=>b.text==='Source operator');
        setup(dest,set(p,'Changed copy'));
        assert.equal(original.ast().word.blocks[3].text,'Source operator');
        assert.equal(sha(original.serialize()),sha(bytes));assert.equal(dest.ast().word.blocks[3].text,'Destination owner');
        return {source:sha(bytes),media:sources,independentEdit:true};
      }finally{dest.close();original.close()}
    }};
});
