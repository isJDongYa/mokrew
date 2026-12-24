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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {select,setup,open,clean,missing} from '../docx-session-command.mjs';

const key='contents-gallery',main='word/document.xml';
const insert={kind:'word.insertHeadingContents',manual:true};
const plain={kind:insert.kind,depth:1,contentsOptions:{pages:false,hyperlinks:true}};
const remove=t=>({kind:'word.updateHeadingContents',scope:'remove',tableId:t.id});
const tables=w=>[...w.contentsTables??[],...w.manualContents??[]];
const labels=(w,t)=>t.paragraphIds.map(id=>w.blocks.find(b=>b.id===id)?.text);
const contents=w=>tables(w).map(t=>({id:t.id,startParagraphId:t.startParagraphId,
  paragraphCount:t.paragraphIds.length,page:!!t.page,manual:!!t.manual,locked:!!t.locked}));
const read=({w,ui,overview})=>{
  const index=contents(w);assert.deepEqual(contents(ui),index);
  assert.deepEqual(overview.contents?.items??[],index);assert.equal(overview.contents?.total??0,index.length);
  return clean({index,blocks:w.blocks.map(b=>[b.text,b.styleId,b.paragraphFormat?.pageBreakBefore])});
};
const without=(w,t)=>w.blocks.filter(b=>!t.ownerParagraphIds.includes(b.id)).map(b=>[b.text,b.styleId]);
const original=w=>w.blocks.map(b=>[b.text,b.styleId]);
const inspect=bytes=>{
  const xml=strFromU8(unzipSync(bytes)[main]);
  const manual=(xml.match(/mokrew\.contents\.manual\./gu)??[]).length;
  const fields=(xml.match(/<w:instrText[^>]*>\s*TOC\s/gu)??[]).length;
  return {manual,fields};
};

for(const page of [true,false]){
  select(key,'D008',page?'page':'inline',(_,w)=>{
    const target=w.blocks[4],command={...insert,before:true,afterParagraphId:target.id,...(page?{contentsPage:'simple',language:'en'}:{})};
    const prefix=page?'Heading ':'标题 ';
    return {read,command,archive:true,invalid:[
      {...command,before:1},{...command,afterParagraphId:missing},{...command,manual:1},
      {...command,contentsPage:'other'},{...command,depth:1},{...command,afterParagraphId:undefined},
      {kind:'word.writeHeadingContents',manual:true,rows:[]}],
      verify(a,b){
        const [t]=b.w.manualContents;
        assert.equal(t.page,page);assert.equal(t.locked,false);
        assert.equal(t.ownerParagraphIds.length,page?5:3);
        const rows=labels(b.w,t);
        assert.deepEqual(rows,[1,2,3].map(i=>prefix+i+'\t'+i));
        assert.deepEqual(without(b.w,t),original(a.w));
        assert.equal(b.w.blocks[4+t.ownerParagraphIds.length].id,target.id);
        return {page,rows,columns:t.paragraphIds.length};
      },
      inspect(bytes){const result=inspect(bytes);assert.deepEqual(result,{manual:1,fields:0});return result},
    };
  });
}
for(const manual of [false,true]){
  select(key,'D008',manual?'delete-manual':'delete-field',(s,w)=>{
    setup(s,{...insert,contentsPage:'classic',afterParagraphId:w.blocks[4].id});
    setup(s,{...plain,afterParagraphId:w.blocks[13].id});
    const initial=s.ast().word,victim=manual?initial.manualContents[0]:initial.contentsTables[0];
    const command=remove(victim),other=manual?initial.contentsTables[0]:initial.manualContents[0];
    return {read,command,archive:true,invalid:[
      {...command,manual},{...command,scope:'invalid'},{...command,tableId:'missing'},
      {...insert,afterParagraphId:victim.startParagraphId},
      {kind:'word.updateHeadingContents',tableId:initial.manualContents[0].id,scope:'all'}],
      verify(a,b){
        assert.equal(tables(b.w).length,1);assert.equal(tables(b.w)[0].id,other.id);
        assert.deepEqual(labels(b.w,tables(b.w)[0]),labels(a.w,other));
        assert.deepEqual(without(a.w,victim),original(b.w));
        return {removed:victim.manual?'manual':'field',preserved:labels(b.w,other)};
      },
      inspect(bytes){const result=inspect(bytes);assert.deepEqual(result,{manual:+!manual,fields:+manual});return result},
    };
  });
}

function variant(mode){
  return bytes=>{
    const s=open('contents.docx',bytes);
    try{
      const w=s.ast().word,manual=['tail','boundary','extra'].includes(mode);
      setup(s,{...(manual?insert:plain),afterParagraphId:w.blocks[4].id,...(manual?{contentsPage:'classic'}:{})});
      const parts=unzipSync(s.serialize());
      const original=strFromU8(parts[main]);
      const inject='<w:r><w:t>保留</w:t></w:r>';
      const result={
        tail:()=>original.replace('</w:p></w:sdtContent>',inject+'</w:p></w:sdtContent>'),
        boundary:()=>original.replace(/(<w:sdtContent>.*?<w:pageBreakBefore)[^>]*\/>/u,'$1 w:val="off"/>'),
        extra:()=>original.replace('</w:sdtContent>','<w:p>'+inject+'</w:p></w:sdtContent>'),
        locked:()=>original.replace(/<w:tag w:val="mokrew\.contents\.field\.inline"\/>/u,'<w:lock w:val="sdtContentLocked"/>'),
        imported:()=>original.replace(/<w:tag w:val="mokrew\.contents\.field\.inline"\/>/u,''),
        prefix:()=>original.replace(/<w:fldChar w:fldCharType="begin"/u,'<w:t>保留</w:t>$&'),
        suffix:()=>original.replace(/<w:fldChar w:fldCharType="end"\/>/u,'$&<w:t>保留</w:t>'),
      }[mode]();
      assert.notEqual(result,original,mode);
      parts[main]=strToU8(result);
      return Buffer.from(zipSync(parts,{level:2,mtime:new Date(2026,0,1)}));
    }finally{s.close()}
  };
}

for(const mode of ['tail','boundary','extra','locked','prefix','suffix','imported']){
  select(key,'D008',mode,(_,w)=>{
    const t=tables(w)[0];assert.ok(t);assert.equal(tables(w).length,1);
    if(mode==='imported')return {
      read,command:remove(t),archive:true,invalid:[{...remove(t),tableId:missing}],
      verify(a,b){
        assert.equal(tables(b.w).length,0);assert.deepEqual(without(a.w,t),original(b.w));
        return {removed:'imported field'};
      },
      inspect(bytes){const result=inspect(bytes);assert.deepEqual(result,{manual:0,fields:0});return result},
    };
    if(!['prefix','suffix'].includes(mode))assert.equal(t.locked,true);
    const head=w.blocks[0];
    return {read,archive:true,invalid:[remove(t)],
      command:{kind:'word.setParagraph',paragraphId:head.id,runs:[{text:'独立修改'}]},
      verify(a,b){
        assert.equal(b.w.blocks[0].text,'独立修改');assert.deepEqual(a.value.index,b.value.index);
        assert.deepEqual(a.value.blocks.slice(1),b.value.blocks.slice(1));
        return {preserved:mode};
      },
      inspect(bytes,before){
        const wrapper=v=>strFromU8(unzipSync(v)[main]).match(/<w:sdt>.*?<\/w:sdt>/u)[0];
        assert.equal(wrapper(bytes),wrapper(before));return {preserved:true};
      },
    };
  },variant(mode));
}
