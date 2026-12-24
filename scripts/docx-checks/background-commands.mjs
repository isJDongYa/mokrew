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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {source,sha,kind,select,setup,clean,xmlPart,open} from '../docx-session-command.mjs';
const document='docx-01-operations-handbook.docx';
const sourceBytes=readFileSync(join(source,document));
const shared=unzipSync(sourceBytes)['word/media/image1.png'];
const other=readFileSync(join(source,'docx-72-berth-route.png'));
const operation=(bytes,tile=false)=>kind('setPageBackground',{color:bytes?'#FFE7D1':null,image:bytes?{
  base64:Buffer.from(bytes).toString('base64'),mimeType:'image/png',tile,fileName:'fill.png',
}:null});
const media=bytes=>Object.entries(unzipSync(bytes)).filter(([k])=>k.startsWith('word/media/')).map(([,buf])=>sha(buf)).sort();
const view=word=>clean({background:word.pageBackground,picture:word.pageBackgroundImage});
const check=async({w,ui,overview})=>{
  const item=view(w);
  assert.deepEqual(view(ui),item);assert.deepEqual(view(overview),item);
  return item;
};
for(const [label,before,payload,tile] of [
  ['share',null,shared,false],['change',shared,other,true],['retile',other,other,true],
  ['keep',shared,null,false],['remove',other,null,false],
]){
  select('L039','D008',label,seed=>{
    if(before)setup(seed,operation(before));
    const command=operation(payload,tile);
    const invalid=operation(other,true);
    return {command,archive:true,parts:false,read:check,invalid:[
      {...invalid,gradient:{angle:0,endColor:'ABCDEF'}},
      {...invalid,image:{...invalid.image,mimeType:'image/gif'}},
      {...invalid,image:{...invalid.image,base64:'AAAA'}},
      {...invalid,image:{...invalid.image,tile:7}},
    ],verify(a,b){
      assert.equal(!!b.value.picture,!!payload);
      if(payload){assert.equal(b.value.picture.tile,tile);assert.equal(b.value.background,'FFE7D1')}
      else assert.equal(b.value.background,undefined);
      return {before:a.value,after:b.value};
    },inspect(disk){
      const expected=[sha(shared)];if(payload===other)expected.push(sha(other));
      assert.deepEqual(media(disk),expected.sort());
      const xml=xmlPart(disk,'word/document.xml'),links=xmlPart(disk,'word/_rels/document.xml.rels');
      assert.equal((links.match(/\/image"/gu)??[]).length,expected.length);
      const body=xml.match(/<a:blip\b[^>]*?r:embed="([^"]+)"/u)?.[1];
      const fill=xml.match(/<v:fill\b[^>]*?r:id="([^"]+)"/u)?.[1];assert.ok(body);
      assert.equal(!!fill,!!payload);
      if(payload)assert.equal(fill===body,payload===shared);
      return {body,fill,expected};
    }};
  });
}
select('L039','D008','preserve',()=>({
  command:kind('setPageBackground',{color:'#C4EAF7'}),invalid:[operation(null),operation(other)],
  archive:true,read:check,verify(a,b){
    assert.equal(b.value.background,'C4EAF7');
    assert.deepEqual(a.value.picture,b.value.picture);
    return b.value;
  },inspect(disk,original){
    assert.deepEqual(media(disk),media(original));
    assert.match(xmlPart(disk,'word/document.xml'),/x:caption="native artwork"/u);
    return {retained:true};
  },
}),bytes=>{
  const seed=open(document,bytes);
  try{
    setup(seed,operation(shared));
    const zip=unzipSync(seed.serialize());
    const part='word/document.xml';
    zip[part]=strToU8(strFromU8(zip[part]).replace('<v:fill ','<v:fill xmlns:x="urn:extra-paint" x:caption="native artwork" '));
    return zipSync(zip);
  }finally{seed.close()}
});
