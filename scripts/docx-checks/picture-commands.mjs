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
import {source,sha,kind,select,setup,clean,xmlPart,missing} from '../docx-session-command.mjs';

const bitmap=readFileSync(join(source,'docx-72-berth-route.png'));
const image=(paragraphId,name,width,height)=>kind('insertImage',{paragraphId,offset:2,width,height,fileName:name,
  mimeType:'image/png',base64:bitmap.toString('base64'),alt:name});
const props=(drawingId,values)=>kind('setImageProperties',{drawingId,...values});
const fields=['drawingId','alt','placement','width','height','crop','lockAspect','resourceId','anchor'];
const view=image=>clean(Object.fromEntries(fields.map(k=>[k,image[k]])));
const pictures=word=>word.blocks.flatMap(block=>block.runs??[]).flatMap(run=>run.image?.resourceId?[view(run.image)]:[]);
async function read({w,ui,query}) {
  const ast=pictures(w);
  assert.deepEqual(pictures(ui),ast);
  const rows=(await query('drawings',{limit:50})).items.filter(item=>item.resourceId);
  const items=[];
  for (const {id} of rows) items.push(view((await query('drawings',{id})).item));
  assert.deepEqual(items,ast);
  return items;
}
const media=bytes=>Object.entries(unzipSync(bytes)).filter(([path])=>path.startsWith('word/media/')).map(([path,data])=>[path,sha(data)]).sort();
const stream=(after,before)=>{
  const values=media(after);
  assert.deepEqual(values,media(before));
  return {values};
};
const first='route-original.png',again='route-copy.png';
for(const [label,name]of [['same-name',first],['new-name',again]]){
  select('WC-071','D067',label,(s,w)=>{
    setup(s,image(w.blocks[0].id,first,63,29));
    const command=image(w.blocks[1].id,name,117,42);
    return {archive:true,command,invalid:[{...command,paragraphId:missing},{...command,base64:''}],read,
      verify(a,b){
        assert.equal(a.value.length,1);
        const [left,right]=b.value;
        assert.deepEqual(left,a.value[0]);assert.notEqual(left.drawingId,right.drawingId);
        assert.equal(left.resourceId,right.resourceId);assert.equal(right.alt,name);
        const sizes=b.value.map(p=>[p.width,p.height]);assert.deepEqual(sizes,[[63,29],[117,42]]);
        return {sizes,path:left.resourceId};
      },
      inspect(after,before) {
        const {values}=stream(after,before),matches=values.filter(([,hash])=>hash===sha(bitmap));
        assert.equal(matches.length,1);
        const xml=xmlPart(after,'word/document.xml');
        const refs=[...xml.matchAll(/<a:blip\b[^>]*?r:embed="([^"]+)"/gu)].map(m=>m[1]);
        assert.equal(refs.length,2);assert.equal(refs[0],refs[1]);
        const links=xmlPart(after,'word/_rels/document.xml.rels');
        assert.equal(links.split('Target="media/'+first+'"').length,2);
        return {matches,refs};
      }};
  });
}
for(const label of ['external','other-type']){
  const rel='word/_rels/document.xml.rels',types='[Content_Types].xml',path='word/media/'+first;
  select('WC-071','D067',label,(s,w)=>{
    const command=image(w.blocks[0].id,first,35,19);
    return {archive:true,parts:false,command,invalid:[{...command,offset:999999}],read,verify(a,b){
      assert.equal(a.value.length,0);assert.equal(b.value.length,1);
      const item=b.value[0];assert.ok(item.resourceId?.startsWith('word/media/'));
      assert.equal(item.resourceId===path,label==='external');
      return {label,path:item.resourceId};
    },inspect(after,before){
      const next=media(after);assert.deepEqual(media(before),[[path,sha(bitmap)]]);
      assert.equal(next.length,label==='external'?1:2);assert.ok(next.every(([,digest])=>digest===sha(bitmap)));
      if(label==='external'){
        assert.match(xmlPart(after,rel),/Id="preserved"[^>]*TargetMode="External"/u);
        assert.doesNotMatch(xmlPart(after,'word/document.xml'),/r:embed="preserved"/u);
        assert.equal(xmlPart(after,rel).split('Target="media/'+first+'"').length,3);
      }else assert.match(xmlPart(after,types),/PartName="\/word\/media\/route-original.png" ContentType="application\/octet-stream"/u);
      return {next};
    }};
  },bytes=>{
    const entries=unzipSync(bytes);
    entries[path]=bitmap;
    entries[types]=strToU8(strFromU8(entries[types]).replace('</Types>',
      '<Override PartName="/'+path+'" ContentType="'+(label==='external'?'image/png':'application/octet-stream')+'"/></Types>'));
    if(label==='external') entries[rel]=strToU8(strFromU8(entries[rel]).replace('</Relationships>',
      '<Relationship Id="preserved" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/'+first+'" TargetMode="External"/></Relationships>'));
    return zipSync(entries);
  });
}
for(const [label,values] of [
  ['crop',{crop:{left:14,top:7,right:23,bottom:5}}],
  ['ratio',{lockAspect:true}],
  ['alternative',{alt:'北岸航线 · Route <A> & B'}],
]){
  select('WC-073','D116',label,(s,w)=>{
    setup(s,{...image(w.blocks[0].id,first,90,40),lockAspect:false});
    const target=pictures(s.ast().word)[0].drawingId,command=props(target,values);
    return {archive:true,command,invalid:[{...command,drawingId:'missing'},props(target,{crop:{left:80,right:90}})],read,
      verify(a,b){
        assert.deepEqual(b.value,[{...a.value[0],...values}]);
        const group=word=>word.blocks.find(x=>x.drawingKind==='shape-group').group;
        assert.deepEqual(clean(group(b.w)),clean(group(a.w)));
        return {values,path:b.value[0].resourceId};
      },inspect:stream};
  });
}
const stack=items=>[false,true].map(behind=>items.filter(p=>p.anchor.behindText===behind)
  .sort((a,b)=>a.anchor.relativeHeight-b.anchor.relativeHeight).map(p=>p.drawingId));
for(const [label,direction] of [['switch'],['raise','forward'],['lower','backward']]) {
  select('WC-075','D035',label,s=>{
    if(direction)setup(s,props('3',{behindText:true}));
    const command=direction?kind('shiftImageLayer',{drawingId:direction==='forward'?'3':'5',direction,peerIds:['1','2','3','4','5']}):props('3',{behindText:true});
    const invalid=[{...command,drawingId:'unused'},direction?{...command,direction:'across'}:{...command,behindText:2}];
    return {archive:true,command,invalid,read,verify(a,b){
      const initial=stack(a.value),final=stack(b.value);
      assert.deepEqual(initial,direction?[['1','2','4'],['3','5']]:[['1','2','3','4'],['5']]);
      assert.deepEqual(final,[['1','2','4'],direction?['5','3']:['3','5']]);
      for(const [i,pic] of a.value.entries()){
        const expected=structuredClone(pic);
        if(direction&&['3','5'].includes(pic.drawingId))expected.anchor.relativeHeight=pic.drawingId==='3'?999:200;
        if(!direction&&pic.drawingId==='3')expected.anchor.behindText=true;
        assert.deepEqual(b.value[i],expected);
      }
      return {initial,final};
    },inspect:stream};
  });
}
