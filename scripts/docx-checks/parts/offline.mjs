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
import { installed } from '../../document-check.mjs';
// Run under Node's permission model with filesystem access scoped to the
// source tree, the fixture directory and the requested output. No network.
import assert from 'node:assert/strict';
import {unzipSync,strToU8,strFromU8} from 'fflate';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {act,roundtrip,edit,main,nodes,at,attr,tree,sha,record,sample,parsed,pack,exact,out} from './fixture.mjs';
const { renderWordPicture } = await installed('growth.document.docx/dist/ui/word-picture.js');
assert.equal(process.permission?.has('net'),false,'Run with --permission and filesystem access only');
const base=sample('docx-01-operations-handbook.docx'),picture='word/media/image1.png',parts=unzipSync(base);
const png=parts[picture],rels='word/_rels/document.xml.rels',credit='word/media/source.txt';
const a='http://schemas.openxmlformats.org/drawingml/2006/main',r='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const video='http://schemas.microsoft.com/office/word/2012/wordprocessingDrawing';
const embed='http://schemas.microsoft.com/office/word/2020/oembed';
const attribution='http://schemas.microsoft.com/office/drawing/2016/11/main';
const link='http://schemas.microsoft.com/office/drawing/2021/scriptlink';
const url='https://example.invalid/saved?name=Figure&n=2';
const live='http://schemas.microsoft.com/office/drawing/2021/livefeed';
const items=[
 [video,'webVideoPr',{embeddedHtml:'<div title="Trend">Local & static</div>',h:'360',w:'640'}],
 [embed,'oembed',{oEmbedUrl:url,mediaType:'video',picLocksAutoForOEmbed:'true'}],
 [link,'scriptLink',{val:'https://example.invalid/description?item=1&n=3'}],
 [attribution,'picAttrSrcUrl',{'r:id':'sourcePage'}],
 [live,'liveFeedProps',{}],
];
const escape=s=>s.replaceAll('&','&amp;').replaceAll('"','&quot;').replaceAll('<','&lt;').replaceAll('>','&gt;');
const uri=(ns)=>ns===video?'{C809E66F-F1BF-436E-b5F7-EEA9579F0CBA}':ns;
function specimen(ns,tag,props){
 const entries={...parts};
 if(ns===attribution){
   entries[credit]=strToU8(url);
   entries[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',
    '<Relationship Id="sourcePage" Type="urn:fixture:attribution" Target="media/source.txt"/></Relationships>'));
   entries['[Content_Types].xml']=strToU8(strFromU8(parts['[Content_Types].xml']).replace('</Types>',
     '<Override PartName="/'+credit+'" ContentType="text/plain"/></Types>'));
 }
 return edit(pack(entries),main,root=>{
   const attributes=Object.entries(props).map(([k,v])=>k+'="'+escape(v)+'"').join(' ');
   const body=ns===live?'<x:backgroundProps><x:Blur/></x:backgroundProps>':'';
   const ext='<a:extLst xmlns:a="'+a+'" xmlns:r="'+r+'"><a:ext uri="'+uri(ns)+'"><x:'+tag+' xmlns:x="'+ns+'" '+attributes+'>'+body+'</x:'+tag+'></a:ext></a:extLst>';
   const host=ns===link||ns===live?at(root,'docPr'):at(root,'blip',a);
   host.children.push(at(parsed(ext),'extLst',a));
 });
}
function plainPicture(img){
 const before=globalThis.document;
 const el=tag=>({tag,style:{},children:[],append(...nodes){this.children.push(...nodes)}});
 const image={...el('img'),src:img.resourceId};
 try{
   globalThis.document={createElement(tag){assert.equal(tag,'span');return el(tag)}};
   const f=renderWordPicture(img,image);
   assert.equal(f.children.length,1);assert.equal(f.children[0].children.length,1);
   assert.strictEqual(f.children[0].children[0],image);
   assert.equal(image.src,picture);assert.doesNotMatch(JSON.stringify(f),/example\.invalid|Local & static/);
   return [f.style.width,f.style.height];
 }finally{if(before===undefined)delete globalThis.document;else globalThis.document=before}
}
const attempts=[];
const fetchBefore=globalThis.fetch;
globalThis.fetch=()=>{attempts.push('fetch');throw new Error('Only local PNG resources allowed')};
const rows=[];
try{
 for(const [ns,tag,props] of items){
  const bytes=specimen(ns,tag,props),witness=unzipSync(bytes);
  let digest;
  const inspect=ast=>{
    const xml=tree(ast),host=ns===link||ns===live?at(xml,'docPr'):at(xml,'blip',a);
    const ext=nodes(host,'ext',a).find(n=>attr(n,'uri')?.value===uri(ns));
    assert.ok(ext);assert.equal(nodes(xml,tag,ns).length,1);
    const node=at(ext,tag,ns);
    if(ns===live)assert.equal(nodes(at(node,'backgroundProps',ns),'Blur',ns).length,1);
    for(const [k,v] of Object.entries(props))assert.equal(k==='r:id'?attr(node,'id',r).value:attr(node,k).value,v);
    const image=ast.word.blocks.flatMap(b=>b.runs??[]).map(r=>r.image).find(i=>i?.drawingId==='1');
    assert.equal(image.resourceId,picture);assert.equal(image.relationshipId,'rId10');
    assert.doesNotMatch(JSON.stringify(image),/example\.invalid|Local & static/);
    return {bounds:plainPicture(image),description:sha(JSON.stringify(exact(ext))),preview:sha(png)};
  };
  rows.push(roundtrip('offline-'+tag,bytes,s=>{
    const prior=inspect(s.ast());digest=prior.description;
    const projection=s.read({scope:'drawings',id:'1'}).word.item;
    assert.equal(projection.resourceId,picture);
    assert.doesNotMatch(JSON.stringify(projection),/example\.invalid|Local & static/);
    act(s,{kind:'word.setImageProperties',drawingId:'1',width:230,height:95});
    return {base:sha(base),prior,ns,tag,uri:uri(ns),descriptor:props,net:process.permission.has('net')};
  },(ast,saved,cold)=>{
    const current=inspect(ast);
    assert.deepEqual(current.bounds,['230pt','95pt']);
    assert.equal(current.description,digest);
    if(cold){
     const zip=unzipSync(saved);assert.deepEqual(zip[picture],png);assert.deepEqual(exact(at(parsed(strFromU8(zip[rels])),'Relationships')),
       exact(at(parsed(strFromU8(witness[rels])),'Relationships')));
     if(ns===attribution)assert.equal(strFromU8(zip[credit]),url);
    }
    assert.deepEqual(attempts,[]);
    return {...current,fetch:attempts.length,...(ns===attribution?{source:url}:{})};
  }));
 }
}finally{globalThis.fetch=fetchBefore}
writeFileSync(join(out,'preview.png'),png);
record('offline',rows);
