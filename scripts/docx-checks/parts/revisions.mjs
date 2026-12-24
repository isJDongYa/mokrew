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
import {unzipSync,strToU8,strFromU8} from 'fflate';
import {scene,w,w14,main,open,act,append,roundtrip,edit,nodes,at,attr,tree,exact,drop,sha,record,pack,sample} from './fixture.mjs';
const rows=[];
const selected=process.env.MOKREW_DOCX_CASE;
const conflict=(id,name,child)=>'<w14:'+name+' w:id="'+id+'"'+(name.endsWith('End')?'':' w:author="C"')+
 (child===undefined?'/>':'>'+child+'</w14:'+name+'>');
if(!selected||selected==='conflict'){
const property='<w:p><w:pPr><w:rPr>'+conflict(1,'conflictDel')+conflict(2,'conflictIns')+'</w:rPr></w:pPr><w:r><w:t>mark</w:t></w:r></w:p>';
const nested=conflict(3,'conflictDel','<w:r><w:delText>old</w:delText></w:r>'+conflict(4,'conflictIns','<w:r><w:t>nested</w:t></w:r>'));
const added=conflict(5,'conflictIns','<w:r><w:t>new</w:t></w:r>');
const start=(id,kind)=>conflict(id,'customXmlConflict'+kind+'RangeStart');
const end=(id,kind)=>conflict(id,'customXmlConflict'+kind+'RangeEnd');
const text='<w:r><w:t>inner</w:t></w:r>';
const body=property+'<w:p>'+nested+added+'</w:p><w:p>'+start(6,'Del')+start(7,'Ins')+
 '<w:customXml w:element="label">'+text+'</w:customXml>'+end(7,'Ins')+end(6,'Del')+
 '<z:conflictIns w:id="999" w:author="Z">'+text+'</z:conflictIns></w:p><w:p>'+text+'</w:p>';
const bytes=scene(body);
const changes=ast=>ast.word.extensions.filter(e=>e.conflict);
const broken=edit(bytes,main,root=>{attr(at(root,'customXmlConflictDelRangeEnd',w14),'id').value='7'});
const bad=open('broken.docx',broken);
const warnings=changes(bad.ast()).filter(e=>e.conflict.problem).map(e=>[e.conflict.id,e.conflict.problem]);
assert.deepEqual(warnings,[['6','missing-end'],['7','missing-start']]);bad.close();
const shape=ast=>changes(ast).map(({parentName,name,conflict})=>[parentName,name,conflict.kind,conflict.action,conflict.id]);
const src=open('source.docx',bytes);
const sequence=shape(src.ast());
const digest=ast=>sha(JSON.stringify(nodes(tree(ast),'p',w).slice(0,3).map(n=>n.children.map(exact))));
const prior=digest(src.ast());src.close();
rows.push(roundtrip('conflict',bytes,s=>{append(s);return {warnings,negative:sha(broken),prior}},ast=>{
 const list=changes(ast);
 assert.deepEqual(list.map(e=>e.conflict.id),['1','2','3','4','5','6','7','7','6']);
 assert.deepEqual(list.map(e=>e.conflict.kind),['property','property','inline','inline','inline','customXml','customXml','customXml','customXml']);
 assert.deepEqual(list.map(e=>e.conflict.action),['delete','insert','delete','insert','insert','delete','insert','insert','delete']);
 assert.deepEqual(list.map(e=>e.parentName),['rPr','rPr','p','conflictDel','p','p','p','p','p']);
 assert.equal(list[3].conflict.parent,list[2].id);
 for(const e of list){
   const c=e.conflict;assert.equal(c.problem,undefined);
   if(c.boundary!=='end')assert.equal(c.author,'C');
   if(c.kind==='customXml'){
     const mate=list.find(v=>v.id===c.pair);
     assert.equal(mate.conflict.id,c.id);assert.equal(mate.conflict.pair,e.id);
     assert.notEqual(mate.conflict.boundary,c.boundary);assert.equal(mate.conflict.action,c.action);
   }
 }
 assert.deepEqual(shape(ast),sequence);assert.equal(digest(ast),prior);
 return {sequence,signature:prior,pairs:list.slice(5).map(e=>[e.conflict.id,e.conflict.boundary,list.findIndex(v=>v.id===e.conflict.pair)])};
}));
}
if(!selected||selected==='utc'){
 const local='2026-12-16T12:05:06.8791234+08:00',utc='2026-12-16T04:05:06.8791234Z';
 const body='<w:p><w:ins w:id="42" w:author="C" w:date="'+local+'" du:dateUtc="'+utc+'"><w:r><w:t>insert</w:t></w:r></w:ins>'+
 '<w:del w:id="44" w:author="S" z:dateUtc="'+utc+'"><w:r><w:delText>delete</w:delText></w:r></w:del></w:p><w:p><w:r><w:t>Other</w:t></w:r></w:p>';
 const bytes=scene(body,[],' xmlns:du="http://schemas.microsoft.com/office/word/2023/wordml/word16du"');
 const src=edit(bytes,main,root=>{attr(at(root,'document',w),'Ignorable').value+=' du'});
 rows.push(roundtrip('utc',src,s=>append(s),ast=>{
    const revisions=ast.word.revisions;
    const c=revisions.find(r=>r.id==='42');assert.equal(c.date,local);assert.equal(c.dateUtc,utc);
    assert.equal(new Date(c.date).getTime(),new Date(c.dateUtc).getTime());
    assert.equal(revisions.find(r=>r.id==='44').dateUtc,undefined);
    return {id:c.id,local:c.date,utc:c.dateUtc};
 }));
}
if(!selected||selected==='entity'){
 const bytes=sample('docx-27-spillway-relay-comment-threads.docx'),parts=unzipSync(bytes);
 const target='word/review/thread.xml',root='http://schemas.microsoft.com/office/word/';
 const attrNs=root+'2026/wordml/cei';
 const extra=(id,value,prefix='i')=>'<e:commentExtensible e:durableId="'+id+'"><e:extLst><m:ext m:uri="urn:example:entity">'+
 '<'+prefix+':commentEntityInfo '+prefix+':entityType="'+value+'"/></m:ext></e:extLst></e:commentExtensible>';
 const file=(part,tail,text)=>{parts[part]=strToU8(strFromU8(parts[part]).replace(tail,text+tail))};
 file('word/_rels/document.xml.rels','</Relationships>','<Relationship Id="review" Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="review/thread.xml"/>');
 file('[Content_Types].xml','</Types>','<Override PartName="/'+target+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"/>');
 parts[target]=strToU8('<e:commentsExtensible xmlns:e="'+root+'2018/wordml/cex" xmlns:m="'+root+'2018/wordml" xmlns:i="'+attrNs+'" xmlns:z="urn:other">'+
  extra('7D27005A',2)+extra('7D27002A',3)+extra('7D27002B',42,'z')+'</e:commentsExtensible>');
 const input=pack(parts),changed=edit(input,target,n=>{attr(at(n,'commentEntityInfo',attrNs,1),'entityType').value='7'});
 const summary=ast=>['42','90','43'].map(id=>ast.word.comments.find(c=>c.id===id)?.entities?.[0].entityType);
 const src=open('source.docx',input);assert.deepEqual(summary(src.ast()),[3,2,undefined]);src.close();
 rows.push(roundtrip('entity',changed,s=>{append(s);return {source:sha(bytes),before:sha(input),order:[3,2,null]}},ast=>{
    assert.deepEqual(summary(ast),[7,2,undefined]);
    return {order:summary(ast),names:ast.word.comments.filter(c=>c.entities).map(c=>[c.id,c.durableId,c.entities[0].entityType])};
 }));
}
record('revision-'+(selected??'all'),rows);
