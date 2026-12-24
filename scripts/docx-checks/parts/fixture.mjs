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
import { installed, buildId, documentCheck } from '../../document-check.mjs';
// Test-side AST edit harness. No ZIP member is changed after the input is made.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {basename,join} from 'node:path';
import {unzipSync,strFromU8,zipSync,strToU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { parseDocxDocumentAst } = await installed('growth.document.docx/dist/engine/docxRuntime/parser/document.js');
const { editDocxSubtree } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/xmlPart.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
import {main,settings,readSource,sha} from '../../docx-edition-inputs.mjs';
import {makePackage} from '../../docx-wml-roots.mjs';
export {main,settings,open,sha};
const files=documentCheck('docx',basename(process.argv[1],'.mjs'));
export const {root:input,output:out}=files;
export const build=buildId();
export const source=readSource(input);
export const sample=file=>readFileSync(join(input,'__echoink_document_fixtures__','docx',file));
export const w='http://schemas.openxmlformats.org/wordprocessingml/2006/main',w14='http://schemas.microsoft.com/office/word/2010/wordml',
 w15='http://schemas.microsoft.com/office/word/2012/wordml',mc='http://schemas.openxmlformats.org/markup-compatibility/2006',
 r='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const attrs=' xmlns:mc="'+mc+'" xmlns:w14="'+w14+'" xmlns:w15="'+w15+'" xmlns:z="urn:foreign" mc:Ignorable="w14 w15 z"';
export const pack=entries=>Buffer.from(zipSync(entries,{level:1,mtime:new Date(2001,0,1)}));
export const xml=(bytes,path=main)=>strFromU8(unzipSync(bytes)[path]);
export function scene(fragment,parts=[],scope=''){
 const base=makePackage(source,'transitional','document','<w:body>'+fragment+'</w:body>','correct',attrs+scope);
 const content=unzipSync(base.bytes);
 let types=strFromU8(content['[Content_Types].xml']);
 const rels=parts.map(({role,body,target=role+'.xml',type,raw})=>{
   const file='word/'+target;
   content[file]=raw??strToU8('<w:'+role+' xmlns:w="'+w+'" xmlns:r="'+r+'"'+attrs+scope+'>'+body+'</w:'+role+'>');
   types=types.replace('</Types>','<Override PartName="/'+file+'" ContentType="'+(type??'application/vnd.openxmlformats-officedocument.wordprocessingml.'+role+'+xml')+'"/></Types>');
   return '<Relationship Id="'+role+'" Type="'+r+'/'+role+'" Target="'+target+'"/>';
 });
 content['[Content_Types].xml']=strToU8(types);
 content['word/_rels/document.xml.rels']=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+rels.join('')+'</Relationships>');
 return pack(content);
}
export const children=(n,k,ns)=>n?.children?.filter(c=>c.kind==='element'&&(!k||c.name.localName===k)&&(!ns||c.name.namespaceUri===ns))??[];
export const nodes=(n,k,ns)=>children(n).flatMap(c=>[...(c.name.localName===k&&(!ns||c.name.namespaceUri===ns)?[c]:[]),...nodes(c,k,ns)]);
export const at=(n,k,ns,i=0)=>{const a=nodes(n,k,ns)[i];assert.ok(a,k+'#'+i);return a};
export const attr=(n,k='val',ns)=>n?.attributes?.find(a=>a.name.localName===k&&(!ns||a.name.namespaceUri===ns));
export const tree=(ast,file=main)=>ast.xmlParts.find(p=>p.path===file)?.tree;
export const parsed=(s)=>parseOoxmlXml(s);
export const exact=n=>n.kind==='element'?[n.name.namespaceUri,n.name.localName,n.attributes.map(a=>[a.name.namespaceUri,a.name.localName,a.value]),n.children.map(exact)]:n.value;
export const drop=(parent,child)=>{const i=parent.children.indexOf(child);assert.ok(i>=0);parent.children.splice(i,1)};
export function edit(blob,file,apply,mode='incremental'){
 const entries=readOoxmlArchive(blob),base=parseDocxDocumentAst(entries,'template.docx');
 const part=base.xmlParts.find(p=>p.path===file);assert.ok(part,file);
 const digest=sha(JSON.stringify(part.tree));
 const next=editDocxSubtree(part,[],apply);
 assert.equal(sha(JSON.stringify(part.tree)),digest);assert.notEqual(sha(JSON.stringify(next.tree)),digest);
 const after=parseDocxDocumentAst(entries, 'edited.docx', { xmlParts: [next], source: base, embeddedWorkbooks: [] });
 return compileDocxArchive(after,entries,mode);
}
export const act=(s,command)=>{
 const before=s.ast();assert.ok(s.apply(command).changed,command.kind);
 const after=s.ast();assert.ok(s.undo());assert.strictEqual(s.ast(),before);
 assert.ok(s.redo());assert.strictEqual(s.ast(),after);
};
export const append=s=>act(s,{kind:'word.insertParagraph',afterParagraphId:s.ast().word.blocks.findLast(b=>b.type==='paragraph').id,text:'Change'});
export function roundtrip(name,bytes,prepare,verify,{addedResources=false}={}){
 const s=open(name+'.docx',bytes);
 try {
   const evidence=prepare(s);
   const view=verify(s.ast(),bytes,false);
   const outputs={};
   const resources=readOoxmlArchive(bytes);
   // The original archive cannot contain newly imported binary parts.
   // Only supply those missing resources. Both XML writes still start at
   // the edited immutable tree and the original input package.
   if(addedResources){
     const staged=readOoxmlArchive(s.serialize());
     const text=new Set(s.ast().xmlParts.map(p=>p.path));
     for(const [key,value] of staged)if(!text.has(key)&&!resources.has(key))resources.set(key,value);
   }
   for(const mode of ['incremental','full']){
     const path=join(out,name+'-'+mode+'.docx');
     writeFileSync(path,compileDocxArchive(s.ast(),resources,mode));
     const saved=readFileSync(path);assert.notEqual(sha(bytes),sha(saved));
     const cold=open(name+'.docx',saved);
     try{
       assert.deepEqual(verify(cold.ast(),saved,true),view);
       outputs[mode]=sha(saved);
     }finally{cold.close()}
   }
   return {name,input:sha(bytes),evidence,view,outputs};
 }finally{s.close()}
}
export function record(name,rows){
 const file=join(out,name+'.json');
 writeFileSync(file,JSON.stringify({build,source:sha(source),rows},null,2)+'\n');
 console.log(name,rows.length,sha(readFileSync(file)));
}
