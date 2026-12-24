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
import { installed, packageFile } from '../../document-check.mjs';
// Transitional VML word-processing declarations. Each real package is
// compiled from a replacement subtree and a separate sibling is then edited.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {main,act,sha,tree,at,nodes,exact,edit,scene,record,roundtrip,parsed,out} from './fixture.mjs';
const { validateWordSchema } = await installed('growth.document.docx/dist/engine/docxRuntime/wordSchemaValidation.js');
const { validateDocxEdition } = await installed('growth.document.docx/dist/engine/docxRuntime/wordSchemaEdition.js');

const drawing='urn:schemas-microsoft-com:vml',legacy='urn:schemas-microsoft-com:office:word';
const xmlns=' xmlns:v="'+drawing+'" xmlns:l="'+legacy+'" xmlns:o="urn:schemas-microsoft-com:office:office"';
const archive=unzipSync(readFileSync(packageFile('document/assets/ooxml-schemas/OfficeOpenXML-XMLSchema-Transitional.zip')));
const schema=parsed(strFromU8(archive['vml-wordprocessingDrawing.xsd']));
const values=type=>nodes(nodes(schema,'simpleType').find(x=>x.attributes.some(a=>a.value===type)),'enumeration')
 .map(x=>x.attributes[0].value);
const attrs=(tag,attributes)=>'<l:'+tag+Object.entries(attributes).map(([k,v])=>' '+k+'="'+v+'"').join('')+'/>';
const pict=(id,body)=>'<w:p><w:r><w:pict><v:rect id="'+id+'" style="position:absolute;width:42pt;height:24pt" o:bordertopcolor="#683015">'+body+'</v:rect></w:pict></w:r></w:p>';
const base=scene(pict('target','<l:borderbottom type="thick"/>')+pict('edit','')+pict('retained','<l:borderbottom type="thick"/>'),[],xmlns);
const rows=[];
function run(label,indices,fragment,check,valid=true){
 const ordinal=rows.length;
 const name='edge-'+ordinal+'-'+label;
 const target=parsed('<v:rect'+xmlns+'>'+fragment+'</v:rect>').children[0].children;
 const bytes=edit(base,main,root=>{at(root,'rect',drawing).children=target});
 writeFileSync(join(out,name+'-input.docx'),bytes);
 const byId=(word,id)=>word.blocks.find(x=>x.drawingId===id)??word.blocks.flatMap(b=>b.runs??[]).map(x=>x.image).find(x=>x?.drawingId===id);
 const declared=ast=>sha(JSON.stringify(exact(at(tree(ast),'rect',drawing))));
 const expected=sha(JSON.stringify(target.map(exact)));
 let original;
 const item=roundtrip(name,bytes,s=>{
   const input=s.ast();original=declared(input);
   assert.equal(sha(JSON.stringify(at(tree(input),'rect',drawing).children.map(exact))),expected,name);
   assert.equal(byId(input.word,'edit').width,42);
   act(s,{kind:'word.updateDrawing',drawingId:'edit',width:96});
   return {edit:'width',before:42,after:96,target:original};
 },(ast,data)=>{
   const file=unzipSync(data)[main],entries=new Map([[main,file]]),parts=[{path:main,contentType:'application/xml'}];
   const diagnostic=validateDocxEdition(entries,parts,'transitional',ast.xmlParts);
   const validation=validateWordSchema(entries,parts,'transitional');
   for(const status of [validation,diagnostic]){
     assert.equal(status.invalidParts,valid?0:1,name+' '+JSON.stringify(status.issues.slice(0,1)));
     if(!valid)assert.ok(status.issues.some(x=>x.xpath.includes('rect')),name+' '+JSON.stringify(status.issues.slice(0,1)));
   }
   const a=byId(ast.word,'target'),b=byId(ast.word,'retained');
   assert.equal(declared(ast),original);
   assert.deepEqual(b.legacyBorders,[{side:'bottom',type:'thick'}]);
   assert.equal(byId(ast.word,'edit').width,96);
   check?.(a);
   return {borders:a.legacyBorders,anchor:a.anchor,paths:diagnostic.issues.map(i=>i.xpath)};
 });
 rows.push({...item,ids:indices.map(i=>'VW-'+String(i).padStart(3,'0')),valid,fragment});
}
for(const [id,key,field,count]of [
 [10,'ST_BorderType','type',27],[11,'ST_BorderShadow','shadow',4],[12,'ST_WrapType','type',5],
 [13,'ST_WrapSide','side',4],[14,'ST_HorizontalAnchor','anchorx',4],[15,'ST_VerticalAnchor','anchory',4]]){
 const all=values(key);assert.equal(all.length,count,key);
 const host=id<12?'bordertop':'wrap',ids=id<12?[id,1,5]:[id,6,7];
 for(const value of all)run(key+'-'+value,ids,attrs(host,{[field]:value}),a=>{
   if(id===10)assert.equal(a.legacyBorders[0].type,value);
   if(id===11)assert.equal(a.legacyBorders[0].shadow,['t','true'].includes(value));
   if(id===12)assert.equal(a.anchor.wrap,value==='topAndBottom'?'top-bottom':value);
   if(id===13)assert.equal(a.anchor.side,value==='both'?'bothSides':value);
   if(id===14)assert.equal(a.anchor.horizontal.relativeFrom,({text:'column',char:'character'})[value]??value);
   if(id===15)assert.equal(a.anchor.vertical.relativeFrom,value==='text'?'paragraph':value);
 });
 run(key+'-illegal',ids,attrs(host,{[field]:'unknown'}),undefined,false);
}
for(const [index,side]of ['top','left','right','bottom'].entries()){
 const tag='border'+side,ids=[index+1,5];
 const color=side==='top'?{color:'#683015'}:{};
 run(side+'-empty',ids,attrs(tag,{}),a=>assert.deepEqual(a.legacyBorders,[{side,...color}]));
 for(const width of ['1','+004','9007199254740993153']){
   run(side+'-width-'+width,ids,attrs(tag,{type:'single',width,shadow:'true'}),a=>
    assert.deepEqual(a.legacyBorders,[{side,type:'single',width,shadow:true,...color}]));
 }
 run(side+'-zero',ids,attrs(tag,{width:'0'}),a=>assert.deepEqual(a.legacyBorders,[{side,...color}]),false);
}
run('unlocked',[6,7],'<l:wrap/>',a=>{assert.equal(a.anchor.locked,false);assert.equal(a.anchor.wrap,'none')});
run('locked',[8,9],'<l:anchorlock/>',a=>assert.equal(a.anchor.locked,true));
run('invalid-lock-attr',[8,9],'<l:anchorlock type="1"/>',undefined,false);
run('invalid-lock-child',[8,9],'<l:anchorlock><l:wrap/></l:anchorlock>',undefined,false);
for(const [id,tag]of [[1,'bordertop'],[2,'borderleft'],[3,'borderright'],[4,'borderbottom'],[6,'wrap'],[8,'anchorlock']]){
 run(tag+'-namespace',[id],'<v:'+tag+'/>',a=>{assert.equal(a.legacyBorders,undefined);assert.equal(a.anchor.locked,false)},false);
 run(tag+'-host',[id],'<v:stroke><l:'+tag+'/></v:stroke>',a=>{assert.equal(a.legacyBorders,undefined);assert.equal(a.anchor.locked,false)},false);
}
record('word-vml',rows);
