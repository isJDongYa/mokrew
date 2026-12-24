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
import { documentCheck, installed, buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {createHash} from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {unzipSync,zipSync} from 'fflate';

const checkFiles = documentCheck('docx', 'multiline-controls');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root=checkFiles.root;
const name='docx-06-content-controls.docx',main='word/document.xml';
const input=join(root,'__echoink_document_fixtures__','docx',name),bytes=readFileSync(input);
const sha=b=>createHash('sha256').update(b).digest('hex');
const report={tree:buildId(),sample:name,source:sha(bytes),checks:[],refusals:[]};
const text=s=>'<w:t>'+s+'</w:t>';
const run=s=>'<w:r><w:rPr><w:b/></w:rPr>'+s+'</w:r>';
const para=(id,s)=>'<w:p w14:paraId="'+id+'"><w:pPr><w:spacing w:after="180"/></w:pPr>'+run(s)+'</w:p>';
const block=para('240112A0',text('A'))+para('240112B0',text('BC'));
const breaks=run(text('A')+'<w:br/>'+text('B')+'<w:tab/>'+text('C')+'<w:cr/>');
const value=val=>({value:val});
const range=(startOffset,endOffset,text)=>({range:{startOffset,endOffset,text}});
function variant(contents,inline,flag){
 const z=unzipSync(bytes);
 const item='<w:sdt><w:sdtPr><w:alias w:val="Multiline"/><w:id w:val="8732"/><w:text '+flag+
  '/></w:sdtPr><w:sdtContent>'+contents+'</w:sdtContent></w:sdt>';
 const insert=inline?'<w:p>'+run(text('LEFT'))+item+run(text('RIGHT'))+'</w:p>':item;
 z[main]=Buffer.from(Buffer.from(z[main]).toString().replace('<w:body>','<w:body>'+insert));
 return Buffer.from(zipSync(z,{mtime:new Date(2001,0,1)}));
}
const locate=s=>s.ast().word.contentControls.find(c=>c.title==='Multiline');
function check(label,{contents=block,inline=false,flag='w:multiLine="true"',initial='A\nBC',expected,op,deny=[],xml,ids}){
 test(label,()=>{
  const data=variant(contents,inline,flag);
  const doc=open(name,data);
  const base=doc.ast(),id=locate(doc).contentControlId;
  const neighbors=w=>w.contentControls.filter(c=>c.contentControlId!==id).map(c=>[c.contentControlId,c.text]);
  const preserved=neighbors(base.word);
  const snapshot=(s,changed)=>{
   const w=s.ast().word;
   const actual=locate(s),visible=changed?expected:initial;
   assert.equal(actual.text,visible);
   assert.equal(actual.contentControlId,id);
   assert.equal(s.read({scope:'controls',id}).word.control.text,visible);
   assert.deepEqual(neighbors(w),preserved);
   if(inline)assert.equal(w.blocks[0].text,'LEFT'+visible+'RIGHT');
   else{
    const paragraphs=w.blocks.filter(b=>b.parentContentControlId===id);
    assert.equal(paragraphs.map(b=>b.text).join('\n'),visible);
    if(changed && ids)assert.deepEqual(paragraphs.map(b=>b.id),ids);
    for(const p of paragraphs){
     assert.equal(p.paragraphFormat.spaceAfter,9);
     if(p.text)assert.equal(p.runs[0].bold,true);
    }
   }
   return visible;
  };
  const apply=payload=>doc.apply({kind:'word.updateContentControl',contentControlId:id,...payload});
  try{
   snapshot(doc,false);
   for(const [payload,pattern] of deny){
    assert.throws(()=>apply(payload),error=>{
     assert.match(error.message,pattern);
     report.refusals.push({label,payload,reason:error.message});
     return true;
    });
    assert.strictEqual(doc.ast(),base);
    assert.equal(sha(doc.serialize()),sha(data));
    snapshot(doc,false);
   }
   if(!op)return;
   const receipt=apply(op);
   assert.deepEqual([...receipt.changedParts],[main]);
   const edited=doc.ast();
   snapshot(doc,true);
   assert.ok(doc.undo());assert.strictEqual(doc.ast(),base);
   snapshot(doc,false);assert.equal(sha(doc.serialize()),sha(data));
   assert.ok(doc.redo());assert.strictEqual(doc.ast(),edited);
   snapshot(doc,true);
   const saved=doc.save(),before=unzipSync(data),after=unzipSync(saved);
   const diff=Object.keys({...before,...after}).filter(k=>!before[k]||!after[k]||sha(before[k])!==sha(after[k]));
   assert.deepEqual(diff,[main]);
   const body=Buffer.from(after[main]).toString().match(/<w:sdtContent\b[^>]*>([^]*?)<\/w:sdtContent>/u)[1];
   xml?.(body);
   const cold=open(name,saved);
   try{
    snapshot(cold,true);
    assert.equal(sha(cold.serialize()),sha(saved));
    report.checks.push({label,initial,op,expected,source:sha(data),output:sha(saved),diff,cold:true});
   }finally{cold.close()}
  }finally{doc.close()}
 });
}
const same=['word:para:240112A0','word:para:240112B0'];
check('block offsets count the paragraph break exactly once',{
 op:range(2,3,'新'),expected:'A\n新C',ids:same,
 deny:[[range(1,2,'-'),/one content control paragraph/u],[range(1,3,'X'),/one content control paragraph/u]],
});
check('a run break and a paragraph boundary both count before the next selection',{
 contents:para('240112A0',text('A')+'<w:br/>'+text('T'))+para('240112B0',text('XYZ')),
 initial:'A\nT\nXYZ',op:range(4,5,'首'),expected:'A\nT\n首YZ',ids:same,
});
check('inline selection addresses text after a break and tab without losing its neighbors',{
 inline:true,contents:breaks,initial:'A\nB\tC\n',op:range(4,5,'新'),expected:'A\nB\t新\n',
});
check('clearing a whole multiline value removes all authored delimiters',{
 inline:true,contents:breaks,initial:'A\nB\tC\n',op:value(''),expected:'',
 xml:x=>assert.doesNotMatch(x,/<w:(?:br|cr|tab)\b/u),
});
check('a final paragraph character remains reachable with an unqualified flag',{
 flag:'multiLine="1"',op:range(3,4,'末'),expected:'A\nB末',ids:same,
});
check('a trailing blank line remains addressable',{
 contents:para('240112A0',text('A'))+para('240112B0',''),initial:'A\n',
 op:range(2,2,'B'),expected:'A\nB',ids:same,
});
check('replace inline control value and remove stale breaks and tabs',{
 inline:true,contents:breaks,initial:'A\nB\tC\n',op:value('Replaced'),expected:'Replaced',
 xml:x=>assert.doesNotMatch(x,/<w:(?:br|tab|cr)\b/u),
});
check('replace the inline value with new structured tabs, CRLF and trailing break',{
 inline:true,contents:breaks,initial:'A\nB\tC\n',op:value('新\t值\r\n\n'),expected:'新\t值\n\n',
 xml:x=>{
  assert.equal(x.match(/<w:tab\b/gu)?.length,1);
  assert.equal(x.match(/<w:br\b/gu)?.length,2);
  assert.doesNotMatch(x,/<w:cr\b/u);
 },
});
check('whole block replacement retains styles and paragraph IDs, expanding the final paragraph',{
 op:value('开\n收\t尾\n'),expected:'开\n收\t尾\n',ids:same,
});
check('whole block replacement drops obsolete unprotected paragraphs',{
 op:value('一行'),expected:'一行',ids:same.slice(0,1),
 xml:x=>assert.equal(x.match(/<w:p\b/gu)?.length,1),
});
check('do not discard a protected paragraph or partially change its neighbor',{
 contents:block.replace('<w:r><w:rPr><w:b/></w:rPr><w:t>BC',
  '<w:bookmarkStart w:id="722" w:name="Second"/><w:bookmarkEnd w:id="722"/><w:r><w:rPr><w:b/></w:rPr><w:t>BC'),
 deny:[[value('A single line'),/protected DOCX content control paragraph/u]],
});
check('single-line controls continue to reject inserted newlines',{
 inline:true,flag:'w:multiLine="0"',contents:run(text('ABC')),initial:'ABC',
 deny:[[range(1,1,'\n'),/one line/u]],op:range(1,2,'Y'),expected:'AYC',
});
after(()=>{
 assert.equal(sha(readFileSync(input)),report.source);
 writeFileSync(join(checkFiles.output,'multiline-controls.json'),JSON.stringify(report,null,2)+'\n');
});
