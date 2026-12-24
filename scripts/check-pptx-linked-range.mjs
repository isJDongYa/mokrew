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
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');

const [root,out]=process.argv.slice(2);
const name='pptx-13-native-text-replacement.pptx';
const original=readFileSync(join(root,name));
const digest=b=>createHash('sha256').update(b).digest('hex');
const report={name,source:digest(original),build:buildId(),cases:[]};
mkdirSync(out,{recursive:true});
const slideId='256',shapeId='3',url='https://reports.example.invalid/citations';
const shape=s=>s.ast().presentation.slides[0].elements.find(e=>e.id===shapeId);
const runs=s=>shape(s).textBody.paragraphs[0].runs;
const command=(start,end,expected,text,expectedLinks)=>({kind:'presentation.replaceTextRange',
  slideId,shapeId,range:{start,end},expected,text,expectedLinks});
const link='rId2';
const operations=[
 ['inside',command(12,15,'rat','RAT',[link]),'Before CalibRATion / Calibration after',true],
 ['across',command(9,14,'libra','XY',[null,link]),'Before CaXYtion / Calibration after',true],
 ['last-use',command(7,21,'Calibration / ','Survey ',[null,link]),'Before Survey Calibration after',false],
 ['remove',command(11,21,'bration / ','',[link]),'Before CaliCalibration after',false],
 ['shared',command(7,21,'Calibration / ','Survey ',[null,link]),'Before Survey Calibration after',true],
];
for(const [label,edit,expected,linked] of operations){
 const s=open(name,original);
 // Keep another use of the same target on this slide.
 if(label==='shared')s.apply({kind:'presentation.setTextHyperlink',slideId,shapeId:'2',range:{start:0,end:5},
   hyperlink:{kind:'external',target:url,relationshipId:link}});
 const input=s.ast(),before=shape(s).textBody,initial=s.state();
 const failures=[];
 for(const invalid of [{...edit,expected:'STALE'},{...edit,expectedLinks:['not-current']},
   {...edit,range:{start:38,end:39},expected:'\n',expectedLinks:[null]},
   {...edit,range:{start:39,end:63},expected:before.text.slice(39,63),expectedLinks:[null]}]){
   assert.throws(()=>s.apply(invalid),err=>{failures.push(err.message);return true});
   assert.equal(s.ast(),input);assert.deepEqual(s.state(),initial);
 }
 const check=doc=>{
   const current=shape(doc).textBody,parts=current.paragraphs[0].runs;
   assert.equal(current.paragraphs[0].level,before.paragraphs[0].level);
   assert.equal(current.text.split('\n')[0],expected);
   assert.deepEqual(current.paragraphs.slice(1),before.paragraphs.slice(1));
   assert.equal(parts[0].color,before.paragraphs[0].runs[0].color);
   assert.equal(parts.at(-3).text,'Calibration after');
   assert.equal(parts.at(-1).fieldId,before.paragraphs[0].runs[5].fieldId);
   assert.equal(parts.at(-3).fontFamily,before.paragraphs[0].runs[3].fontFamily);
   if(label==='inside')assert.equal(parts.filter(p=>p.hyperlink?.target===url).map(p=>p.text).join(''),'bRATion / ');
   if(label==='across'){
     assert.equal(parts.find(p=>p.text==='XY')?.bold,true);
     assert.equal(parts.find(p=>p.text==='tion / ')?.hyperlink?.target,url);
     assert.equal(parts.find(p=>p.text==='tion / ')?.italic,true);
   }
   if(label==='shared')assert.equal(doc.ast().presentation.slides[0].elements.find(e=>e.id==='2').textBody.paragraphs[0].runs[0].hyperlink?.target,url);
 };
 s.apply(edit);check(s);
 assert.ok(s.undo());assert.deepEqual(shape(s).textBody,before);
 assert.ok(s.redo());check(s);
 const file=join(out,label+'.pptx');
 const fields=runs(s).map(p=>[p.text,p.fontFamily,!!p.bold,!!p.italic,p.hyperlink?.target]);
 writeFileSync(file,s.serialize());s.close();
 const bytes=readFileSync(file),parts=unzipSync(bytes),old=unzipSync(original);
 const output=open(file,bytes);check(output);output.close();
 const changes=Object.keys(parts).filter(path=>!Buffer.from(parts[path]).equals(Buffer.from(old[path])));
 assert.ok(changes.includes('ppt/slides/slide1.xml') && changes.every(path=>['ppt/slides/slide1.xml','ppt/slides/_rels/slide1.xml.rels'].includes(path)));
 assert.equal(strFromU8(parts['ppt/slides/_rels/slide1.xml.rels']).includes(url),linked);
 report.cases.push({label,edit,expected,changes,failures,fields,digest:digest(bytes)});
}
writeFileSync(join(out,'linked.json'),JSON.stringify(report,null,2));
console.log('Five range edits and twenty rejected stale or protected ranges verified');
