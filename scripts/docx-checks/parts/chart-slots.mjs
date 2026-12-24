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
import {unzipSync,strToU8,strFromU8} from 'fflate';
import {open,act,roundtrip,edit,at,attr,tree,sha,record,pack,sample,out,nodes,children} from './fixture.mjs';
const base=sample('docx-45-pressure-trends-during-drawdown.docx');
const part='word/charts/inspection-pressure.xml',book='word/embeddings/Microsoft_Excel_Sheet1.xlsx';
const c='http://schemas.openxmlformats.org/drawingml/2006/chart';
const c15='http://schemas.microsoft.com/office/drawing/2012/chart';
const c14='http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
const labels='{CE6537A1-D6FC-4f65-9D91-7224C49458BB}',filter='{02D57815-91ED-43cb-92C2-25804820EDAC}';
const negative='{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}';
const ext=(tag,child,uri=labels,ns='c15',attrs='')=>'<c:ext uri="'+uri+'"><'+ns+':'+tag+attrs+'>'+child+'</'+ns+':'+tag+'></c:ext>';
const flag=tag=>ext(tag,'',labels,'c15',' val="1"');
const list=inner=>'<c:extLst>'+inner+'</c:extLst>';
const parts=unzipSync(base),workbook=sha(parts[book]);
const data=values=>'<c:ptCount val="'+values.length+'"/>'+values.map((v,i)=>'<c:pt idx="'+i+'"><c:v>'+v+'</c:v></c:pt>').join('');
const sheet="'Review Data'!",range=sheet+'$A$2:$A$4';
const ref=(name,text)=>ext(name,'<c15:sqref>'+text+'</c15:sqref>',filter);
const guid='{B46F27BD-6711-4C6D-B555-D5FB9FD7DB5B}';
const format='<a:solidFill><a:srgbClr val="338811"/></a:solidFill>';
const text='<c:rich><a:bodyPr/><a:lstStyle/><a:p><a:fld id="'+guid+'" type="CELLREF"><a:t>Batch 32</a:t></a:fld></a:p></c:rich>';
const field='<c15:dlblFTEntry><c15:txfldGUID>'+guid+'</c15:txfldGUID><c15:f>'+sheet+'$A$3</c15:f>'+
 '<c15:dlblFieldTableCache>'+data(['Batch 32'])+'</c15:dlblFieldTableCache></c15:dlblFTEntry>';
const rangeData=ext('datalabelsRange','<c15:f>'+range+'</c15:f><c15:dlblRangeCache>'+data(['Batch 31','Batch 32','Batch 33'])+'</c15:dlblRangeCache>',filter);
const layout=ext('layout','<c:manualLayout><c:x val="0.125"/></c:manualLayout>');
const hide=ext('xForSave','',labels,'c15',' val="0"');
const group=flag('showLeaderLines')+ext('leaderLines','<c:spPr><a:ln>'+format+'</a:ln></c:spPr>')+ext('tx','<c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Batch</a:t></a:r></a:p></c:rich>')+
 ext('dlblFieldTable',field)+flag('showDataLabelsRange')+ext('spPr',format)+layout;
const individual=ext('dlblFieldTable',field)+hide+flag('showDataLabelsRange')+ext('spPr',format)+layout;
const dataLabels='<c:dLbls><c:dLbl><c:idx val="1"/><c:tx>'+text+'</c:tx><c:showVal val="1"/>'+list(individual)+'</c:dLbl>'+
 '<c:showVal val="1"/>'+list(group)+'</c:dLbls>';
// D069 uses signed axis identifiers. Normalize both IDs and their
// cross-references in this derived schema-positive test only.
const input=strFromU8(parts[part]).replaceAll('-2068027336','11').replaceAll('-2113994440','22').replace('<c:chartSpace ','<c:chartSpace xmlns:c15="'+c15+'" xmlns:c14="'+c14+'" ')
 .replace(/<c:ser>[\s\S]*?<\/c:ser>/gu,(s,i)=>{
    const col=s.includes('Measured')?'B':'C',value=sheet+'$'+col+'$2:$'+col+'$4';
    const refs=ref('fullRef',sheet+'$A$1:$C$4')+ref('levelRef',sheet+'$'+col+'$1:$'+col+'$4')+ref('formulaRef',value);
    const seriesExt=rangeData+ext('invertSolidFillFmt','<c14:spPr>'+format+'</c14:spPr>',negative,'c14');
    const labelled=dataLabels.replaceAll(guid,guid.slice(0,-3)+col+'1}');
    return s.replace('<c:cat>',()=>labelled+'<c:cat>').replace('</c:numRef>',()=>list(refs)+'</c:numRef>')
      .replace('</c:ser>',()=>list(seriesExt)+'</c:ser>');
 });
const bytes=pack({...parts,[part]:strToU8(input)});
const chart=ast=>ast.word.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId==='11').image.chart;
const cmd=removeExtension=>({kind:'word.updateChart',drawingId:'11',removeExtension});
const cached=ast=>chart(ast).plots[0].series.map(s=>[s.index,s.order,s.name,s.nameFormula,s.categoryFormula,s.categories,s.valueFormula,s.values]);
const validate=async blob=>{
 const s=open('schema.docx',blob);
 try{
  const report=await s.validateSchema(undefined,part);
  assert.equal(report.checkedParts,1);assert.equal(report.issueCount,0,JSON.stringify(report.issues.slice(0,2)));
 }finally{s.close()}
};
const original=open('source.docx',bytes);
const source=cached(original.ast()),slots=chart(original.ast()).extensions;
await validate(bytes);
assert.equal(slots.length,34);
assert.deepEqual(original.read({scope:'charts',id:'11',limit:50}).word.chart.extensions.items,slots);
original.close();
const withoutExtensions=edit(bytes,part,root=>{
 function remove(node){
   if(!node.children)return;
   node.children=node.children.filter(e=>e.name?.namespaceUri!==c||e.name.localName!=='extLst');
   for(const item of node.children)remove(item);
 }
 remove(root);
});
const fallback=open('base.docx',withoutExtensions);
assert.deepEqual(cached(fallback.ast()),source);
assert.equal(chart(fallback.ast()).extensions,undefined);
fallback.close();
const wrongBytes=edit(bytes,part,root=>{
 const ex=nodes(root,'ext',c).find(e=>children(e,'datalabelsRange',c15).length);
 attr(ex,'uri').value='urn:wrong-filter';
});
const foreign=open('wrong.docx',wrongBytes);
assert.equal(chart(foreign.ast()).extensions.length,slots.length-1);
assert.throws(()=>foreign.apply(cmd(slots.find(t=>t.name==='datalabelsRange'))),/missing/i);
foreign.close();
const rows=[];
const verifyIndex=(ast,expected)=>{
 const xml=tree(ast,part);
 const labels=nodes(xml,'dLbl',c);
 assert.deepEqual(labels.map(n=>attr(at(n,'idx',c)).value),['1','1']);
 assert.deepEqual(cached(ast),source);
 const filterSources=chart(ast).plots[0].series[0].filterReferences?.values;
 for(const [name,reference] of Object.entries({fullRef:sheet+'$A$1:$C$4',levelRef:sheet+'$B$1:$B$4',formulaRef:sheet+'$B$2:$B$4'})){
  const found=expected.some(f=>f.name===name&&f.key.includes('ser#0/'));
  assert.equal(filterSources?.[name],found?reference:undefined);
 }
 const fields=nodes(xml,'fld','http://schemas.openxmlformats.org/drawingml/2006/main').map(n=>attr(n,'id').value);
 for(const t of nodes(xml,'dlblFTEntry',c15)){
  const guid=at(t,'txfldGUID',c15).children[0].value;
  assert.ok(fields.includes(guid));
  assert.equal(at(t,'f',c15).children[0].value,sheet+'$A$3');
  assert.equal(at(t,'v',c).children[0].value,'Batch 32');
 }
 for(const range of nodes(xml,'datalabelsRange',c15)){
  assert.equal(at(range,'f',c15).children[0].value,sheet+'$A$2:$A$4');
  assert.deepEqual(nodes(range,'pt',c).map(n=>[attr(n,'idx').value,at(n,'v',c).children[0].value]),[['0','Batch 31'],['1','Batch 32'],['2','Batch 33']]);
 }

 assert.deepEqual(chart(ast).extensions,expected);
 assert.deepEqual(nodes(xml,'numCache',c).map(cache=>children(cache,'pt',c).map(pt=>attr(pt,'idx').value)),[['0','1','2'],['0','1','2']]);
};
for(const slot of slots.filter(s=>s.key.includes('ser#0/'))){
 const name=slot.host+'-'+slot.name;
 const expected=slots.filter(s=>s.key!==slot.key);
 const result=roundtrip(name,bytes,s=>{
   verifyIndex(s.ast(),slots);
   const before=s.ast();assert.throws(()=>s.apply(cmd({...slot,signature:'stale'})),/stale/);
   assert.throws(()=>s.apply(cmd({...slot,key:'arbitrary'})),/missing/i);assert.strictEqual(s.ast(),before);
   act(s,cmd(slot));assert.throws(()=>s.apply(cmd(slot)),/missing/i);
   return {...slot,fallback:sha(withoutExtensions),wrong:sha(wrongBytes)};
 },(ast,saved,cold)=>{
   verifyIndex(ast,expected);
   if(cold)assert.equal(sha(unzipSync(saved)[book]),workbook);
   return {source,remaining:expected.length,digest:sha(JSON.stringify(expected))};
 });
 for(const mode of ['incremental','full']) await validate(readFileSync(join(out,name+'-'+mode+'.docx')));
 rows.push(result);console.log(name);
}
record('chart-slots',rows);
