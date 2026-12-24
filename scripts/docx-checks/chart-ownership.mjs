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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'chart-ownership');
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readChartWorkbookValues } = await installed('document/dist/drawing/chartWorkbook.js');

const root=checkFiles.fixtures;
const output=checkFiles.output;
mkdirSync(output,{recursive:true});
const name='docx-45-pressure-trends-during-drawdown.docx',input=readFileSync(join(root,name));
const hash=b=>createHash('sha256').update(b).digest('hex');
assert.ok(hash(input).startsWith('7979e6e6903c'));
const report={id:'OB-06',build:buildId(),sample:'D069',name,sha256:hash(input),edits:[],refused:[],aborted:[]};
const chart='word/charts/inspection-pressure.xml',links='word/charts/_rels/inspection-pressure.xml.rels';
const book='word/embeddings/Microsoft_Excel_Sheet1.xlsx',sheet='xl/worksheets/sheet1.xml',extra='xl/worksheets/sheet2.xml';
const drawingId='11',plotIndex=0,seriesIndex=0;
const update=properties=>({kind:'word.updateChart',drawingId,...properties});
const series=properties=>({plotIndex,seriesIndex,...properties});
const embedded=properties=>update({embeddedSeries:series(properties)});
const generic=properties=>update({series:[series(properties)]});
const data=s=>s.ast().word.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId===drawingId).image.chart;
const plots=s=>data(s).plots[0].series;
const points=(s,index=0,offset=0)=>s.read({scope:'charts',id:drawingId,plotIndex,seriesIndex:index,offset,limit:3}).word.items;
const worksheet=(s,part=sheet)=>strFromU8(unzipSync(s.readPart(book))[part]);
const staged=s=>s.ast().embeddedWorkbooks.find(child=>child.path===book)?.changes.length??0;
const refs=(s,source="'Review Data'!$B$2:$B$4")=>readChartWorkbookValues(s.readPart(book),source,3);
const mod=(items,key,from,to)=>{
  const text=strFromU8(items[key]),after=text.replace(from,to);
  assert.notEqual(after,text,key);
  items[key]=strToU8(after);
};
function sample(mode){
  const files=unzipSync(input);
  if(mode==='external'||mode==='broken'){
    const dest=mode==='external'?'TargetMode="External" Target="https://example.invalid/blocked.xlsx"':'Target="../embeddings/missing-source.xlsx"';
    mod(files,links,'Target="../embeddings/Microsoft_Excel_Sheet1.xlsx"',dest);
  } else if(mode==='corrupt'){
    files[book]=strToU8('Truncated workbook test copy');
  } else {
    const wb=unzipSync(files[book]);
    if(mode==='gap'){
      mod(files,chart,'<c:pt idx="1"><c:v>39</c:v></c:pt>','');
      mod(wb,sheet,'<c r="B3" t="n"><v>39</v></c>','');
    } else if(mode==='cross'){
      wb[extra]=wb[sheet];
      for(const [i,value] of [42,39,52].entries()) mod(wb,extra,'<c r="B'+(i+2)+'" t="n"><v>'+value+'</v></c>',
        '<c r="B'+(i+2)+'" t="n"><v>'+(72+i)+'</v></c>');
      mod(wb,'xl/workbook.xml',/<sheet [^>]*name="Review Data"[^>]*\/>/u,
        row=>row+row.replace('Review Data','Cold Data').replace('sheetId="1"','sheetId="2"').replace('rId1','rExtra'));
      mod(wb,'xl/_rels/workbook.xml.rels','</Relationships>',
        '<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml" Id="rExtra"/></Relationships>');
      mod(wb,'[Content_Types].xml',/<Override [^>]*sheet1\.xml[^>]*\/>/u,row=>row+row.replace('sheet1.xml','sheet2.xml'));
    } else if(mode==='protected'){
      mod(wb,sheet,'</sheetData>','</sheetData><sheetProtection sheet="1"/>');
    } else throw new Error(mode);
    files[book]=zipSync(wb);
  }
  return open(name,zipSync(files));
}
function pending(s){return {doc:s.ast(),state:s.state(),bytes:s.save()};}
function same(s,before){
  assert.strictEqual(s.ast(),before.doc);
  assert.deepEqual(s.state(),before.state);
  assert.deepEqual(s.save(),before.bytes);
}
function reject(s,label,command,match){
  const before=pending(s);
  let problem;
  assert.throws(()=>s.apply(command),e=>{problem=e.message;return match.test(problem)},label);
  same(s,before);
  report.refused.push({label,problem,unchanged:true,source:hash(before.bytes)});
  console.log(label,'refused',problem);
}
async function chartSchema(doc){
  const result=await doc.validateSchema(undefined,chart);
  assert.equal(result.checkedParts,1);
  return result.issues.map(item=>item.xpath).sort();
}
const initial=open(name,input);
report.sourceIssues=await chartSchema(initial);
initial.close();
const cold=[];
function trial(s,label,command,expected,verify){
  const prior=pending(s);
  const result=s.apply(command),after=s.ast();
  assert.ok(result.changed);
  assert.deepEqual([...result.changedParts].sort(),expected,label+' receipt');
  const evidence=verify(s),changes=staged(s);
  assert.ok(s.undo());
  assert.strictEqual(s.ast(),prior.doc);
  assert.deepEqual(s.save(),prior.bytes);
  assert.ok(s.redo());
  assert.strictEqual(s.ast(),after);
  const bytes=s.save(),filename=label+'.docx';
  writeFileSync(join(output,filename),bytes);
  const a=unzipSync(prior.bytes),b=unzipSync(bytes);
  const diff=(a,b)=>[...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>!a[k]||!b[k]||hash(a[k])!==hash(b[k])).sort();
  assert.deepEqual(diff(a,b),expected,label+' OPC');
  const workbookChanges=diff(unzipSync(a[book]),unzipSync(b[book]));
  cold.push(async()=>{
    const doc=open(name,readFileSync(join(output,filename)));
    assert.deepEqual(verify(doc),evidence,label+' reopened');
    assert.deepEqual(await chartSchema(doc),report.sourceIssues,label+' chart XSD');
    doc.close();
    report.edits.push({label,source:hash(prior.bytes),filename,hash:hash(bytes),changes,parts:expected,workbookChanges,
      undo:true,redo:true,cold:true,noNewChartIssues:true,evidence});
    console.log(label,'✓');
  });
}
const check=expected=>doc=>{
  assert.deepEqual(plots(doc)[0].values,expected);
  assert.deepEqual(refs(doc),expected);
  assert.deepEqual(points(doc).map(p=>p.value),expected);
  return {values:expected,source:plots(doc)[0].valueFormula};
};
const both=[chart,book],values=[43,40,55];
{
  const s=open(name,input);
  trial(s,'title-only',update({title:'Stage summary'}),[chart],doc=>{
    assert.equal(data(doc).title,'Stage summary');
    assert.deepEqual(refs(doc),[42,39,52]);
    return {title:data(doc).title,book:hash(doc.readPart(book))};
  });
  trial(s,'linked-series-values',generic({values}),both,check(values));
  trial(s,'linked-series-name',generic({name:'Peak stage'}),both,doc=>{
    assert.equal(plots(doc)[0].name,'Peak stage');
    assert.match(worksheet(doc),/<c r="B1" [^>]*><is><t[^>]*>Peak stage<\/t>/u);
    return {name:'Peak stage',cell:'B1'};
  });
  const categories=['North','Centre','South'];
  trial(s,'shared-categories',generic({categories}),both,doc=>{
    assert.deepEqual(plots(doc).map(row=>row.categories),[categories,categories]);
    for(const [i,label] of categories.entries()) assert.ok(worksheet(doc).includes(label+'</t>')&&points(doc,1)[i].category===label);
    return {categoryCount:categories.length,series:plots(doc).length};
  });
  reject(s,'cache-conflict',update({embeddedSeries:series({values:[41,41,41]}),series:[series({values:[90,91,92]})]}),/conflicting/iu);
  trial(s,'shared-value-range',embedded({valueFormula:"'Review Data'!$C$2:$C$4"}),[chart],doc=>{
    assert.equal(plots(doc)[0].valueFormula,plots(doc)[1].valueFormula);
    assert.deepEqual(plots(doc)[0].values,plots(doc)[1].values);
    return {source:plots(doc)[0].valueFormula,values:plots(doc)[0].values};
  });
  reject(s,'shared-cell-write',generic({values}),/share these cells/iu);
  s.close();
}
{
  const s=sample('gap');
  const sparse=doc=>points(doc).map(p=>p.value??null);
  assert.deepEqual(sparse(s),[42,null,52]);
  assert.deepEqual(points(s,0,1).map(p=>p.value??null),[null,52]);
  trial(s,'preserve-missing-point',embedded({values:[47,null,63]}),both,doc=>{
    assert.deepEqual(sparse(doc),[47,null,63]);
    const source=worksheet(doc),xml=strFromU8(doc.readPart(chart));
    assert.ok(!source.includes('r="B3"'));
    assert.ok(source.includes('r="B2" t="n"><v>47</v>')&&source.includes('r="B4" t="n"><v>63</v>'));
    const cache=xml.match(/<c:numCache>.*?<\/c:numCache>/su)[0];
    assert.deepEqual([...cache.matchAll(/<c:pt idx="(\d+)"/gu)].map(m=>m[1]),['0','2']);
    assert.match(cache,/<c:ptCount val="3"/u);
    return {points:sparse(doc),sourceGap:'B3'};
  });
  reject(s,'invent-gap',embedded({values:[null,null,63]}),/finite number/iu);
  s.close();
}
{
  const s=sample('cross'),valueFormula="'Cold Data'!$B$2:$B$4";
  const active=expected=>doc=>{
    assert.equal(plots(doc)[0].valueFormula,valueFormula);
    assert.deepEqual(plots(doc)[0].values,expected);
    assert.deepEqual(refs(doc,valueFormula),expected);
    assert.deepEqual(refs(doc),[42,39,52]);
    return {formula:valueFormula,values:expected,original:refs(doc)};
  };
  trial(s,'repoint-other-sheet',embedded({valueFormula}),[chart],active([72,73,74]));
  trial(s,'write-other-sheet',embedded({values:[74,75,76]}),both,active([74,75,76]));
  reject(s,'unknown-sheet',embedded({valueFormula:"'Absent'!$B$2:$B$4"}),/worksheet|sheet/iu);
  s.close();
}
for(const [mode,reason] of [['external',/local embedded/iu],['broken',/local embedded|not found|missing/iu],
  ['corrupt',/zip|archive|invalid|workbook|package/iu],['protected',/protected/iu]]){
  const s=sample(mode);
  assert.deepEqual(plots(s)[0].values,[42,39,52]);
  for(const [path,cmd] of [['typed',embedded({values})],['series',generic({values})]]){
    reject(s,mode+'-'+path,{kind:'document.batch',commands:[update({title:'Draft'}),cmd]},reason);
  }
  s.close();
}
for(const stage of ['project-document','command-changed']){
  const s=open(name,input),before=pending(s),events=[],controller=new AbortController();
  const listener=e=>{events.push(e.stage);if(e.stage===stage)controller.abort()};
  const engine=channel('mokrew.docx.engine');
  engine.subscribe(listener);
  try{assert.throws(()=>s.apply(generic({values}),{signal:controller.signal}),{name:'AbortError'});}
  finally{engine.unsubscribe(listener)}
  assert.ok(events.includes(stage)&&!events.includes('publish'));
  same(s,before);
  report.aborted.push({stage,events,unchanged:true});
  trial(s,'retry-'+stage,generic({values}),both,check(values));
  s.close();
}
for(const verify of cold)await verify();
assert.equal(hash(readFileSync(join(root,name))),report.sha256);
assert.equal(report.build,buildId());
writeFileSync(join(output,'chart-ownership.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.build,report.edits.length,'writes',report.refused.length,'refused',report.aborted.length,'aborted');
