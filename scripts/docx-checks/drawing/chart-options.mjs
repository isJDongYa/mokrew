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
import { loadIsoCatalog } from '../../check-docx-iso-catalog.mjs';
const files=documentCheck('docx', 'chart-options');
const out=files.output;
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import { chartPart,book } from '../../docx-chart-axis-cases.mjs';
import { chartDrawingCases } from './chart-user-shapes.mjs';
import { chartOptionCases } from './chart-option-cases.mjs';

const file='docx-45-pressure-trends-during-drawdown.docx';
const sha=data=>createHash('sha256').update(data).digest('hex');
const update=(drawingId,values)=>({kind:'word.updateChart',drawingId,...values});
const charts=s=>s.ast().word.blocks.flatMap(b=>b.runs??[]).map(r=>r.image).filter(i=>i?.drawingKind==='chart');
const target=s=>charts(s).find(b=>b.drawingId==='11');
const rules=s=>s.read({scope:'charts',id:'11',limit:2}).word.chart.options;
const text=s=>strFromU8(s.readPart(chartPart));
const status=buildId;
const test1=files.root;
const smoke=/^(?:layout-target-v0|layout-mode-default|marker-size-bad0|bar-dir-v1|holeSize-v0|axis-place-bad0|fit-period-v1|calendar-default|paper-direction-v2|picture-mode-required|manual-x-2016|error-range-v0|scatter-style-v2|log-base-v0|hierarchy-0-1|hierarchy-1-0|category-choice)$/u;
function refuse(s,changes,pattern){
  const before=s.ast(),initial=s.save(),state=s.state();
  assert.throws(()=>s.apply(update('11',{formatOptions:changes})),pattern);
  assert.equal(s.ast(),before);assert.deepEqual(s.state(),state);assert.deepEqual(s.save(),initial);
}
function history(s,command){
  const before=s.ast(),prior=s.save();assert.ok(s.apply(command).changed);
  const edited=s.save(),after=s.ast();assert.notEqual(before,after);
  assert.ok(s.undo());assert.equal(s.ast(),before);assert.deepEqual(s.save(),prior);
  assert.ok(s.redo());assert.equal(s.ast(),after);assert.deepEqual(s.save(),edited);
  return edited;
}
async function schema(s,valid){
  const report=await s.validateSchema(undefined,chartPart);
  assert.equal(report.checkedParts,1);
  assert.equal(report.issueCount===0,valid,JSON.stringify(report.issues[0]));
  return report.issues.map(i=>i.xpath);
}
function workbookLabels(workbook,mode) {
  const parts=unzipSync(workbook);
  const sheet='xl/worksheets/sheet1.xml';
  let xml=strFromU8(parts[sheet]).replace('A1:E4',mode?'A1:H8':'A1:G4');
  const cell=(key,v)=>'<c r="'+key+'" t="inlineStr"><is><t>'+v+'</t></is></c>';
  const leaf=['South','West','East'],outer=['Intake','Outflow','Return'];
  if(!mode){
    for(let i=2;i<=4;i++){
      const row=new RegExp('<row r="'+i+'">.*?</row>','u');
      xml=xml.replace(row,s=>s.replace('</row>',cell('F'+i,outer[i-2])+cell('G'+i,leaf[i-2])+'</row>'));
    }
  }else{
    const row=(n,list)=>'<row r="'+n+'">'+list.map((x,i)=>cell('FGH'[i]+n,x)).join('')+'</row>';
    xml=xml.replace('</sheetData>',row(7,outer)+row(8,leaf)+'</sheetData>');
  }
  parts[sheet]=strToU8(xml);return zipSync(parts,{mtime:new Date(2025,0,1)});
}
function verifyCategory(s,step,record,source,category,mode){
  const changed=step==='edit';
  const wb=unzipSync(s.readPart(book)),base=unzipSync(source),sheet='xl/worksheets/sheet1.xml';
  for(const k of Object.keys(base))if(k!==sheet)assert.deepEqual(wb[k],base[k]);
  const row=category.levelIndex;
  const expectedLevels=['West','Outflow'];if(changed)expectedLevels[row]=category.value;
  for (const i of [0,1]){
    const data=s.read({scope:'charts',id:'11',plotIndex:0,seriesIndex:i,offset:1,limit:1}).word;
    assert.deepEqual(data.items[0].categoryLevels,expectedLevels);
    assert.equal(data.items[0].category,expectedLevels.join(' / '));
    assert.equal(data.items[0].value,i?35:39);
  }
  const cell=mode?(row?'G7':'G8'):(row?'F3':'G3');
  const xml=strFromU8(wb[sheet]),prior=strFromU8(base[sheet]);
  const cells=s=>Object.fromEntries([...s.matchAll(/<c r="([^"]+)"[^>]*>(.*?)<\/c>/gu)].map(m=>[m[1],m[2].replace(/<[^>]*>/gu,'')]));
  const after=cells(xml),before=cells(prior);
  assert.equal(before[cell],category.expected);
  assert.deepEqual(after,{...before,[cell]:expectedLevels[row]});
  record.cell=cell;record.labels=expectedLevels;record.workbook=sha(s.readPart(book));
  if(step==='input'){
    const check=level=>s.apply(update('11',{embeddedSeries:{plotIndex:0,seriesIndex:0,categoryLevel:level}}));
    const initial=s.save(),state=s.state(),ast=s.ast();
    for(const level of [{...category,levelIndex:2},{...category,pointIndex:3},{...category,expected:'stale'}])assert.throws(()=>check(level));
    assert.equal(s.ast(),ast);assert.deepEqual(s.state(),state);assert.deepEqual(s.save(),initial);
    record.denied=['levelIndex=2','pointIndex=3','stale cell'];
  }
}
function sample(out){
  const original=join(test1,'__echoink_document_fixtures__','docx',file);
  const copy=join(out,file);
  writeFileSync(copy,readFileSync(original));
  const bytes=readFileSync(copy);
  assert.ok(sha(bytes).startsWith('7979e6e6903c'));
  return {original,copy,bytes};
}
async function runChartOptions(iso){

  const {original,copy,bytes}=sample(out);
  const root=open(copy,bytes);
  assert.ok(root.apply(update('11',{repairAxisIds:true})).changed);
  const series=[{name:'Control',categories:['A','B'],values:[1,2]}];
  assert.ok(root.apply({kind:'word.insertChart',title:'Adjacent',chartType:'bar',series,
    afterParagraphId:root.ast().word.blocks.find(b=>b.text?.startsWith('Batch 33')).id}).changed);
  const other=charts(root).find(b=>b.drawingId!=='11');
  const id=other.drawingId,otherPart=other.partPath;
  assert.ok(id&&otherPart&&otherPart!==chartPart);
  const transitional=root.save();
  let strict;
  const conversion=await root.convertConformance('strict',data=>{strict=data});
  assert.equal(conversion.ready,true,JSON.stringify(conversion.issues));root.close();
  const report={build:status(),input:sha(bytes),control:{id,otherPart},editions:iso?.expected,cases:[],errors:[],refused:[]};
  const dump=()=>writeFileSync(join(out,'options.json'),JSON.stringify(report,null,2)+'\n');
  for(const [family,template] of Object.entries({transitional,strict})){
    const pack=unzipSync(template),source=strFromU8(pack[chartPart]);
    const guards=open(copy,template);
    const record=rules(guards)?.find(r=>r.key==='style');
    assert.equal(record?.value,10);
    const option={key:record.key,expected:record.value,value:18};
    for(const [name,fields,pattern] of [
      ['repeated',[option,option],/repeated/u],['unknown',[{...option,key:'chart.extLst.style'}],/Missing/u],
      ['stale',[{...option,expected:9}],/Stale/u],['empty',[],/1–256/u],['bad-day',[{...option,value:0}],/Invalid/u],
      ['wrong-type',[{...option,value:'12'}],/Invalid/u],
      ['partial',[option,{key:'chart.plotArea.barChart[0].barDir',expected:'col',value:'diagonal'}],/Invalid/u],
    ]){refuse(guards,fields,pattern);report.refused.push({name,family})}
    guards.close();
    const all=chartOptionCases(source,family);
    assert.equal(new Set(all.map(i=>i.name)).size,all.length);
    const selection=process.env.MOKREW_CHART_CASES;
    const cases=all.filter(c=>selection?new RegExp(selection,'u').test(c.name):iso||smoke.test(c.name));
    console.log(family,cases.length,'of',all.length);
    if(!selection||selection==='^hosts$') await chartDrawingCases({template,family,out,report,iso,otherPart,id,history,sha});
    for (const [i,entry]of cases.entries()){
      const {ids,name,xml,valid,where,change,expect,oldOnly}=entry;
      const {category,mode,newTitle,oldTitle}=entry;
      const key=family+'-'+name;
      const result={ids,name,family,valid,where,oldOnly,change,category,mode,newTitle,oldTitle,stages:{}};
      let s;
      try{
        const wb=category?workbookLabels(pack[book],mode):pack[book];
        const input=Buffer.from(zipSync({...pack,[book]:wb,[chartPart]:strToU8(xml)},{level:1,mtime:new Date(2025,0,1)}));
        const cold=async(stage,data,want)=>{
          s?.close();
          const fn=join(out,key+'-'+stage+'.docx');writeFileSync(fn,data);
          const opened=readFileSync(fn);
          s=open(fn,opened);assert.deepEqual(s.save(),opened);
          assert.equal(s.ast().word.documentFamily,family);
          const current=text(s);assert.equal(current,want,stage+' should preserve all untargeted markup');
          const before=await schema(s,valid);
          const stamp={hash:sha(opened),chartHash:sha(current),controlHash:sha(s.readPart(otherPart)),v2016:before};
          if(iso){
            const newer=iso.validateOoxmlSchema(new Map([[chartPart,s.readPart(chartPart)]]),[
              {path:chartPart,contentType:'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'}],family);
            assert.equal(newer.checkedParts,1);
            assert.equal(newer.issueCount===0,valid&&!oldOnly,JSON.stringify(newer.issues[0]));
            stamp.v2026=newer.issues.map(i=>i.xpath);
          }
          if(category)verifyCategory(s,stage,stamp,wb,category,mode);
          else assert.equal(sha(s.readPart(book)),sha(pack[book]));
          if(entry.axisLabel||entry.axisX){
            const dataset=target(s).chart.plots[0].series[0];
            const row=s.read({scope:'charts',id:'11',plotIndex:0,seriesIndex:0,offset:1,limit:1}).word.items[0];
            if(entry.axisLabel) {
              assert.equal(row.category,entry.axisLabel);
              assert.equal(dataset.categories[1],entry.axisLabel);
            }else {assert.equal(dataset.xValues[1],entry.axisX);assert.equal(row.x,entry.axisX)}
            stamp.point=row;
          }
          if(newTitle){
            stamp.title=s.read({scope:'charts',id:'11',limit:2}).word.chart.title;
            assert.equal(stamp.title,stage==='edit'?newTitle:oldTitle);
          }
          if(stage!=='input'){
            assert.deepEqual(before,result.stages.input.v2016);
            assert.deepEqual(stamp.v2026,result.stages.input.v2026);
            assert.equal(charts(s).find(b=>b.drawingId===id).chart.title,'Control revised');
          }
          if(change){
            const ast=target(s).chart.options.find(o=>o.key===change.key);
            const read=rules(s).find(o=>o.key===change.key);
            assert.ok(ast,change.key+' missing from chart');
            assert.deepEqual(read,ast,change.key+' agent mismatch');
            assert.equal(ast.value,stage==='edit'?change.value:change.expected,change.key);
            if(stage!=='edit')assert.equal(Boolean(ast.defaulted),Boolean(change.defaulted));
            if(change.percentage)assert.equal(ast.unit,'percent');
            stamp.option=ast;
          }
          result.stages[stage]=stamp;
        };
        await cold('input',input,xml);
        const near=history(s,update(id,{title:'Control revised'}));
        await cold('near',near,xml);
        assert.notEqual(result.stages.near.controlHash,result.stages.input.controlHash);
        if(change||newTitle||category){
          const operation=newTitle?{title:newTitle}:category?{embeddedSeries:{plotIndex:0,seriesIndex:0,categoryLevel:category}}
            :{formatOptions:[{key:change.key,expected:change.expected,value:change.value}]};
          if(change)assert.notEqual(change.expected,change.value);
          assert.notEqual(xml,expect);
          const edited=history(s,update('11',operation));
          await cold('edit',edited,expect);
          assert.equal(result.stages.edit.controlHash,result.stages.near.controlHash);
          assert.notEqual(result.stages.edit.chartHash,result.stages.near.chartHash);
        }
        report.cases.push(result);
      }catch(error){
        console.error(key,error.message.slice(0,220));
        report.errors.push({key,error:String(error.message).slice(0,220),at:error.stack.split('\n').find(l=>l.includes('/scripts/'))});
        if(report.errors.length>=15){dump();throw error}
      }finally{s?.close()}
      if(i%50===0)dump();
    }
  }
  dump();assert.deepEqual(readFileSync(original),bytes);assert.equal(status(),report.build);
  assert.equal(report.errors.length,0);
  console.log('DOCX chart options',report.build,report.cases.length,'inputs,',report.refused.length,'refusals');
}
const archives=process.env.MOKREW_DOCX_ISO_SCHEMAS;
await runChartOptions(archives ? await loadIsoCatalog(archives) : undefined);
