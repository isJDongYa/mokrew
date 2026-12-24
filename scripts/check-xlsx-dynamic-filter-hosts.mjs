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
// The same dynamic filter can be retained inside a saved sheet view or a
// PivotTable. Reading it must not change the active grid's predicate.
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {strFromU8 as text,strToU8 as data,unzipSync,zipSync} from 'fflate';
import {open,sha,sheet,read} from './xlsx-function-roundtrip.mjs';

const fx=resolve(process.argv[2]??process.env.MOKREW_XLSX_FIXTURES);
const output=process.argv[3],options={preview:false};
const ws='xl/worksheets/sheet1.xml',dialog='xl/dialogsheets/sheet1.xml',report='xl/pivotTables/compact-layout.xml';
const sources={},results=[];
const get=file=>{
  const bytes=readFileSync(resolve(fx,file));
  sources[file]=sha(bytes);
  return bytes;
};
const dates='2026-12-16T00:00:00',guid='{B427394A-9513-4C78-BFCE-2652DE0354A2}';
function inject(z,part,anchor,xml) {
  const prior=text(z[part]);
  assert.equal(prior.split(anchor).length,2);
  z[part]=data(prior.replace(anchor,xml+anchor));
}
function inspect(s) {
  return s.inspectPackage({view:'workbook-package',section:'compatibility-lexicals'}).rows
    .filter(item=>item.kind==='dynamic-filter')
    .map(item=>({...item,details:Object.fromEntries(item.details.map(({key,value})=>[key,value]))}));
}
function exercise(family,part,z,check) {
  const bytes=zipSync(z,{level:1,mtime:new Date(2026,11,16)}),s=open('filters.xlsx',bytes,options);
  try{
    const owner=part===report
      ? [...s.ast().worksheets.values()].find(q=>q.partPath===s.ast().workbook.advancedData.pivotTables.find(v=>v.partPath===part).sourcePart).id
      :sheet;
    const verify=u=>{
      assert.equal(u.ast().workbook.conformance,family);
      const observations=inspect(u);
      check(u,observations);
      return observations;
    };
    const initial=verify(s);
    assert.equal(sha(s.serialize()),sha(bytes));
    s.apply({kind:'sheet.setCell',sheet:owner,cell:'AZ99',value:37});
    assert.ok(s.undo());assert.deepEqual(verify(s),initial);
    assert.ok(s.redo());assert.deepEqual(verify(s),initial);
    const outputs=[];
    for(const mode of ['incremental','full']){
      const compiled=s.compile({mode}),saved=compiled.bytes;
      if(mode==='incremental')assert.deepEqual(compiled.report.unplanned,[]);
      const parsed=unzipSync(saved);
      // A full compile normalises the declaration and the legacy spaced
      // empty-element syntax. The filter markup itself must be byte-exact.
      if(part===dialog&&mode==='full')assert.equal(text(parsed[part]),text(z[part])
        .replace("<?xml version='1.0' encoding='utf-8'?>",'<?xml version="1.0" encoding="UTF-8"?>')
        .replace('workbookViewId="0" />','workbookViewId="0"/>'));
      else assert.equal(sha(parsed[part]),sha(z[part]));
      if(part===dialog){
        const region=raw=>text(raw).match(/<x:autoFilter .*?<\/x:autoFilter>/u)[0];
        assert.equal(region(parsed[ws]),region(z[ws]));
      }
      const again=open('filters.xlsx',saved,options);
      try{
        assert.deepEqual(verify(again),initial);
        assert.equal(read(again,'AZ99',owner).value,37);
      }finally{again.close()}
      outputs.push({mode,sha256:sha(saved),preserved:sha(parsed[part])});
    }
    results.push({family,part,sha256:sha(bytes),initial,outputs});
    if(process.env.MOKREW_XLSX_CAPTURE_FILTER_HOSTS){
      const role=part===dialog?'views':'report';
      writeFileSync(resolve(process.env.MOKREW_XLSX_CAPTURE_FILTER_HOSTS,role+'-'+family+'.xlsx'),bytes,{flag:'wx'});
    }
  }finally{s.close()}
}

for(const family of ['strict','transitional']){
  test(family+' saved views keep sheet and dialog thresholds separate',()=>{
    const input=get('xlsx-44-retention-workbook-structure.xlsx');
    const source=open('views.xlsx',input,options);
    let z;
    try{
      source.apply({kind:'workbook.upsertCustomView',guid,name:'Tidal inspection',activeSheet:0});
      z=unzipSync(source.compile({mode:'incremental'}).bytes);
    }finally{source.close()}
    const condition=(type,values)=>'<x:autoFilter ref="A1:A5"><x:filterColumn colId="0">'+
      '<x:dynamicFilter type="'+type+'" '+values+'/></x:filterColumn></x:autoFilter>';
    inject(z,ws,'</x:customSheetView>',condition('aboveAverage','val="12.5"'));
    inject(z,dialog,'</x:dialogsheet>','<x:customSheetViews><x:customSheetView guid="'+guid+'">'+
      condition('belowAverage','valIso="'+dates+'"')+'</x:customSheetView></x:customSheetViews>');
    if(family==='strict')for(const [path,raw] of Object.entries(z))if(/\.(?:xml|rels)$/u.test(path)){
      z[path]=data(text(raw)
        .replaceAll('http://schemas.openxmlformats.org/spreadsheetml/2006/main','http://purl.oclc.org/ooxml/spreadsheetml/main')
        .replaceAll('http://schemas.openxmlformats.org/officeDocument/2006/relationships','http://purl.oclc.org/ooxml/officeDocument/relationships')
        .replaceAll('http://schemas.openxmlformats.org/drawingml/2006/','http://purl.oclc.org/ooxml/drawingml/'));
    }
    exercise(family,dialog,z,(u,rows)=>{
      const sheetModel=u.ast().worksheets.get(sheet);
      assert.equal(sheetModel.autoFilter,undefined);
      assert.equal(sheetModel.customViews[0].autoFilter.columns[0].criteria.value,12.5);
      assert.equal(u.ast().workbook.sheets.find(s=>s.partPath===dialog).specialSheet.customViews[0].autoFilter.columns[0].criteria.valueIso,dates);
      assert.equal(rows.length,2);
      const grid=rows.find(v=>v.part===ws),special=rows.find(v=>v.part===dialog);
      assert.equal(grid.reference,'A1:A5');assert.equal(special.reference,'A1:A5');
      assert.notEqual(grid.sheet,special.sheet);
      assert.equal(grid.details.customView,guid);assert.equal(special.details.customView,guid);
      assert.equal(grid.details.type,'aboveAverage');assert.equal(grid.details.val,'12.5');
      if(family==='strict')assert.match(grid.details.warning,/Strict .*val and valIso/);
      else assert.equal(grid.details.warning,undefined);
      assert.equal(special.details.valIso,dates);assert.equal(special.details.val,undefined);
      assert.match(special.details.warning,/Preserve the source/);
    });
  });
  test(family+' report filter ordinals belong to the pivot and retain raw ISO and numeric forms',()=>{
    const z=unzipSync(get('xlsx-90-'+family+'-calendar-lexicals.xlsx'));
    const item=(id,kind,attrs)=>'<filter fld="0" type="'+kind+'" evalOrder="0" id="'+id+'">'+
      '<autoFilter ref="A1:A3"><filterColumn colId="0"><dynamicFilter '+attrs+'/></filterColumn></autoFilter></filter>';
    inject(z,report,'</pivotTableDefinition>','<filters count="2">'+
      item(12,'today','type="today" valIso="'+dates+'"')+
      item(13,'valueGreaterThan','type="aboveAverage" val="12.50"')+'</filters>');
    exercise(family,report,z,(u,rows)=>{
      const source=u.ast().workbook.advancedData.pivotTables.find(v=>v.partPath===report);
      assert.equal(source.dynamicThresholds.length,2);
      assert.equal(source.dynamicThresholds[1].value,'12.50');
      assert.equal(source.dynamicThresholds[0].valueIso,dates);
      const entries=rows.filter(row=>row.part===report);
      assert.equal(entries.length,2);
      assert.equal(entries[0].sheet,[...u.ast().worksheets.values()].find(q=>q.partPath===source.sourcePart).name);
      const [date,mean]=entries.map(v=>v.details);
      assert.equal(date.pivotFilterId,'12');assert.equal(date.type,'today');assert.equal(date.valIso,dates);
      assert.equal(date.warning,undefined);
      assert.equal(mean.pivotFilterId,'13');assert.equal(mean.val,'12.50');assert.equal(mean.field,'0');
      if(family==='strict')assert.match(mean.warning,/Strict .*val and valIso/);
      else assert.equal(mean.warning,undefined);
    });
  });
}
after(()=>{if(output)writeFileSync(output,JSON.stringify({sources,results},null,2)+'\n')});
