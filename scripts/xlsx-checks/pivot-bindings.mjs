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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { strFromU8 as str, strToU8 as data, unzipSync, zipSync } from 'fflate';

const runFiles=xlsxSchemaCheck('pivot-bindings', { iso: true });
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const {openXlsxPackage}=await xlsxPart('parser/package.js');
const fixtures=runFiles.fixtures;
const ecma=runFiles.schema,iso=runFiles.iso;
const target='pivot.xlsx',opts={preview:false},sheetId='workbook:sheet:1';
const read=bytes=>open(target,bytes,opts);
const catalog=book=>book.ast().workbook.advancedData;
const digest=value=>createHash('sha256').update(value).digest('hex');
const set=(sheet,cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
const modes=['incremental','full'];
const map=parts=>new Map(Object.entries(parts));
const change=(parts,part,from,to)=>{
  const xml=str(parts[part]),modified=xml.replace(from,to);
  assert.notEqual(xml,modified,part+' '+String(from));
  return {...parts,[part]:data(modified)};
};

if (fixtures) test('S-P11–13 actual PivotTable, workbook, cache and record relationships survive an unrelated worksheet edit',t=>{
  const report=[];
  for(const file of readdirSync(fixtures).filter(name=>name.endsWith('.xlsx')).sort()) {
    const bytes=readFileSync(resolve(fixtures,file));
    if (bytes[0]!==80) continue;
    const input=openXlsxPackage(bytes).entries;
    if(!str(input.get('[Content_Types].xml')).includes('.pivotTable+xml')) continue;
    validate(input);
    const doc=read(bytes);
    try {
      const {pivotTables:tables,pivotCacheDefinitions:caches}=catalog(doc);
      const records=new Map();
      const paths=new Set();
      for(const table of tables){
        const cache=caches.find(c=>c.cacheId===table.cacheId);
        assert.equal(table.cachePartPath,cache.partPath);
        assert.equal(table.fields.length,cache.fields.length);
        assert.ok(table.location.reference);
        paths.add(table.partPath);
      }
      for(const cache of caches) {
        paths.add(cache.partPath);
        assert.equal(cache.records.rows.length,cache.recordCount);
        for (const row of cache.records.rows) {
          assert.ok(row.length>=cache.fields.length);
          assert.ok(row.slice(cache.fields.length).every(value=>value===null));
        }
        paths.add(cache.records.partPath);
        records.set(cache.records.partPath,cache.records.rows);
      }
      const first=[...doc.ast().worksheets.values()].find(s=>!s.opaqueSource);
      assert.ok(!first.cells.some(cell=>cell.reference==='Z99'));
      doc.apply(set(first.id,'Z99',46317));
      const binding={file,sha256:digest(bytes),profile:doc.ast().workbook.conformance,
        reports:tables.map(item=>[item.name,item.cacheId,item.location.reference,item.fields.length]),
        caches:caches.map(cache=>[cache.cacheId,cache.fields.length,cache.records.rows.length,cache.records.rows[0].length]),
        recordParts:records.size,rows:[...records.values()].reduce((n,rows)=>n+rows.length,0)};
      for(const mode of modes) {
        const out=doc.compile({mode}).bytes, parts=openXlsxPackage(out).entries;
        validate(parts);
        const reopened=read(out);
        try {
          assert.deepEqual(catalog(reopened).pivotTables,tables,file+' reports');
          assert.deepEqual(catalog(reopened).pivotCacheDefinitions,caches,file+' caches');
          assert.equal(reopened.ast().worksheets.get(first.id).cells.find(cell=>cell.reference==='Z99').content.value,46317);
          binding[mode]=[...paths].filter(path=>digest(input.get(path))===digest(parts.get(path))).length;
        } finally { reopened.close() }
      }
      report.push(binding);
    } finally { doc.close() }
  }
  assert.ok(report.some(b=>b.profile==='strict') && report.some(b=>b.profile==='transitional'));
  assert.ok(report.some(b=>b.reports.length>b.caches.length) && report.some(b=>b.caches.length>1));
  t.diagnostic(JSON.stringify({samples:report}));
});

const workbook='xl/workbook.xml',types='[Content_Types].xml';
const table='xl/pivotTables/mokrewPivot1.xml',cache='xl/pivotCache/mokrewCache1.xml',records='xl/pivotCache/mokrewRecords1.xml';
const rels=['xl/_rels/workbook.xml.rels','xl/worksheets/_rels/sheet1.xml.rels',
  'xl/pivotTables/_rels/mokrewPivot1.xml.rels','xl/pivotCache/_rels/mokrewCache1.xml.rels'];
const dimensions='<dimensions count="2"><dimension name="Row" caption="Row" uniqueName="[Row]"/>'+
  '<dimension name="Amount" caption="Amount" uniqueName="[Amount]" measure="1"/></dimensions>'+
  '<measureGroups count="1"><measureGroup name="Amount" caption="Amount"/></measureGroups>'+
  '<maps count="1"><map measureGroup="0" dimension="1"/></maps>';
const record='<r><x v="0"/><s v=""/><n v="3.75"/><m/><b v="1"/><e v="#N/A"/><d v="2026-01-01T00:00:00Z"/></r>';
const make=(strict)=>{
  const doc=blank(target,opts);
  try {
    doc.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'A1',
      values:[['Row','Col','Amount','V','W','X','Y'],['a','x',10,1,2,3,4],['b','y',5,1,2,3,4]]});
    doc.apply({kind:'sheet.createPivotTable',sheetId,sourceSheetId:sheetId,range:'A1:G3',destination:'J1',
      rowField:0,columnField:1,valueField:2,subtotal:'sum',name:'Portfolio'});
    if(strict) doc.apply({kind:'document.setConformance',conformance:'strict'});
    const raw=unzipSync(doc.compile({mode:'full'}).bytes);
    const withMap=change(raw,cache,'</pivotCacheDefinition>',dimensions+'</pivotCacheDefinition>');
    return change(withMap,records,/<r>.*?<\/r>/u,record);
  } finally { doc.close() }
};
function dropRecords(base) {
  let p=change(base,cache,' r:id="rId1"','');
  p=change(p,cache,'saveData="1"','saveData="0"');
  p=change(p,types,/<Override [^>]*mokrewRecords1\.xml[^>]*\/>/u,'');
  delete p[records];
  delete p[rels[3]];
  return p;
}
function roundTrip(parts,check) {
  const doc=read(zipSync(parts));
  try {
    check(catalog(doc));
    doc.apply(set(sheetId,'Z99',46317));
    for (const mode of modes) {
      const bytes=doc.compile({mode}).bytes;
      const reopened=read(bytes);
      try { check(catalog(reopened)); validate(openXlsxPackage(bytes).entries) }
      finally { reopened.close() }
    }
  } finally { doc.close() }
}

for(const strict of [false,true]) {
  const family=strict?'Strict':'Transitional', sample=make(strict);
  const edit=(part,from,to)=>change(sample,part,from,to);
  const empty=dropRecords(sample);
  test(family+' S-P11–13 seven record types, measures, cache absence, field formats and page count defaults',()=>{
    validate(map(sample));
    roundTrip(sample,({pivotTables:[table],pivotCacheDefinitions:[cache]})=>{
      assert.equal(table.cachePartPath,cache.partPath);
      assert.equal(table.cacheId,cache.cacheId);
      assert.equal(table.fields[0].numberFormatId,undefined);
      assert.deepEqual([table.location.rowPageCount,table.location.columnPageCount],[0,0]);
      assert.deepEqual(table.rowAxis.fields,[0]);assert.deepEqual(table.columnAxis.fields,[1]);
      assert.equal(cache.records.rows.length,2);
      assert.deepEqual(cache.records.rows[0],['a','',3.75,null,true,{kind:'error',code:'#N/A'},'2026-01-01T00:00:00Z']);
      assert.deepEqual(cache.records.rows[1],['b','y',5,1,2,3,4]);
      assert.deepEqual(cache.dimensions.map(d=>d.measure),[false,true]);
      assert.deepEqual(cache.measureDimensionMaps,[{measureGroup:0,dimension:1}]);
      assert.equal(cache.measureGroups[0].caption,'Amount');
    });
    roundTrip(empty,({pivotCacheDefinitions:[cache]})=>{
      assert.equal(cache.saveData,false);
      assert.equal(cache.records,undefined);
      assert.equal(cache.recordCount,2);
    });
    roundTrip(edit(cache,' dimension="1"',''),({pivotCacheDefinitions:[cache]})=>{
      assert.deepEqual(cache.measureDimensionMaps,[{measureGroup:0}]);
    });
    const explicit=change(edit(table,'<pivotField ','<pivotField numFmtId="0" '),table,'<location ',
      '<location rowPageCount="1" colPageCount="2" ');
    roundTrip(explicit,({pivotTables:[table]})=>{
      assert.equal(table.fields[0].numberFormatId,0);
      assert.deepEqual([table.location.rowPageCount,table.location.columnPageCount],[1,2]);
    });
    const noRows=change(edit(cache,'recordCount="2"','recordCount="0"'),records,
      /count="2"><r>.*<\/r>/u,'count="0"><extLst/>');
    roundTrip(noRows,({pivotCacheDefinitions:[cache]})=>assert.deepEqual(cache.records.rows,[]));
    roundTrip(edit(cache,'sheet="Sheet1"','r:id="rId1" sheet="Sheet1"'),({pivotCacheDefinitions:[cache]})=>{
      assert.equal(cache.source.sheetName,'Sheet1');
      assert.equal(cache.source.relationshipId,'rId1');
    });
  });

  test(family+' S-P11–13 reject broken, duplicated, misplaced and external package relationships',t=>{
    const cases=[];
    for(const part of rels) {
      const links=[...str(sample[part]).matchAll(/<Relationship [^>]*\/pivot(?:Table|CacheDefinition|CacheRecords)"[^>]*\/>/gu)];
      assert.equal(links.length,1,part);
      const link=links[0][0];
      for(const [reason,replacement] of [['removed',''],['duplicate',link+link.replace(/Id="[^"]+"/u,'Id="extra"')],
        ['wrong family',link.replace(/Type="[^"]+\/relationships\//u,'Type="'+(strict?
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/':'http://purl.oclc.org/ooxml/officeDocument/relationships/'))],
        ['external',link.replace(/Target="[^"]+"/u,'TargetMode="External" Target="https://example.invalid/unused"')]])
        cases.push([part+' '+reason,edit(part,link,replacement)]);
    }
    for(const role of ['pivotTable','pivotCacheDefinition','pivotCacheRecords']) {
      const type='application/vnd.openxmlformats-officedocument.spreadsheetml.'+role+'+xml';
      cases.push(['content type '+role,edit(types,type,'application/xml')]);
      cases.push(['unreferenced '+role,{...edit(types,'</Types>','<Override PartName="/extra.xml" ContentType="'+type+'"/></Types>'),
        'extra.xml':sample[({pivotTable:table,pivotCacheDefinition:cache,pivotCacheRecords:records})[role]]}]);
    }
    cases.push(['duplicate cache ID',edit(workbook,/<pivotCache [^>]*\/>/u,'$&$&')]);
    cases.push(['misdirected cache ID',edit(table,'cacheId="1"','cacheId="999"')]);
    cases.push(['wrong records ID',edit(cache,'r:id="rId1"','r:id="unknown"')]);
    cases.push(['wrong source sheet',edit(cache,'Sheet1','Other')]);
    cases.push(['wrong source name',edit(cache,'ref="A1:G3"','name="Other"')]);
    cases.push(['wrong source range',edit(cache,'A1:G3','G3:A1')]);
    cases.push(['missing source',edit(cache,'<worksheetSource sheet="Sheet1" ref="A1:G3"/>','')]);
    cases.push(['records with saveData disabled',edit(cache,'saveData="1"','saveData="0"')]);
    cases.push(['saveData without records',change(empty,cache,'saveData="0"','saveData="1"')]);
    for(const [label,p] of cases) assert.throws(()=>validate(map(p)),/XLSX save validation failed/u,label);
    t.diagnostic(JSON.stringify({family,packageRejections:cases.length}));
  });

  const controls=[];
  const probe=(part,label,from,to,accept=false,old=accept,current=old)=>{
    controls.push({part,label,parts:edit(part,from,to),accept,old,current});
  };
  for(const part of [workbook,table,cache,records]) controls.push({part,label:part,parts:sample,accept:true,old:true,current:true});
  probe(workbook,'cache ID','cacheId="1"','');
  probe(workbook,'negative cache ID','cacheId="1"','cacheId="-1"');
  probe(workbook,'missing ID',/\w+:id="rId2"/u,'');
  probe(workbook,'empty pivotCaches',/<pivotCache [^>]*\/>/u,'');
  probe(workbook,'half missing binding','cacheId="1"','cacheId="99"',false,true);
  probe(table,'missing ref','ref="J1:M5"','');
  probe(table,'invalid ref','ref="J1:M5"','ref="XFE1"',false,true);
  for(const field of ['firstHeaderRow','firstDataRow','firstDataCol'])
    probe(table,field,new RegExp(field+'="[0-9]+"','u'),'');
  probe(table,'negative header row','firstHeaderRow="1"','firstHeaderRow="-1"');
  probe(table,'page offsets','<location ','<location rowPageCount="1" colPageCount="2" ',true);
  probe(table,'multiple locations',/<location [^>]*\/>/u,'$&$&');
  probe(table,'missing location',/<location [^>]*\/>/u,'');
  probe(table,'empty pivotFields',/<pivotFields .*?<\/pivotFields>/u,'<pivotFields/>');
  probe(table,'invalid pivotFields member','<pivotFields count="7">','<pivotFields count="7"><r/>');
  probe(table,'single field removed',/<pivotField [^>]*(?:\/>|><\/pivotField>)/u,'',false,true);
  probe(table,'matching count but stale field',/<pivotFields count="7">/u,'<pivotFields count="8"><pivotField/>',false,true);
  probe(table,'format zero','<pivotField ','<pivotField numFmtId="0" ',true);
  probe(table,'invalid format','<pivotField ','<pivotField numFmtId="true" ');
  probe(table,'data field','fld="2"','fld="7"',false,true);
  probe(table,'item','<item x="0"','<item x="2"',false,true);
  for(const axis of ['row','col']){
    const fields=axis+'Fields';
    const tag=new RegExp('<'+fields+' count="1"><field x="\\d+"/></'+fields+'>','u');
    for(const [label,field,accept,valid] of [
      ['empty','',false,false],['missing','<field/>',false,false],['wrong','<item/>',false,false],
      ['negative','<field x="-3"/>',false,true],['outside','<field x="7"/>',false,true],
      ['text','<field x="bad"/>',false,false],['omitted count','<field x="0"/>',true,true],
      ['explicit count','<field x="0"/>',false,true],
    ]) probe(table,fields+' '+label,tag,'<'+fields+(label==='explicit count'?' count="2"':'')+'>'+field+'</'+fields+'>',accept,valid);
  }
  probe(cache,'empty fields',/<cacheFields .*?<\/cacheFields>/u,'<cacheFields/>',false,true);
  probe(cache,'wrong cacheFields member','<cacheFields count="7">','<cacheFields count="7"><r/>');
  probe(cache,'field count','<cacheFields count="7">','<cacheFields count="6">',false,true);
  probe(cache,'no field count','<cacheFields count="7">','<cacheFields>',true);
  probe(cache,'record mismatch','recordCount="2"','recordCount="3"',false,true);
  probe(cache,'record metadata omitted','recordCount="2"','',true);
  probe(cache,'absent source type','type="worksheet"','');
  probe(cache,'unknown source type','type="worksheet"','type="unknown"');
  probe(cache,'unknown source ID','sheet="Sheet1"','sheet="Sheet1" r:id="missing"',false,true);
  probe(cache,'matching source ID','sheet="Sheet1"','sheet="Sheet1" r:id="rId1"',true);
  probe(cache,'anchor name','name="Row" caption="Row"','caption="Row"');
  probe(cache,'dimension unique name','uniqueName="[Row]"','');
  probe(cache,'dimension caption','caption="Row"','');
  probe(cache,'measure group name','<measureGroup name="Amount"','<measureGroup');
  probe(cache,'measure group caption','<measureGroup name="Amount" caption="Amount"','<measureGroup name="Amount"');
  for(const [name,count] of [['dimensions',2],['measureGroups',1],['maps',1]]) {
    const group='<'+name+' count="'+count+'">';
    probe(cache,name+' count omitted',group,'<'+name+'>',true);
    probe(cache,name+' mismatch',group,'<'+name+' count="3">',false,true);
  }
  probe(cache,'empty dimensions, measureGroups and maps',dimensions,'<dimensions/><measureGroups/><maps/>',true);
  for(const [key,value] of [['measureGroup',0],['dimension',1]]) {
    const field=key+'="'+value+'"';
    probe(cache,key+' omitted',field,'',true,true,false);
    probe(cache,key+' outside',field,key+'="2"',false,true);
    probe(cache,key+' negative',field,key+'="-1"');
  }
  probe(records,'idx boundary','<x v="0"/>','<x v="2"/>',false,true);
  probe(records,'idx max','<x v="0"/>','<x v="4294967295"/>',false,true);
  probe(records,'idx overflow','<x v="0"/>','<x v="4294967296"/>');
  probe(records,'negative idx','<x v="0"/>','<x v="-1"/>');
  probe(records,'missing idx','<x v="0"/>','<x/>');
  probe(records,'short row','<m/>','',false,true);
  probe(records,'long row','<m/>','<m/><m/>',false,true);
  probe(records,'empty row',record,'<r/>');
  probe(records,'invalid value','<m/>','<alien/>');
  probe(records,'bad count','count="2"','count="3"',false,true);
  probe(records,'no count','count="2"','',true);
  probe(records,'extension tail','</pivotCacheRecords>','<extLst/></pivotCacheRecords>',true);
  probe(records,'extension first',record,'<extLst/>'+record);
  for(const key of ['n','s','d','e','b']) probe(records,'missing '+key,new RegExp('<'+key+' v="[^"]*"/>','u'),'<'+key+'/>');
  for(const [key,value] of [['n','0xFF'],['d','bad'],['b','yes']])
    probe(records,'invalid '+key,new RegExp('<'+key+' v="[^"]*"/>','u'),'<'+key+' v="'+value+'"/>');

  test(family+' S-37 required attributes, cardinality, field and record indexes',t=>{
    for(const {parts,label,accept} of controls) {
      if (accept) assert.doesNotThrow(()=>validate(map(parts)),label);
      else assert.throws(()=>validate(map(parts)),/XLSX save validation failed/u,label);
    }
    t.diagnostic(JSON.stringify({family,controls:controls.length,accepted:controls.filter(c=>c.accept).length,
      ecma:controls.filter(c=>c.old).length,iso2026:controls.filter(c=>c.current).length}));
  });

  for (const [root,edition,key] of [[ecma,'ECMA','old'],[iso,'ISO 2026','current']]) if (root)
    test(family+' '+edition+' source schema comparison',()=>{
      const schema=resolve(root,strict?'schema1':'schema4','sml.xsd');
      const input=controls.map(c=>[c.label,str(c.parts[c.part]),c[key]]);
      const code=`
import sys,json
if sys.argv[2]=='old':
    from lxml import etree
    schema=etree.XMLSchema(etree.parse(sys.argv[1],etree.XMLParser(no_network=True)))
    def errors(data):
        return [] if schema.validate(etree.fromstring(data.encode())) else list(schema.error_log)
else:
    import xmlschema
    schema=xmlschema.XMLSchema10(sys.argv[1],validation='lax',allow='local',use_fallback=False)
    issues=[e.message for e in schema.all_errors]
    assert len(issues)==7 and sum('xml:space' in e for e in issues)==5,issues
    assert all(sum('default value '+repr(v) in e for e in issues)==1 for v in ('true','false')),issues
    assert all(schema.types['CT_MeasureDimensionMap'].attributes[k].use=='required' for k in ('measureGroup','dimension'))
    assert schema.types['CT_PivotField'].attributes['numFmtId'].default=='true'
    def errors(data):
        return list(schema.iter_errors(data,use_defaults=False))
for label,content,valid in json.load(sys.stdin):
    problems=errors(content)
    if bool(problems)==valid: raise ValueError((label,problems))
`;
      const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,schema,key],{input:JSON.stringify(input)});
      assert.equal(result.status,0,String(result.stderr));
    });
}

if (fixtures) test('S-37 different valid caches cannot be interchanged, grouped members and timeline slots agree',()=>{
  const original=file=>unzipSync(readFileSync(resolve(fixtures,file)));
  const independent=original('xlsx-58-pivot-report-formulas.xlsx');
  const reports='xl/pivotTables/';
  for (const bad of [
    change(independent,reports+'_rels/sales-report.xml.rels','sales-cache.xml','echoInkCache502.xml'),
    change(independent,reports+'sales-report.xml','cacheId="501"','cacheId="502"')]) {
    assert.throws(()=>validate(map(bad)),/cacheId .* disagree/u);
    const doc=read(zipSync(bad));
    try {
      const before=digest(doc.serialize());
      assert.throws(()=>doc.compile({mode:'full'}),/cacheId .* disagree/u);
      assert.equal(digest(doc.serialize()),before);
    } finally { doc.close() }
  }
  const grouped=original('xlsx-61-pivot-layout-groups-and-shared-cache.xlsx');
  const path='xl/pivotCache/shipment-cache.xml';
  assert.throws(()=>validate(map(change(grouped,path,'<fieldGroup base="2"','<fieldGroup base="8"'))),/group base index/u);
  assert.throws(()=>validate(map(change(grouped,path,'<x v="0"/>','<x v="9"/>'))),/group item index/u);
  const timeline=original('xlsx-63-pivot-chart-slicers-and-timeline.xlsx');
  assert.throws(()=>validate(map(change(timeline,'xl/pivotCache/calendar-cache.xml','v="East"','v="Other"'))),
    /different shared items/u);
  assert.throws(()=>validate(map(change(timeline,'xl/pivotCache/shipment-records.xml','<m/>','<n v="6"/>'))),
    /record 1 has 8 columns for 4 fields/u);
});
