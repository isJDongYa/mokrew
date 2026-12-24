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
import { createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
// MS-XLSX §§2.2.4.5, 2.2.4.6, 2.6.15–25, 2.6.31–32, 2.6.93, 2.6.102, 2.6.141.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {test,after} from 'node:test';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {resolve} from 'node:path';
import {strFromU8 as text,unzipSync,zipSync} from 'fflate';
import {source,assembleWorkbookReport,replaceReportXml as change,reportParts} from '../xlsx-workbook-report-fixture.mjs';

const runFiles=xlsxSchemaCheck('pivot-field-extensions');
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const {fixtures:fx,reportFile:output}=runFiles;
const root=runFiles.schema;
const hash=v=>createHash('sha256').update(v).digest('hex');
const check=z=>validate(new Map(Object.entries(z)));
const pack=z=>zipSync(z,{mtime:new Date(2026,11,16)});
const file='xlsx-121-harbor-pivot-slicers.xlsx';
const basis=readFileSync(resolve(fx,file)),linked=readFileSync(resolve(fx,source));
const base=unzipSync(basis),external=assembleWorkbookReport(unzipSync(linked));
const summary={inputs:[{file,sha256:hash(basis)},{file:source,sha256:hash(linked)}],labels:[],compiled:[],rejections:[]};
const samples=[];
const sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const xm='http://schemas.microsoft.com/office/excel/2006/main';
const tag=(guid,inner)=>'<ext uri="{'+guid+'}" xmlns:a="'+x14+'" xmlns:b="'+x15+'" xmlns:m="'+xm+'">'+inner+'</ext>';
const list=inner=>'<extLst>'+inner+'</extLst>';
const table='xl/pivotTables/echoInkPivot1.xml',sheet='xl/worksheets/sheet2.xml',port='workbook:sheet:2';
const {cube,report,conn}=reportParts;
const data=s=>s.ast().workbook.advancedData;
const lookup=(s,path)=>[...data(s).pivotTables,...data(s).pivotCacheDefinitions].find(p=>p.partPath===path);
const one=(s,path,role,ns,index=0)=>lookup(s,path)?.fieldExtensions?.find(item=>item.role===role&&item.ns===ns&&item.index===index);
const agent=(s,scope,options={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...options}}).xlsx;
function assertRows(s,parts){
  const rows=[];
  let offset=0;
  for(let i=0;i<1000;i++){
    const page=agent(s,'extensions',{offset,limit:2});
    rows.push(...page.items.filter(o=>o.kind==='pivot-field-extension'));
    if(page.nextOffset===undefined)break;
    assert.ok(page.nextOffset>offset);
    offset=page.nextOffset;
  }
  for(const p of parts){
    const owner=lookup(s,p);
    if(!owner)continue;
    const expected=owner.fieldExtensions??[];
    const matching=rows.filter(r=>r.partPath===p);
    assert.equal(matching.length,expected.length);
    for(const [i,row] of matching.entries()){
      assert.equal(row.readOnly,true);
      assert.equal(row.cacheId,owner.cacheId);
      for(const k of ['role','index','ns','repeatLabels','pivotShowAs','isCountDistinct','aggregatedColumn','numberFormat','ignore'])
        assert.equal(row[k],expected[i][k],k);
      assert.ok(!('mdxLong' in row)&&!('tupleSet' in row)&&!('weightExpression' in row));
      if(expected[i].tupleSet)assert.equal(row.tupleRows,expected[i].tupleSet.rows.length);
    }
  }
  return rows.filter(r=>parts.includes(r.partPath));
}
function round(label,z,parts,verify,edit){
  check(z);
  const s=open('fields.xlsx',pack(z),{preview:false});
  try{
    assertRows(s,parts);
    const record={label,inputs:Object.fromEntries(parts.map(p=>[p,hash(z[p])])),edit:edit?'sheet.revisePivotFields':'sheet.setCell AZ99'};
    summary.labels.push(record);
    for(const p of parts)samples.push([label,p,text(z[p]),true]);
    const sheetId=s.ast().worksheets.keys().next().value;
    if(edit)edit(s);
    else s.apply({kind:'sheet.setCell',sheet:sheetId,cell:'AZ99',value:23});
    verify(s);
    record.agent=assertRows(s,parts);

    for(const mode of ['incremental','full']){
      const result=s.compile({mode}),saved=unzipSync(result.bytes);
      if(mode==='incremental')assert.deepEqual(result.report.unplanned,[]);
      check(saved);
      const u=open('again.xlsx',result.bytes,{preview:false});
      try{
        assert.deepEqual(assertRows(u,parts),record.agent);
        verify(u);
        if(!edit)assert.equal(agent(u,'cell',{sheetId,cell:'AZ99'}).cell.value,23);
        for(const p of parts){
          if(!edit)assert.deepEqual(saved[p],z[p],p);
          samples.push([label+' '+mode,p,text(saved[p]),true]);
        }
        summary.compiled.push({label,mode,parts:Object.fromEntries(parts.map(p=>[p,hash(saved[p])]))});
      }finally{u.close()}
    }
  }finally{s.close()}
}
function reject(label,z,part,from,to,expected,schema=false){
  const copy=change(z,part,from,to);
  assert.throws(()=>check(copy),e=>{
    assert.match(e.message,expected,label+' '+e.message);
    const concise=value=>value.length>140?value.slice(0,136)+'… ('+value.length+')':value;
    summary.rejections.push({label:concise(label),part,replacement:concise(to),reason:e.message});
    return true;
  });
  if(schema)samples.push([label,part,text(copy[part]),false]);
}
const calc='0C70D0D5-359C-4A49-802D-23BBF952B5CE',measure='57DEB092-E4DC-418E-9C9A-C0C97F8552CB';
const set='8CF416AD-EC4C-4ABA-99F5-12A058AE0983',column='B97F6D7D-B522-45F9-BDA1-12C45D357490';
const result='E15A36E0-9728-4E99-A89B-3F7291B0FE68',field='2946ED86-A175-432A-8AC1-64E0C546D7DE';
const view='962EF5D1-5CA2-4C93-8EF4-DBF5C05439D2';
const cap='<a:rowItem u="[Region].[North]" d="North_x0020_gate"/>';
const tuple='<a:tupleSet columnCount="2" rowCount="2"><a:headers><a:header hierarchyName="[Region]" uniqueName="[North]"/>'+
  '<a:header uniqueName="[Amount]"/></a:headers><a:rows><a:row>'+cap+'<a:rowItem d="Value"/></a:row>'+
  '<a:row><a:rowItem d="South"/><a:rowItem/></a:row></a:rows></a:tupleSet>';
const member=tag(calc,'<a:calculatedMember displayFolder="Metrics" dynamicSet="1" flattenHierarchies="false" hierarchizeDistinct="1">'+tuple+'</a:calculatedMember>');
const levels='<a:setLevels count="3"><a:setLevel hierarchy="0"/><a:setLevel hierarchy="-2"/><a:setLevel hierarchy="-1"/></a:setLevels>';
const setProps=tag(set,'<a:cacheHierarchy flattenHierarchies="0" measuresSet="true">'+levels+'</a:cacheHierarchy>');
const measureProps=tag(measure,'<b:calculatedMember measure="1" numberFormat="percent" measureGroup="Sales"/>');
const agg=tag(column,'<b:cacheHierarchy aggregatedColumn="0"/>');
const sourceHierarchies='<cacheHierarchy uniqueName="[Regions]" set="1" count="2">'+list(setProps)+'</cacheHierarchy>'+
  '<cacheHierarchy uniqueName="[Measures].[Total]" measure="1" count="1">'+list(agg)+'</cacheHierarchy>';
const calculated='<calculatedMembers count="2"><calculatedMember name="[Regions]" mdx="[Region].Members" set="1">'+list(member)+'</calculatedMember>'+
  '<calculatedMember name="[Measures].[Total]" mdx="[Measures].[Amount]">'+list(measureProps)+'</calculatedMember></calculatedMembers>';
const withMembers=change(change(external,cube,'<cacheHierarchies count="1">','<cacheHierarchies count="3">'),
  cube,'</cacheHierarchies>',sourceHierarchies+'</cacheHierarchies>'+calculated);
test('S-G015, 016, 044, 052 / tuples, levels, typed measure, aggregated column',()=>{
  round('Named set and implicit measure',withMembers,[cube],s=>{
    const a=one(s,cube,'calculatedMember',x14),b=one(s,cube,'calculatedMember',x15,1);
    assert.equal(a.dynamicSet,true);assert.equal(a.displayFolder,'Metrics');
    assert.deepEqual(a.tupleSet.headers.map(h=>h.uniqueName),['[North]','[Amount]']);
    assert.equal(a.tupleSet.rows[0][0].caption,'North gate');
    assert.deepEqual([b.measure,b.numberFormat,b.measureGroup],[true,'percent','Sales']);
    const h=one(s,cube,'cacheHierarchy',x14,1);
    assert.deepEqual(h.setLevels,[0,-2,-1]);
    assert.equal(h.flattenHierarchies,false);
    assert.equal(h.measuresSet,true);
    assert.equal(one(s,cube,'cacheHierarchy',x15,2).aggregatedColumn,0);
  });
});
test('S-G015, 044, 052 / long MDX, defaults and explicit measure',()=>{
  const long='M'.repeat(32768);
  let z=change(withMembers,cube,'mdx="[Measures].[Amount]"','mdx=" "');
  z=change(z,cube,measureProps,tag(calc,'<a:calculatedMember mdxLong="'+long+'"/>')+tag(measure,'<b:calculatedMember/>'));
  z=change(z,cube,'aggregatedColumn="0"','aggregatedColumn="-1"');
  round('Long MDX and explicit measure',z,[cube],s=>{
    assert.equal(one(s,cube,'calculatedMember',x14,1).mdxLong,long);
    const v=one(s,cube,'calculatedMember',x15,1);
    assert.deepEqual([v.measure,v.numberFormat],[false,'default']);
    assert.equal(one(s,cube,'cacheHierarchy',x15,2).aggregatedColumn,-1);
  });
  reject('Long MDX needs space',z,cube,'mdx=" "','mdx="X"',/mdxLong/);
  reject('Too short mdxLong',z,cube,long,long.slice(1),/mdxLong/);
});

test('S-G015, 044 / exact 3000-cell tuple bound, XML escapes and numeric measure formatting',()=>{
  const group=n=>'<a:tupleSet rowCount="'+n+'"><a:headers><a:header uniqueName="[Codes]"/></a:headers><a:rows>'+
    '<a:row><a:rowItem u="_x005F_x000A_"/></a:row>'.repeat(n)+'</a:rows></a:tupleSet>';
  const z=change(change(withMembers,cube,tuple,group(3000)),cube,'numberFormat="percent"','numberFormat="number"');
  round('3000 cells',z,[cube],s=>{
    const set=one(s,cube,'calculatedMember',x14).tupleSet;
    assert.equal(set.rows.length,3000);
    assert.equal(set.rows[2999][0].uniqueName,'_x000A_');
    assert.equal(one(s,cube,'calculatedMember',x15,1).numberFormat,'number');
  });
  reject('3001 tuple cells',z,cube,group(3000),group(3001),/dimensions/);
});
test('S-G015, 016, 044, 052 / malformed typed set and hierarchy inputs',()=>{
  const bad=(from,to,reason,schema=false)=>reject(from,withMembers,cube,from,to,reason,schema);
  bad('set="1">'+list(member),'set="0">'+list(member),/non-set/);
  bad('dynamicSet="1"','dynamicSet="yes"',/dynamicSet/,true);
  bad('displayFolder="Metrics"','displayFolder="'+'界'.repeat(65536)+'"',/displayFolder/);
  bad('columnCount="2"','columnCount="1501"',/dimensions/);
  bad('columnCount="2"','columnCount="1"',/count mismatch/);
  bad('rowCount="2"','rowCount="3"',/count mismatch/);
  bad(cap,'',/row width/);
  bad('set="1" count="2"','set="0" count="2"',/named set/);
  bad('flattenHierarchies="0"','flattenHierarchies="true"',/options mismatch/);
  bad('setLevels count="3"','setLevels count="4"',/setLevels count/);
  bad('hierarchy="-2"','hierarchy="-3"',/invalid hierarchy/);
  bad('hierarchy="0"','hierarchy="3"',/invalid hierarchy/);
  bad('hierarchy="0"','hierarchy="x"',/invalid hierarchy/,true);
  bad('numberFormat="percent"','numberFormat="scientific"',/numberFormat/,true);
  bad('numberFormat="percent"','displayFolder="alias"',/unexpected attribute/,true);
  bad('measure="1" count="1"','measure="0" count="1"',/requires a measure/);
  bad('aggregatedColumn="0"','aggregatedColumn="-2"',/aggregatedColumn/);
  bad('aggregatedColumn="0"','aggregatedColumn="3"',/aggregatedColumn/);
  bad('aggregatedColumn="0"','',/aggregatedColumn/,true);
  bad(column,set,/host, URI/);
  bad(calc,measure,/host, URI/);
});

const insertData=(z,ext,attrs='')=>change(z,table,'subtotal="sum" numFmtId="0"/>',
  'subtotal="sum" numFmtId="0"'+attrs+'>'+list(ext)+'</dataField>');
const display=(choice)=>tag(result,'<a:dataField uniqueName="[Measures].[Amount]" pivotShowAs="'+choice+'"/>');
const displays=['percentOfParent','percentOfParentRow','percentOfParentCol','percentOfRunningTotal','rankAscending','rankDescending'];
for(const choice of displays)test('S-G017 / '+choice,()=>{
  const z=insertData(base,display(choice),' baseField="0"');
  round(choice,z,[table],s=>{
    assert.equal(lookup(s,table).dataFields[0].showDataAs,choice);
    assert.equal(one(s,table,'dataField',x14).uniqueName,'[Measures].[Amount]');
  });
});
const distinct=tag(result,'<b:dataField isCountDistinct="true"/>');
test('S-G068 / distinguish x15 aggregation from x14 display',()=>{
  const z=insertData(base,distinct+display('percentOfParentCol'));
  round('Distinct and parent column',z,[table],s=>{
    const data=lookup(s,table).dataFields[0];
    assert.equal(data.subtotal,'countDistinct');
    assert.equal(data.showDataAs,'percentOfParentCol');
    assert.equal(one(s,table,'dataField',x15).isCountDistinct,true);
  });
  round('Use original subtotal',insertData(base,tag(result,'<b:dataField/>')),[table],s=>{
    assert.equal(lookup(s,table).dataFields[0].subtotal,'sum');
    assert.equal(one(s,table,'dataField',x15).isCountDistinct,false);
  });
});
test('S-G017, S-G068 / invalid display, duplicated names and ambiguous source',()=>{
  const z=insertData(base,display('rankAscending'),' baseField="0"');
  const bad=(from,to,reason,schema=false)=>reject(from,z,table,from,to,reason,schema);
  bad('baseField="0"','',/baseField/);
  bad('baseField="0"','baseField="-1"',/baseField/);
  bad('baseField="0"','baseField="5"',/baseField/);
  bad('baseField="0"','baseField="0" showDataAs="normal"',/conflicting/);
  bad('rankAscending','rankWrong',/conflicting/,true);
  bad('uniqueName="','sourceField="1" uniqueName="',/requires OLAP/);
  bad('uniqueName="','sourceField="5" uniqueName="',/out of bounds/);
  bad('uniqueName="','uniqueName="'+'T'.repeat(65536),/uniqueName/);
  bad('</dataFields>','<dataField fld="3">'+list(display('percentOfParentRow'))+'</dataField></dataFields>',/duplicate dataField/);
  bad(result,field,/host, URI/);
  reject('distinct boolean',insertData(base,distinct),table,'isCountDistinct="true"','isCountDistinct="yes"',/boolean/,true);
  reject('wrong x15 attribute',insertData(base,distinct),table,'isCountDistinct="true"','uniqueName="A"',/unexpected attribute/,true);
});

test('S-G017, 068 / advanced aggregations cannot be silently rewritten as elementary totals',()=>{
  for(const sample of [insertData(base,display('percentOfParentRow')),insertData(base,distinct)]){
    const s=open('advanced.xlsx',pack(sample),{preview:false});
    try{
      const before=lookup(s,table);
      assert.throws(()=>s.apply({...setting(true),pivotId:before.id}),/advanced PivotTable layout/);
      assert.deepEqual(lookup(s,table).dataFields,before.dataFields);

    }finally{s.close()}
  }
});
const fill=tag(field,'<a:pivotField fillDownLabels="1"/>');
const row=(z,ext)=>change(z,table,'</items></pivotField>','</items>'+list(ext)+'</pivotField>');
const setting=repeatLabels=>({kind:'sheet.revisePivotFields',sheetId:port,rowField:0,valueField:3,subtotal:'sum',
  presentation:{layout:'tabular',repeatLabels}});
test('S-G018 / create, edit existing alias, undo and redo via native pivot settings',()=>{
  for(const enabled of [true,false]){
    const z=enabled?base:row(base,fill);
    round('Author repeat '+enabled,z,[table],s=>{
      assert.equal(lookup(s,table).fields[0].repeatLabels,enabled);
      assert.equal(one(s,table,'pivotField',x14).fillDownLabels,enabled);
    },s=>{
      const target=lookup(s,table);
      assert.equal(target.fields[0].repeatLabels,!enabled);
      s.apply({...setting(enabled),pivotId:target.id});
      assert.equal(lookup(s,table).fields[0].repeatLabels,enabled);
      s.undo();assert.equal(lookup(s,table).fields[0].repeatLabels,!enabled);
      s.redo();
    });
  }
});
test('S-G018 / compact outline, non-axis, exact QName',()=>{
  const z=row(base,fill);
  const compact=change(z,table,'compact="0" showAll="0" axis="axisRow"','compact="1" outline="true" showAll="0" axis="axisRow"');
  const nonAxis=change(compact,table,' dataField="1"></pivotField>',' dataField="1">'+list(fill)+'</pivotField>');
  round('Ignored fillDownLabels',nonAxis,[table],s=>{
    for(const i of [0,3]){
      assert.equal(one(s,table,'pivotField',x14,i).fillDownLabels,true);
      assert.equal(lookup(s,table).fields[i].repeatLabels,false);
    }
  });
  const foreign=row(base,'<ext uri="other"><z:pivotField xmlns:z="urn:unrelated" fillDownLabels="1"/></ext>');
  round('Foreign element',foreign,[table],s=>{
    assert.equal(lookup(s,table).fields[0].repeatLabels,false);
    assert.equal(one(s,table,'pivotField',x14),undefined);
  });
  reject('invalid fill',z,table,'fillDownLabels="1"','fillDownLabels="wrong"',/boolean/,true);
  reject('valid URI but wrong QName',z,table,'<a:pivotField fillDownLabels','<b:pivotField fillDownLabels',/QName/);
  reject('invalid field URI',z,table,field,view,/host, URI/);
  reject('invalid ignore',z,table,'fillDownLabels="1"','ignore="1"',/discarded pivotField/);
  reject('duplicate field',z,table,fill,fill+fill,/duplicate/);
});

const cache='xl/pivotCache/echoInkCache1.xml';
const columnMarker='63CAB8AC-B538-458D-9797-405883B0398D',hierarchyMarker='F1805F06-0CD304483-9156-8803C3D141DF';
const hiddenField='<pivotField compact="0" dataField="1" defaultSubtotal="0" dragOff="0" dragToCol="0" dragToData="0" dragToPage="0" dragToRow="0" includeNewItemsInFilter="1" itemPageCount="0" outline="0" showAll="0" subtotalTop="0" topAutoShow="0">'+
  list(tag(field,'<a:pivotField ignore="1"/>'))+'</pivotField>';
const placeholder='<cacheHierarchy uniqueName="Dummy0" count="0" measure="1" set="0">'+list(tag(set,
  '<a:cacheHierarchy ignore="1" flattenHierarchies="0" hierarchizeDistinct="0"/>'))+'</cacheHierarchy>';
const ignoredColumn='<cacheField name="Dummy" numFmtId="0" level="32767" hierarchy="1">'+
  list(tag(columnMarker,'<a:cacheField ignore="1"/>'))+'</cacheField>';
const ignoredHierarchy='<pivotHierarchy dragOff="0" dragToCol="0" dragToRow="0" dragToPage="0" dragToData="1" includeNewItemsInFilter="1">'+
  list(tag(hierarchyMarker,'<a:pivotHierarchy ignore="true"/>'))+'</pivotHierarchy>';
const duplicate='<dataField fld="4" name="Other amount">'+list(tag(result,'<a:dataField sourceField="3" uniqueName="[Measures].[Other]"/>'))+'</dataField>';
function olapSource(z){
  z=change(z,cache,/<cacheSource.*?<\/cacheSource>/,'<cacheSource type="external" connectionId="24"/>');
  z=change(z,'xl/_rels/workbook.xml.rels','</Relationships>',
    '<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Id="rIdCube" Target="connections.xml"/></Relationships>');
  z=change(z,'[Content_Types].xml','</Types>',
    '<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/></Types>');
  return {...z,[conn]:external[conn]};
}
function duplicateInput(){
  let z=olapSource(base);
  z=change(z,cache,'<cacheField name="Amount"','<cacheField hierarchy="0" name="Amount"');
  z=change(z,cache,'<cacheField name="Inspected" numFmtId="0"/>',ignoredColumn);
  z=change(z,cache,'</cacheFields>','</cacheFields><cacheHierarchies count="2"><cacheHierarchy count="1" uniqueName="[Amount]" measure="1"/>'+placeholder+'</cacheHierarchies>');
  z=change(z,table,'<pivotField compact="0" showAll="0"></pivotField></pivotFields>',hiddenField+'</pivotFields>');
  z=change(z,table,'<dataFields count="1">','<dataFields count="2">');
  return change(z,table,'</dataFields>',duplicate+'</dataFields><pivotHierarchies count="2"><pivotHierarchy/>'+ignoredHierarchy+'</pivotHierarchies>');
}
const linkedMeasure=duplicateInput();
test('S-G016–018, 026, 027 / repeated OLAP measure via source field with four discard markers',()=>{
  round('Repeat measure',linkedMeasure,[cache,table],s=>{
    assert.equal(one(s,cache,'cacheHierarchy',x14,1).ignore,true);
    assert.equal(one(s,cache,'cacheField',x14,4).hierarchy,1);
    assert.equal(one(s,table,'pivotHierarchy',x14,1).ignore,true);
    assert.equal(one(s,table,'pivotField',x14,4).ignore,true);
    assert.equal(one(s,table,'dataField',x14,1).sourceField,3);
    assert.deepEqual(lookup(s,table).dataFields.map(f=>[f.field,f.sourceField]),[[3,undefined],[4,3]]);
  });
  const bad=(part,from,to,reason,schema=false)=>reject(from,linkedMeasure,part,from,to,reason,schema);
  bad(conn,'<olapPr/>','',/requires OLAP/);
  bad(conn,'name="Offline cube"','name="Offline cube" deleted="true"',/Unresolved XLSX connectionId/);
  bad(cache,'Dummy0','Dummy1',/hierarchy name or order/);
  bad(cache,'measure="1" set="0"','measure="1" set="1"',/discarded cache hierarchy/);
  bad(cache,'ignore="1" flattenHierarchies="0"','ignore="1" flattenHierarchies="1"',/discarded cache hierarchy/);
  bad(cache,'level="32767"','level="0"',/discarded cacheField/);
  bad(cache,'<a:cacheField ignore="1"','<a:cacheField ignore="0"',/discarded cacheField/);
  bad(cache,'<a:cacheField ignore="1"','<a:cacheField ignore="yes"',/boolean/,true);
  bad(table,'<a:pivotHierarchy ignore="true"','<a:pivotHierarchy ignore="no"',/boolean/,true);
  bad(table,'<a:pivotHierarchy ignore="true"','<a:pivotHierarchy ignore="false"',/requires ignore/);
  bad(table,'<pivotHierarchy dragOff="0"','<pivotHierarchy dragOff="1"',/discarded pivotHierarchy/);
  bad(table,'sourceField="3"','sourceField="2"',/unlinked/);
  bad(table,duplicate,'<dataField fld="3" name="Other amount"/>',/duplicate OLAP measure/);
  bad(table,'sourceField="3"','',/orphaned ignored/);
  bad(table,ignoredHierarchy,'<pivotHierarchy/>',/unlinked/);
});
const conditionalId='{E8D7BA2A-0E2A-4715-8DEB-D25C73C382D2}';
const ownerRule=tag('78C0D931-6437-407D-A8EE-F0AAD7539E65','<a:conditionalFormattings><a:conditionalFormatting pivot="1">'+
  '<a:cfRule type="expression" priority="5" id="'+conditionalId+'"><m:f>B4&gt;0</m:f></a:cfRule>'+
  '<m:sqref>B4:B5</m:sqref></a:conditionalFormatting></a:conditionalFormattings>');
const tupleItems='<a:tupleItems><a:tupleItem>[Region].[North]</a:tupleItem><a:tupleItem>[Measures].[Sales]</a:tupleItem></a:tupleItems>';
const numeric='<a:editValue valueType="number">45.5</a:editValue>';
const areas='<references count="1"><reference field="0" count="1" selected="1"><x v="0"/></reference></references>';
const whatIf=value=>'<a:pivotEdit><a:userEdit>'+value+'</a:userEdit>'+tupleItems+'<a:pivotArea field="0" type="normal">'+areas+'</a:pivotArea></a:pivotEdit>';
const edits='<a:pivotEdits>'+whatIf('<m:f>B4+25</m:f>')+whatIf(numeric)+'</a:pivotEdits>';
const changes='<a:pivotChanges><a:pivotChange allocationMethod="weightedIncrement" weightExpression="[Measures].[Weight]">'+numeric+tupleItems+'</a:pivotChange></a:pivotChanges>';
const formats='<a:conditionalFormats count="1"><a:conditionalFormat scope="data" type="none" priority="5" id="'+conditionalId+'">'+
  '<a:pivotAreas count="1"><pivotArea field="3" type="data"/></a:pivotAreas></a:conditionalFormat></a:conditionalFormats>';
const reportView=tag(view,'<a:pivotTableDefinition altText="Quarter_x0020_sales" altTextSummary="North" fillDownLabelsDefault="1" visualTotalsForSets="1" calculatedMembersInFilters="true" enableEdit="1" autoApply="1" allocationMethod="weightedAllocation" weightExpression="[Measures].[Weight]" hideValuesRow="1">'+
  edits+changes+formats+'</a:pivotTableDefinition>');
const sheetRules=change(olapSource(base),sheet,'</worksheet>',list(ownerRule)+'</worksheet>');
const withView=change(sheetRules,table,'</pivotTableDefinition>',list(reportView)+'</pivotTableDefinition>');
test('S-G019 / extended options, what-if formulas, typed values, tuples and conditional rules',()=>{
  round('What-if view',withView,[table],s=>{
    const v=one(s,table,'pivotTableDefinition',x14);
    for(const k of ['fillDownLabelsDefault','visualTotalsForSets','calculatedMembersInFilters','enableEdit','autoApply','hideValuesRow'])assert.equal(v[k],true,k);
    assert.deepEqual([v.altText,v.altTextSummary,v.allocationMethod],['Quarter sales','North','weightedAllocation']);
    assert.deepEqual(v.edits.map(e=>e.input),[{valueType:'formula',value:'B4+25'},{valueType:'number',value:'45.5'}]);
    assert.equal(v.edits[0].area.attributes.field,'0');
    assert.deepEqual(v.edits[0].area.references,[{field:0,indexes:[0]}]);
    assert.deepEqual(v.changes[0].tupleItems,['[Region].[North]','[Measures].[Sales]']);
    assert.equal(v.changes[0].allocationMethod,'weightedIncrement');
    assert.equal(v.formats[0].areas[0].attributes.field,'3');
    assert.equal(v.formats[0].id,conditionalId);
  });
  round('Workbook report',external,[report],s=>{
    const v=one(s,report,'pivotTableDefinition',x14);
    assert.equal(v.enableEdit,false);
    assert.equal(v.hideValuesRow,false);
    assert.equal(v.allocationMethod,'equalAllocation');
  });
});
test('S-G019 / preserve all five declared value types, owning range and formula alternative',()=>{
  const values=[['dateTime','2026-12-16T01:35:00'],['boolean','true'],['error','#N/A'],['number','3.75'],['string','A_x0020_B']];
  const inputs=values.map(([key,value])=>whatIf('<a:editValue valueType="'+key+'">'+value+'</a:editValue>')).join('');
  const z=change(withView,table,whatIf(numeric),inputs);
  round('Typed what-if inputs',z,[table],s=>{
    const all=one(s,table,'pivotTableDefinition',x14).edits.map(e=>[e.input.valueType,e.input.value]);
    assert.deepEqual(all,[['formula','B4+25'],...values.slice(0,4),['string','A B']]);
  });
});
test('S-G019 / invalid what-if records and missing conditional formatting links',()=>{
  const bad=(from,to,why,xsd=false)=>reject(from,withView,table,from,to,why,xsd);
  bad('altTextSummary="North"','altTextSummary="'+'Z'.repeat(2001)+'"',/too long/);
  bad('enableEdit="1"','enableEdit="maybe"',/boolean/,true);
  bad('weightedIncrement','equalIncrement',/weightExpression/);
  bad('weightedAllocation','other',/allocationMethod/,true);
  bad('<m:f>B4+25</m:f>',numeric+numeric,/userEdit/,true);
  bad('B4+25','!B4+25',/formula token/);
  bad('valueType="number"','valueType="null"',/valueType/,true);
  bad('>45.5<','><',/length/);
  bad('>45.5<','>'+'2'.repeat(32768)+'<',/length/);
  bad(edits+changes,changes+edits,/unexpected child/,true);
  bad(tupleItems,'<a:tupleItems/>',/count/,true);
  bad(areas,'<a:references/>',/pivotArea namespace/,true);
  bad('type="normal"','type="normal" labelOnly="yes"',/boolean/,true);
  bad('selected="1"','selected="yes"',/boolean/,true);
  bad('field="0" count="1"','field="0" count="2"',/reference count/);
  bad('scope="data"','scope="other"',/scope/,true);
  bad('type="none"','type="all"',/scope/);
  bad('priority="5"','priority="0"',/priority/);
  bad('priority="5"','priority="6"',/mismatch/);
  bad(conditionalId,'{F8D7BA2A-0E2A-4715-8DEB-D25C73C382D2}',/mismatch/);
  reject('owner must be pivot',withView,sheet,'pivot="1"','pivot="0"',/mismatch/);
});

test('S-G018/019 / new row and column adopt the report default, explicit row action takes precedence',()=>{
  const options=tag(view,'<a:pivotTableDefinition fillDownLabelsDefault="1"/>');
  const settings=change(base,table,'</pivotTableDefinition>',list(options)+'</pivotTableDefinition>');
  const payload=tag(result,'<b:dataField isCountDistinct="false"/>')+tag(result,'<a:dataField uniqueName="amount_label"/>');
  const z=insertData(settings,payload);
  for(const explicit of [undefined,false]){
    round('New axes, override '+explicit,z,[table],s=>{
      assert.equal(one(s,table,'pivotTableDefinition',x14).fillDownLabelsDefault,true);
      assert.equal(lookup(s,table).fields[1].repeatLabels,explicit??true);
      assert.equal(lookup(s,table).fields[2].repeatLabels,true);
      assert.equal(one(s,table,'dataField',x14).uniqueName,'amount_label');
      assert.equal(one(s,table,'dataField',x15).isCountDistinct,false);
    },s=>{
      s.apply({...setting(explicit),rowField:1,columnField:2,pivotId:lookup(s,table).id});
    });
  }
});

if(root)test('Independent §§5.1, 5.3–4 extension and ECMA-376 host schema validation',()=>{
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',String.raw`
from pathlib import Path
from lxml import etree as et
from tempfile import TemporaryDirectory
from zipfile import ZipFile, is_zipfile
from collections import Counter
import sys,re,json,hashlib,copy
base=Path(sys.argv[1]).resolve()
x14,x15,xm,main,fx=sys.argv[2:]
doc=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in doc
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+','',doc.decode(),flags=re.S)
xs='http://www.w3.org/2001/XMLSchema'
parser=et.XMLParser(no_network=True,resolve_entities=False)
digest=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()
sml=base/'schema4'/'sml.xsd'
shared=base/'schema4'/'shared-commonSimpleTypes.xsd'
host=et.XMLSchema(et.parse(str(sml),parser))
def schema(ns):
 return et.Element('{'+xs+'}schema',nsmap={'xsd':xs,None:ns,'x':main,'xm':xm},targetNamespace=ns,elementFormDefault='qualified')
def declarations(ns,names,source=None):
 if source is None:
  body=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(ns)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
  source=et.fromstring(body.encode(),parser)
 fragment=schema(ns)
 if ns==main:
  et.SubElement(fragment,'{'+xs+'}include',schemaLocation=sml.as_uri())
 else:
  et.SubElement(fragment,'{'+xs+'}import',namespace=main,schemaLocation='main.xsd')
  if ns==x14:et.SubElement(fragment,'{'+xs+'}import',namespace=xm,schemaLocation='xm.xsd')
 keys=set(names.split())
 for item in source:
  if item.get('name') in keys:
   keys.remove(item.get('name'))
   fragment.append(copy.deepcopy(item))
 assert not keys, keys
 return et.tostring(fragment)
common='calculatedMember cacheHierarchy dataField'
older=common+' pivotField pivotTableDefinition pivotHierarchy cacheField'
types=' CT_CalculatedMember CT_CacheHierarchy CT_DataField'
details=''' CT_TupleSet CT_TupleSetHeaders CT_TupleSetHeader CT_TupleSetRows CT_TupleSetRow CT_TupleSetRowItem CT_SetLevels CT_SetLevel
ST_PivotShowAs CT_PivotField CT_PivotHierarchy CT_CacheField CT_PivotTableDefinition CT_PivotEdits CT_PivotEdit CT_PivotChanges
CT_PivotChange CT_PivotUserEdit CT_PivotEditValue ST_PivotEditValueType CT_TupleItems ST_AllocationMethod CT_ConditionalFormats CT_ConditionalFormat'''
with TemporaryDirectory() as tmp:
 def make(name,*args):
  file=Path(tmp)/(name+'.xsd')
  file.write_bytes(declarations(*args))
  return file
 # xlbasictypes locates these two shared types in the SML namespace.
 make('main',main,'ST_Xstring ST_Guid',et.parse(str(shared),parser).getroot())
 make('xm',xm,'f')
 schemas={uri:et.XMLSchema(et.parse(str(make(name,uri,names)),parser)) for uri,name,names in [
  (x14,'x14',older+types+details),(x15,'x15',common+types+' ST_CalcMemNumberFormat')]}
lookup={'{'+ns+'}'+key:label+':'+key for label,ns,names in [('x14',x14,older),('x15',x15,common)] for key in names.split()}
seen=Counter()
files=sorted(Path(fx).glob('*.xlsx'))
unpacked=0
for path in files:
 if not is_zipfile(path):continue
 with ZipFile(path) as z:
  unpacked+=1
  hits=set()
  candidates={name for name in z.namelist() if re.search(r'(^|/)(pivotTables|pivotCache)/[^/]+\.xml$',name)}
  for override in et.fromstring(z.read('[Content_Types].xml'),parser):
   if override.get('ContentType','').endswith(('.pivotTable+xml','.pivotCacheDefinition+xml')):
    candidates.add(override.get('PartName').lstrip('/'))
  for name in candidates:
   hits.update(lookup[n.tag] for n in et.fromstring(z.read(name),parser).iter() if n.tag in lookup)
  seen.update(hits)
stats={name:dict(valid=0,invalid=0,originals=seen[name]) for name in lookup.values()}
hosts=Counter()
for label,part,xml,valid in json.load(sys.stdin):
 tree=et.fromstring(xml.encode(),parser)
 assert host.validate(tree),(label,part,str(host.error_log))
 hosts[et.QName(tree).localname]+=1
 rejected=0
 for n in tree.iter():
  if n.tag not in lookup:continue
  scope=schemas[et.QName(n).namespace]
  ok=scope.validate(n)
  assert ok or not valid,(label,part,str(scope.error_log))
  rejected+=not ok
  stats[lookup[n.tag]]['valid' if ok else 'invalid']+=1
 assert rejected==int(not valid),(label,part,rejected)
print(json.dumps(dict(msSha256=hashlib.sha256(doc).hexdigest(),smlSha256=digest(sml),sharedSha256=digest(shared),
 files=len(files),zips=unpacked,hosts=hosts,stats=stats)))
`,root,x14,x15,xm,sml,fx],{input:JSON.stringify(samples),encoding:'utf8',maxBuffer:16*1024*1024});
  assert.equal(proc.status,0,proc.stderr);
  summary.schema=JSON.parse(proc.stdout);
  for(const [key,stats] of Object.entries(summary.schema.stats))assert.ok(stats.valid>0&&stats.invalid>0,key);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(summary,null,2)+'\n')});
