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
import {test} from 'node:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as session,
  xlsxFixtureBaseline, xlsxPart } from '../xlsx-session.mjs';
import { documentCheck, installed } from '../document-check.mjs';

const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');
const { cellImageNamespace } = await xlsxPart('compatibility/displayImages.js');
const { fixtures } = documentCheck('xlsx', 'table-filters');
const files = [...xlsxFixtureBaseline(fixtures)].filter(name => name.endsWith('.xlsx')).sort();
const data=name=>readFileSync(join(fixtures,name));
const fixture=n=>unzipSync(data(files.find(name=>name.startsWith('xlsx-'+n+'-'))));
const open=bytes=>session('copy.xlsx',bytes instanceof Uint8Array?bytes:zipSync(bytes),{preview:false});
const sheetId='workbook:sheet:1';
const sheet=(doc,id=sheetId)=>doc.ast().worksheets.get(id);
const cell=(doc,ref,id)=>sheet(doc,id).cells.find(c=>c.reference===ref);
const table=doc=>sheet(doc).tables[0];
const hidden=doc=>sheet(doc).rows.filter(row=>row.hidden).map(row=>row.index);
const edit=(doc,action,params={})=>doc.apply({kind:'sheet.manageStructuredTable',sheetId,
  ...(action==='create'?{}:{tableId:table(doc).id}),action,...params});
const update=(doc,params)=>doc.apply({kind:'sheet.updateTable',sheetId,tableId:table(doc).id,...params});
const set=(doc,cell,value,formula)=>doc.apply({kind:'sheet.setCell',sheet:sheetId,cell,value,
  ...(formula?{formula:{kind:'normal',text:formula}}:{})});
const fill=(doc,startCell,values)=>doc.apply({kind:'sheet.setRange',sheet:sheetId,startCell,values});
const worksheet='xl/worksheets/sheet1.xml';
function rejected(doc,action,reason) {
  const state=doc.state();
  assert.throws(action,reason);
  assert.deepEqual(doc.state(),state);
}
function mutate(parts,key,before,after) {
  const source=strFromU8(parts[key]);
  const xml=source.replace(before,after);
  assert.notEqual(source,xml,key);
  return {...parts,[key]:strToU8(xml)};
}
function round(doc,verify) {
  for (const mode of ['incremental','full']) {
    const bytes=doc.compile({mode}).bytes;
    const copy=open(bytes);
    try {verify(copy,unzipSync(bytes),mode)} finally {copy.close()}
  }
}
const host=(doc,path)=>{
  for (const ws of doc.ast().worksheets.values()) {
    if (ws.partPath===path) return {id:ws.id,filter:ws.autoFilter};
    const object=ws.tables.find(item=>item.partPath===path);
    if (object) return {id:ws.id,filter:object.filter,object};
  }
  throw new Error('Missing table/filter host '+path);
};

test('S-31 S-P21 · original table parts + 25 omitted refs and 5 omitted values survive unrelated writes and can be repaired',()=>{
  const count={tables:0,tableRefs:0,sheetRefs:0,values:0,custom:0};
  for (const name of files) {
    const bytes=data(name);
    if (bytes[0]!==0x50) continue;
    const parts=unzipSync(bytes);
    const targets=new Map();
    const tables=[];
    for (const key of Object.keys(parts).sort()) {
      if (!/^xl\/(tables|worksheets)\/[^/]+\.xml$/u.test(key)) continue;
      const xml=strFromU8(parts[key]);
      if (key.startsWith('xl/tables/')) tables.push(key);
      for (const [tag,attribute] of [['autoFilter','ref'],['filter','val'],['customFilter','val']]) {
        const pattern=new RegExp('<(?:\\w+:)?'+tag+'\\s[^>]*?\\b'+attribute+'="([^"]*)"[^>]*>','u');
        const match=pattern.exec(xml);
        if (!targets.has(tag)&&match) targets.set(tag,{key,attribute,markup:match[0],original:match[1]});
      }
    }
    if (!targets.size&&!tables.length) continue;
    const source=open(bytes);
    try {
      const compiled=unzipSync(source.compile({mode:'full'}).bytes);
      const family=source.ast().workbook.conformance;
      for (const key of tables) {
        const before=host(source,key).object;
        const xml=strFromU8(parts[key]);
        const connection=/\bconnectionId="(\d+)"/u.exec(xml)?.[1];
        assert.equal(before.connectionId,connection===undefined?undefined:Number(connection),name);
        const [first,last=first]=before.range.split(':');
        if (before.filter) assert.equal(before.filter.reference,first+':'+last.replace(/\d+$/u,n=>String(Number(n)-before.totalsRowCount)));
        const selected=[{path:key,contentType:'application/xml'}];
        for (const p of [parts,compiled]) {
          const result=validateOoxmlSchema(new Map(Object.entries(p)),selected,family);
          assert.equal(result.checkedParts,1);
          assert.deepEqual(result.issues,[],name);
        }
        count.tables++;
      }
      for (const [tag,{key,attribute,markup,original}] of targets) {
        assert.ok(strFromU8(compiled[key]).includes(attribute+'="'+original+'"'),name);
        const changed=mutate(parts,key,markup,markup.replace(' '+attribute+'="'+original+'"',''));
        const originalBytes=Buffer.from(zipSync(changed));
        const doc=open(originalBytes);
        try {
          assert.deepEqual(doc.serialize(),originalBytes);
          const {id,filter,object}=host(doc,key);
          const diagnosed=model=>tag==='autoFilter'?model.missingReference:
            model.columns.some(c=>c.criteria?.missingValues);
          assert.equal(diagnosed(filter),true,name+' '+tag);
          doc.apply({kind:'sheet.setCell',sheet:id,cell:'XFD91',value:1});
          round(doc,(after,out)=>{
            if (object) assert.deepEqual(out[key],changed[key]);
            assert.equal(diagnosed(host(after,key).filter),true,name+' '+tag);
          });
          if (object) {
            doc.apply({kind:'sheet.updateTable',sheetId:id,tableId:object.id,autoFilter:true});
            count.tableRefs++;
          } else {
            // Reassigning a missing worksheet range uses an explicit user choice.
            // Resupply missing criteria from this copy's known-good control.
            doc.apply({kind:'sheet.setAutoFilter',sheetId:id,filter:host(source,key).filter});
            count[tag==='autoFilter'?'sheetRefs':tag==='filter'?'values':'custom']++;
          }
          round(doc,(after,out)=>{
            const restored=host(after,key).filter;
            assert.ok(!diagnosed(restored),name);
            assert.equal(restored.reference,host(source,key).filter.reference,name);
            assert.ok(strFromU8(out[key]).includes(attribute+'="'+original+'"'),name);
          });
          console.log('repair',name,key,tag,attribute);
        } finally {doc.close()}
      }
    } finally {source.close()}
  }
  assert.deepEqual(count,{tables:27,tableRefs:16,sheetRefs:9,values:3,custom:2});
  console.log(count);
});

test('C-081 S-35 · create, calculate, rename, append, resize, subtotal, table to range',()=>{
  const doc=blank('table.xlsx');
  try {
    fill(doc,'B2',[['Unit','Unit',null],['a',12,null],['b',16,null]]);
    edit(doc,'create',{range:'B2:D4',header:true,name:'Orders'});
    assert.deepEqual(table(doc).columns.map(c=>c.name),['Unit','Unit 2','Column3']);
    edit(doc,'rename-column',{column:1,name:'Quantity'});
    edit(doc,'column-formula',{column:2,formula:'=C3*$A$1'});
    set(doc,'A1',10);
    set(doc,'H1',null,'SUM(Orders[Quantity])');
    set(doc,'H2',null,'IF(1,"Orders[Quantity]",Orders[Quantity])');
    edit(doc,'rename-column',{column:1,name:'Count'});
    update(doc,{name:'Metrics',style:{showFirstColumn:true,showLastColumn:true,showRowStripes:false,showColumnStripes:true}});
    assert.equal(cell(doc,'H1').formula.text,'SUM(Metrics[Count])');
    assert.equal(cell(doc,'H2').formula.text,'IF(1,"Orders[Quantity]",Metrics[Count])');
    edit(doc,'totals',{show:true});
    edit(doc,'total-function',{column:1,function:'sum'});
    const append={kind:'sheet.appendRecord',sheetId,range:'B2:D5',destination:'B5',values:['c','8']};
    doc.apply(append);
    const check=copy=>{
      const t=table(copy);
      assert.equal(t.range,'B2:D6');
      assert.equal(t.filter.reference,'B2:D5');
      assert.equal(t.totalsRowCount,1);
      assert.equal(cell(copy,'D5').formula.text,'C5*$A$1');
      assert.equal(cell(copy,'C6').formula.text,'SUBTOTAL(109,Metrics[Count])');
      assert.equal(cell(copy,'H1').formula.text,'SUM(Metrics[Count])');
    };
    check(doc);
    round(doc,check);
    doc.undo();assert.equal(table(doc).range,'B2:D5');
    doc.redo();check(doc);
    set(doc,'E2','Memo');
    set(doc,'D7',99);
    edit(doc,'resize',{range:'B2:E9'});
    const verify=copy=>{
      const t=table(copy);
      assert.equal(t.range,'B2:E9');
      assert.equal(t.filter.reference,'B2:E8');
      assert.equal(t.columns[3].name,'Memo');
      assert.equal(cell(copy,'C9').formula.text,'SUBTOTAL(109,Metrics[Count])');
      assert.equal(cell(copy,'D6').formula.text,'C6*$A$1');
      assert.equal(cell(copy,'D7').content.value,99);
      assert.equal(cell(copy,'D8').formula.text,'C8*$A$1');
      assert.deepEqual(t.style,{name:'TableStyleMedium2',showFirstColumn:true,showLastColumn:true,showRowStripes:false,showColumnStripes:true});
      assert.equal(t.connectionId,undefined);
    };
    verify(doc);round(doc,verify);
    edit(doc,'totals',{show:false});
    edit(doc,'resize',{range:'B2:D7'});
    const removed=table(doc);
    assert.equal(removed.filter.reference,'B2:D7');
    assert.equal(cell(doc,'D7').content.value,99);
    edit(doc,'convert');
    round(doc,(copy,out)=>{
      assert.deepEqual(sheet(copy).tables,[]);
      assert.ok(!(removed.partPath in out));
      assert.ok(!strFromU8(out['[Content_Types].xml']).includes(removed.partPath));
      assert.ok(!strFromU8(out[worksheet]).includes('tableParts'));
      assert.ok(!Object.entries(out).filter(([part])=>part.endsWith('.rels')).some(([,v])=>strFromU8(v).includes('/table"')));
      assert.ok(!cell(copy,'H1').formula.text.includes('Metrics['));
      assert.ok(cell(copy,'H1').formula.text.includes('$C$3:$C$7'));
      assert.ok(cell(copy,'H2').formula.text.includes('"Orders[Quantity]"'));
    });
    doc.undo();
    assert.equal(table(doc).name,'Metrics');
  } finally {doc.close()}
});

test('S-35 · preserve mapped columns and their target ranges when editing shape',async()=>{
  const parts=fixture(81);
  const path='xl/tables/mapped-notes.xml';
  const xml='xl/sounding-maps.xml';
  const doc=open(parts);
  try {
    const {id,object}=host(doc,path);
    const initial=object.columns.map(c=>c.xmlColumn);
    assert.ok(initial.every(Boolean));
    const change=(action,fields)=>doc.apply({kind:'sheet.manageStructuredTable',sheetId:id,tableId:object.id,action,...fields});
    rejected(doc,()=>change('resize',{range:'A3:B5'}),/bound XML/u);
    rejected(doc,()=>change('convert',{}),/dependent relationships|XML bindings/u);
    change('rename-column',{column:1,name:'Sample'});
    change('resize',{range:'A3:D7'});
    const check=async(copy,out)=>{
      const t=host(copy,path).object;
      assert.equal(t.range,'A3:D7');
      assert.equal(t.columns[1].name,'Sample');
      assert.deepEqual(t.columns.slice(0,3).map(c=>c.xmlColumn),initial);
      assert.equal(t.columns[3].xmlColumn,undefined);
      assert.deepEqual(out[xml],parts[xml]);
      const all=await copy.readWorkbookView({view:'xmlMap'});
      assert.deepEqual(all.maps[0].bindings.filter(b=>b.part===path).map(b=>[b.first,b.last]),[['A4','A7'],['B4','B7'],['C4','C7']]);
    };
    for (const mode of ['incremental','full']) {
      const bytes=doc.compile({mode}).bytes;
      const copy=open(bytes);
      try { await check(copy,unzipSync(bytes)) } finally {copy.close()}
    }
    change('resize',{range:'A3:C5'});
    round(doc,copy=>assert.deepEqual(host(copy,path).object.columns.map(c=>c.xmlColumn),initial));
  } finally {doc.close()}
});

test('S-31 C-083 · zero, empty text and missing fields, combined filters, grouping and row origins',()=>{
  const seed=blank('filters.xlsx');
  const reference='B2:D7';
  fill(seed,'B2',[
    ['Zone','Tag','Date'],['East','Code-1',45292],['North','Code-2',45293],
    ['West','Code-3',45294],['East','Other',45323],['East','Code-5',45324],
  ]);
  const group=mutate(unzipSync(seed.serialize()),worksheet,/<row r="5"/u,'<row r="5" hidden="1" outlineLevel="1"');
  seed.close();
  const doc=open(group);
  try {
    const filter=(columnId,criteria,range=reference)=>doc.apply({kind:'sheet.setAutoFilterColumn',sheetId,reference:range,columnId,criteria});
    const replace=filter=>doc.apply({kind:'sheet.setAutoFilter',sheetId,filter});
    doc.apply({kind:'sheet.setRowProperties',sheetId,row:4,hidden:true});
    doc.apply({kind:'sheet.filterRange',sheetId,range:reference,hasHeader:true,column:1,acceptedValues:['North','East']});
    assert.deepEqual(hidden(doc),[4,5]);
    filter(1,{kind:'custom',conditions:[{operator:'equal',value:'Code-*'}]});
    assert.deepEqual(hidden(doc),[4,5,6]);
    filter(2,{kind:'values',dateGroups:[{year:2024,month:1,grouping:'month'}]});
    assert.deepEqual(hidden(doc),[4,5,6,7]);
    const verify=copy=>{
      const ws=sheet(copy);
      assert.deepEqual(hidden(copy),[4,5,6,7]);
      assert.equal(ws.rows.find(r=>r.index===5).outlineLevel,1);
      assert.deepEqual(ws.autoFilter.columns[0].criteria.values,['North','East']);
      assert.deepEqual(ws.autoFilter.columns[2].criteria.dateGroups,[{year:2024,month:1,grouping:'month'}]);
    };
    round(doc,verify);
    filter(2,null); filter(1,null); filter(0,null);
    round(doc,copy=>assert.deepEqual(hidden(copy),[4,5]));
    for (const action of [
      ()=>replace({columns:[]}),
      ()=>filter(0,{kind:'values',values:[undefined]}),
      ()=>filter(0,{kind:'values',values:[null]}),
      ()=>filter(1,{kind:'custom',conditions:[{operator:'equal'}]}),
    ]) rejected(doc,action,/reference|comparison value/u);
    rejected(doc,()=>filter(3,{kind:'values',values:['x']}),/outside/u);
    for (const ref of ['B2:F8','B2:C7']) {
      filter(0,{kind:'values',values:['',0]},ref);
      filter(1,{kind:'custom',conditions:[{operator:'notEqual',value:''},{operator:'notEqual',value:0}]},ref);
      round(doc,(copy,out)=>{
        const auto=sheet(copy).autoFilter;
        assert.equal(auto.reference,ref);
        assert.deepEqual(auto.columns[0].criteria.values,['','0']);
        assert.deepEqual(auto.columns[1].criteria.conditions.map(c=>c.value),['','0']);
        assert.equal((strFromU8(out[worksheet]).match(/\bval="(?:0)?"/gu)??[]).length,4);
      });
      filter(1,null,ref); filter(0,null,ref);
    }
    replace({reference,columns:[{columnId:0,criteria:{kind:'values',values:['West']}}]});
    assert.deepEqual(hidden(doc),[3,4,5,6,7]);
    replace({reference,columns:[{columnId:0,criteria:{kind:'values',values:['East']}}]});
    assert.deepEqual(hidden(doc),[4,5]);
    replace({reference,columns:[{columnId:0,criteria:{kind:'values',values:['North']}}]});
    replace(null);
    round(doc,copy=>{
      assert.equal(sheet(copy).autoFilter,undefined);
      assert.deepEqual(hidden(copy),[4,5]);
    });
  } finally {doc.close()}
});

test('S-31 · absolute key bounds and sort flags, time filter and bad sort ranges',()=>{
  const doc=blank('sort.xlsx');
  try {
    const apply=sortState=>doc.apply({kind:'sheet.setSortState',sheetId,sortState});
    const state={reference:'$C$2:$F$7',columnSort:true,caseSensitive:true,sortMethod:'stroke',
      conditions:[{reference:'$C$4:$F$4',descending:true},{reference:'C5:F5',customList:'A,B'}]};
    apply(state);
    round(doc,(copy,out)=>{
      const sorted=sheet(copy).sortState;
      assert.deepEqual([sorted.reference,sorted.columnSort,sorted.caseSensitive,sorted.sortMethod],['C2:F7',true,true,'stroke']);
      assert.deepEqual(sorted.conditions.map(c=>[c.reference,c.descending,c.customList]),[['C4:F4',true,undefined],['C5:F5',false,'A,B']]);
      assert.match(strFromU8(out[worksheet]),/ref="\$C\$4:\$F\$4"/u);
    });
    rejected(doc,()=>apply({...state,conditions:[{reference:'A4:F4'}]}),/outside sortState/u);
    rejected(doc,()=>apply({...state,conditions:Array(65).fill({reference:'C4:F4'})}),/64/u);
    apply(null);
    doc.apply({kind:'sheet.setAutoFilter',sheetId,filter:{reference:'B4:D8',
      columns:[{columnId:2,criteria:{kind:'dynamic',type:'today',value:45292,maximumValue:45293}}]}});
    doc.apply({kind:'document.setConformance',conformance:'strict'});
    round(doc,copy=>{
      const criteria=sheet(copy).autoFilter.columns[0].criteria;
      assert.equal(criteria.type,'today');
      assert.match(criteria.valueIso,/2024-01-01/u);
      assert.match(criteria.maximumValueIso,/2024-01-02/u);
    });
  } finally {doc.close()}
});

test('S-P21 · table cardinality, optional name and column count, style defaults, unsafe deletions and wrong owner',()=>{
  const seed=blank('defaults.xlsx');
  fill(seed,'A1',[['Item','Num'],['first',5],['last',10]]);
  edit(seed,'create',{range:'A1:B3',name:'Samples'});
  const key=table(seed).partPath;
  const parts=unzipSync(seed.serialize());
  seed.close();
  const source=mutate(parts,key,/ name="Samples"| count="2"| totalsRowShown="0"| show(?:FirstColumn|LastColumn|RowStripes|ColumnStripes)="[01]"/gu,'');
  const bad=(p,pattern)=>assert.throws(()=>{
    const d=open(p);
    try {d.compile({mode:'full'})} finally {d.close()}
  },pattern);
  const sheetLinks='xl/worksheets/_rels/sheet1.xml.rels';
  const tableLink=strFromU8(parts[sheetLinks]).match(/<Relationship [^>]*\/table"[^>]*\/>/u)[0];
  bad(mutate(parts,worksheet,/ r:id="[^"]+"/u,''),/relationship id/u);
  bad(mutate(parts,worksheet,'tableParts count="1"','tableParts count="2"'),/count/u);
  bad(mutate(parts,sheetLinks,tableLink,tableLink.replace('Target=','TargetMode="External" Target=')),/relationship|external/iu);
  bad(mutate(parts,'[Content_Types].xml','spreadsheetml.table+xml','spreadsheetml.unknown+xml'),/content type/iu);
  bad(mutate(parts,key,'<table ','<table bad="1" '),/attribute|invalid/iu);
  bad(mutate(parts,key,'<tableColumns count="2"','<tableColumns count="3"'),/count/u);
  bad(mutate(parts,key,'ref="A1:B3"','ref="A1:C3"'),/count/u);
  bad(mutate(parts,key,'autoFilter ref="A1:B3"','autoFilter ref="A1:B2"'),/autoFilter/u);
  bad(mutate(parts,key,'headerRowCount="1"','headerRowCount="0"'),/header/u);
  bad(mutate(parts,key,'totalsRowCount="0"','totalsRowCount="3"'),/row counts/u);
  const rel=key.replace(/\/([^/]+)$/u,'/_rels/$1.rels');
  bad({...parts,[rel]:strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="bad" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" TargetMode="External" Target="https://example.invalid/"/></Relationships>')},/outgoing/u);
  for(const explicit of [false,true]) {
    const doc=open(explicit?mutate(source,key,'<table ','<table connectionId="0" '):source);
    try {
      const t=table(doc);
      assert.equal(t.name,'Samples');
      assert.equal(t.totalsRowShown,true);
      assert.equal(t.totalsRowCount,0);
      assert.deepEqual(t.style,{name:'TableStyleMedium2',showFirstColumn:false,showLastColumn:false,showRowStripes:false,showColumnStripes:false});
      edit(doc,'resize',{range:'A1:C5'});
      round(doc,(copy,out)=>{
        assert.equal(cell(copy,'B3').content.value,10);
        assert.equal(table(copy).connectionId,explicit?0:undefined);
        assert.equal(table(copy).filter.reference,'A1:C5');
        assert.ok(!strFromU8(out[key]).includes('name="Samples"'));
      });
      edit(doc,'totals',{show:true});
      assert.equal(table(doc).totalsRowCount,1);
      edit(doc,'totals',{show:false});
      edit(doc,'header',{show:false});
      assert.equal(table(doc).headerRowCount,0);
      assert.equal(table(doc).autoFilter,false);
      edit(doc,'header',{show:true});
      round(doc,copy=>assert.equal(table(copy).filter.reference,'A1:C5'));
    } finally {doc.close()}
  }
});

const groups=['year','month','day','hour','minute','second'];
const operators=['equal','lessThan','lessThanOrEqual','notEqual','greaterThanOrEqual','greaterThan'];
const sortMethods=['none','stroke','pinYin'];
const sortBy=['value','cellColor','fontColor','icon'];
const functions=['none','sum','min','max','average','count','countNums','stdDev','var','custom'];
const kinds=['worksheet','xml','queryTable'];
const icons=['3Arrows','3ArrowsGray','3Flags','3TrafficLights1','3TrafficLights2','3Signs','3Symbols','3Symbols2',
  '4Arrows','4ArrowsGray','4RedToBlack','4Rating','4TrafficLights','5Arrows','5ArrowsGray','5Rating','5Quarters'];
for(const family of ['strict','transitional']) test('S-P21 S-31 S-35 · schema declarations in worksheet and table hosts · '+family,()=>{
  const strict=family==='strict';
  const ns=strict?'http://purl.oclc.org/ooxml/spreadsheetml/main':'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const check=(label,body,ok=true)=>{
    const xml=body.replace(/^<(\w+)/u,'<$1 xmlns="'+ns+'" xmlns:r="'+rel+'"');
    const path='test.xml';
    const report=validateOoxmlSchema(new Map([[path,strToU8(xml)]]),[{path,contentType:'application/xml'}],family);
    assert.equal(report.checkedParts,1,label);
    assert.equal(report.invalidParts,ok?0:1,label+' '+JSON.stringify(report.issues));
  };
  const ws=children=>'<worksheet><sheetData/>'+children+'</worksheet>';
  const rule=children=>'<filterColumn colId="0">'+children+'</filterColumn>';
  const filtering=children=>ws('<autoFilter ref="A1:B7">'+rule(children)+'</autoFilter>');
  const list='<filter val="0"/>';
  const dt='<dateGroupItem year="2024" dateTimeGrouping="year"/>';
  const vals='<filters>'+list+dt+'</filters>';
  const custom='<customFilter val="1"/>';
  const comparison='<customFilters>'+custom+'</customFilters>';
  const key='<sortCondition ref="A2:A7"/>';
  const sort='<sortState ref="A1:B7">'+key+'</sortState>';
  const relation='<tablePart r:id="one"/>';
  const wsTable=ws('<tableParts>'+relation+'</tableParts>');
  const formula='<calculatedColumnFormula>A2*2</calculatedColumnFormula>';
  const col='<tableColumn id="1" name="x">'+formula+'</tableColumn>';
  const style='<tableStyleInfo/>';
  const master='<table id="1" displayName="Data" ref="A1:A4"><tableColumns>'+col+'</tableColumns>'+style+'</table>';
  const cases=[
    ['CT_AutoFilter',filtering(vals),rule(vals),sort+rule(vals),rule(vals)+sort],
    ['CT_FilterColumn',filtering(vals),rule(vals),rule(vals+comparison),'<filterColumn colId="0" showButton="1" hiddenButton="0"/>'],
    ['CT_Filters',filtering(vals),vals,'<filters>'+dt+list+'</filters>','<filters blank="0" calendarType="none"/>'],
    ['CT_Filter',filtering(vals),list,'<filter bad="1"/>','<filter val=""/>'],
    ['CT_CustomFilter',filtering(comparison),custom,'<customFilter operator="bad"/>','<customFilter operator="equal" val=""/>'],
    ['CT_CustomFilters',filtering(comparison),comparison,'<customFilters>'+custom.repeat(3)+'</customFilters>','<customFilters and="false">'+custom.repeat(2)+'</customFilters>'],
    ['CT_DateGroupItem',filtering(vals),dt,'<dateGroupItem dateTimeGrouping="year"/>','<dateGroupItem year="2024" month="1" day="1" hour="0" minute="0" second="0" dateTimeGrouping="second"/>'],
    ['CT_Top10',filtering('<top10 val="1"/>'),'val="1"','','val="1" top="true" percent="0" filterVal="15"'],
    ['CT_IconFilter',filtering('<iconFilter iconSet="3Arrows"/>'),'iconSet="3Arrows"','','iconSet="3Flags" iconId="2"'],
    ['CT_ColorFilter',filtering('<colorFilter/>'),'<colorFilter/>','<colorFilter dxfId="-1"/>','<colorFilter cellColor="1" dxfId="0"/>'],
    ['CT_SortState',ws(sort),key,key.repeat(65),key.repeat(64)],
    ['CT_SortCondition',ws(sort),key,'<sortCondition/>','<sortCondition ref="A2:A7" descending="0" sortBy="value" iconSet="3Arrows"/>'],
    ['CT_TablePart',wsTable,relation,'<tablePart id="one"/>','<tablePart r:id="two"/>'],
    ['CT_TableParts',wsTable,relation,'<table/>',''],
    ['CT_Table',master,'displayName="Data"','','displayName="Data" headerRowCount="1" totalsRowCount="0" totalsRowShown="true" tableType="worksheet" insertRow="0" insertRowShift="0" published="0" connectionId="0"'],
    ['CT_TableColumns',master,col,'',col+col.replace('id="1" name="x"','id="2" name="y"')],
    ['CT_TableColumn',master,formula,formula+formula,formula+'<totalsRowFormula array="false">SUM(A2:A3)</totalsRowFormula>'],
    ['CT_TableFormula',master,formula,'<calculatedColumnFormula array="invalid"/>','<calculatedColumnFormula array="false">A2+2</calculatedColumnFormula>'],
    ['CT_TableStyleInfo',master,style,'<tableStyleInfo showRowStripes="bad"/>','<tableStyleInfo showFirstColumn="0" showLastColumn="0" showRowStripes="0" showColumnStripes="0"/>'],
  ];
  for (const [label,body,from,bad,alt] of cases) {
    check(label,body);
    assert.notEqual(body.replace(from,bad),body);
    assert.notEqual(body.replace(from,alt),body);
    check(label,body.replace(from,bad),false);
    check(label,body.replace(from,alt));
  }
  const enums=[
    ['ST_DateTimeGrouping',groups,v=>filtering(vals.replace('Grouping="year"','Grouping="'+v+'"'))],
    ['ST_FilterOperator',operators,v=>filtering(comparison.replace('val="1"','val="1" operator="'+v+'"'))],
    ['ST_SortMethod',sortMethods,v=>ws(sort.replace('<sortState ','<sortState sortMethod="'+v+'" '))],
    ['ST_SortBy',sortBy,v=>ws(sort.replace('<sortCondition ','<sortCondition sortBy="'+v+'" '))],
    ['ST_TableType',kinds,v=>master.replace('<table ','<table tableType="'+v+'" ')],
    ['ST_TotalsRowFunction',functions,v=>master.replace('<tableColumn ','<tableColumn totalsRowFunction="'+v+'" ')],
    ['ST_IconSetType',icons,v=>filtering('<iconFilter iconSet="'+v+'"/>')],
  ];
  for (const [label,choices,render] of enums) {
    for (const v of choices) check(label,render(v));
    check(label,render('unsupported'),false);
  }
  check('empty sort state',ws(sort.replace(key,'')));
  check('missing historical filter value',filtering(vals.replace(list,'<filter/>')));
  check('missing historical comparison value',filtering(comparison.replace(custom,'<customFilter/>')));
  check('missing historical reference',filtering(vals).replace(' ref="A1:B7"',''));
  check('empty customFilters',filtering('<customFilters/>'),false);
  check('alternative formula order',master.replace(formula,'<totalsRowFormula/> '+formula),false);
  check('table part count',wsTable.replace('<tableParts>','<tableParts count="1">'));
});

test('S-31 S-35 · enum values survive source edits and both conformance classes',()=>{
  const doc=blank('enumerations.xlsx');
  try {
    fill(doc,'G2',[['Kind','Result'],['x',2],['y',3]]);
    edit(doc,'create',{range:'G2:H4',name:'Entries'});
    edit(doc,'totals',{show:true});
    const components={year:2024,month:1,day:1,hour:0,minute:0,second:0};
    for (let index=0;index<icons.length;index++) {
      const grouping=groups[index%groups.length], iconSet=icons[index];
      const operator=operators[index%operators.length];
      const fn=functions[index%functions.length],by=sortBy[index%sortBy.length],method=sortMethods[index%sortMethods.length];
      const columns=table(doc).columns.map((column,i)=>i===0?column:{...column,totalsRowFunction:fn,
        totalsRowFormula:fn==='custom'?{text:'SUM(H3:H4)'}:null});
      update(doc,{columns});
      doc.apply({kind:'sheet.setAutoFilter',sheetId,filter:{reference:'A1:E7',columns:[
        {columnId:0,criteria:{kind:'values',values:[],dateGroups:[{...components,grouping}]}},
        {columnId:1,criteria:{kind:'icon',iconSet,iconId:0}},
        {columnId:2,criteria:{kind:'custom',conditions:[{operator,value:0}]}},
        {columnId:3,criteria:{kind:'top10',value:4}},
        {columnId:4,criteria:{kind:'color',cellColor:true}},
      ],sortState:{reference:'A1:E7',sortMethod:method,conditions:[
        {reference:'A2:A7',sortBy:by,...(by==='icon'?{iconId:0,iconSet}:{})},
      ]}}});
      for (const family of ['strict','transitional']) {
        doc.apply({kind:'document.setConformance',conformance:family});
        round(doc,copy=>{
          const filter=sheet(copy).autoFilter;
          assert.equal(filter.columns[0].criteria.dateGroups[0].grouping,grouping);
          assert.equal(filter.columns[1].criteria.iconSet,iconSet);
          assert.equal(filter.columns[2].criteria.conditions[0].operator,operator);
          assert.equal(filter.columns[3].criteria.value,4);
          assert.equal(filter.columns[4].criteria.cellColor,true);
          assert.equal(filter.sortState.sortMethod,method);
          assert.equal(filter.sortState.conditions[0].sortBy,by);
          assert.equal(table(copy).columns[1].totalsRowFunction,fn);
        });
      }
    }
  } finally {doc.close()}
});

test('C-083 · ambiguous table values stay unknown until a deliberate edit and table filters clear cleanly',()=>{
  const seed=blank('embedded.xlsx');
  fill(seed,'A1',[['Key','Flag'],['One',1],['Two',0],['Three',0]]);
  edit(seed,'create',{name:'Flags',range:'A1:B4'});
  const ref=table(seed);
  const command=criteria=>({kind:'sheet.setAutoFilterColumn',tableId:ref.id,reference:ref.range,sheetId,columnId:1,criteria});
  seed.apply(command({kind:'values',values:['0']}));
  const parts=unzipSync(seed.serialize());
  seed.close();
  for (const kind of ['values','custom']) {
    const bad=kind==='values'?'<filters><filter/></filters>':'<customFilters><customFilter operator="equal"/></customFilters>';
    const changed=mutate(parts,ref.partPath,/<filters[^>]*>[^]*?<\/filters>/u,bad);
    const doc=open(changed);
    try {
      assert.equal(table(doc).filter.columns[0].criteria.missingValues,true);
      rejected(doc,()=>doc.apply(command(kind==='values'?{kind,values:[null]}:{kind,conditions:[{operator:'equal'}]})),/comparison value/u);
      doc.apply(command(kind==='values'?{kind,values:[0]}:{kind,conditions:[{operator:'equal',value:0}]}));
      round(doc,(copy,out)=>{
        assert.ok(!table(copy).filter.columns[0].criteria.missingValues);
        assert.match(strFromU8(out[ref.partPath]),/val="0"/u);
        assert.deepEqual(hidden(copy),[2]);
      });
    } finally {doc.close()}
  }
  const doc=open(parts);
  try {
    doc.apply(command(null));
    round(doc,copy=>{
      assert.equal(table(copy).filter.columns.length,0);
      assert.deepEqual(hidden(copy),[]);
    });
  } finally {doc.close()}
});

test('S-35 C-081 · table connection, absence, formula cross-references and snapshots survive resize',()=>{
  const path='xl/tables/soundings.xml';
  const doc=open(fixture(70));
  try {
    const {id,object}=host(doc,path);
    for (const range of ['A4:B9','A4:B7']) {
      doc.apply({kind:'sheet.updateTable',sheetId:id,tableId:object.id,range});
      round(doc,(copy,out)=>{
        const updated=host(copy,path).object;
        assert.equal(updated.connectionId,19);
        assert.equal(updated.filter.reference,range);
        assert.ok(strFromU8(out[path]).includes('connectionId="19"'));
      });
    }
    rejected(doc,()=>doc.apply({kind:'sheet.deleteTable',sheetId:id,tableId:object.id}),/dependent relationships/u);
  } finally {doc.close()}
  const local=blank('cross.xlsx');
  try {
    fill(local,'A1',[['Thing','Count','Product'],['T',10,null],['F',8,null]]);
    edit(local,'create',{name:'Metrics',range:'A1:C3'});
    edit(local,'column-formula',{column:2,formula:'=[@Count]*2'});
    set(local,'F2',null,'SUM(Metrics[Count])');
    update(local,{name:'Sales'});
    edit(local,'rename-column',{column:1,name:'Units'});
    round(local,copy=>{
      assert.equal(cell(copy,'F2').formula.text,'SUM(Sales[Units])');
      assert.match(table(copy).columns[2].calculatedColumnFormula.text,/Units/u);
      assert.match(cell(copy,'C2').formula.text,/Units/u);
    });
    edit(local,'convert');
    round(local,copy=>{
      assert.ok(cell(copy,'C2').formula.text.includes('$B$2'));
      assert.ok(cell(copy,'C3').formula.text.includes('$B$3'));
    });
  } finally {local.close()}
});

function verifyFilterResize(bytes,path,flag,range,marker) {
  const original=unzipSync(bytes)[path];
  assert.ok(strFromU8(original).includes(flag));
  const book=open(bytes);
  try {
    const {id,object,filter}=host(book,path);
    const before=filter.reference;
    const checkMarker=copy=>{
      const value=cell(copy,'Z42',id).content.value;
      assert.equal(typeof marker==='string'?value.text:value,marker);
    };
    book.apply({kind:'sheet.setCell',sheet:id,cell:'Z42',value:marker});
    round(book,(copy,out)=>{
      assert.deepEqual(out[path],original);
      checkMarker(copy);
    });
    book.apply({kind:'sheet.manageStructuredTable',sheetId:id,tableId:object.id,action:'resize',range});
    assert.ok(book.undo());
    assert.equal(host(book,path).filter.reference,before);
    checkMarker(book);
    assert.ok(book.redo());
    round(book,(copy,out)=>{
      assert.equal(host(copy,path).filter.reference,range);
      assert.ok(strFromU8(out[path]).includes(flag));
      checkMarker(copy);
    });
  } finally {book.close()}
}

test('S-P21 · External autoFilter flags survive both compilers without relaxing standard table validation',()=>{
  const seed=blank('external-table.xlsx');
  fill(seed,'A1',[['Item','Num'],['first',5],['last',10]]);
  edit(seed,'create',{range:'A1:B3',name:'Samples'});
  const path=table(seed).partPath;
  const parts=unzipSync(seed.serialize());
  seed.close();
  const uri=cellImageNamespace;
  const flag='filterBottomFollowUsedRange';
  const inject=(key,attrs='')=>mutate(parts,path,'<autoFilter ',`<autoFilter xmlns:custom="${uri}" custom:${key}="0" ${attrs} `);
  for (const [key,attrs] of [[flag,''],['other','xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="custom"']]) {
    verifyFilterResize(zipSync(inject(key,attrs)),path,'custom:'+key+'="0"','A1:B4','unrelated');
  }
  for (const [files,reason] of [
    [inject('other'),/other/u],
    [inject(flag,'custom:extra="1"'),/extra/u],
    [inject(flag,'unknownFlag="1"'),/unknownFlag/u],
    [mutate(inject(flag),path,uri,'urn:other'),/filterBottomFollowUsedRange/u],
    [mutate(inject(flag),path,'custom:'+flag+'="0"','custom:'+flag+'="9"'),/filterBottomFollowUsedRange/u],
    [mutate(inject(flag),path,'<tableColumns ','<tableColumns xmlns:custom="'+uri+'" custom:'+flag+'="0" '),/filterBottomFollowUsedRange/u],
  ]) {
    const book=open(files);
    try {assert.throws(()=>book.compile({mode:'full'}),reason)} finally {book.close()}
  }
});

const retainedFlag='etc:filterBottomFollowUsedRange="0"';
test('S-P21 · a single marked table header key denotes its own data column only',()=>{
  const source=fixture('85'), path='xl/tables/table1.xml';
  const marked=mutate(source,path,'<autoFilter ','<autoFilter xmlns:etc="'+cellImageNamespace+'" '+retainedFlag+' ');
  const add=(parts,attrs)=>mutate(parts,path,'<tableColumns ',
    '<sortState ref="A3:C7"><sortCondition '+attrs+'/></sortState><tableColumns ');
  const make=attrs=>add(marked,attrs);
  const state=doc=>table(doc).sortState.conditions[0];
  const value=(doc,ref,sid=sheetId)=>doc.readWorkbookView({view:'xlsx-agent-ast',
    selector:{scope:'cell',sheetId:sid,cell:ref}}).xlsx.cell.value;
  for(const descending of [false,true]){
    const parts=make('ref="B2"'+(descending?' descending="1"':''));
    const bytes=zipSync(parts),doc=open(bytes);
    try{
      assert.deepEqual(new Uint8Array(doc.serialize()),bytes);
      const key=state(doc);
      assert.equal(key.reference,'B3:B7');
      assert.equal(key.sourceReference,'B2');
      assert.equal(key.descending,descending);
      assert.equal(value(doc,'B3'),10);
      set(doc,'G7',9);
      assert.ok(doc.undo());assert.ok(doc.redo());
      round(doc,(copy,out,mode)=>{
        assert.deepEqual(state(copy),key);
        assert.equal(value(copy,'G7'),9);
        assert.equal(value(copy,'A2','workbook:sheet:3'),187);
        assert.ok(strFromU8(out[path]).includes(retainedFlag));
        assert.ok(strFromU8(out[path]).includes('<sortCondition ref="B2"'));
        if(mode==='incremental')assert.deepEqual(out[path],parts[path]);
      });
      doc.apply({kind:'sheet.sortRange',sheetId,range:'A2:C7',tableId:table(doc).id,hasHeader:true,
        keys:[{column:2,order:'descending'}]});
      assert.equal(value(doc,'A7'),'Oak');
      assert.ok(doc.undo());assert.deepEqual(state(doc),key);
      assert.ok(doc.redo());
      round(doc,(copy,out)=>{
        assert.equal(state(copy).reference,'B3:B7');
        assert.equal(state(copy).sourceReference,undefined);
        assert.equal(state(copy).descending,true);
        assert.equal(value(copy,'A7'),'Oak');
        assert.equal(value(copy,'D3'),'Ready');
        assert.ok(strFromU8(out[path]).includes(retainedFlag));
        assert.ok(strFromU8(out[path]).includes('ref="B3:B7"'));
      });
    }finally{doc.close()}
  }
  const bad=make('ref="B2"');
  const alter=(before,after)=>mutate(bad,path,before,after);
  for(const parts of [
    add(source,'ref="B2"'),alter(retainedFlag,'etc:filterBottomFollowUsedRange="9"'),
    alter('ref="B2"','ref="B1"'),alter('ref="B2"','ref="D2"'),alter('ref="B2"','ref="B2:B3"'),
    alter('ref="B2"','ref="B2:C2"'),alter('ref="B2"','ref="B8"'),
    alter('ref="A3:C7"','ref="A3:D7"'),alter('ref="A3:C7"','ref="A3:C6"'),
    alter('ref="A3:C7"','ref="A4:C7"'),alter('<sortState ','<sortState columnSort="1" '),
    alter('</sortState>','<sortCondition ref="C3:C7"/></sortState>'),
    alter('name="Stage"','name="flow"'),make('ref="B2" sortBy="fontColor" dxfId="0"'),
    alter('<sortState ','<sortState bogus="1" '),
    alter('headerRowCount="1"','headerRowCount="0"'),
  ]){
    const doc=open(parts);
    try{
      assert.throws(()=>value(doc,'B3'),{code:'XLSX_OPAQUE_SHEET'});
      rejected(doc,()=>set(doc,'B3',40),/cannot be edited/u);
      assert.equal(value(doc,'A2','workbook:sheet:3'),187);
    }finally{doc.close()}
  }
  const ordinary=open(make('ref="B4"'));
  try{
    assert.equal(state(ordinary).reference,'B4');
    assert.equal(state(ordinary).sourceReference,undefined);
  }finally{ordinary.close()}
});

test('S-P21 offset table keeps its filter attribute and original anchor across resize history',()=>{
  const seed=blank('offset.xlsx');
  try {
    fill(seed,'B4',[['Name','East','West','Sum'],['a',3,1,4],['b',2,6,8],['c',1,4,5],['d',2,3,5]]);
    edit(seed,'create',{range:'B4:E8',name:'Readings'});
    const path=table(seed).partPath;
    const original=unzipSync(seed.serialize());
    const parts=mutate(original,path,'<table ','<table xmlns:etc="'+cellImageNamespace+'" ');
    const input=mutate(parts,path,'<autoFilter ','<autoFilter '+retainedFlag+' ');
    verifyFilterResize(zipSync(input),path,retainedFlag,'B4:E9',42);
  } finally {seed.close()}
});

const exchange = process.env.MOKREW_XLSX_FILTER_SAMPLES;
if (exchange) for (const filename of ['Test-RMMresults.xlsx', 'Test-RMOresults.xlsx']) test('S-P21 External table filter byte preservation '+filename,()=>{
  const original=readFileSync(join(exchange,filename));
  verifyFilterResize(original,'xl/tables/table1.xml',retainedFlag,'B4:E9',42);
});

test('versioned table edits survive JSON, history and both compilers without implicit fields',()=>{
  const doc=blank('profiles.xlsx');
  const command=(kind,argumentProfile,fields)=>JSON.parse(JSON.stringify({
    kind,commandVersion:1,requires:['argumentProfiles'],argumentProfile,sheetId,...fields
  }));
  try {
    fill(doc,'A1',[['Region','Units'],['North',1],['South',2]]);
    const create=command('sheet.manageStructuredTable','action=create,name=string,range=area,sheetId=string',
      {action:'create',name:'Sales',range:'A1:B3'});
    rejected(doc,()=>doc.apply({...create,tableId:'foreign'}),{code:'XLSX_INVALID_ARGUMENT'});
    doc.apply(create);
    const tableId=table(doc).id;
    const update=command('sheet.updateTable','name=string,sheetId=string,style=object,tableId=string',
      {tableId,name:'Orders',style:{showFirstColumn:true,showLastColumn:true}});
    const before=doc.ast();
    rejected(doc,()=>doc.apply({...update,style:null}),{code:'XLSX_INVALID_ARGUMENT'});
    assert.equal(doc.ast(),before);
    doc.apply(update);
    const check=copy=>{
      assert.equal(table(copy).name,'Orders');
      assert.equal(table(copy).style.showFirstColumn,true);
      assert.equal(table(copy).style.showLastColumn,true);
    };
    check(doc);
    doc.undo();
    assert.equal(table(doc).name,'Sales');
    doc.redo();
    check(doc);
    round(doc,check);
  } finally {doc.close()}
});
