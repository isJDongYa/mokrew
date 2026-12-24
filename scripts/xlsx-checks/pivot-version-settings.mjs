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
// [MS-XLSX] §§2.4.45, 46, 73, 91, 93–96. All packages are modified in memory.
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {spawnSync} from 'node:child_process';
import {resolve} from 'node:path';
import {unzipSync,zipSync,strFromU8 as text} from 'fflate';
import {source,assembleWorkbookReport,replaceReportXml as change,reportParts} from '../xlsx-workbook-report-fixture.mjs';

const runFiles=xlsxSchemaCheck('pivot-version-settings');
const {fixtures:fx,reportFile:output}=runFiles;
const root=runFiles.schema;
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const check=z=>validate(new Map(Object.entries(z)));
const hash=v=>createHash('sha256').update(v).digest('hex');
const pack=z=>zipSync(z,{mtime:new Date(2026,11,16)});
const summary={inputs:[],roundTrips:[],rejected:[],guards:[]},samples=[];
function fixture(file){
  const b=readFileSync(resolve(fx,file));
  summary.inputs.push({file,sha256:hash(b)});
  return unzipSync(b);
}
const local=fixture('xlsx-121-harbor-pivot-slicers.xlsx'),period=fixture('xlsx-121-harbor-native-timeline.xlsx');
const linked=fixture(source),external=assembleWorkbookReport(linked);
const {cube,report,conn}=reportParts;
const cache='xl/pivotCache/echoInkCache1.xml',table='xl/pivotTables/echoInkPivot1.xml',other='xl/pivotTables/echoInkPivot2.xml';
const sheetId='workbook:sheet:2';
const names=['pivotTableUISettings','pivotFilter','pivotTableDefinition16','implicitMeasureSupport','dataFieldFutureData',
  'ignorableAfterVersion','cacheVersionInfo','pivotVersionInfo'];
const [x15,x16,x20,x22]=['2010/11/main','2016/pivotdefaultlayout','2020/pivotNov2020','2022/pivotVersionInfo']
  .map(key=>'http://schemas.microsoft.com/office/spreadsheetml/'+key);
const ids=['{E67621CE-5B39-4880-91FE-76760E9C1902}','{0605FD5F-26C8-4aeb-8148-2DB25E43C511}',
  '{747A6164-185A-40DC-8AA5-F01512510D54}'];
const ext=(id,value)=>'<ext uri="'+(ids[id]??'urn:fixture:'+names[id])+'" xmlns:b="'+x15+'" xmlns:l="'+x16+
  '" xmlns:v="'+x20+'" xmlns:w="'+x22+'">'+value+'</ext>';
const list=value=>'<extLst>'+value+'</extLst>';
const add=(z,part,value)=>change(z,part,'</pivotTableDefinition>',value+'</pivotTableDefinition>');
const toCache=value=>change(local,cache,'</pivotCacheDefinition>',list(value)+'</pivotCacheDefinition>');
const metadata=(s,path)=>{
  const d=s.ast().workbook.advancedData;
  return [...d.pivotCacheDefinitions,...d.pivotTables].find(t=>t.partPath===path);
};
const one=(s,path,role,index=0)=>metadata(s,path).fieldExtensions?.find(e=>e.role===names[role]&&e.index===index);
const agent=(s,options)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:options}).xlsx;
function rows(s,parts){
  const all=[];
  let offset=0;
  for(;;){
    const result=agent(s,{scope:'extensions',offset,limit:7});
    all.push(...result.items.filter(item=>parts.includes(item.partPath)&&names.includes(item.role)));
    if(result.nextOffset===undefined)break;
    assert.ok(result.nextOffset>offset);
    offset=result.nextOffset;
  }
  const features=all.filter(r=>r.kind==='pivot-field-extension');
  const expected=parts.flatMap(p=>metadata(s,p).fieldExtensions?.filter(e=>names.includes(e.role))??[]);
  assert.equal(features.length,expected.length);
  for(const r of all){
    assert.equal(r.readOnly,true);
    assert.equal(r.cacheId,metadata(s,r.partPath).cacheId);
    if(r.kind==='pivot-version-item'){assert.ok(r.name.length<=257);continue}
    const e=metadata(s,r.partPath).fieldExtensions.find(e=>e.role===r.role&&e.index===r.index&&e.owner===r.owner);
    assert.equal(e.ns,r.ns);
    for(const [k,v] of Object.entries(e)){
      if(Array.isArray(v))assert.equal(r[k+'Count'],v.length);
      else assert.equal(r[k],v,k);
    }
  }
  return all;
}
function round(label,z,parts,verify,edit){
  check(z);
  const s=open('pivot.xlsx',pack(z),{preview:false});
  const digests=archive=>Object.fromEntries(parts.map(p=>[p,hash(archive[p])]));
  const apply=(doc,part,valid)=>samples.push([label,part,text(doc[part]),valid]);
  const result={label,source:digests(z),command:!edit?'sheet.setCell AZ99':label.startsWith('Automatic')?'sheet.setCell D4':
      label.startsWith('Assign')?'sheet.revisePivotFields':label.startsWith('History')?'sheet.refreshPivotCache':'sheet.setPivotOptions',compiled:[]};
  try{
    rows(s,parts);
    for(const p of parts)apply(z,p,true);
    const first=s.ast().worksheets.keys().next().value;
    if(edit)edit(s);
    else s.apply({kind:'sheet.setCell',sheet:first,cell:'AZ99',value:91});

    verify(s);
    result.agent=rows(s,parts);
    for(const mode of ['incremental','full']){
      const out=s.compile({mode}),saved=unzipSync(out.bytes);
      if(mode==='incremental')assert.deepEqual(out.report.unplanned,[]);
      check(saved);
      const u=open('reopen.xlsx',out.bytes,{preview:false});
      try{
        verify(u);
        assert.deepEqual(rows(u,parts),result.agent);
        if(!edit)assert.equal(agent(u,{scope:'cell',sheetId:first,cell:'AZ99'}).cell.value,91);
        for(const p of parts){
          if(!edit)assert.deepEqual(saved[p],z[p]);
          apply(saved,p,true);
        }
        result.compiled.push({mode,sha256:digests(saved)});
      }finally{u.close()}
    }
    summary.roundTrips.push(result);
  }finally{s.close()}
}
function reject(label,z,path,from,to,why,xsd=false){
  const bad=change(z,path,from,to);
  assert.throws(()=>check(bad),error=>{
    assert.match(error.message,why,label+': '+error.message);
    summary.rejected.push({label,path,message:error.message});
    return true;
  });
  if(xsd)samples.push([label,path,text(bad[path]),false]);
}
const options=(s,patch)=>({kind:'sheet.setPivotOptions',pivotId:metadata(s,table).id,sheetId,...patch});
const revise=(s,presentation)=>({kind:'sheet.revisePivotFields',sheetId,pivotId:metadata(s,table).id,
  rowField:1,columnField:2,valueField:3,subtotal:'sum',presentation});
function guard(z,make,reason){
  const s=open('guard.xlsx',pack(z),{preview:false});
  try{
    const previous=metadata(s,table),cmd=make(s);
    assert.throws(()=>s.apply(cmd),error=>{
      assert.match(error.message,reason);
      summary.guards.push({kind:cmd.kind,reason:error.message});
      return true;
    });
    assert.deepEqual(metadata(s,table),previous);

  }finally{s.close()}
}

const dimension='<b:activeTabTopLevelEntity type="0" name="[Shipment]"/>';
const member='<b:activeTabTopLevelEntity type="1" name="ShipmentData"/>';
const fieldList=ext(0,'<b:pivotTableUISettings sourceDataName="Offline_x0020_cube" relNeededHidden="1">'+dimension+member+'</b:pivotTableUISettings>');
const ui=change(external,report,'</extLst>',fieldList+'</extLst>');
test('S-G045 / field list, connection, entity types and names',()=>{
  round('Primary OLAP connection and local table',ui,[report],s=>{
    const view=one(s,report,0);
    assert.deepEqual([view.relNeededHidden,view.sourceDataName],[true,'Offline cube']);
    assert.deepEqual(view.entities,[{type:0,name:'[Shipment]'},{type:1,name:'ShipmentData'}]);
    assert.deepEqual(rows(s,[report]).filter(e=>e.kind==='pivot-version-item').map(e=>e.name),['[Shipment]','ShipmentData']);
  });
  const bad=(from,to,why,xsd=false)=>reject('field list '+from,ui,report,from,to,why,xsd);
  bad(ids[0],ids[2],/URI/);
  bad('type="0" name="[Shipment]"','name="[Shipment]"',/type/);
  bad('type="0" name="[Shipment]"','type="2" name="[Shipment]"',/entity/);
  bad('type="1" name="ShipmentData"','type="1"',/entity/,true);
  bad('ShipmentData','LostTable',/missing field list table/);
  bad('[Shipment]','missing closing bracket]',/MDX/);
  bad('Offline_x0020_cube','Another',/connection name/);
  bad('relNeededHidden="1"','relNeededHidden="zero"',/boolean/,true);
  bad(fieldList,fieldList+fieldList,/duplicate/);
  bad('<b:pivotTableUISettings ','<b:pivotTableUISettings xmlns:b="urn:foreign" ',/QName/);
});

test('S-G045 / edit relationship warning, retaining table entity, prefix and nested vendor payload',()=>{
  const part='xl/pivotTables/tabular-layout.xml';
  const vendor='<b:extLst><ext uri="urn:private"><p:keep xmlns:p="urn:p" v="kept"/></ext></b:extLst>';
  const z=add(linked,part,list(ext(0,'<b:pivotTableUISettings>'+member+vendor+'</b:pivotTableUISettings>')));
  round('Modify warning dismissal',z,[part],s=>{
    const settings=one(s,part,0);
    assert.equal(settings.relNeededHidden,true);
    assert.deepEqual(settings.entities,[{type:1,name:'ShipmentData'}]);
    const xml=text(unzipSync(s.compile({mode:'incremental'}).bytes)[part]);
    assert.match(xml,/<b:pivotTableUISettings/);
    assert.match(xml,/v="kept"/);
  },s=>{
    const report=metadata(s,part);
    const sheet=[...s.ast().worksheets.values()].find(w=>w.partPath===report.sourcePart);
    s.apply({kind:'sheet.setPivotOptions',sheetId:sheet.id,pivotId:report.id,relNeededHidden:true});
    s.undo();assert.equal(one(s,part,0).relNeededHidden,false);
    s.redo();
  });
});

const defaults=ext(2,'<l:pivotTableDefinition16/>');
const layout=ext(2,'<l:pivotTableDefinition16 EnabledSubtotalsDefault="false" SubtotalsOnTopDefault="0" InsertBlankRowDefault="1"/>');
const opaque='<ext uri="urn:other"><o:pivotTableDefinition16 xmlns:o="urn:outside" custom="1"/></ext>';
const withLayout=add(local,table,list(layout+opaque));
test('S-G045, 073 / create and revise independent field-list and layout properties',()=>{
  const values={enabledSubtotals:false,subtotalsOnTop:false,insertBlankRow:true};
  const checkDefaults=(s,expected)=>{
    const t=one(s,table,2);
    assert.deepEqual([t.EnabledSubtotalsDefault,t.SubtotalsOnTopDefault,t.InsertBlankRowDefault],expected);
  };
  round('Declared defaults',add(local,table,list(defaults+ext(0,'<b:pivotTableUISettings/>'))),[table],s=>{
    checkDefaults(s,[true,true,false]);
    assert.equal(one(s,table,0).relNeededHidden,false);
  });
  round('Create preferences',local,[table],s=>{
    checkDefaults(s,[false,false,true]);
    assert.equal(one(s,table,0).relNeededHidden,true);
  },s=>{
    s.apply(options(s,{layoutDefaults:values,relNeededHidden:true}));
    s.undo();assert.equal(one(s,table,2),undefined);assert.equal(one(s,table,0),undefined);
    s.redo();
  });
  const withUI=change(withLayout,table,layout,ext(0,'<b:pivotTableUISettings relNeededHidden="true"/>')+layout);
  round('Patch only one default',withUI,[table],s=>{
    checkDefaults(s,[true,false,true]);
    assert.equal(one(s,table,0).relNeededHidden,false);
  },s=>{
    s.apply(options(s,{layoutDefaults:{enabledSubtotals:true},relNeededHidden:false}));
    s.undo();checkDefaults(s,[false,false,true]);s.redo();
    assert.match(text(unzipSync(s.compile({mode:'incremental'}).bytes)[table]),/urn:outside/);
  });
  guard(local,s=>options(s,{layoutDefaults:{insertBlankRow:1}}),/options/);
  guard(local,s=>options(s,{layoutDefaults:{unknown:true}}),/layout defaults/);
  reject('misplaced layout',withLayout,table,ids[2],ids[0],/URI/);
  reject('non-boolean subtotal',withLayout,table,'EnabledSubtotalsDefault="false"','EnabledSubtotalsDefault="yes"',/boolean/,true);
  reject('unknown layout option',withLayout,table,'InsertBlankRowDefault','insertBlankRowDefault',/unexpected attribute/,true);
});
test('S-G073 / new axes inherit defaults unless explicitly overridden',()=>{
  for(const override of [false,true]){
    round('Assign two axes, override '+override,withLayout,[table],s=>{
      const [a,b]=metadata(s,table).fields.slice(1,3);
      assert.deepEqual([a.defaultSubtotal,a.subtotalTop,a.insertBlankRow],[override,override,!override]);
      assert.deepEqual([b.defaultSubtotal,b.subtotalTop,b.insertBlankRow],[false,false,true]);
      assert.equal(one(s,table,2).InsertBlankRowDefault,true);
    },s=>s.apply(revise(s,override?{summary:'auto',summaryTop:true,insertBlankRow:false}:{})));
  }
});

const eligible=('dateBetween dateEqual dateNewerThan dateNewerThanOrEqual dateNotBetween dateNotEqual dateOlderThan dateOlderThanOrEqual '+
  'lastMonth lastQuarter lastWeek lastYear M1 M10 M11 M12 M2 M3 M4 M5 M6 M7 M8 M9 nextMonth nextQuarter nextWeek nextYear '+
  'percent Q1 Q2 Q3 Q4 sum thisMonth thisQuarter thisWeek thisYear today tomorrow').split(' ');
const excluded=('unknown count captionEqual captionNotEqual captionBeginsWith captionNotBeginsWith captionEndsWith captionNotEndsWith '+
  'captionContains captionNotContains captionGreaterThan captionGreaterThanOrEqual captionLessThan captionLessThanOrEqual captionBetween '+
  'captionNotBetween valueEqual valueNotEqual valueGreaterThan valueGreaterThanOrEqual valueLessThan valueLessThanOrEqual valueBetween '+
  'valueNotBetween yesterday yearToDate').split(' ');
function filters(z,types,predicate,part=table){
  const listXml=types.map((type,i)=>'<filter id="'+(i+1)+'" fld="4" type="'+type+'"><autoFilter ref="E1:E7"/>'+
    list(ext(1,'<b:pivotFilter useWholeDay="'+Number(predicate(type))+'"/>'))+'</filter>').join('');
  return add(z,part,'<filters count="'+types.length+'">'+listXml+'</filters>');
}
test('S-G046 / all SML filter types and timeline consumer',()=>{
  const types=eligible.concat(excluded);
  const all=filters(period,types,t=>eligible.includes(t));
  round('Timeline useWholeDay',all,[table],s=>{
    const entries=metadata(s,table).fieldExtensions.filter(e=>e.role==='pivotFilter').sort((a,b)=>a.index-b.index);
    assert.deepEqual(entries.map(e=>e.type),types);
    assert.deepEqual(entries.map(e=>e.useWholeDay),types.map(t=>eligible.includes(t)));
  });
  round('Non-linked date filter',filters(local,['dateEqual'],()=>false),[table],s=>assert.equal(one(s,table,1).useWholeDay,false));
  const day=filters(period,['dateEqual'],()=>true);
  reject('date filter with timeline',day,table,'useWholeDay="1"','useWholeDay="false"',/timeline requires/);
  reject('useWholeDay required',day,table,'useWholeDay="1"','',/missing useWholeDay/,true);
  reject('bad day value',day,table,'useWholeDay="1"','useWholeDay="yes"',/boolean/,true);
  reject('wrong filter owner',day,table,'fld="4"','fld="5"',/invalid filter/);
  reject('missing parent autoFilter',day,table,'<autoFilter ref="E1:E7"/>','',/invalid filter/);
  for(const name of excluded)reject(name+' must not set useWholeDay',day,table,'type="dateEqual"','type="'+name+'"',/forbidden/);
});

const supports=ext(3,'<v:implicitMeasureSupport> true </v:implicitMeasureSupport>');
const implicit=change(external,cube,'</extLst>',supports+'</extLst>');
test('S-G091 / connection 24, XML boolean text, host and inert data source',()=>{
  for(const value of [' true ','false','1','0']){
    const z=value===' true '?implicit:change(implicit,cube,'> true <','>'+value+'<');
    round('Implicit measure '+value,z,[cube],s=>{
      const info=one(s,cube,3);
      assert.equal(info.connectionId,24);
      assert.equal(info.implicitMeasureSupport,value===' true '||value==='1');
      assert.equal(dataPolicy(s),'blocked-until-explicit-sand-authorization');
    });
  }
  reject('invalid lexical boolean',implicit,cube,'> true <','>TRUE<',/boolean/,true);
  reject('boolean may not carry extra attributes',implicit,cube,'<v:implicitMeasureSupport>','<v:implicitMeasureSupport x="1">',/content/,true);
  reject('duplicate implicit declaration',implicit,cube,supports,supports+supports,/duplicate/);
  reject('misplaced implicit declaration',external,report,'</extLst>',supports+'</extLst>',/connection|owner/);
  reject('unresolved connection',implicit,conn,'id="24"','id="7"',/connection|OLAP/);
  reject('no connection',local,cache,'</pivotCacheDefinition>',list(supports)+'</pivotCacheDefinition>',/connection/);
  reject('reserved URI',implicit,cube,'urn:fixture:implicitMeasureSupport','{725AE2AE-9491-48BE-B2B4-4EB974FC3084}',/host|URI|extension/);
});
const dataPolicy=s=>s.ast().workbook.advancedData.executionPolicy;
const migrated=ext(4,'<v:dataFieldFutureData version="3" sourceField="2"/>');
const measure=change(local,table,'subtotal="sum" numFmtId="0"/>','subtotal="sum" numFmtId="0">'+list(migrated)+'</dataField>');
test('S-G093 / updatedVersion threshold and old field',()=>{
  for(const [updated,version] of [[2,3],[3,3],[4,3],[255,255],[0,0]]){
    let z=updated===3?measure:change(measure,table,'updatedVersion="3"','updatedVersion="'+updated+'"');
    if(version!==3)z=change(z,table,'version="3" sourceField','version="'+version+'" sourceField');
    round('Field threshold '+updated+'/'+version,z,[table],s=>{
      const record=one(s,table,4),data=metadata(s,table).dataFields[0],active=updated>=version;
      assert.deepEqual([record.active,record.version,record.sourceField,record.updated],[active,version,2,updated]);
      assert.equal(data.field,active?2:3);
      assert.equal(data.legacyField,active?3:undefined);
    });
  }
  const bad=(from,to,why,xsd=false)=>reject('future '+to,measure,table,from,to,why,xsd);
  bad('version="3" sourceField','version="256" sourceField',/unsignedByte/,true);
  bad('version="3" sourceField','sourceField',/version/,true);
  bad('sourceField="2"','sourceField="-1"',/unsignedInt/,true);
  bad('sourceField="2"','sourceField="5"',/out of range/);
  bad(migrated,migrated+migrated,/duplicate/);
  bad('urn:fixture:dataFieldFutureData','',/URI/);
  reject('future outside dataField',local,table,'</pivotTableDefinition>',list(migrated)+'</pivotTableDefinition>',/owner/);
  guard(measure,s=>revise(s,{}),/版本|筛选/);
});

const versionTag='<ext uri="{ABF5C744-AB39-4B91-8756-CFA1BBC848D5}"><b:pivotCacheIdVersion xmlns:b="'+x15+'" cacheIdSupportedVersion="5" cacheIdCreatedVersion="6"/></ext>';
const gate=n=>ext(5,'<v:ignorableAfterVersion version="'+n+'"/>');
function ignored(z,n){
  return change(z,table,'<pivotField compact="0" showAll="0"/>','<pivotField compact="0" showAll="0">'+list(gate(n))+'</pivotField>');
}
const dated=change(period,cache,'</extLst>',versionTag+'</extLst>');
test('S-G094 / cache version agreement, disagreement and missing gate',()=>{
  for(const [base,n,resolved,off] of [[dated,4,true,true],[dated,5,true,true],[dated,6,false,false],[dated,7,true,false],[period,5,false,false]]){
    const z=ignored(base,n);
    round('Version gate '+n+' '+resolved,z,[cache,table],s=>{
      const decision=one(s,table,5);
      assert.deepEqual([decision.version,decision.resolved,decision.ignored],[n,resolved,off]);
      assert.equal(!!metadata(s,table).fields[0].ignored,off);
      assert.equal(metadata(s,table).fields.length,5);
      assert.equal(metadata(s,table).rowAxis.fields[0],4);
    });
  }
  const z=ignored(dated,5);
  reject('missing ignored version',z,table,'version="5"','',/version/,true);
  reject('negative ignored version',z,table,'version="5"','version="-1"',/version/,true);
  reject('duplicate ignored version',z,table,gate(5),gate(5)+gate(5),/duplicate/);
  reject('ignored object required',local,table,'</pivotTableDefinition>',list(gate(7))+'</pivotTableDefinition>',/owner/);
});

const event=(cache,blocked)=>{
  const key=cache?'cacheVersionInfo':'pivotVersionInfo',last=cache?'lastRefreshFeature':'lastUpdateFeature';
  const require=blocked?'<w:requiredFeature>Unknown</w:requiredFeature><w:requiredFeature>'+('Long'.repeat(90))+'</w:requiredFeature>':'';
  return ext(cache?6:7,'<w:'+key+'>'+require+'<w:'+last+'>C1</w:'+last+'><w:'+last+'>C2</w:'+last+'></w:'+key+'>');
};
const inCache=toCache(event(true,true)),inReport=add(local,table,list(event(false,true)));
const refresh=s=>({kind:'sheet.refreshPivotCache',sheetId,pivotId:metadata(s,table).id});
test('S-G095, 096 / unknown features prevent refresh and/or report updates, history alone permits updates',()=>{
  for(const [z,path,index,last] of [[inCache,cache,6,'lastRefreshFeature'],[inReport,table,7,'lastUpdateFeature']]){
    round('Requirements '+last,z,[path],s=>{
      const item=one(s,path,index);
      assert.equal(item.blocked,true);
      assert.equal(item.requiredFeature.length,2);
      assert.deepEqual(item[last],['C1','C2']);
      const items=rows(s,[path]).filter(i=>i.key==='requiredFeature');
      assert.equal(items[1].nameLength,360);
      assert.ok(items[1].name.endsWith('…'));
    });
    guard(z,refresh,/刷新功能|版本|筛选/);
    const node='<w:'+last+'>C2</w:'+last+'>';
    reject('requirements after '+last,z,path,node,node+'<w:requiredFeature>other</w:requiredFeature>',/order/,true);
    reject('wrong '+last+' content',z,path,node,'<w:'+last+'><w:extra/></w:'+last+'>',/content/,true);
    reject('duplicate '+last,z,path,event(path===cache,true),event(path===cache,true).repeat(2),/duplicate/);
  }
  guard(inReport,s=>options(s,{showHeaders:false}),/更新功能/);
  round('Cache requirements allow report metadata edits',inCache,[cache,table],s=>{
    assert.ok(one(s,cache,6).blocked);
    assert.equal(metadata(s,table).name,'Local report');
  },s=>s.apply(options(s,{name:'Local report'})));
  const history=add(toCache(event(true,false)),table,list(event(false,false)));
  round('History only with manual refresh',history,[cache,table],s=>{
    assert.equal(one(s,cache,6).blocked,false);
    assert.equal(one(s,table,7).blocked,false);
    assert.deepEqual(one(s,table,7).lastUpdateFeature,['C1','C2']);
    assert.deepEqual(one(s,cache,6).lastRefreshFeature,['C1','C2']);
  },s=>s.apply(refresh(s)));
  reject('cache info attached to view',inReport,table,event(false,true),event(true,true),/owner/);
  reject('report info attached to cache',inCache,cache,event(true,true),event(false,true),/owner/);
});

test('S-G095, 096 / automatic refresh preserves source edit and invalidates stale assertions',()=>{
  const auto='<ext uri="urn:fixture:autoRefresh"><a:autoRefresh xmlns:a="http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh">1</a:autoRefresh></ext>';
  const clean='<ext uri="urn:fixture:dataSourceClean"><a:dataSourceClean xmlns:a="http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean">1</a:dataSourceClean></ext>';
  for(const [blockCache,blockSecond] of [[true,false],[false,true],[false,false]]){
    const z=add(toCache(event(true,blockCache)+auto+clean),other,list(event(false,blockSecond)));
    const blocked=blockCache||blockSecond;
    round('Automatic refresh '+(blockCache?'cache requirement':blockSecond?'linked report requirement':'history only'),z,[cache,table,other],s=>{
      const value=(id,cell)=>agent(s,{scope:'cell',sheetId:'workbook:sheet:'+id,cell}).cell.value;
      assert.equal(value(1,'D4'),24);
      assert.equal(metadata(s,cache).records.rows[2][3],blocked?20:24);
      assert.equal(value(2,'B6'),blocked?210:214);
      assert.equal(value(3,'B6'),blocked?210:214);
      const assertion=s.ast().workbook.extensions.sources.items.find(i=>i.kind==='pivot-cache-refresh');
      assert.equal(assertion.autoRefresh,true);
      assert.equal(assertion.dataSourceClean,blocked?undefined:true);
      assert.equal(one(s,cache,6).blocked,blockCache);
      assert.equal(one(s,other,7).blocked,blockSecond);
    },s=>{
      s.apply({kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'D4',value:24});
      s.undo();assert.equal(metadata(s,cache).records.rows[2][3],20);
      s.redo();
    });
  }
});

test('Independent MS-XLSX §§5.3, 5.19, 5.29 and 5.32 plus SML host schema',{
  skip:root?false:'MOKREW_XLSX_SCHEMA_ROOT required for the independent schema and source inventory'
},()=>{
  const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',String.raw`
from pathlib import Path
from lxml import etree as et
from zipfile import ZipFile,is_zipfile
from collections import Counter
import sys, json, re, hashlib, copy
base=Path(sys.argv[1]).resolve()
x15,x16,x20,x22,fx=sys.argv[2:]
sml=base/'schema4'/'sml.xsd'
doc=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in doc
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+','',doc.decode(),flags=re.S)
parser=et.XMLParser(no_network=True,resolve_entities=False)
target='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
host=et.XMLSchema(et.parse(str(sml),parser))
xs='http://www.w3.org/2001/XMLSchema'
groups=[
 (x15,'pivotTableUISettings pivotFilter CT_PivotTableUISettings CT_FieldListActiveTabTopLevelEntity CT_PivotFilter'),
 (x16,'pivotTableDefinition16 CT_PivotTableDefinition16'),
 (x20,'implicitMeasureSupport dataFieldFutureData ignorableAfterVersion CT_DataFieldFutureData CT_Ignorable'),
 (x22,'cacheVersionInfo pivotVersionInfo CT_CacheVersionInfo CT_PivotVersionInfo')]
lookup={}
schemas={}
for uri,group in groups:
 schema=et.Element('{'+xs+'}schema',nsmap={'xsd':xs,None:uri,'x':target},targetNamespace=uri,elementFormDefault='qualified')
 et.SubElement(schema,'{'+xs+'}import',namespace=target,schemaLocation=sml.as_uri())
 body=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 requested=set(group.split())
 for node in et.fromstring(body.encode(),parser):
  key=node.get('name')
  if key in requested:
   requested.remove(key)
   schema.append(copy.deepcopy(node))
   if node.tag=='{'+xs+'}element':lookup['{'+uri+'}'+key]=key
 assert not requested, requested
 schemas[uri]=et.XMLSchema(et.fromstring(et.tostring(schema),parser))
seen=Counter();files=sorted(Path(fx).glob('*.xlsx'));unpacked=0
for file in files:
 if not is_zipfile(file):continue
 with ZipFile(file) as z:
  unpacked+=1
  parts={n for n in z.namelist() if re.search(r'(^|/)(pivotTables|pivotCache)/[^/]+\.xml$',n)}
  for o in et.fromstring(z.read('[Content_Types].xml'),parser):
   if o.get('ContentType','').endswith(('.pivotTable+xml','.pivotCacheDefinition+xml')):
    parts.add(o.get('PartName').lstrip('/'))
  seen.update({lookup[n.tag] for part in parts for n in et.fromstring(z.read(part),parser).iter() if n.tag in lookup})
stats={name:dict(originals=seen[name],valid=0,invalid=0) for name in lookup.values()}
hosts=Counter()
for label,part,xml,valid in json.load(sys.stdin):
 tree=et.fromstring(xml.encode(),parser)
 assert host.validate(tree),(label,part,str(host.error_log))
 hosts[et.QName(tree).localname]+=1
 bad=0
 for node in tree.iter():
  if node.tag not in lookup:continue
  schema=schemas[et.QName(node).namespace]
  ok=schema.validate(node)
  assert ok or not valid,(label,part,str(schema.error_log))
  stats[lookup[node.tag]]['valid' if ok else 'invalid']+=1
  bad+=not ok
 assert bad==int(not valid),(label,part,bad)
filterType=et.parse(str(sml),parser).find('{'+xs+'}simpleType[@name="ST_PivotFilterType"]')
filters={v.get('value') for v in filterType.iter('{'+xs+'}enumeration')}
sections=re.findall(r'^2\.6\.95[ \t]*CT_PivotFilter[ \t]*\n(.*?)^2\.6\.96[ \t]*CT_PivotTableUISettings[ \t]*$',ms,re.M|re.S)
assert len(sections)==1,'Cannot uniquely identify the pivot filter clause'
section=sections[0]
whole=set(re.findall(r'^([A-Za-z][A-Za-z0-9]+) \(',section,re.M)) & filters
print(json.dumps(dict(msSha256=hashlib.sha256(doc).hexdigest(),smlSha256=hashlib.sha256(sml.read_bytes()).hexdigest(),
 files=len(files),zips=unpacked,stats=stats,hosts=hosts,wholeDay=sorted(whole),otherFilters=sorted(filters-whole))))
`,root,x15,x16,x20,x22,fx],{encoding:'utf8',input:JSON.stringify(samples),maxBuffer:16*1024*1024});
  assert.equal(result.status,0,result.stderr);
  summary.schema=JSON.parse(result.stdout);
  assert.deepEqual(summary.schema.wholeDay,[...eligible].sort());
  assert.deepEqual(summary.schema.otherFilters,[...excluded].sort());
  for(const key of names){
    const s=summary.schema.stats[key];
    assert.ok(s.valid>0&&s.invalid>0,key);
  }
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(summary,null,2)+'\n')});
