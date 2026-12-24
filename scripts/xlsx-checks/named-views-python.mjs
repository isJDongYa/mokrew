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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test,after} from 'node:test';
import {Socket} from 'node:net';
import childProcess from 'node:child_process';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank, xlsxPart, xlsxFixtureBaseline } from '../xlsx-session.mjs';
import { documentCheck } from '../document-check.mjs';

const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const {fixtures,output}=documentCheck('xlsx', 'named-views-python');
const read=file=>readFileSync(join(fixtures,file));
const report={packages:{},nonZip:[],matched:[],roundTrips:[],cases:[]};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const sheet='workbook:sheet:1',types='[Content_Types].xml',wb='xl/_rels/workbook.xml.rels';
const ws='xl/worksheets/sheet1.xml',rels='xl/worksheets/_rels/sheet1.xml.rels',table='xl/tables/soundings.xml';
const source='xlsx-67-soundings-extension-register.xlsx';
const view='xl/entries/localView.xml',python='xl/entries/localScripts.xml';
const viewMime='application/vnd.ms-excel.namedsheetviews+xml',pyMime='application/vnd.ms-excel.python+xml';
const viewRole='http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView';
const pyRole='http://schemas.microsoft.com/office/2023/09/relationships/Python';
const viewNs='http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews';
const pyNs='http://schemas.microsoft.com/office/spreadsheetml/2023/python';
const sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const revision='http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
const revision3='http://schemas.microsoft.com/office/spreadsheetml/2016/revision3';
const pkg='http://schemas.openxmlformats.org/package/2006/relationships';
const guid=i=>'{17274E0C-2404-11F0-AE83-180CC220AB'+String(i).padStart(2,'0')+'}';
const agent=(s,scope)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,limit:100}}).xlsx.items;
const errors=s=>agent(s,'diagnostics').filter(item=>['XLSX_NAMED_SHEET_VIEW','XLSX_PYTHON'].includes(item.code));
const rows=(s,kind)=>agent(s,'extensions').filter(item=>item.kind===kind);
const cell=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',cell,sheetId:sheet}}).xlsx.cell;
const check=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const touch=b=>b.apply({kind:'sheet.setTypedCell',sheetId:sheet,cell:'AA2',content:{kind:'number',value:17}});
const put=(s,cell,text)=>s.apply({kind:'sheet.setCell',sheet,cell,formula:{kind:'normal',text},value:81});
let total=0;
function verify(name,fn){
  total++;
  test(name,t=>{
    const stop=()=>{throw new Error('offline-only')};
    const hooks=[t.mock.method(Socket.prototype,'connect',stop),t.mock.method(globalThis,'fetch',stop)];
    for(const key of ['spawn','spawnSync','exec','execSync','execFile','execFileSync','fork'])hooks.push(t.mock.method(childProcess,key,stop));
    fn();
    for(const hook of hooks)assert.equal(hook.mock.callCount(),0);
    report.cases.push(name);
  });
}
function change(z,path,from,to){
  const old=strFromU8(z[path]),next=old.replace(from,to);
  assert.notEqual(next,old,path);
  z[path]=strToU8(next);
}
function relate(z,path,id,type,target){
  if(!z[path])z[path]=strToU8('<Relationships xmlns="'+pkg+'"></Relationships>');
  change(z,path,'</Relationships>','<Relationship Id="'+id+'" Type="'+type+'" Target="'+target+'"/></Relationships>');
}
function attach(z,path,mime,xml){
  z[path]=strToU8(xml);
  change(z,types,'</Types>','<Override PartName="/'+path+'" ContentType="'+mime+'"/></Types>');
}
function addView(z,body){
  relate(z,rels,'rView',viewRole,'../entries/localView.xml');
  attach(z,view,viewMime,'<namedSheetViews xmlns="'+viewNs+'" xmlns:x="'+sml+'">'+body+'</namedSheetViews>');
  return z;
}
function addScripts(z,body){
  relate(z,wb,'rScripts',pyRole,'entries/localScripts.xml');
  attach(z,python,pyMime,'<p:python xmlns:p="'+pyNs+'">'+body+'</p:python>');
  return z;
}
const header='<namedSheetView id="'+guid(1)+'" name="本地 A">';
const ending='</namedSheetView>';
const emptyView='<namedSheetView id="'+guid(2)+'" name="无筛选"/>';
const criteria='<columnFilter colId="0" id="'+guid(3)+'"><filter colId="0"><x:filters blank="1"><x:filter val="North"/></x:filters></filter></columnFilter>';
const localStyle='<dxf><x:font><x:b/></x:font></dxf>';
const color='<columnFilter colId="1">'+localStyle+'<filter colId="1"><x:colorFilter dxfId="29"/></filter></columnFilter>';
const sort='<sortRule colId="0" id="'+guid(3)+'">'+localStyle+'<sortCondition ref="B5:B8" sortBy="fontColor" descending="true" dxfId="82"/></sortRule>';
const rich='<sortRule colId="1"><richSortCondition ref="B5:B8" richSortKey="City" iconSet="3Stars"/></sortRule>';
const worksheetFilter='<nsvFilter filterId="'+guid(5)+'" tableId="0">'+color+'</nsvFilter>';
const tableFilter='<nsvFilter filterId="'+guid(4)+'" tableId="0" ref="C4:D8">'+criteria+'<sortRules sortMethod="stroke" caseSensitive="1">'+sort+rich+'</sortRules></nsvFilter>';
const ext='<extLst><x:ext uri="urn:keep"><future:item xmlns:future="urn:future"/></x:ext></extLst>';
const viewDoc=header+tableFilter+worksheetFilter+ending+emptyView+ext;
function sample(){
  const z=unzipSync(read(source));
  change(z,ws,'</x:sheetData>','</x:sheetData><x:autoFilter ref="C4:D8"/>');
  change(z,table,'<table ', '<table xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:xr="'+revision+'" xmlns:xr3="'+revision3+'" mc:Ignorable="xr xr3" ');
  change(z,table,'<autoFilter ','<autoFilter xr:uid="'+guid(4)+'" ');
  change(z,table,'<tableColumn id="2"','<tableColumn xr3:uid="'+guid(3)+'" id="2"');
  return addView(z,viewDoc);
}
const init='<p:environmentDefinition id="'+guid(8)+'"><p:initialization userModified="1"><p:code>PRIVATE_INIT</p:code></p:initialization></p:environmentDefinition>';
const scripts='<p:pythonScripts><p:pythonScript><p:code><![CDATA[PRIVATE_SOURCE %P2%]]></p:code></p:pythonScript><p:pythonScript><p:code>PRIVATE_OTHER</p:code></p:pythonScript></p:pythonScripts>';
const py0='_xlfn._xlws.PY(0,1,B2)',py1='_xlfn._xlws.PY(1,0)';
function pySample(family='transitional'){
  const s=blank();
  if(family==='strict')s.apply({kind:'document.setConformance',conformance:family});
  const z=unzipSync(s.save());
  s.close();
  change(z,ws,'<sheetData/>','<sheetData><row><c><f>'+py0+'</f><v>81</v></c><c><f>'+py1+'</f><v>82</v></c></row></sheetData>');
  return addScripts(z,init+scripts);
}
function round(s,z,label,verify){
  const summary={label,parts:{},outputs:{}};
  for(const part of Object.keys(z).filter(p=>p.startsWith('xl/entries/')))summary.parts[part]=sha(z[part]);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const copy=open('verified.xlsx',bytes),parts=unzipSync(bytes);
    try{
      verify(copy,parts);
      for(const part of Object.keys(summary.parts))assert.deepEqual(parts[part],z[part]);
      summary.outputs[mode]={sha256:sha(bytes),preservedParts:Object.fromEntries(Object.keys(summary.parts).map(k=>[k,sha(parts[k])]))};
    }finally{copy.close()}
  }
  report.roundTrips.push(summary);
}
verify('MS-XLSX §2.1.19 and §2.1.23 source relationship, MIME and PY inventory',()=>{
  for(const file of [...xlsxFixtureBaseline(fixtures)].filter(f=>/\.(?:xlsx|xlsm|xltx|xltm)$/iu.test(f)).sort()){
    const bytes=read(file);
    if(bytes.readUInt32LE(0)!==0x04034b50){report.nonZip.push(file);continue}
    const suffix=file.split('.').at(-1);
    report.packages[suffix]=(report.packages[suffix]??0)+1;
    const parts=unzipSync(bytes,{filter:e=>e.name.endsWith('.rels')||e.name===types||e.name.startsWith('xl/worksheets/')&&e.name.endsWith('.xml')});
    for(const [path,part] of Object.entries(parts)){
      const xml=Buffer.from(part).toString(part[0]===255&&part[1]===254?'utf16le':'utf8');
      if(xml.includes(viewRole)||xml.includes(pyRole)||xml.toLowerCase().includes(viewMime)||xml.toLowerCase().includes(pyMime)||
        /_xlfn\._xlws\.PY\s*\(/iu.test(xml))report.matched.push({file,path});
    }
  }
  assert.ok(Object.keys(report.packages).length);
  assert.deepEqual(report.matched,[{file:'xlsx-99-future-functions.xlsx',path:ws}]);
  report.base={file:source,sha256:sha(read(source))};
});
verify('S-M19 view ids, same-sheet ownership, UID precedence, local color dxf, rich sorting and inactive filter state',()=>{
  const z=sample(),s=open('views.xlsx',zipSync(z));
  try{
    const confirm=copy=>{
      assert.deepEqual(errors(copy),[]);
      const list=rows(copy,'named-sheet-view'),filters=rows(copy,'named-sheet-filter');
      assert.deepEqual(list.map(i=>[i.id,i.name,i.sheetId,i.filterCount]),[[guid(1),'本地 A',sheet,2],[guid(2),'无筛选',sheet,0]]);
      const [a,b]=filters;
      assert.equal(a.matchedBy,'filterId');
      assert.equal(a.ownerPart,table);
      assert.equal(a.reference,'A4:B8');
      assert.equal(a.requestedRef,'C4:D8');
      assert.equal(a.columns[0].index,1);
      assert.equal(a.columns[0].tableColumnId,2);
      assert.equal(a.columns[0].columnName,'North gate');
      assert.deepEqual(a.columns[0].conditions[0].criteria.values,['North']);
      assert.equal(a.sort.caseSensitive,true);
      assert.equal(a.sort.method,'stroke');
      assert.equal(a.sort.rules[0].matchedBy,'columnUid');
      assert.equal(a.sort.rules[0].condition.descending,true);
      assert.ok(a.sort.rules[0].dxf.font);
      assert.equal(a.sort.rules[1].condition.richSortKey,'City');
      assert.equal(b.matchedBy,'worksheet');
      assert.equal(b.ownerPart,ws);
      assert.equal(b.columns[0].matchedBy,'colId');
      assert.ok(b.columns[0].dxf.font);
    };
    confirm(s);touch(s);
    round(s,z,'UID and worksheet AutoFilter',(copy,parts)=>{
      confirm(copy);
      assert.deepEqual(parts[table],z[table]);
      assert.doesNotMatch(strFromU8(parts[ws]),/colorFilter|filterColumn/u);
    });
  }finally{s.close()}
});
for(const family of ['transitional','strict'])verify('S-M23 '+family+' offline environment, parameter mapping, caches, edit and re-open',()=>{
  const z=pySample(family),s=open('bindings.xlsx',zipSync(z));
  try{
    const confirm=copy=>{
      assert.deepEqual(errors(copy),[]);
      const [part]=rows(copy,'python-part');
      assert.equal(part.sha256,sha(z[python]));
      assert.deepEqual(part.environment,{id:guid(8),userModified:true});
      assert.equal(part.execution,'blocked');
      assert.equal(part.network,false);
      assert.deepEqual(rows(copy,'python-script').map(i=>i.parameterIndices),[[2],[]]);
      assert.deepEqual(rows(copy,'python-reference').map(i=>[i.sheetId,i.cell,i.scriptIndex,i.output,i.argumentCount]),
        [[sheet,'A1',0,1,3],[sheet,'B1',1,0,2]]);
      assert.doesNotMatch(JSON.stringify(agent(copy,'extensions')),/PRIVATE_/u);
      assert.equal(cell(copy,'A1').providers[0].status,'disabled');
      assert.equal(cell(copy,'A1').value,81);
      assert.equal(cell(copy,'B1').value,82);
    };
    confirm(s);touch(s);s.apply({kind:'workbook.recalculate'});
    round(s,z,'Python '+family,confirm);
  }finally{s.close()}
});
verify('S-M19 same-sheet table id then positional fallback when saved UIDs no longer exist',()=>{
  const z=sample();
  change(z,view,'filterId="'+guid(4)+'" tableId="0"','filterId="'+guid(6)+'" tableId="1"');
  change(z,view,new RegExp(guid(3).replaceAll('{','\\{').replaceAll('}','\\}'),'gu'),guid(7));
  const s=open('fallback.xlsx',zipSync(z));
  try{
    const [a]=rows(s,'named-sheet-filter');
    assert.deepEqual(errors(s),[]);
    assert.equal(a.matchedBy,'tableId');
    assert.equal(a.columns[0].tableColumnId,1);
    assert.equal(a.sort.rules[0].index,0);
    assert.equal(a.sort.rules[0].matchedBy,'colId');
    touch(s);round(s,z,'fallback',copy=>assert.deepEqual(rows(copy,'named-sheet-filter')[0],a));
  }finally{s.close()}
});
verify('S-M19 stale range alone cannot identify a filter and rejected columns cannot affect current worksheet',()=>{
  const z=sample();
  change(z,view,'filterId="'+guid(5)+'" tableId="0"','filterId="'+guid(5)+'" ref="C4:D8"');
  change(z,view,'<columnFilter colId="0" id="'+guid(3)+'"','<columnFilter colId="3"');
  change(z,view,'<sortRule colId="1">','<sortRule colId="3">');
  const s=open('ignore.xlsx',zipSync(z));
  try{
    const confirm=copy=>{
      assert.deepEqual(errors(copy).map(i=>i.severity),['ignored','ignored','ignored']);
      const filters=rows(copy,'named-sheet-filter');
      assert.equal(filters.length,1);
      assert.equal(filters[0].columns.length,0);
      assert.equal(filters[0].sort.rules.length,1);
    };
    confirm(s);touch(s);
    round(s,z,'obsolete filter and columns',confirm);
  }finally{s.close()}
});
verify('S-M19 and S-M23 combined Strict worksheet with relocated opaque part names, Unicode boundary and extension lists',()=>{
  const z=pySample('strict'),name='表'.repeat(126)+'🗂';
  change(z,ws,'</sheetData>','</sheetData><autoFilter ref="A1:B4"/>');
  addView(z,header.replace('本地 A',name)+worksheetFilter+ending+ext);
  change(z,python,'</p:python>',ext.replace('extLst','p:extLst').replace('</extLst>','</p:extLst>').replace('<x:ext ','<x:ext xmlns:x="'+sml+'" ')+'</p:python>');
  for(const [path,links] of [[python,wb],[view,rels]]){
    const renamed=path.replace(/\.xml$/u,'.data');
    z[renamed]=z[path];delete z[path];
    change(z,types,path,renamed);
    change(z,links,path.slice(3),renamed.slice(3));
  }
  const s=open('strict.xlsx',zipSync(z));
  try{
    const confirm=copy=>{
      assert.deepEqual(errors(copy),[]);
      assert.equal(rows(copy,'named-sheet-view')[0].name,name);
      assert.equal(rows(copy,'named-sheet-filter')[0].ownerPart,ws);
      assert.equal(rows(copy,'python-reference').length,2);
    };
    confirm(s);touch(s);
    round(s,z,'relocated',(copy,parts)=>{
      confirm(copy);
      for(const path of Object.keys(z).filter(p=>p.endsWith('.data')))assert.deepEqual(z[path],parts[path]);
    });
  }finally{s.close()}
});
verify('S-M23 real xlsx-99 opaque provider stays disabled without inventing a script relationship',()=>{
  const name='xlsx-99-future-functions.xlsx',bytes=read(name),z=unzipSync(bytes),s=open(name,bytes);
  try{
    const confirm=copy=>{
      const list=errors(copy);
      assert.equal(list.length,1);
      assert.equal(list[0].severity,'ignored');
      assert.equal(list[0].reason,'invalid PY parameters');
      assert.equal(rows(copy,'python-part').length,0);
      const old=cell(s,list[0].cell),out=cell(copy,list[0].cell);
      assert.equal(out.formula.text,old.formula.text);
      assert.equal(out.value,old.value);
      assert.equal(out.providers[0].status,'disabled');
    };
    confirm(s);touch(s);
    round(s,z,'xlsx-99 provider',confirm);
    report.legacy={file:name,sha256:sha(bytes),diagnostic:errors(s)[0]};
  }finally{s.close()}
});
verify('S-M23 new dependencies are visible before compile, undo, redo and re-open',()=>{
  const z=pySample(),s=open('draft.xlsx',zipSync(z));
  try{
    const checkCells=(copy,list)=>assert.deepEqual(rows(copy,'python-reference').map(i=>i.cell),list);
    put(s,'C1','_xlfn._xlws.PY(0,0,SUM(A1:B1))');
    checkCells(s,['A1','B1','C1']);
    s.undo();checkCells(s,['A1','B1']);
    s.redo();checkCells(s,['A1','B1','C1']);
    round(s,z,'added formula',copy=>checkCells(copy,['A1','B1','C1']));
  }finally{s.close()}
});
verify('S-M23 last reference deletion fails save until undo restores the original dependency',()=>{
  const z=pySample(),s=open('delete.xlsx',zipSync(z));
  try{
    s.apply({kind:'sheet.setCell',sheet,cell:'A1',value:17});
    assert.ok(errors(s).some(i=>i.reason==='unreferenced Python script 0'&&i.severity==='error'));
    for(const mode of ['incremental','full'])assert.throws(()=>s.compile({mode}),/unreferenced Python script/u);
    s.undo();
    assert.deepEqual(errors(s),[]);
    touch(s);round(s,z,'restored formula',copy=>assert.equal(rows(copy,'python-reference').length,2));
  }finally{s.close()}
});
verify('S-M23 optional environment omitted, split CDATA and 252 argument limit',()=>{
  const z=pySample();
  change(z,python,init,'');
  change(z,python,'%P2%','%P253%');
  change(z,ws,py0,'_xlfn.<![CDATA[_xlws.PY]]>(0,0'+',42'.repeat(252)+')');
  const s=open('optional.xlsx',zipSync(z));
  try{
    assert.deepEqual(errors(s),[]);
    assert.equal(rows(s,'python-part')[0].environment,undefined);
    assert.equal(rows(s,'python-reference')[0].argumentCount,254);
    assert.deepEqual(rows(s,'python-script')[0].parameterIndices,[253]);
    touch(s);round(s,z,'252 optional arguments',copy=>assert.deepEqual(errors(copy),[]));
  }finally{s.close()}
});
function reject(kind,label,modify,pattern){
  verify(kind+' rejects '+label,()=>{
    const z=kind==='S-M19'?sample():pySample();
    modify(z);
    assert.throws(()=>check(z),pattern);
  });
}
const nsv=(label,from,to,pattern)=>reject('S-M19',label,z=>change(z,view,from,to),pattern);
const py=(label,from,to,pattern)=>reject('S-M23',label,z=>change(z,python,from,to),pattern);
const badCall=(label,to,pattern)=>reject('S-M23',label,z=>change(z,ws,py0,to),pattern);
nsv('foreign root',viewNs,'urn:unrelated',/namedSheetViews root/u);
nsv('empty collection',viewDoc,'',/empty namedSheetViews/u);
nsv('duplicate name','无筛选','本地 A',/duplicate named sheet view/u);
nsv('duplicate id',guid(2),guid(1),/duplicate named sheet view/u);
nsv('malformed view GUID',guid(1),'3',/invalid id GUID/u);
nsv('malformed filter GUID',guid(4),'4',/invalid filterId GUID/u);
nsv('malformed column GUID',guid(3),'7',/invalid id GUID/u);
nsv('invalid tableId','tableId="0"','tableId="-1"',/invalid tableId/u);
nsv('missing colId','colId="0"','',/invalid colId/u);
for(const [label,name] of [['empty',''],['leading space',' 前'],['trailing space','后 '],['semicolon','春;季'],['tab','春&#x9;季'],['128 codepoints','李'.repeat(128)]])
  nsv('view name '+label,'本地 A',name,/invalid named sheet view name/u);
nsv('missing local color format',color,color.replace(localStyle,''),/incorrect local dxf/u);
nsv('missing local sort format',sort,sort.replace(localStyle,''),/incorrect local dxf/u);
nsv('unexpected local sort format',' dxfId="82"','',/incorrect local dxf/u);
nsv('two condition types',rich,rich.replace('</sortRule>','<sortCondition ref="A5:A8"/></sortRule>'),/unexpected child|multiple sort/u);
nsv('65 sort keys',sort+rich,rich.repeat(65),/invalid sortRules/u);
nsv('invalid sort method','sortMethod="stroke"','sortMethod="ordinal"',/invalid sortRules/u);
nsv('invalid sort flags','caseSensitive="1"','caseSensitive="2"',/invalid caseSensitive/u);
nsv('missing sort ref',' ref="B5:B8"','',/missing ref/u);
nsv('foreign criteria namespace','<x:filters blank=','<x:filters xmlns:x="urn:wrong" blank=',/invalid filter choice/u);
reject('S-M19','workbook as owner',z=>{
  change(z,rels,/<Relationship Id="rView"[^>]*\/>/u,'');
  relate(z,wb,'rView',viewRole,'entries/localView.xml');
},/single worksheet owner/u);
reject('S-M19','shared view part',z=>relate(z,'xl/worksheets/_rels/sheet2.xml.rels','rSharedView',viewRole,'../entries/localView.xml'),/single worksheet owner/u);
reject('S-M19','outgoing MS-XLSX relationship',z=>relate(z,'xl/entries/_rels/localView.xml.rels','rTo','urn:opaque','localView.xml'),/forbidden outgoing/u);
reject('S-M19','incorrect content type',z=>change(z,types,viewMime,'application/xml'),/incorrect content type/u);
reject('S-M19','look-alike role',z=>change(z,rels,viewRole,'urn:fake/namedSheetView'),/missing source relationship/u);
reject('S-M19','external target',z=>change(z,rels,'Target="../entries/localView.xml"','TargetMode="External" Target="https://offline.invalid/f"'),/expected internal part/u);
py('foreign root',pyNs,'urn:unrelated',/expected python root/u);
py('invalid environment guid',guid(8),'4F',/invalid id GUID/u);
py('missing initialization',/<p:initialization .*?<\/p:initialization>/u,'',/missing environment initialization/u);
py('missing initialization code','<p:code>PRIVATE_INIT</p:code>','',/initialization code/u);
py('invalid userModified','userModified="1"','userModified="off"',/invalid userModified/u);
py('duplicate environment',init,init+init,/unexpected child/u);
py('missing script list',scripts,'',/missing pythonScripts/u);
py('empty script list',scripts,'<p:pythonScripts/>',/empty pythonScripts/u);
py('unreferenced script','</p:pythonScripts>','<p:pythonScript/></p:pythonScripts>',/unreferenced Python script 2/u);
py('invalid nested code','PRIVATE_OTHER','<p:code/>',/invalid code element/u);
py('missing optional parameter','%P2%','%P3%',/missing optional PY argument/u);
py('output flag placeholder','%P2%','%P1%',/invalid optional parameter/u);
badCall('missing mode','_xlfn._xlws.PY(0)',/invalid PY parameters/u);
badCall('illegal mode','_xlfn._xlws.PY(0,2,B2)',/invalid PY parameters/u);
badCall('fractional script index','_xlfn._xlws.PY(0.5,0,B2)',/invalid PY parameters/u);
badCall('computed script index','_xlfn._xlws.PY(0+0,0,B2)',/invalid PY parameters/u);
badCall('script out of range','_xlfn._xlws.PY(7,1,B2)',/invalid PY script index/u);
badCall('nested PY','SUM('+py0+')',/solo function/u);
badCall('nested PY argument','_xlfn._xlws.PY(0,1,'+py1+')',/nested PY/u);
badCall('253 optional arguments','_xlfn._xlws.PY(0,0'+',1'.repeat(253)+')',/invalid PY parameters|malformed PY/u);
badCall('quoted pseudo-call','"'+py0+'"',/unreferenced Python script 0/u);
badCall('unqualified name','PY(0,1,B2)',/unreferenced Python script 0/u);
badCall('different provider','_xlfn.PYTHON_TYPE(0)',/unreferenced Python script 0/u);
reject('S-M23','incorrect content type',z=>change(z,types,pyMime,'application/xml'),/incorrect content type/u);
reject('S-M23','look-alike role',z=>change(z,wb,pyRole,'urn:fake/Python'),/missing source relationship/u);
reject('S-M23','worksheet as explicit owner',z=>{
  change(z,wb,/<Relationship Id="rScripts"[^>]*\/>/u,'');
  relate(z,rels,'rScripts',pyRole,'../entries/localScripts.xml');
},/expected workbook source/u);
reject('S-M23','external target',z=>change(z,wb,'Target="entries/localScripts.xml"','TargetMode="External" Target="https://offline.invalid/a"'),/expected internal part/u);
reject('S-M23','missing part and relationship',z=>{
  delete z[python];
  change(z,wb,/<Relationship Id="rScripts"[^>]*\/>/u,'');
  change(z,types,/<Override PartName="\/xl\/entries\/localScripts.xml"[^>]*\/>/u,'');
},/no Python script collection/u);
verify('S-M19 reserved names are retained without application',()=>{
  const z=sample();
  change(z,view,'本地 A','_xlnsv.FutureView');
  const s=open('reserved.xlsx',zipSync(z));
  try{
    assert.equal(errors(s)[0].severity,'ignored');
    assert.equal(rows(s,'named-sheet-filter').length,0);
    touch(s);round(s,z,'reserved name',copy=>assert.deepEqual(errors(copy),errors(s)));
  }finally{s.close()}
});
verify('S-M19 moving a valid view to another worksheet cannot capture filters owned by the former sheet',()=>{
  const z=sample(),other=rels.replace('sheet1','sheet2');
  change(z,rels,/<Relationship Id="rView"[^>]*\/>/u,'');
  relate(z,other,'rView',viewRole,'../entries/localView.xml');
  const s=open('moved.xlsx',zipSync(z));
  try{
    const confirm=copy=>{
      const [info]=rows(copy,'named-sheet-view');
      assert.equal(info.sheetId,'workbook:sheet:2');
      assert.equal(info.sheetName,'Field Notes');
      assert.equal(info.filterCount,0);
      assert.deepEqual(errors(copy).map(e=>e.severity),['ignored','ignored']);
    };
    confirm(s);touch(s);round(s,z,'worksheet boundary',confirm);
  }finally{s.close()}
});
verify('S-M19 broken identities appear in AST diagnostics before saving, without exposing partial views',()=>{
  const z=sample();change(z,view,guid(2),guid(1));
  const s=open('duplicate.xlsx',zipSync(z));
  try{
    assert.equal(rows(s,'named-sheet-view').length,0);
    assert.equal(errors(s)[0].code,'XLSX_NAMED_SHEET_VIEW');
    assert.equal(errors(s)[0].severity,'error');
    touch(s);
    for(const mode of ['incremental','full'])assert.throws(()=>s.compile({mode}),/duplicate named sheet view/u);
  }finally{s.close()}
});
verify('S-M23 one script collection supports different worksheets and repeated script indices',()=>{
  const z=addScripts(sample(),init+scripts);
  const row=(a,b)=>'<x:row r="13"><x:c r="A13"><x:f>'+a+'</x:f><x:v>88</x:v></x:c>'+
    (b?'<x:c r="B13"><x:f>'+b+'</x:f><x:v>89</x:v></x:c>':'')+'</x:row></x:sheetData>';
  change(z,ws,'</x:sheetData>',row(py0));
  change(z,ws.replace('sheet1','sheet2'),'</x:sheetData>',row(py1,py0));
  const s=open('multisheet.xlsx',zipSync(z));
  try{
    const confirm=copy=>{
      assert.deepEqual(errors(copy),[]);
      assert.deepEqual(rows(copy,'python-reference').map(r=>[r.sheetName,r.cell,r.scriptIndex]),
        [['Intake Ledger','A13',0],['Field Notes','A13',1],['Field Notes','B13',0]]);
      assert.equal(rows(copy,'named-sheet-view').length,2);
    };
    confirm(s);touch(s);round(s,z,'multiple sheets',confirm);
  }finally{s.close()}
});
verify('S-M23 hidden MCE choice cannot satisfy a script reference, and diagnostics exclude raw script text',()=>{
  const z=pySample();
  change(z,ws,'<f>'+py0+'</f>','<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:q="urn:unavailable"><mc:Choice Requires="q"><f>'+py0+'</f></mc:Choice><mc:Fallback><f>40+2</f></mc:Fallback></mc:AlternateContent>');
  const s=open('inactive.xlsx',zipSync(z));
  try{
    assert.equal(rows(s,'python-reference').length,1);
    assert.equal(errors(s)[0].reason,'unreferenced Python script 0');
    assert.doesNotMatch(JSON.stringify(errors(s)),/PRIVATE_/u);
    assert.throws(()=>check(z),/unreferenced Python script 0/u);
  }finally{s.close()}
});
verify('S-M23 standalone quoted text never requires a Python part',()=>{
  const s=blank();
  try{
    put(s,'C1','"'+py0+'"');
    assert.deepEqual(errors(s),[]);
    assert.equal(rows(s,'python-part').length,0);
    round(s,{},'quoted text',copy=>assert.deepEqual(errors(copy),[]));
  }finally{s.close()}
});
reject('S-M23','ambiguous Python collections',z=>relate(z,wb,'rOther',pyRole,'entries/localScripts.xml'),/ambiguous Python script collection/u);
reject('S-M23','namespace-confused script collection',z=>change(z,python,'<p:pythonScripts>','<p:pythonScripts xmlns:p="urn:unrelated">'),/unexpected child/u);
after(()=>{
  assert.equal(report.cases.length,total);
  writeFileSync(join(output,'report.json'),JSON.stringify(report,null,2)+'\n');
});
