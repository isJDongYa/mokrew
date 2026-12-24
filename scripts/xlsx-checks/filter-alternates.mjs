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
// MS-XLSX §§2.2.4.5, 7, 10, 12. AlternateContent is retained on disk,
// while the selected branch alone contributes to the working filter.
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {spawnSync} from 'node:child_process';
import {resolve} from 'node:path';
import {unzipSync,zipSync,strFromU8 as text,strToU8 as xml} from 'fflate';

const runFiles=xlsxSchemaCheck('filter-alternates');
const {fixtures:fx,reportFile:output}=runFiles;
const root=runFiles.schema;
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const check=z=>validate(new Map(Object.entries(z)));
const hash=b=>createHash('sha256').update(b).digest('hex');
const pack=z=>zipSync(z,{mtime:new Date(2026,11,16)});
const summary={inputs:[],edits:[],rejected:[]},samples=[];
function input(file){
  const bytes=readFileSync(resolve(fx,file));
  summary.inputs.push({file,sha256:hash(bytes)});
  return unzipSync(bytes);
}
const page='xl/worksheets/sheet2.xml',table='xl/tables/soundings.xml';
const query='xl/cached-query.xml',pivot='xl/pivotTables/echoInkPivot1.xml';
const first='workbook:sheet:1',second='workbook:sheet:2';
const sheet=input('xlsx-26-metadata-merge-and-split.xlsx');
const soundings=input('xlsx-67-soundings-extension-register.xlsx');
const harbor=input('xlsx-121-harbor-pivot-slicers.xlsx');
const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
function change(z,path,from,to){
  const raw=text(z[path]),next=raw.replace(from,()=>to);
  assert.notEqual(raw,next,path+' '+String(from).slice(0,80));
  return {...z,[path]:xml(next)};
}
const alternate=(selected,fallback,requires='q')=>'<m:AlternateContent xmlns:m="'+mc+'" xmlns:q="'+x14+'" xmlns:z="urn:unsupported">'+
  '<m:Choice Requires="'+requires+'">'+selected+'</m:Choice>'+(fallback===undefined?'':'<m:Fallback>'+fallback+'</m:Fallback>')+'</m:AlternateContent>';
const legacyCustom='<customFilters><customFilter val="legacy"/></customFilters>';
const pick=value=>'<q:filter val="'+value+'"/>';
const icon=(set,id)=>'<q:iconFilter iconSet="'+set+'" iconId="'+id+'"/>';
const low='<q:customFilter operator="greaterThanOrEqual" val="9"/>';
const high='<q:customFilter operator="lessThan" val="14"/>';
const custom='<q:customFilters and="true">'+low+high+'</q:customFilters>';
const mixed='<filters><filter val="P. Marin"/>'+alternate(pick('R._x0020_Nair'),'<filter val="J. Lowe"/>')+'</filters>';
const whole=alternate('<filters>'+pick('P._x0020_Marin')+pick('J. Lowe')+'</filters>',legacyCustom);
const col=(value,id=1)=>'<filterColumn colId="'+id+'">'+value+'</filterColumn>';
const key=(ref='B5:B8',attrs='descending="true" sortBy="icon" iconSet="5Boxes" iconId="4"')=>
  alternate('<q:sortCondition ref="'+ref+'" '+attrs+'/>','<sortCondition ref="'+ref+'" descending="0" sortBy="value"/>');
const sort=(ref='A5:D8',keys=key(),attributes='')=>'<sortState ref="'+ref+'"'+attributes+'>'+keys+'</sortState>';
function worksheet(columns,inside='',outside=''){
  const filter=columns||inside?'<autoFilter ref="A4:D8">'+columns+inside+'</autoFilter>':'<autoFilter ref="A4:D8"/>';
  return change(sheet,page,'</sheetData>','</sheetData>'+filter+outside);
}
function structured(columns,inside='',outside=''){
  return change(soundings,table,'<autoFilter ref="A4:B8"/>','<autoFilter ref="A4:B8">'+columns+inside+'</autoFilter>'+outside);
}
function pivotFilter(contents){
  return change(harbor,pivot,'</pivotTableDefinition>','<filters count="1"><filter fld="0" type="captionEqual" id="1">'+
    '<autoFilter ref="A1:E7">'+contents+'</autoFilter></filter></filters></pivotTableDefinition>');
}
const querySort=change(soundings,query,'</queryTableRefresh>',sort('A5:B8')+'</queryTableRefresh>');
const pivotSort=pivotFilter(col(alternate(icon('3Stars',2),legacyCustom))+col(whole,2)+
  col(alternate(custom,''),3)+sort('A2:E7',key('D2:D7')));
const sheetAll=worksheet(col(alternate(icon('3Triangles',2),legacyCustom),0)+col(alternate(custom,legacyCustom))+col(mixed,2),sort());
const tableAll=structured(col(alternate('<filters>'+pick('Tide gauge')+pick('Flow meter')+'</filters>',legacyCustom),0)+
  col(alternate(custom,legacyCustom)),sort('A5:B8'));
const sheetCustom=worksheet(col(whole,2),sort());
const tableCustom=structured(col(alternate(custom,legacyCustom)),sort('A5:B8'));
const sample=(label,z,path,valid=true)=>samples.push([label,path,text(z[path]),valid]);

const schemaBad=[
  ['invalid icon type','iconSet="3Triangles"','iconSet="3Unknown"'],
  ['missing iconId','iconId="2"',''],
  ['invalid filter attribute','val="R._x0020_Nair"','criterion="R._x0020_Nair"'],
  ['filter element content',pick('R._x0020_Nair'),'<q:filter>unexpected</q:filter>'],
  ['unsupported operator','operator="lessThan"','operator="less"'],
  ['empty customFilters',custom,'<q:customFilters/>'],
  ['too many criteria',custom,custom.replace(high,high+high)],
  ['invalid sort order','descending="true"','descending="maybe"'],
  ['missing sort ref','<q:sortCondition ref="B5:B8"','<q:sortCondition'],
  ['sort method outside enum','sortBy="icon"','sortBy="notASort"']
];
for(const [name,from,to] of schemaBad)sample(name,change(sheetAll,page,from,to),page,false);
sample('invalid fallback sort',change(sheetAll,page,'<sortCondition ref="B5:B8"','<sortCondition'),page,'fallback');

const grid=(s,path)=>s.ast().worksheets.get(path===page?second:first);
const auto=(s,path)=>path===page?grid(s,path).autoFilter:grid(s,path).tables[0].filter;
const criterion=(s,path,id)=>auto(s,path).columns.find(c=>c.columnId===id)?.criteria;
const hosts={[page]:'worksheet',[table]:'table',[query]:'queryTable',[pivot]:'pivotTableDefinition'};
const read=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
function rows(s,path){
  const catalog=s.ast().workbook.extensions.filterBranches;
  assert.deepEqual(catalog?.issues??[],[]);
  const ast=(catalog?.items??[]).filter(e=>e.partPath===path);
  const all=[];
  let offset=0;
  for(;;){
    const result=read(s,{scope:'extensions',offset,limit:3});
    all.push(...result.items.filter(e=>e.kind==='filter-branch'&&e.partPath===path));
    if(result.nextOffset===undefined)break;
    assert.ok(result.nextOffset>offset);
    offset=result.nextOffset;
  }
  assert.deepEqual(all,ast.map(item=>({kind:'filter-branch',...item,readOnly:true})));
  assert.ok(all.every(e=>e.host===hosts[path]));
  return all;
}
function round(name,z,path,verify,edit,inspect){
  check(z);
  const s=open('filters.xlsx',pack(z),{preview:false});
  const output={name,path,input:hash(z[path]),modes:[]};
  try{
    output.before=rows(s,path);
    sample(name,z,path);
    if(edit)edit(s);
    else s.apply({kind:'sheet.setCell',sheet:first,cell:'AZ99',value:32});

    output.after=rows(s,path);
    verify(s,output.after);
    if(edit){
      const owner=auto(s,path);
      output.filterRef=owner.reference;
      output.sortRef=owner.sortState?.reference;
      output.keys=owner.sortState?.conditions.map(c=>c.reference);
      output.hiddenRows=grid(s,path).rows.filter(r=>r.hidden).map(r=>r.index);
    }
    for(const mode of ['incremental','full']){
      const compiled=s.compile({mode}),saved=unzipSync(compiled.bytes);
      if(mode==='incremental')assert.deepEqual(compiled.report.unplanned,[]);
      check(saved);
      const u=open('reopen.xlsx',compiled.bytes,{preview:false});
      try{
        const actual=rows(u,path);
        assert.deepEqual(actual,output.after);
        verify(u,actual);
        if(!edit){
          assert.equal(read(u,{scope:'cell',sheetId:first,cell:'AZ99'}).cell.value,32);
          // Full worksheet compilation can normalize the XML declaration
          // and whitespace before '/>'. Both AC branches must stay exact.
          const lexical=raw=>text(raw).replace(/<\?xml.*?\?>/u,'').replace(/\s+\/>/gu,'/>');
          assert.equal(lexical(saved[path]),lexical(z[path]),path);
          const branches=raw=>text(raw).match(/<m:AlternateContent[^]*?<\/m:AlternateContent>/gu);
          assert.deepEqual(branches(saved[path]),branches(z[path]));
          if(mode==='incremental'||path!==page)assert.deepEqual(saved[path],z[path],path);
        }
        if(inspect)inspect(text(saved[path]));
        sample(name+' '+mode,saved,path);
        output.modes.push({mode,sha256:hash(saved[path]),partByteExact:hash(saved[path])===output.input});
      }finally{u.close()}
    }
    summary.edits.push(output);
  }finally{s.close()}
}
function branchNames(items){
  return items.map(r=>[r.element,r.fallback,r.columnId??null,r.selected]);
}
function checkedIcon(cond,ref){
  assert.deepEqual([cond.extensionNamespace,cond.reference,cond.descending,cond.sortBy,cond.iconSet,cond.iconId,cond.noIcon],
    [x14,ref,true,'icon','5Boxes',4,false]);
}
function checkedCustom(c){
  assert.equal(c.extensionNamespace,x14);
  assert.equal(c.and,true);
  assert.deepEqual(c.conditions,[{operator:'greaterThanOrEqual',value:'9'},{operator:'lessThan',value:'14'}]);
}
test('S-G029–032 / worksheet Choice, legacy criteria and a mixed filters collection',()=>{
  round('Worksheet choices',sheetAll,page,(s,items)=>{
    assert.deepEqual(branchNames(items),[['iconFilter','customFilters',0,0],['customFilters','customFilters',1,0],
      ['filter','filter',2,0],['sortCondition','sortCondition',null,0]]);
    assert.deepEqual(criterion(s,page,0),{kind:'icon',extensionNamespace:x14,iconSet:'3Triangles',iconId:2});
    checkedCustom(criterion(s,page,1));
    const list=criterion(s,page,2);
    assert.equal(list.extensionNamespace,x14);
    assert.deepEqual(list.values,['P. Marin','R. Nair']);
    assert.deepEqual(list.extendedIndexes,[1]);
    checkedIcon(auto(s,page).sortState.conditions[0],'B5:B8');
  });
});
test('S-G030–032 / table filters and nested sort state',()=>{
  round('Table choices',tableAll,table,(s,items)=>{
    assert.deepEqual(branchNames(items),[['filter','customFilters',0,0],['customFilters','customFilters',1,0],
      ['sortCondition','sortCondition',null,0]]);
    assert.deepEqual(criterion(s,table,0).values,['Tide gauge','Flow meter']);
    assert.deepEqual(criterion(s,table,0).extendedIndexes,[0,1]);
    checkedCustom(criterion(s,table,1));
    checkedIcon(auto(s,table).sortState.conditions[0],'B5:B8');
  });
});
test('S-G032 / queryTableRefresh embedded sort state',()=>{
  round('Query table',querySort,query,(s,items)=>{
    assert.deepEqual(branchNames(items),[['sortCondition','sortCondition',null,0]]);
    assert.equal(items[0].reference,'A5:B8');
  });
});
test('S-G029–032 / PivotTable advanced filter with four alternate choices',()=>{
  round('Pivot filter',pivotSort,pivot,(s,items)=>{
    assert.deepEqual(branchNames(items),[['iconFilter','customFilters',1,0],['filter','customFilters',2,0],
      ['customFilters',null,3,0],['sortCondition','sortCondition',null,0]]);
  });
});
for(const [path,z,id,last,expected] of [[page,sheetCustom,second,2,[6,8]],[table,tableCustom,first,1,[5,8]]]){
  test('S-G030/031 / changing a companion column retains both branches in '+hosts[path],()=>{
    round('Companion column '+hosts[path],z,path,(s,items)=>{
      assert.equal(items.length,2);
      assert.deepEqual(grid(s,path).rows.filter(r=>r.hidden).map(r=>r.index),expected);
      assert.equal(criterion(s,path,0).conditions[0].value,'never');
      if(path===page)assert.deepEqual(criterion(s,path,last).values,['P. Marin','J. Lowe']);
      else checkedCustom(criterion(s,path,last));
      checkedIcon(auto(s,path).sortState.conditions[0],'B5:B8');
    },s=>{
      const old=rows(s,path);
      s.apply({kind:'sheet.setAutoFilterColumn',sheetId:id,columnId:0,reference:auto(s,path).reference,
        ...(path===table?{tableId:grid(s,path).tables[0].id}:{}),
        criteria:{kind:'custom',conditions:[{operator:'notEqual',value:'never'}]}});
      assert.ok(s.undo());assert.deepEqual(rows(s,path),old);assert.ok(s.redo());
    },raw=>{
      assert.match(raw,/val="legacy"/);
      assert.equal(raw.match(/<m:AlternateContent\b/gu)?.length,2);
    });
  });
  test('S-G032 / inserted rows rebase both sort branches in '+hosts[path],()=>{
    const ref=path===table?'B7:B10':'B5:B10';
    round('Rebase '+hosts[path],z,path,(s,items)=>{
      assert.equal(items.length,2);
      assert.equal(auto(s,path).reference,path===page?'A4:D10':'A6:B10');
      assert.equal(auto(s,path).sortState.reference,path===page?'A5:D10':'A7:B10');
      checkedIcon(auto(s,path).sortState.conditions[0],ref);
    },s=>{
      s.apply({kind:'sheet.insertRows',sheetId:id,beforeRow:path===table?4:7,count:2});
      assert.ok(s.undo());checkedIcon(auto(s,path).sortState.conditions[0],'B5:B8');
      assert.ok(s.redo());
    },raw=>{
      assert.equal(raw.match(new RegExp('sortCondition[^>]+ref="'+ref+'"','gu'))?.length,2);
      assert.ok(!raw.includes('B5:B8'));
    });
  });
}

const sets=('3Arrows 3ArrowsGray 3Flags 3TrafficLights1 3TrafficLights2 3Signs 3Symbols 3Symbols2 '+
  '4Arrows 4ArrowsGray 4RedToBlack 4Rating 4TrafficLights 5Arrows 5ArrowsGray 5Rating 5Quarters 3Stars 3Triangles 5Boxes NoIcons').split(' ');
test('S-G029 / upper index of each declared icon set, NoIcons is inactive',()=>{
  const list=sets.map((set,i)=>col(alternate(icon(set,set==='NoIcons'?0:Number(set[0])-1),legacyCustom),i)).join('');
  const z=change(worksheet(list),page,'ref="A4:D8"','ref="A4:U8"');
  round('Every icon set',z,page,(s,items)=>{
    assert.equal(items.length,sets.length);
    for(const [i,set] of sets.entries()){
      const rule=criterion(s,page,i);
      if(set==='NoIcons')assert.equal(rule,undefined);
      else assert.deepEqual([rule.iconSet,rule.iconId,rule.extensionNamespace],[set,Number(set[0])-1,x14]);
    }
  });
});
test('S-G029–032 / unsupported Choice resolves to genuine SML Fallback',()=>{
  for(const [path,z] of [[page,sheetAll],[table,tableAll]]){
    const raw=text(z[path]).replaceAll('Requires="q"','Requires="z"');
    const fallback={...z,[path]:xml(raw)};
    round('Legacy consumer '+hosts[path],fallback,path,(s,items)=>{
      assert.deepEqual(items,[]);
      for(const id of [0,1]){
        const expected=criterion(s,path,id);
        assert.equal(expected.kind,'custom');
        assert.equal(expected.extensionNamespace,undefined);
        assert.deepEqual(expected.conditions,[{operator:'equal',value:'legacy'}]);
      }
      if(path===page)assert.deepEqual(criterion(s,path,2).values,['P. Marin','J. Lowe']);
      const key=auto(s,path).sortState.conditions[0];
      assert.deepEqual([key.reference,key.descending,key.sortBy,key.extensionNamespace],['B5:B8',false,'value',undefined]);
    });
  }
  const multiple=alternate(icon('3Stars',1),legacyCustom).replace('<m:Choice ',
    '<m:Choice Requires="z"><z:unknown/></m:Choice><m:Choice ');
  round('Second supported Choice',worksheet(col(multiple)),page,(s,items)=>{
    assert.equal(items[0].selected,1);
    assert.equal(criterion(s,page,1).iconId,1);
  });
});
test('S-G030, 031 / empty or absent fallback and optional attributes',()=>{
  const absent=alternate('<q:customFilters><q:customFilter/></q:customFilters>',undefined);
  const optional='<filters><filter val="one"/>'+alternate('<q:filter/>','')+alternate(pick(''),undefined)+'</filters>';
  round('Absent and empty values',worksheet(col(absent,0)+col(optional,1)),page,(s,items)=>{
    assert.deepEqual(items.map(i=>i.fallback),[null,null,null]);
    const a=criterion(s,page,0),b=criterion(s,page,1);
    assert.equal(a.missingValues,true);
    assert.equal(a.and,false);
    assert.deepEqual(a.conditions,[{operator:'equal'}]);
    assert.deepEqual(b.values,['one',undefined,'']);
    assert.equal(b.missingValues,true);
    assert.deepEqual(b.extendedIndexes,[1,2]);
  });
  const empty=worksheet(col(alternate(custom,'','z'),1));
  round('Empty fallback selected',empty,page,(s,items)=>{
    assert.equal(criterion(s,page,1),undefined);assert.deepEqual(items,[]);
  });
});
test('S-G030, 031 / decoded text lengths and OR relation',()=>{
  const long='界'.repeat(65534)+'🌕';
  const list='<filters>'+alternate(pick(long),'<filter val="short"/>')+'</filters>';
  const pair='<q:customFilters><q:customFilter val="'+long+'"/><q:customFilter operator="notEqual" val="A_x0020_B"/></q:customFilters>';
  round('65535 characters',worksheet(col(list,0)+col(alternate(pair,legacyCustom))),page,s=>{
    assert.deepEqual(criterion(s,page,0).values,[long]);
    assert.equal(criterion(s,page,1).and,false);
    assert.deepEqual(criterion(s,page,1).conditions,[{operator:'equal',value:long},{operator:'notEqual',value:'A B'}]);
  });
});
test('S-G032 / standalone sort, columnSort, custom lists, colors and icon absence',()=>{
  const list=key('A5:A8','customList="A_x002C_B"')+
    key('B5:B8','sortBy="icon" iconId="0" customList="discard"')+
    key('C5:C8','sortBy="icon" iconSet="4Rating"')+key('D5:D8','sortBy="icon" iconSet="NoIcons" iconId="0"');
  round('Standalone worksheet sort',worksheet('', '',sort('A5:D8',list)),page,(s,items)=>{
    assert.equal(items.length,4);
    const [a,b,c,d]=grid(s,page).sortState.conditions;
    assert.deepEqual([a.descending,a.sortBy,a.customList],[false,'value','A,B']);
    for(const field of [b,c,d])assert.deepEqual([field.noIcon,field.customList],[true,undefined]);
  });
  const line=sort('A5:B8',key('A5:B5','sortBy="cellColor"')+key('A7:B7','sortBy="fontColor"'),' columnSort="1"');
  round('Standalone table sort',structured('','',line),table,(s,items)=>{
    assert.equal(items.length,2);
    const ss=grid(s,table).tables[0].sortState;
    assert.equal(ss.columnSort,true);
    assert.deepEqual(ss.conditions.map(c=>[c.reference,c.sortBy]),[['A5:B5','cellColor'],['A7:B7','fontColor']]);
  });
});

function reject(label,z,path,reason,diagnostic=false){
  assert.throws(()=>check(z),error=>{
    assert.match(error.message,reason,label+' '+error.message);
    summary.rejected.push({label,path,error:error.message.slice(0,350)});
    return true;
  },label);
  if(!diagnostic)return;
  const s=open('bad-fallback.xlsx',pack(z),{preview:false});
  try{
    const issue=s.ast().workbook.extensions.filterBranches.issues.find(e=>e.partPath===path&&e.severity==='error');
    assert.ok(issue,label);
    const diagnostics=read(s,{scope:'diagnostics',limit:100}).items;
    const item=diagnostics.find(i=>i.code==='XLSX_FILTER_BRANCH'&&i.partPath===path);
    assert.equal(item?.reason,issue.reason);
    summary.rejected.at(-1).diagnostic=item.code;
  }finally{s.close()}
}
test('S-G029–032 / schema-invalid payloads fail before save',()=>{
  for(const [label,from,to] of schemaBad){
    const pattern=label.includes('icon')?/icon/i:label.includes('sort')?/sort/i:/filter|operator/i;
    reject(label,change(sheetAll,page,from,to),page,pattern);
  }
});
test('S-G029–032 / semantic bounds beyond the schema',()=>{
  const bad=(label,from,to,why)=>reject(label,change(sheetAll,page,from,to),page,why);
  for(const set of ['3Stars','4Rating','5Boxes','NoIcons']){
    const limit=set==='NoIcons'?1:Number(set[0]);
    bad(set+' index',icon('3Triangles',2),icon(set,limit),/iconId/);
  }
  const long='界'.repeat(65536);
  bad('too long filter value',pick('R._x0020_Nair'),pick(long),/65535/);
  bad('too long custom value',low,'<q:customFilter val="'+long+'"/>',/65535/);
  bad('invalid sort icon','iconId="4"','iconId="5"',/iconId/);
  bad('key outside state',key(),key('B5:B9'),/outside/);
  bad('key spans columns',key(),key('A5:B8'),/one field/);
  bad('key spans rows','<sortState ref=','<sortState columnSort="true" ref=',/one field/);
  bad('color style on value',key(),key('B5:B8','sortBy="value" dxfId="0"'),/dxfId/);
  bad('color style on icon','sortBy="icon"','sortBy="icon" dxfId="0"',/dxfId/);
  bad('icon on value',key(),key('B5:B8','iconSet="3Stars"'),/icon attributes/);
  bad('icon on color',key(),key('B5:B8','sortBy="cellColor" iconId="1"'),/icon attributes/);
  bad('sort count above 64',key(),key().repeat(65),/64/);
});
test('S-G029–032 / wrong MCE host, missing branches and invalid fallback diagnostics',()=>{
  const a=alternate(icon('3Triangles',2),legacyCustom);
  const bad=(label,from,to,why,issue=false)=>reject(label,change(sheetAll,page,from,to),page,why,issue);
  bad('icon needs fallback',a,alternate(icon('3Triangles',2),undefined),/Fallback/i,true);
  bad('icon fallback type',legacyCustom,'<filters><filter val="A"/></filters>',/Fallback/i,true);
  bad('empty sort fallback','<sortCondition ref="B5:B8" descending="0" sortBy="value"/>','',/Fallback/i,true);
  bad('fallback sort missing ref','<sortCondition ref="B5:B8"','<sortCondition',/sortCondition/i,true);
  bad('single value expects filter fallback','<filter val="J. Lowe"/>',legacyCustom,/Fallback/i,true);
  bad('filter in worksheet must use AlternateContent',a,icon('3Triangles',2).replace(' iconSet',' xmlns:q="'+x14+'" iconSet'),/AlternateContent/);
  bad('mismatched Requires','Requires="q"','Requires="m"',/Choice|Requires/i);
  reject('whole filters cannot mix legacy children',change(tableAll,table,pick('Tide gauge'),'<filter val="Tide gauge"/>'),table,/Choice|host/i);
  reject('invalid table sort fallback',change(tableAll,table,'<sortCondition ref="B5:B8"','<sortCondition ref="B5:B9"'),table,/outside/i,true);
  reject('invalid query sort fallback',change(querySort,query,'<sortCondition ref="B5:B8"','<sortCondition ref="B5:B9"'),query,/outside/i,true);
  reject('invalid pivot icon',change(pivotSort,pivot,'iconSet="3Stars" iconId="2"','iconSet="3Stars" iconId="3"'),pivot,/iconId/i,true);
});

test('S-G029–032 / declared prefixes required and standard MCE branch order',()=>{
  for(const [label,requires] of [['undeclared','Requires="undeclared"'],['empty','Requires="  "'],['absent','']]){
    reject(label+' Requires',change(sheetAll,page,'Requires="q"',requires),page,/undeclared|declared|unbound|prefix|Requires/i);
  }
  const a=alternate(icon('3Triangles',2),legacyCustom);
  const fallback='<m:Fallback>'+legacyCustom+'</m:Fallback>';
  const before=a.replace(fallback,'').replace('<m:Choice',fallback+'<m:Choice');
  reject('fallback before choice',change(sheetAll,page,a,before),page,/Choice|Fallback|order/i);
  reject('two fallback elements',change(sheetAll,page,fallback,fallback+fallback),page,/Choice|Fallback|order/i);
});
test('S-G030–032 / prefixes inherited from host with local MCE alias and unrelated prefixes',()=>{
  const doc=text(sheetCustom[page]).replaceAll(' xmlns:q="'+x14+'"','').replace('<worksheet ','<worksheet xmlns:q="'+x14+'" ');
  round('Parent namespace binding',{...sheetCustom,[page]:xml(doc)},page,(s,items)=>{
    assert.equal(items.length,2);
    assert.deepEqual(criterion(s,page,2).values,['P. Marin','J. Lowe']);
    checkedIcon(auto(s,page).sortState.conditions[0],'B5:B8');
  });
  const legacy=worksheet(col(alternate(custom,legacyCustom,'q z')));
  round('Unsupported second requirement',legacy,page,(s,items)=>{
    assert.deepEqual(items,[]);
    assert.equal(criterion(s,page,1).conditions[0].value,'legacy');
  });
});

test('S-G029–031 / table icon and individual values with two different fallback shapes',()=>{
  const entry='<filters>'+alternate(pick('11'),'<filter val="9"/>')+alternate(pick('14'),'')+'</filters>';
  const z=structured(col(alternate(icon('4TrafficLights',3),legacyCustom),0)+col(entry));
  round('Table icon and individual values',z,table,(s,items)=>{
    assert.deepEqual(branchNames(items),[['iconFilter','customFilters',0,0],['filter','filter',1,0],['filter',null,1,0]]);
    assert.equal(criterion(s,table,0).iconSet,'4TrafficLights');
    assert.deepEqual(criterion(s,table,1).values,['11','14']);
  });
});
test('S-G032 / exactly 64 x14 keys in a sort state',()=>{
  const keys=Array.from({length:64},(_,i)=>{
    const n=i+1;
    const column=(n>26?String.fromCharCode(64+Math.floor(i/26)):'')+String.fromCharCode(65+i%26);
    return key(column+'5:'+column+'8','sortBy="value" descending="'+(i%2)+'"');
  });
  const z=worksheet('','',sort('A5:BL8',keys.join('')));
  round('64 independent sort keys',z,page,(s,items)=>{
    assert.equal(items.length,64);
    const conditions=grid(s,page).sortState.conditions;
    assert.equal(conditions.length,64);
    assert.equal(conditions[63].reference,'BL5:BL8');
    assert.equal(conditions[63].descending,true);
  });
});
test('ECMA-376 SML fallback and MS-XLSX §5.4 declarations, validated independently',{
  skip:root?false:'Set MOKREW_XLSX_SCHEMA_ROOT to run the independent schemas and inventory'
},()=>{
  const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',String.raw`
from pathlib import Path
from lxml import etree as E
from zipfile import ZipFile,is_zipfile
from collections import Counter
import sys,json,copy,hashlib,re
base=Path(sys.argv[1])
sml,x14,mc,fx=sys.argv[2:]
xs='http://www.w3.org/2001/XMLSchema'
doc=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in doc
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+','',doc.decode(),flags=re.S)
parser=E.XMLParser(no_network=True,resolve_entities=False)
main=(base/'schema4'/'sml.xsd').resolve()
shared=(main.parent/'shared-commonSimpleTypes.xsd')
baseSchema=E.XMLSchema(E.parse(str(main),parser))
def schema(ns):
 return E.Element('{'+xs+'}schema',nsmap={None:ns,'xsd':xs,'x':sml},targetNamespace=ns,elementFormDefault='qualified')
# The xlbasictypes declaration of ST_Xstring has moved into sharedTypes.
alias=schema(sml)
E.SubElement(alias,'{'+xs+'}include',schemaLocation=main.as_uri())
for item in E.parse(str(shared),parser).getroot():
 if item.get('name')=='ST_Xstring':alias.append(copy.deepcopy(item))
assert len(alias)==2
class Resolver(E.Resolver):
 def resolve(self,url,pub,ctx):
  if url=='urn:sml':return self.resolve_string(E.tostring(alias),ctx)
parser.resolvers.add(Resolver())
body=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(x14)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
fragment=schema(x14)
E.SubElement(fragment,'{'+xs+'}import',namespace=sml,schemaLocation='urn:sml')
names=['iconFilter','filter','customFilters','sortCondition']
needed=set(names+['CT_IconFilter','CT_Filter','CT_CustomFilters','CT_CustomFilter','CT_SortCondition','ST_IconSetType'])
for item in E.fromstring(body.encode(),parser):
 if item.get('name') in needed:
  needed.remove(item.get('name'))
  fragment.append(copy.deepcopy(item))
assert not needed
extension=E.XMLSchema(E.fromstring(E.tostring(fragment),parser))
icons=fragment.find('{'+xs+'}simpleType[@name="ST_IconSetType"]')
enums=[v.get('value') for v in icons.iter('{'+xs+'}enumeration')]
lookup={'{'+x14+'}'+k:k for k in names}
seen=Counter();files=sorted(Path(fx).glob('*.xlsx'));unpacked=0
for file in files:
 if not is_zipfile(file):continue
 with ZipFile(file) as z:
  unpacked+=1
  hits=set()
  for o in E.fromstring(z.read('[Content_Types].xml'),parser):
   if not o.get('ContentType','').endswith(('.worksheet+xml','.table+xml','.queryTable+xml','.pivotTable+xml')):continue
   part=o.get('PartName').lstrip('/')
   if part in z.namelist():data=z.read(part)
   else:
    # Fixture 36 uses interleaved OPC pieces for sheet1.xml.
    parts=sorted((int(m[1]),bool(m[2]),n) for n in z.namelist()
      if (m:=re.fullmatch(re.escape(part)+r'/\[(\d+)\](\.last)?\.piece',n)))
    assert parts and all(i==j and last==(j==len(parts)-1) for j,(i,last,n) in enumerate(parts)),(file,part)
    data=b''.join(z.read(n) for i,last,n in parts)
   if x14.encode() not in data:continue
   hits.update(lookup[node.tag] for node in E.fromstring(data,parser).iter() if node.tag in lookup)
  seen.update(hits)
stats={k:dict(originals=seen[k],valid=0,invalid=0) for k in names}
fallback=Counter();sortRefs=[]
for label,path,data,expected in json.load(sys.stdin):
 host=E.fromstring(data.encode(),parser)
 found=0
 for wrapper in list(host.iter('{'+mc+'}AlternateContent')):
  branches=wrapper.findall('{'+mc+'}Choice')
  unsupported=wrapper.find('{'+mc+'}Fallback')
  for branch in branches:
   for child in branch.iter():
    if child.tag not in lookup:continue
    valid=extension.validate(child)
    assert valid or expected is False,(label,path,str(extension.error_log))
    stats[lookup[child.tag]]['valid' if valid else 'invalid']+=1
    found+=not valid
    if lookup[child.tag]=='sortCondition' and expected is True:
     old=unsupported.find('{'+sml+'}sortCondition')
     assert old is not None,(label,'missing fallback')
     assert child.get('ref')==old.get('ref'),(label,'branch divergence',child.get('ref'),old.get('ref'))
     sortRefs.append(dict(label=label,path=path,primary=child.get('ref'),fallback=old.get('ref')))
  parent=wrapper.getparent()
  index=parent.index(wrapper)
  parent.remove(wrapper)
  if unsupported is not None:
   for n,node in enumerate(unsupported):parent.insert(index+n,copy.deepcopy(node))
 assert int(expected is False)==found,(label,found)
 valid=baseSchema.validate(host)
 assert valid==(expected!='fallback'),(label,path,str(baseSchema.error_log))
 fallback[E.QName(host).localname+('Valid' if valid else 'Rejected')]+=1
print(json.dumps(dict(msSha256=hashlib.sha256(doc).hexdigest(),smlSha256=hashlib.sha256(main.read_bytes()).hexdigest(),
 sharedSha256=hashlib.sha256(shared.read_bytes()).hexdigest(),files=len(files),zips=unpacked,stats=stats,fallback=fallback,sortRefs=sortRefs,iconSets=enums)))
`,root,sml,x14,mc,fx],{input:JSON.stringify(samples),encoding:'utf8',maxBuffer:24*1024*1024});
  assert.equal(result.status,0,result.stderr);
  summary.schema=JSON.parse(result.stdout);
  assert.deepEqual(summary.schema.iconSets,sets);
  for(const [key,row] of Object.entries(summary.schema.stats))assert.ok(row.valid>0&&row.invalid>0,key);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(summary,null,2)+'\n')});
