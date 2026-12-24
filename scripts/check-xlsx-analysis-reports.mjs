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
import {spawnSync} from 'node:child_process';
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync,strFromU8,strToU8,zipSync} from 'fflate';

const runtime=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const load=name=>import(pathToFileURL(resolve(runtime,name+'.js')).href);
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open}=await load('session');
const {projectXlsxWorksheetOutline:groups}=await load('spreadsheet/worksheetOutline');
const sheetId='workbook:sheet:1', second='workbook:sheet:2', file='reports.xlsx';
const set=(cell,value,sheet=sheetId)=>({kind:'sheet.setCell',sheet,cell,value});
const matrix=(startCell,values,sheet=sheetId)=>({kind:'sheet.setRange',sheet,startCell,values});
const formula=(cell,text)=>({...set(cell,null),formula:{kind:'normal',text}});
const batch=(...commands)=>({kind:'document.batch',commands});
const filter=(reference,criteria={kind:'values',values:['keep']})=>({kind:'sheet.setAutoFilterColumn',sheetId,reference,columnId:2,criteria});
const subtotal={kind:'sheet.categorizedSubtotal',sheetId,range:'A1:C6',groupColumn:1,columns:[2],destination:'F10',operation:'SUM'};
const consolidate={kind:'sheet.consolidateRanges',sheetId,destination:'K2',operation:'SUM',sources:[
  {sheetId,range:'B2'},{sheetId,range:'B3'},
]};
test('subtotal profiles preserve a single exact operation and never combine unrelated options',async()=>{
  const {checkXlsxProtocol}=await load('ast/contract');
  const named={...subtotal,commandVersion:1,excludeHidden:false,
    argumentProfile:'columns=array1,destination=string,excludeHidden=false,groupColumn=number,operation=SUM,range=area,sheetId=string'};
  assert.doesNotThrow(()=>checkXlsxProtocol(named));
  for(const patch of [{operation:'COUNT'},{operation:'sum'},{operation:'MEDIAN'},{excludeHidden:true},
    {allowOverwrite:true},{columns:[1,2]},{useLeftColumn:true},{sourceEntries:[]}]){
    assert.throws(()=>checkXlsxProtocol({...named,...patch}),{code:'XLSX_INVALID_ARGUMENT'});
  }
  const {subtotalFunction}=await load('spreadsheet/subtotalFunctions');
  for(const value of [0,false,'',null,{},'MEDIAN','toString','sum']){
    assert.throws(()=>subtotalFunction(value),/Unsupported aggregate/);
  }
});

const preview=(s,command)=>s.readWorkbookView({...command,view:command.kind.slice(6)});
const model=s=>s.ast().worksheets.get(sheetId);
const agent=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{sheetId,...selector}}).xlsx;
const cell=(s,cell)=>agent(s,{scope:'cell',cell}).cell;
const value=(s,ref)=>cell(s,ref)?.value??null;
const list=(s,...refs)=>refs.map(ref=>value(s,ref));
const inspect=(s,p,verify)=>{
  verify(s);
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes;
    const saved=open(file,bytes,{preview:p});
    try{verify(saved,strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']))}finally{saved.close()}
  }
};
function unchanged(s,fn) {
  const ast=s.ast(),state=s.state(),trail=s.auditTrail();
  fn();
  assert.equal(s.ast(),ast);
  assert.deepEqual(s.state(),state);
  assert.deepEqual(s.auditTrail(),trail);
}
const details=matrix('A1',[
  ['Group','Amount','Status'],['A',2,'keep'],['A',4,'drop'],['B',8,'keep'],['B',16,'drop'],['B',32,'keep'],
]);
const outline=s=>groups(model(s)).map(g=>[g.level,g.first,g.last,g.summary,g.collapsed]);
const total=(s,...expected)=>assert.deepEqual(list(s,'G13','G17','G18'),expected);
for(const p of [true,false]){
  test('C-085 linked grouped detail, outline, filter and manual visibility, undo, double recalculation, preview='+p,()=>{
    const s=blank(file,{preview:p});
    try{
      s.apply(batch(details,{kind:'sheet.setRowProperties',sheetId,row:11,height:33}));
      unchanged(s,()=>{
        const result=preview(s,subtotal);
        assert.deepEqual([result.destination,result.groups,result.summaryBelow,result.basis],['F10:H18',2,true,'source']);
        assert.deepEqual(result.rows.map(r=>r.kind),['header','detail','detail','subtotal','detail','detail','detail','subtotal','grand-total']);
        assert.equal(result.rows.at(-1).fields[1].formula,'SUBTOTAL(9,B2:B6)');
        assert.deepEqual(result.blockers,[]);
      });
      s.apply(subtotal);
      inspect(s,p,(doc,xml)=>{
        total(doc,6,56,62);
        assert.equal(cell(doc,'G13').formula.text,'SUBTOTAL(9,B2:B3)');
        assert.equal(cell(doc,'G17').formula.text,'SUBTOTAL(9,B4:B6)');
        assert.equal(model(doc).rows.find(r=>r.index===11).height,33);
        assert.deepEqual(outline(doc),[[1,11,17,18,false],[2,11,12,13,false],[2,14,16,17,false]]);
        if(xml)assert.match(xml,/outlineLevelRow="2"/u);
      });
      assert.ok(s.undo());
      assert.deepEqual(outline(s),[]);total(s,null,null,null);
      assert.ok(s.redo());
      const toggle=action=>s.apply({kind:'sheet.setOutline',sheetId,axis:'row',first:11,last:12,level:2,action});
      toggle('collapse');
      inspect(s,p,doc=>{assert.equal(outline(doc)[1][4],true);total(doc,6,56,62)});
      toggle('expand');
      s.apply({kind:'sheet.setRowProperties',sheetId,row:4,hidden:true});
      s.apply(filter('A1:C6'));
      total(s,2,40,42);
      const other={...subtotal,excludeHidden:true,destination:'F21'};
      const result=preview(s,other);
      assert.equal(result.rows.at(-1).fields[1].value,34);
      assert.equal(result.rows.at(-1).fields[1].formula,'SUBTOTAL(109,B2:B6)');
      s.apply(other);
      assert.deepEqual(list(s,'G24','G28','G29'),[2,32,34]);
      s.apply(set('B6',64));
      for(let i=0;i<2;i++){
        s.apply({kind:'workbook.recalculate'});
        total(s,2,72,74);
        assert.equal(value(s,'G29'),66);
      }
      inspect(s,p,doc=>{total(doc,2,72,74);assert.equal(value(doc,'G29'),66)});
      s.apply(filter('A1:C6',null));
      total(s,6,88,94);
      assert.equal(value(s,'G29'),86);
    }finally{s.close()}
  });

  test('C-085 interleaved details remain linked and a report filter excludes nested totals, preview='+p,()=>{
    const s=blank(file,{preview:p});
    try{
      s.apply(matrix('A1',[['Group','Amount','Status'],['A',2,'keep'],['B',8,'keep'],['a',4,'drop'],['B',16,'drop']]));
      const op={...subtotal,range:'A1:C5'};
      const result=preview(s,op);
      assert.equal(result.basis,'report');
      assert.equal(result.rows.at(-1).fields[1].formula,'SUBTOTAL(9,G11:G16)');
      s.apply(op);
      assert.deepEqual(list(s,'G13','G16','G17'),[6,24,30]);
      s.apply(filter('F10:H17'));
      inspect(s,p,doc=>assert.deepEqual(list(doc,'G13','G16','G17'),[2,8,10]));
    }finally{s.close()}
  });
}

test('C-085 imported active filter without private visibility metadata distinguishes matching hidden rows',()=>{
  const source=blank(file);
  let bytes;
  try{
    source.apply(batch(details,{kind:'sheet.setRowProperties',sheetId,row:4,hidden:true}));
    source.apply(filter('A1:C6'));
    const parts=unzipSync(source.serialize()),path='xl/worksheets/sheet1.xml';
    const xml=strFromU8(parts[path]);
    const changed=xml.replace(/<extLst>.*?<\/extLst>/su,'');
    assert.notEqual(xml,changed);
    parts[path]=Buffer.from(changed);
    bytes=Buffer.from(zipSync(parts));
  }finally{source.close()}
  const s=open(file,bytes);
  try{
    assert.equal(model(s).filterVisibility,undefined);
    for(const [excludeHidden,destination,expected] of [[false,'F10',42],[true,'F21',34]]){
      const cmd={...subtotal,excludeHidden,destination};
      assert.equal(preview(s,cmd).rows.at(-1).fields[1].value,expected);
      s.apply(cmd);
    }
    inspect(s,true,doc=>assert.deepEqual(list(doc,'G18','G29'),[42,34]));
  }finally{s.close()}
});

test('C-085 summaryAbove, input blanks and nested SUBTOTALs, collapse marker precedes details',()=>{
  const source=blank(file);
  let bytes;
  try{
    source.apply(batch(details,set('B5',null),formula('B3','SUBTOTAL(9,B2)')));
    const parts=unzipSync(source.serialize()),path='xl/worksheets/sheet1.xml';
    const xml=strFromU8(parts[path]);
    const changed=xml.replace(/<((?:\w+:)?)worksheet\b[^>]*>/u,(tag,pre)=>tag+
      '<'+pre+'sheetPr><'+pre+'outlinePr summaryBelow="0"/></'+pre+'sheetPr>');
    assert.notEqual(xml,changed);
    parts[path]=Buffer.from(changed);
    bytes=Buffer.from(zipSync(parts));
  }finally{source.close()}
  const s=open(file,bytes);
  try{
    const result=preview(s,subtotal);
    assert.equal(result.summaryBelow,false);
    assert.equal(result.rows[1].fields[1].value,42);
    s.apply(subtotal);
    assert.deepEqual(list(s,'G11','G12','G15'),[42,2,40]);
    s.apply(set('B5',7));
    s.apply({kind:'sheet.setOutline',sheetId,axis:'row',first:13,last:14,level:2,action:'collapse'});
    inspect(s,true,doc=>{
      assert.deepEqual(list(doc,'G11','G12','G15'),[49,2,47]);
      assert.deepEqual(outline(doc),[[1,12,18,11,false],[2,13,14,12,true],[2,16,18,15,false]]);
    });
  }finally{s.close()}
});

const operations=[
  ['AVERAGE','average',3],['COUNT','countNums',2],['COUNTA','count',2],['MAX','max',4],['MIN','min',2],
  ['PRODUCT','product',8],['STDEV','stdDev',Math.SQRT2],['STDEVP','stdDevp',1],['SUM','sum',6],['VAR','var',2],['VARP','varp',1],
];
test('C-085, C-086 all eleven functions, both SUBTOTAL families and ST_DataConsolidateFunction',()=>{
  for(const [i,[operation,name,expected]] of operations.entries()){
    const s=blank(file,{preview:false});
    try{
      s.apply(details);
      for(const excludeHidden of [false,true]){
        const cmd={...subtotal,operation,excludeHidden,destination:excludeHidden?'F21':'F10'};
        const result=preview(s,cmd).rows[3].fields[1];
        assert.equal(result.formula,'SUBTOTAL('+(1+i+Number(excludeHidden)*100)+',B2:B3)');
        assert.ok(Math.abs(result.value-expected)<1e-12);
        s.apply(cmd);
      }
      s.apply({...consolidate,operation});
      inspect(s,false,(doc,xml)=>{
        for(const v of list(doc,'G13','G24','K2'))assert.ok(Math.abs(v-expected)<1e-12,operation+' '+v);
        assert.equal(model(doc).dataConsolidate.function,name);
        if(xml)assert.ok(xml.includes('function="'+name+'"'));
      });
    }finally{s.close()}
  }
});

const otherName="South's Data";
const twoSheets=batch({kind:'workbook.addSheet',name:otherName},
  matrix('A1',[['Region','Q1','Q2','q1'],['East',2,3,4],['West',null,5,null],['east',6,7,8]]),
  matrix('C3',[['Region','Q2','Q3'],['North',1,2],['East',11,12]],second));
const byLabel={...consolidate,useTopRow:true,useLeftColumn:true,sources:[
  {sheetId,range:'A1:D4'},{sheetId:otherName,range:'C3:E5'},
]};
const byPosition={...consolidate,destination:'P2',sources:[
  {sheetId,range:'B2:D4'},{sheetId:second,range:'D4:E5'},
]};
const labelResult=[
  ['Region','Q1','Q2','Q3'],['East',20,21,12],['West',0,5,null],['North',null,1,2],
];
const region=(s,cols,row,height)=>Array.from({length:height},(_,i)=>list(s,...Array.from(cols,col=>col+(i+row))));
function validateSchemas(worksheets,conformance){
  const schema=root=>resolve(root,conformance==='strict'?'schema1':'schema4','sml.xsd');
  const {MOKREW_XLSX_SCHEMA_ROOT:ecma,MOKREW_XLSX_2026_SCHEMA_ROOT:iso,MOKREW_XMLSCHEMA_PYTHON:python}=process.env;
  assert.equal(worksheets.length,4);
  if(ecma)for(const xml of worksheets){
    const result=spawnSync('xmllint',['--nonet','--noout','--schema',schema(ecma),'-'],{input:xml});
    assert.equal(result.status,0,String(result.stderr));
  }
  if(iso){
    // The ISO attachment has seven declaration diagnostics. Keep those
    // visible while testing the generated worksheet instances independently.
    const code=`
import sys,json,xmlschema
schema=xmlschema.XMLSchema10(sys.argv[1],validation='lax',allow='local',use_fallback=False)
errors=[error.message for error in schema.all_errors]
assert len(errors)==7 and sum('xml:space' in e for e in errors)==5, errors
assert all(sum('default value '+repr(v) in e for e in errors)==1 for v in ('true','false')), errors
for data in json.load(sys.stdin):
    issues=list(schema.iter_errors(data,use_defaults=False))
    assert not issues, issues
`;
    const result=spawnSync(python??'python3',['-c',code,schema(iso)],{input:JSON.stringify(worksheets)});
    assert.equal(result.status,0,String(result.stderr));
  }
}
for(const conformance of ['strict','transitional']){
  for(const space of ['preserve','default',undefined])test('S-00 '+conformance+' consolidation xml:space '+(space??'absent')+' through source edits and Agent reads',()=>{
    const base=blank(file,{preview:false});
    try{
      base.apply(twoSheets);
      base.apply({kind:'document.setConformance',conformance});
      base.apply(byPosition);
      const path='xl/worksheets/sheet1.xml',parts=unzipSync(base.serialize());
      if(space){
        const xml=strFromU8(parts[path]);
        const text=xml.replace(/<(?:\w+:)?dataConsolidate\b/u,tag=>tag+' xml:space="'+space+'"');
        assert.notEqual(text,xml);
        parts[path]=strToU8(text);
      }
      const verify=(doc,xml)=>{
        const record=model(doc).dataConsolidate;
        const projected=agent(doc,{scope:'sheet',offset:1,limit:1}).dataConsolidate;
        assert.equal(record.xmlSpace,space);assert.equal(projected.xmlSpace,space);
        assert.equal(Object.hasOwn(record,'xmlSpace'),space!==undefined);
        assert.equal(Object.hasOwn(projected,'xmlSpace'),space!==undefined);
        assert.deepEqual(projected.items,[record.refs[1]]);
        assert.equal(record.refs.length,2);
        if(xml){
          const tag=xml.match(/<(?:\w+:)?dataConsolidate\b[^>]*>/u)[0];
          assert.equal(tag.match(/xml:space="([^"]+)"/u)?.[1],space);
        }
      };
      const copy=open(file,zipSync(parts),{preview:false});
      try{
        verify(copy);
        copy.apply({...byLabel,allowOverwrite:true});
        assert.equal(model(copy).dataConsolidate.topLabels,true);
        verify(copy);
        assert.ok(copy.undo());assert.equal(model(copy).dataConsolidate.topLabels,false);verify(copy);
        assert.ok(copy.redo());assert.equal(model(copy).dataConsolidate.topLabels,true);
        inspect(copy,false,verify);
      }finally{copy.close()}
    }finally{base.close()}
  });
  test('S-00 '+conformance+' invalid consolidation xml:space is reported and retained',()=>{
    const base=blank(file,{preview:false});
    try{
      base.apply(twoSheets);
      base.apply({kind:'document.setConformance',conformance});
      base.apply(byPosition);
      const path='xl/worksheets/sheet1.xml',parts=unzipSync(base.serialize());
      const xml=strFromU8(parts[path]);
      parts[path]=strToU8(xml.replace(/<(?:\w+:)?dataConsolidate\b/u,tag=>tag+' xml:space="trim"'));
      const source=Buffer.from(zipSync(parts)),doc=open(file,source,{preview:false});
      try{
        const issues=doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics'}}).xlsx.items;
        assert.ok(issues.some(e=>e.partPath===path&&e.message.includes('dataConsolidate xml:space')),JSON.stringify(issues));
        assert.deepEqual(Buffer.from(doc.serialize()),source);
      }finally{doc.close()}
    }finally{base.close()}
  });
  test('C-086 position, reordered labels, duplicates, sparse intersections, overwrite and save in '+conformance,()=>{
    const s=blank(file,{preview:false});
    try{
      s.apply(twoSheets);
      s.apply({kind:'document.setConformance',conformance});
      s.apply(batch(set('K1','above'),set('O3','beside'),set('K6','below'),set('N4','occupied'),set('M3',101),
        {kind:'sheet.mergeCells',sheetId,range:'U1:V1'}));
      unchanged(s,()=>{
        const result=preview(s,byLabel);
        assert.equal(result.destination,'K2:N5');
        assert.deepEqual(result.collisions,['M3','N4']);
        assert.deepEqual(result.rows.map(row=>row.fields.map(f=>f.value)),labelResult);
        assert.throws(()=>s.apply(byLabel),/overwrite M3, N4/u);
      });
      const cmd={...byLabel,allowOverwrite:true};
      s.apply(cmd);
      const name=model(s).name;
      const worksheets=[];
      inspect(s,false,(doc,xml)=>{
        assert.deepEqual(region(doc,'KLMN',2,4),labelResult);
        assert.deepEqual(list(doc,'K1','O3','K6'),['above','beside','below']);
        assert.match(cell(doc,'M3').formula.text,/'South''s Data'!D5/u);
        assert.ok(cell(doc,'L4').formula?.text);
        assert.ok(!cell(doc,'N4')?.formula);
        assert.deepEqual(model(doc).dataConsolidate,{function:'sum',topLabels:true,startLabels:true,link:true,
          refs:[{sheet:name,ref:'A1:D4'},{sheet:otherName,ref:'C3:E5'}]});
        const data=agent(doc,{scope:'sheet',offset:1,limit:1}).dataConsolidate;
        assert.deepEqual(data.items,[{sheet:otherName,ref:'C3:E5'}]);
        if(xml){
          assert.ok(xml.indexOf('dataConsolidate')<xml.indexOf('mergeCells'));
          assert.match(xml,/dataRefs count="2"/u);
          assert.match(xml,conformance==='strict'?/startLabels="1"/u:/leftLabels="1"/u);
          assert.doesNotMatch(xml,conformance==='strict'?/leftLabels=/u:/startLabels=/u);
          worksheets.push(xml);
        }
      });
      assert.ok(s.undo());
      assert.equal(model(s).dataConsolidate,undefined);
      assert.deepEqual(list(s,'M3','N4'),[101,'occupied']);
      assert.ok(s.redo());
      s.apply(byPosition);
      inspect(s,false,(doc,xml)=>{
        assert.deepEqual(region(doc,'KLMN',2,4),labelResult);
        assert.deepEqual(region(doc,'PQR',2,3),[[3,5,4],[11,17,0],[6,7,8]]);
        assert.deepEqual(model(doc).dataConsolidate,{function:'sum',topLabels:false,startLabels:false,link:true,
          refs:[{sheet:name,ref:'B2:D4'},{sheet:otherName,ref:'D4:E5'}]});
        if(xml){
          assert.equal(xml.match(/<(?:\w+:)?dataConsolidate\b/gu).length,1);
          worksheets.push(xml);
        }
      });
      validateSchemas(worksheets,conformance);
      s.apply(cmd); // Restore settings only, without changing either report.
      s.apply({kind:'workbook.renameSheet',sheetId:second,name:'Updated'});
      s.apply(set('D5',15,second));
      inspect(s,false,doc=>{
        assert.deepEqual(list(doc,'M3','P3'),[25,15]);
        assert.equal(model(doc).dataConsolidate.refs[1].sheet,'Updated');
        assert.equal(model(doc).dataConsolidate.startLabels,true);
      });
      s.apply({kind:'workbook.deleteSheet',sheetId:second});
      inspect(s,false,(doc,xml)=>{
        assert.deepEqual(model(doc).dataConsolidate.refs,[{sheet:name,ref:'A1:D4'}]);
        if(xml)assert.match(xml,/dataRefs count="1"/u);
      });
    }finally{s.close()}
  });
}

test('C-086 External static output, one reference, label corner, captured local book and undo',()=>{
  const s=blank(file),other=blank('other.xlsx');
  try{
    s.apply(matrix('A1',[['Station','A'],['Tide',14],['Meter',9]]));
    other.apply(batch(matrix('A1',[['Station','A'],['Tide',11],['Meter',8]]),formula('B3','4+4')));
    const local={sheetId,range:'A1:B3'};
    const cmd={...consolidate,destination:'J2',link:false,useLeftColumn:true,useTopRow:true,sources:[local]};
    const result=preview(s,cmd);
    assert.deepEqual(result.rows.map(row=>row.fields.map(f=>f.value)),[[null,'A'],['Tide',14],['Meter',9]]);
    s.apply(cmd);
    inspect(s,false,saved=>{
      const settings=model(saved).dataConsolidate;
      assert.equal(settings.link,false);
      assert.equal(settings.refs[0].ref,'A1:B3');
      assert.equal(value(saved,'K3'),14);
      assert.equal(cell(saved,'K3')?.formula,undefined);
    });
    s.undo();
    assert.equal(value(s,'K3'),null);
    const capture=other.readWorkbookView({view:'consolidateRanges',sheetId,captureRange:'A1:B3'});
    assert.equal(capture.values[5].value,8);
    const snapshot={...capture,book:'Other.xlsx'};
    const cross={...cmd,sources:[local,{...local,snapshot}]};
    unchanged(s,()=>{
      assert.throws(()=>s.apply({...cross,link:true}),/cannot supply live references/u);
      assert.throws(()=>s.apply({...cmd,sources:[{...local,snapshot:{...snapshot,values:[]}}]}),/snapshot/u);
      assert.throws(()=>s.apply({...cmd,sources:[{...local,snapshot:{...snapshot,values:snapshot.values.map(()=>({kind:'formula'}))}}]}),/snapshot/u);
    });
    const captured=preview(s,cross);
    assert.deepEqual(captured.rows.map(row=>row.fields.map(f=>f.value)),[[null,'A'],['Tide',25],['Meter',17]]);
    s.apply(cross);
    s.apply(set('B2',90));other.apply(set('B2',500));
    inspect(s,false,saved=>{
      assert.deepEqual(list(saved,'J2','K2','K3','K4'),[null,'A',25,17]);
      assert.equal(model(saved).dataConsolidate,undefined);
      assert.equal(cell(saved,'K4')?.formula,undefined);
    });
  }finally{s.close();other.close()}
});

test('C-086 native and saved sources follow inserted rows, columns and complete removal of an input',()=>{
  const s=blank(file,{preview:false});
  try{
    s.apply(twoSheets);
    s.apply(byPosition);
    const verify=(refs,col='P')=>inspect(s,false,doc=>{
      assert.deepEqual(model(doc).dataConsolidate.refs.map(r=>r.ref),refs);
      assert.deepEqual(agent(doc,{scope:'sheet'}).dataConsolidate.items.map(r=>r.ref),refs);
      if(refs.length===2)assert.deepEqual(list(doc,col+'2',col+'3'),[3,11]);
    });
    s.apply({kind:'sheet.insertRows',sheetId:second,beforeRow:3,count:1});
    verify(['B2:D4','D5:E6']);
    s.apply({kind:'sheet.insertColumns',sheetId,beforeColumn:2,count:2});
    verify(['D2:F4','D5:E6'],'R');
    s.apply({kind:'sheet.deleteRows',sheetId:second,startRow:5,count:2});
    verify(['D2:F4'],'R');
    assert.ok(s.undo());verify(['D2:F4','D5:E6'],'R');
  }finally{s.close()}
});

test('C-086 independent row and column labels, errors, numeric count vs nonblank, blank or invalid label',()=>{
  const s=blank(file);
  try{
    s.apply(twoSheets);
    const top={...byLabel,useLeftColumn:false,sources:[{sheetId,range:'B1:D4'},{sheetId:second,range:'D3:E5'}]};
    const left={...byLabel,useTopRow:false,sources:[{sheetId,range:'A2:D4'},{sheetId:second,range:'C4:E5'}],destination:'P2'};
    s.apply(top);
    s.apply(left);
    inspect(s,true,doc=>{
      assert.deepEqual(region(doc,'KLM',2,4),[['Q1','Q2','Q3'],[6,4,2],[0,16,12],[14,7,null]]);
      assert.deepEqual(region(doc,'PQRS',2,3),[['East',19,22,12],['West',0,5,0],['North',1,2,null]]);
    });
    for(const bad of [set('A3',null),set('B1',' '),formula('A2','1/0')]){
      s.apply(bad);
      unchanged(s,()=>{
        for(const fn of [()=>preview(s,byLabel),()=>s.apply(byLabel)])assert.throws(fn,/Missing consolidation label/u);
      });
      assert.ok(s.undo());
    }
    s.apply(batch(formula('B2','1/0'),set('B3',4)));
    for(const [operation,expected] of [['SUM','#DIV/0!'],['AVERAGE','#DIV/0!'],['COUNT',1],['COUNTA',2]]){
      const cmd={...consolidate,operation,destination:'W1',allowOverwrite:true};
      assert.equal(preview(s,cmd).rows[0].fields[0].value,expected);
      s.apply(cmd);
      inspect(s,true,doc=>assert.equal(value(doc,'W1'),expected));
    }
  }finally{s.close()}
});

test('C-085, C-086 stale manual caches, overlapping source or merge, outline, invalid switches and rollback',()=>{
  const s=blank(file);
  try{
    s.apply(batch(details,{kind:'sheet.mergeCells',sheetId,range:'K7:L7'},
      {kind:'sheet.setRowProperties',sheetId,row:12,outlineLevel:3}));
    const reject=(op,why)=>unchanged(s,()=>{
      assert.throws(()=>preview(s,op),why);
      assert.throws(()=>s.apply(op),why);
    });
    for(const cmd of [subtotal,consolidate]){
      for(const [destination,why] of [['B2',/source range/u],['K7',/merged range/u]])unchanged(s,()=>{
        const op={...cmd,destination,allowOverwrite:true};
        assert.match(preview(s,op).blockers.join(),why);
        assert.throws(()=>s.apply(batch(set('M1',99),op)),why);
      });
      reject({...cmd,operation:'INVALID'},/Unsupported/u);
    }
    assert.throws(()=>s.apply(subtotal),/row outline/u);
    reject({...subtotal,excludeHidden:1},/excludeHidden/u);
    reject({...consolidate,useTopRow:1},/useTopRow/u);
    reject({...consolidate,sources:[{sheetId,range:'B2'},{sheetId:model(s).name,range:'B2'}]},/distinct/u);
    s.apply(batch(set('D1',1),formula('B2','D1+1')));
    s.apply({kind:'workbook.setCalculation',mode:'manual'});
    s.apply(set('D1',3));
    for(const cmd of [subtotal,consolidate])reject(cmd,{code:'XLSX_VALUE_UNAVAILABLE'});
    s.apply({kind:'workbook.recalculate'});
    assert.equal(preview(s,consolidate).rows[0].fields[0].value,8);
    assert.equal(preview(s,subtotal).rows[3].fields[1].value,8);
  }finally{s.close()}
});

if(process.env.XLSX_TEST_CHROME)test('C-085, C-086 browser previews, hidden rows, sources, overwrite revalidation and commit',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-analysis-tools',async function run(){
    try{
      const check=(ok,why)=>{if(!ok)throw Error(why)};
      const tick=()=>new Promise(resolve=>setTimeout(resolve,0));
      const anchor=document.body.appendChild(document.createElement('button'));
      let dialog,command,last,location;
      const app={language:'zh-CN',tr:key=>key,popups:{
        open:(_,el)=>{dialog=el;document.body.append(el)},close:()=>dialog.remove(),
      }};
      const read=async input=>{
        last=input;
        if(input.inPlace)return {schema:['Group','Amount','Status'],range:'A1:C6',summaryBelow:true,
          destination:'A1:C9',changed:true,hasSubtotals:false};
        return {schema:['Group','Amount','Status'],rows:[{kind:'subtotal',fields:[{cell:'G13',value:6,formula:'SUBTOTAL(9,B2:B3)'}]}],
          collisionCount:1,collisions:['G13'],blockers:input.destination==='A1'?['The output overlaps a source range']:[],rowCount:9,
          destination:input.destination+':H18'};
      };
      const sheets=[{id:'workbook:sheet:1',name:'One'},{id:'workbook:sheet:2',name:'Two'}];
      const open=mode=>tools.openSheetAnalysisTool(app,anchor,mode,sheets[0].id,'A1:C6',sheets,read,
        async input=>{command=input},cell=>{location=cell});
      const field=name=>dialog.querySelector('[aria-label="'+name+'"]');
      const change=async(name,value)=>{
        field(name).value=value;
        field(name).dispatchEvent(new Event('change',{bubbles:true}));
        await tick();
      };
      const submit=()=>dialog.querySelector('button[type="submit"]');
      const confirm=()=>field('覆盖已有目标单元格');
      open('subtotal');await tick();
      check(last.inPlace&&last.settingsOnly&&field('Status').checked&&!field('Amount').checked,'default last column');
      check(!field('目标首格')&&!field('源范围')&&dialog.scrollWidth<=dialog.clientWidth+1,'native dialog');
      field('Status').click();check(submit().disabled,'no totals');
      field('Amount').click();field('每组数据分页').click();field('汇总结果显示在数据下方').click();
      field('替换当前分类汇总').click();
      check(!field('汇总结果显示在数据下方').disabled,'first summary direction remains editable');
      field('替换当前分类汇总').click();
      await change('汇总方式','MAX');
      submit().click();await tick();
      check(command.inPlace&&command.columns.join(',')==='2'&&command.operation==='MAX'&&command.pageBreaks&&
        command.replace&&!command.summaryBelow&&location==='A1','native submit');
      command=undefined;
      open('subtotal');await tick();field('全部删除').click();await tick();
      check(command.inPlace&&command.remove,'remove in place');
      command=undefined;
      open('subtotal');await tick();field('生成独立汇总报表').click();await tick();
      check(last.view==='categorizedSubtotal'&&last.destination==='A8'&&submit().disabled,'subtotal preview');
      check(dialog.querySelector('[data-analysis-cell="G13"]').title==='=SUBTOTAL(9,B2:B3)','formula tooltip');
      field('忽略手动隐藏的行').click();await tick();
      check(last.excludeHidden&&last.columns.join(',')==='2','manual visibility');
      field('Status').click();await tick();
      await change('汇总方式','COUNTA');
      confirm().click();check(!submit().disabled,'confirmation');
      field('目标首格').value='F10';
      field('目标首格').dispatchEvent(new Event('input',{bubbles:true}));
      dialog.querySelector('form').dispatchEvent(new Event('submit',{cancelable:true,bubbles:true}));
      check(submit().disabled&&!command&&!confirm().checked,'stale Enter');
      await change('目标首格','F10');
      check(submit().disabled&&!confirm().checked,'reset overwrite on change');
      confirm().click();submit().click();await tick();
      check(command.kind==='sheet.categorizedSubtotal'&&command.destination==='F10'&&command.operation==='COUNTA'
        &&command.columns.join(',')==='2,3'&&command.excludeHidden&&command.allowOverwrite&&location==='F10','subtotal submit');
      open('consolidate');await tick();
      const reference=field('引用位置'),refs=field('所有引用位置'),add=field('添加(A)'),remove=field('删除(D)');
      check(field('函数').value==='SUM'&&!refs.length&&add.disabled&&remove.disabled,'initial references');
      check(dialog.scrollWidth<=dialog.clientWidth+1,'consolidate dialog overflows');
      const include=async value=>{
        reference.value=value;
        reference.dispatchEvent(new Event('input',{bubbles:true}));
        add.click();await tick();
      };
      await include('a1:d4');
      check(refs.length===1&&refs.value==='One!$A$1:$D$4','first reference');
      confirm().click();check(submit().disabled,'blocked destination');
      await change('目标首格','K2');
      await include('Two!c3:e5');
      check(refs.length===2&&!remove.disabled,'second reference');
      remove.click();await tick();check(refs.length===1&&remove.disabled,'remove source');
      await include("'Two'!$C$3:$E$5");
      field('首行(T)').click();await tick();field('最左列(L)').click();await tick();
      check(last.useTopRow&&last.useLeftColumn&&submit().disabled&&!confirm().checked,'labels');
      confirm().click();submit().click();await tick();
      check(command.kind==='sheet.consolidateRanges'&&!command.link&&command.sources[1].sheetId===sheets[1].id
        &&command.sources.map(item=>item.range).join(',')==='A1:D4,C3:E5'&&command.allowOverwrite&&location==='K2','consolidate submit');
      document.body.innerText='UI_OK';
    }catch(error){document.body.innerText='UI_ERROR '+error.stack}
  });
});

if(process.env.MOKREW_XLSX_AGENT_TEST)test('C-085, C-086 Agent edits and reads reports through AST, then saves and reopens',async()=>{
  const {RunningTree}=await import(pathToFileURL(resolve(runtime,'../../../../tree/dist/startup.js')).href);
  const {mkdirSync,mkdtempSync,realpathSync,rmSync,writeFileSync}=await import('node:fs');
  const {tmpdir}=await import('node:os');
  const temp=realpathSync(mkdtempSync(resolve(tmpdir(),'mokrew-reports-agent-')));
  const old=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=resolve(temp,'home');
  let tree;
  try{
    const project=resolve(temp,'project'),path=resolve(project,file);
    mkdirSync(project);
    const s=blank(file);
    try{
      s.apply(details);
      writeFileSync(path,s.serialize());
    }finally{s.close()}
    tree=new RunningTree(resolve(temp,'runtime'));
    const {id:workspace}=await tree.dispatch('workspace.add',{name:'Reports',path:project});
    const openFile=()=>tree.dispatch('document.open',{workspace,path});
    let {id}=await openFile();
    const tool=async(name,input)=>{
      let result=await tree.dispatch('tool.invoke',{workspace,name,input:{id,...input}});
      if(result.detailResource)result=JSON.parse(tree.resources.bytes(result.detailResource).toString());
      if(!result.ok)throw Error(result.text);
      return JSON.parse(result.text);
    };
    const read=async cell=>tool('document_read',{xlsx:cell?{scope:'cell',sheetId,cell}:{scope:'sheet',sheetId}});
    const edit=async command=>tool('document_edit',{revision:(await read('B2')).document.revision,command});
    await edit({kind:'sheet.categorizedSubtotal',inPlace:true,sheetId,range:'A1:C6',groupColumn:1,columns:[2],pageBreaks:true});
    assert.equal((await read('B9')).content.xlsx.cell.value,62);
    await edit({kind:'sheet.categorizedSubtotal',inPlace:true,sheetId,range:'A1:C9',remove:true});
    assert.equal((await read('B6')).content.xlsx.cell.value,32);
    await edit(subtotal);
    assert.equal((await read('G18')).content.xlsx.cell.value,62);
    const before=await read();
    await assert.rejects(edit({...consolidate,destination:'B2',allowOverwrite:true}),/source range|源范围/u);
    assert.equal((await read()).document.revision,before.document.revision);
    await edit(consolidate);
    assert.equal((await read('K2')).content.xlsx.cell.value,6);
    await edit(set('B2',10));
    const verify=async()=>{
      assert.equal((await read('G18')).content.xlsx.cell.value,70);
      assert.equal((await read('K2')).content.xlsx.cell.value,14);
      const page=(await read()).content.xlsx;
      assert.equal(page.format.outlineLevelRow,2);
      assert.deepEqual(page.dataConsolidate.items.map(r=>r.ref),['B2','B3']);
    };
    await verify();
    await tool('document_save',{});
    await tree.dispatch('document.discard',{id});
    ({id}=await openFile());
    await verify();
    const disk=open(file,readFileSync(path),{preview:false});
    try{
      assert.equal(model(disk).dataConsolidate.function,'sum');
      total(disk,14,56,70);
      assert.equal(value(disk,'K2'),14);
    }finally{disk.close()}
  }finally{
    if(tree)await tree.close();
    if(old===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=old;
    rmSync(temp,{recursive:true,force:true,maxRetries:3});
  }
});

const inPlace={kind:'sheet.categorizedSubtotal',inPlace:true,sheetId,range:'A1:C6',groupColumn:1,columns:[2]};
for (const p of [true,false]) test('U-G38 in-place runs, native breaks, replace above, reopen, remove and undo, preview='+p,()=>{
  const s=blank(file,{preview:p});
  try{
    s.apply(batch(details,set('D4','beside'),formula('E20','B5*2'),
      {kind:'sheet.setRowProperties',sheetId,row:5,hidden:true},
      {kind:'sheet.setProperties',sheetId,fitToPage:true}));
    const observed=s.observeCell(sheetId,'D4');
    const first={...inPlace,pageBreaks:true};
    unchanged(s,()=>{
      const plan=preview(s,first);
      assert.deepEqual([plan.schema,plan.groups,plan.destination],[['Group','Amount','Status'],2,'A1:C9']);
    });
    s.apply(first);
    assert.equal(s.resolveCell(observed).cell,'D5');
    inspect(s,p,doc=>{
      assert.deepEqual(list(doc,'A4','B4','A8','B8','A9','B9','D5','E23'),['A 汇总',6,'B 汇总',56,'总计',62,'beside',32]);
      assert.equal(cell(doc,'B9').formula.text,'SUBTOTAL(9,B2:B7)');
      assert.equal(cell(doc,'E23').formula.text,'B6*2');
      assert.deepEqual(model(doc).rowBreaks.breaks.map(b=>b.position),[4,9]);
      assert.deepEqual(model(doc).views[0].selections[0].ranges,['A1:C9']);
      assert.deepEqual(outline(doc),[[1,2,8,9,false],[2,2,3,4,false],[2,5,7,8,false]]);
    });
    assert.ok(s.undo());
    assert.equal(s.resolveCell(observed).cell,'D4');
    assert.ok(s.redo());
    s.apply({...inPlace,range:'A1:C9',summaryBelow:false,operation:'AVERAGE'});
    inspect(s,p,(doc,xml)=>{
      assert.equal(model(doc).properties.summaryBelow,false);
      assert.equal(model(doc).properties.fitToPage,true);
      assert.equal(model(doc).rowBreaks,undefined);
      assert.deepEqual(list(doc,'A2','B2','A3','B3','A6','B6','D7'),['总平均值',62/5,'A 平均值',3,'B 平均值',56/3,'beside']);
      assert.equal(cell(doc,'B2').formula.text,'SUBTOTAL(1,B4:B9)');
      if (xml)assert.match(xml,/outlinePr[^>]*summaryBelow="0".*pageSetUpPr/su);
    });
    const disk=open(file,s.serialize(),{preview:p});
    try{
      disk.apply({...inPlace,remove:true,range:'A1:C9'});
      inspect(disk,p,doc=>{
        assert.deepEqual(outline(doc),[]);
        assert.equal(model(doc).properties.summaryBelow,false);
        assert.equal(model(doc).rows.find(r=>r.index===5).hidden,true);
        assert.deepEqual(list(doc,'A2','B3','A4','D4','E20'),['A',4,'B','beside',32]);
        assert.equal(cell(doc,'E20').formula.text,'B5*2');
      });
      assert.equal(disk.apply({...inPlace,remove:true}).changed,false);
    }finally{disk.close()}
  }finally{s.close()}
});

test('U-G38 adjacent categories, repeated operation, same-column count, stale and non-owned summary rows',()=>{
  const s=blank(file,{preview:false});
  try{
    s.apply(matrix('A1',[['Group','N','M'],['A',2,3],['B',4,7],['A',8,9]]));
    const cmd={...inPlace,range:'A1:C4',summaryBelow:false};
    assert.equal(preview(s,{...cmd,range:'B3'}).range,'A1:C4');
    for (const invalid of [{columns:[]},{columns:[2,2]},{pageBreaks:1},{operation:'BAD'},{destination:'D1'}])
      unchanged(s,()=>assert.throws(()=>s.apply({...cmd,...invalid})));
    s.apply(cmd);
    assert.deepEqual(list(s,'A3','A5','A7','B2'),['A 汇总','B 汇总','A 汇总',14]);
    s.apply({...cmd,range:'A1:C8',replace:false,columns:[3]});
    inspect(s,false,doc=>{
      assert.deepEqual(list(doc,'B2','C3','B4','C5'),[14,19,2,3]);
      assert.equal(model(doc).rows.find(r=>r.index===6).outlineLevel,3);
    });
    const clear={...cmd,range:'A1:C12',remove:true};
    s.apply(set('F4','preserve'));
    unchanged(s,()=>assert.throws(()=>s.apply(clear),/汇总/u));
    assert.ok(s.undo());
    s.apply(set('B4',999));
    unchanged(s,()=>assert.throws(()=>s.apply(clear),/汇总/u));
    assert.ok(s.undo());
    s.apply(clear);
    s.apply({...cmd,operation:'COUNTA',columns:[1]});
    inspect(s,false,doc=>{
      assert.deepEqual(list(doc,'B1','A2','B2','A3','B3','B4'),['Group','总计数',3,'A 计数',1,'A']);
      assert.equal(cell(doc,'B2').formula.text,'SUBTOTAL(3,B4:B8)');
    });
  }finally{s.close()}
});

test('U-G38 native subtotal formula codes for all eleven functions, batch atomicity',()=>{
  const ops=['AVERAGE','COUNT','COUNTA','MAX','MIN','PRODUCT','STDEV','STDEVP','SUM','VAR','VARP'];
  for(const [i,operation] of ops.entries()){
    const s=blank(file,{preview:false});
    try{
      s.apply(batch(details,{...inPlace,operation}));
      assert.equal(cell(s,'B4').formula.text,'SUBTOTAL('+(i+1)+',B2:B3)');
      assert.equal(cell(s,'B9').formula.text,'SUBTOTAL('+(i+1)+',B2:B7)');
      assert.ok(s.undo());
      assert.equal(value(s,'A1'),null);
    }finally{s.close()}
  }
});
