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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {localFunctions,legacyNames,additions} from './xlsx-regression-contract.mjs';
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {join} from 'node:path';
import {writeFileSync,mkdirSync,readFileSync,readdirSync,mkdtempSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { parseXlsxFormula: parse,serializeXlsxFormula: print } = await installed('document/dist/xlsx/formula-language.js');
const sheetId='workbook:sheet:1';
const set=(cell,value)=>({kind:'sheet.setCell',sheet:sheetId,cell,value});
const formula=(cell,text)=>({...set(cell,null),formula:{kind:'normal',text}});
const current=(s,address)=>s.ast().worksheets.get(sheetId).cells.find(c=>c.reference===address);
const query=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const read=(s,cell)=>query(s,{scope:'cell',cell,sheetId}).cell;
const image=s=>s.ast().worksheets.get(sheetId).cells.map(c=>[c.reference,c.formula?.text,c.content?.kind,
  c.content?.kind==='inlineString'?c.content.value.text:c.content?.value??c.content?.code]);

test('K008 K029 K030 K036 K039 K109 blank AST, recovery manifest, isolated CSV, no preview or file',()=>{
  const s=blank('Budget.xlsx',{preview:false});
  const text='=1+2,"第一行"\n第二行';
  s.apply({kind:'document.batch',commands:[set('A1','0012'),set('B1',12),set('C1',text),formula('D1','B1*2')]});
  const state=s.state(),snapshot=s.ast(),audit=s.auditTrail();
  assert.equal(state.sourceHash,undefined);
  assert.equal(read(s,'A1').value,'0012');
  assert.equal(read(s,'C1').formula,undefined);
  assert.equal(read(s,'D1').value,24);
  const request={sheetId,range:'A1:D1',expected:state,formatted:true};
  const result=s.exportDelimited(request);
  assert.equal(result.bytes.toString(),'"0012","12","\'=1+2,""第一行""\n第二行","24"\r\n');
  assert.equal(result.losses[1].formulas,1);
  assert.equal(result.losses[3].count,1);
  assert.throws(()=>s.exportDelimited({...request,range:'A1:XFD1048576'}),/100000/u);
  assert.throws(()=>s.exportDelimited({...request,signal:AbortSignal.abort()}),{name:'AbortError'});
  const recovery=s.recoverRange(request);
  assert.equal(recovery.fidelity,'partial');
  assert.equal(recovery.losses[0].range,request.range);
  const copy=open(recovery.name,recovery.bytes);
  assert.equal(read(copy,'D1').value,24);
  assert.equal(read(copy,'D1').formula,undefined);
  assert.deepEqual(s.state(),state);
  assert.equal(s.ast(),snapshot);
  assert.deepEqual(s.auditTrail(),audit);
  const reopened=open('Budget.xlsx',s.serialize());
  assert.deepEqual(image(reopened),image(s));
  assert.equal(read(reopened,'D1').formula.text,'B1*2');
  assert.equal(s.undo(),true);
  assert.throws(()=>s.recoverRange(request),{code:'XLSX_STALE_REVISION'});
  assert.equal(image(s).length,0);
  for(const session of [reopened,copy,s]) session.close();
});

test('K032 K033 K034 K041 K042 K062 K064 operator tree, spelling, roundtrip, typed results and short circuit',()=>{
  const s=blank();
  const cases=[
    ['-2^2',4],['2^3^2',64],['2^(3^2)',512],['20%',0.2],['-10%',-0.1],['2+3*4',14],
    ['(2+3)*4',20],['8/4/2',1],['8/(4/2)',4],['1&2+3','15'],['2+3=5',true],['3<>3',false],
    ['1/0','#DIV/0!'],['IFERROR(1/0,7)',7],['IF(FALSE,1/0,3)',3],['ROUND(-2.5,0)',-3],['ROUND(2.5,0)',3],
    ['1E-12+0',1e-12],['ISBLANK(Z1)',true],['ISBLANK(Z2)',false],['COUNT(Z1:Z5)',1],['COUNTA(Z1:Z5)',3],
    ['SUM(Z1:Z5)',0],['Z1&"a"','a'],['Z1=0',true],
  ];
  const inputs=[set('Z2',''),set('Z3',false),set('Z4',0)];
  assert.equal(parse('-2^2').left.kind,'unary');
  assert.equal(parse('2^3^2').left.operator,'^');
  assert.equal(parse('2+3*4').right.operator,'*');
  for(const [expression] of cases) assert.deepEqual(parse(print(parse(expression))),parse(expression),expression);
  s.apply({kind:'document.batch',commands:[...inputs,...cases.map(([name],i)=>formula('A'+(i+1),name))]});
  const saved=open('Test.xlsx',s.serialize());
  for(const book of [s,saved]) for(const [i,[expression,value]] of cases.entries()){
    const cell=read(book,'A'+(i+1));
    assert.equal(cell.formula.text,expression);
    assert.equal(cell.value,value,expression);
  }
  saved.close();s.close();
});

function generate(seed,count){
  let state=seed;
  const pick=n=>(state=(Math.imul(state,1664525)+1013904223)>>>0)%n;
  return Array.from({length:count},()=>{
    const row=1+pick(12),address='ABC'[pick(3)]+row;
    switch(pick(9)){
      case 0:return {kind:'sheet.insertRows',sheetId,beforeRow:row,count:1+pick(2)};
      case 1:return {kind:'sheet.deleteRows',sheetId,startRow:row,count:1};
      case 2:return formula('D'+row,'SUM(A'+row+':C'+row+')');
      case 3:return set(address,null);
      case 4:return set(address,'00'+pick(100));
      case 5:return {kind:'sheet.setRange',sheet:sheetId,startCell:'A'+row,values:[[pick(50),pick(50),pick(50)]]};
      default:return set(address,pick(100)-50);
    }
  });
}
function check(commands,initialBytes){
  const s=initialBytes?open('replay.xlsx',initialBytes):blank();
  const initial=s.serialize(),frames=[image(s)];
  try{
    for(const [index,command] of commands.entries()){
      try{
        const before=s.ast();
        const delta=s.apply(command);
        if(!delta.changed) {assert.equal(s.ast(),before);continue;}
        const expected=image(s);
        frames.push(expected);
        for(const mode of ['incremental','full']){
          const restored=open('test.xlsx',s.compile({mode}).bytes);
          try {assert.deepEqual(image(restored),expected);} finally {restored.close();}
        }
      }catch(e){e.index=index;e.input=initial;throw e;}
    }
    for(let i=frames.length-2;i>=0;i--){assert.ok(s.undo());assert.deepEqual(image(s),frames[i]);}
    assert.equal(s.undo(),false);
    assert.deepEqual(s.serialize(),initial);
    for(let i=1;i<frames.length;i++){assert.ok(s.redo());assert.deepEqual(image(s),frames[i]);}
  }finally{s.close();}
}
function shrink(commands,fails){
  let rest=commands.slice();
  for(let width=Math.ceil(rest.length/2);width; width=Math.floor(width/2)){
    for(let i=0;i+width<=rest.length;){
      const smaller=[...rest.slice(0,i),...rest.slice(i+width)];
      if(fails(smaller)){rest=smaller;i=0;} else i++;
    }
  }
  return rest;
}
// Replay a reduced local failure without loading the fixture registry or
// capturing secrets. Both the initial workbook and the reduced inputs matter.
if(process.env.XLSX_REPLAY_CASE){
  const stem=process.env.XLSX_REPLAY_CASE;
  const {sequence}=JSON.parse(readFileSync(stem+'.json','utf8'));
  check(sequence,readFileSync(stem+'.xlsx'));
  console.log('XLSX_REPLAY_STEPS='+sequence.length);
  process.exit(0);
}
test('K071 K080 K120 K124 K144 K147 seeded sequences, full compiler, undo and shrinking',t=>{
  assert.deepEqual(shrink([0,1,2,3,4,5],s=>s.includes(2)&&s.includes(4)),[2,4]);
  const dir=mkdtempSync(join(tmpdir(),'xlsx-replay-'));
  t.after(()=>rmSync(dir,{recursive:true,force:true}));
  const file=join(dir,'replay'), initial=blank();
  const commands=[set('B8',6),set('A1',2),set('B5',7),formula('C1','A1+5'),set('B4',3)];
  const triggers=xs=>xs.some(c=>c.cell==='A1')&&xs.some(c=>c.cell==='C1');
  const sequence=shrink(commands,triggers);
  assert.equal(sequence.length,2);
  assert.ok(sequence.every((_,i)=>!triggers(sequence.filter((_,j)=>j!==i))));
  writeFileSync(file+'.json',JSON.stringify({sequence}));
  writeFileSync(file+'.xlsx',initial.serialize());
  initial.close();
  const child=spawnSync(process.execPath,[fileURLToPath(import.meta.url)],{
    encoding:'utf8',env:{...process.env,XLSX_REPLAY_CASE:file}});
  assert.equal(child.status,0,child.stderr);
  assert.match(child.stdout,/XLSX_REPLAY_STEPS=2/u);
  t.diagnostic('reduced 5 to 2 steps and replayed in a separate process');
  for(const seed of [20261213,42,0x9e3779b9]){
    const commands=generate(seed,32);
    try{check(commands);t.diagnostic(JSON.stringify({seed,steps:commands.length}));}
    catch(error){
      const sequence=shrink(commands.slice(0,(error.index??commands.length)+1),xs=>{
        try{check(xs);return false;}catch(e){return e.code===error.code && e.message.split('\n')[0]===error.message.split('\n')[0];}
      });
      const dir=process.env.XLSX_FAILURES??'dist/test-results/xlsx-properties';
      mkdirSync(dir,{recursive:true});
      const file=join(dir,'case-'+seed);
      writeFileSync(file+'.json',JSON.stringify({seed,index:error.index,sequence,difference:error.message},null,2));
      if(error.input)writeFileSync(file+'.xlsx',error.input);
      t.diagnostic(JSON.stringify({seed,sequence}));
      throw error;
    }
  }
});


const { sheetAxes,sheetSplitPanes } = await installed('document/dist/sheet-layout.js');
const { xlsxSerialToDateTime: day,xlsxSerialToDuration: duration,xlsxTimeToSerial,xlsxDateTimeToSerial: serial } = await installed('xlsx-shared/dist/date-serial.js');
const { createSheetPrintLayout } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/ast/printLayout.js');
const { pageObjects } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/ast/pageObjects.js');

const samples=process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx';
function load(prefix){
  const name=readdirSync(samples).find(name=>name.startsWith('xlsx-'+prefix+'-')&&name.endsWith('.xlsx'));
  return open(name,readFileSync(join(samples,name)));
}
test('K035 K067 date systems, leap anomaly, midnight and negative elapsed time are independent of host timezone',()=>{
  const expected=[[0,'timeOnly'],[1,'calendar',1,1],[59,'calendar',2,28],[60,'excel1900LeapDay',2,29],[61,'calendar',3,1]];
  for(const [number,kind,month,date] of expected){
    const value=day(number,'1900');
    assert.deepEqual([value.kind,value.month,value.day],[kind,month,date]);
    assert.equal(kind==='timeOnly'?xlsxTimeToSerial(value):serial(value,'1900'),number);
  }
  const base=day(0,'1904');
  assert.deepEqual([base.year,base.month,base.day],[1904,1,1]);
  assert.equal(day(1-1/86400,'1900').hour,23);
  assert.equal(day(1+1/86400,'1900').hour,0);
  assert.equal(duration(-0.25).negative,true);
  assert.equal(duration(-0.25).hours,6);
});
test('K039 K089 K101 K103 K105 K107 K109 same revision on grid, AST selection, print and delimited export',()=>{
  const s=load('04');
  const readSurface=()=>{
    const window=s.readWorkbookView({view:'grid',sheet:sheetId,rowStart:5,rowCount:1,columnStart:3,columnCount:1});
    const print=s.readWorkbookView({view:'print',sheet:sheetId,page:1});
    const paper=print.cells.find(row=>row.index===5).cells.find(c=>c.ref==='C5');
    const agent=read(s,'C5');
    const csv=s.exportDelimited({sheetId,range:'C5:C5',formatted:true});
    assert.equal(csv.bytes.toString(),'"'+agent.formattedValue+'"\r\n');
    assert.equal(String(window.rows[0].cells[0].value),agent.formattedValue);
    assert.equal(Number(window.rows[0].cells[0].rawValue),agent.value);
    assert.equal(agent.valueKind,'number');
    assert.deepEqual(paper,window.rows[0].cells[0]);
    const summary=s.readWorkbookView({view:'selection-summary',sheet:sheetId,ranges:['C4:C6','C5:C7']});
    assert.equal(summary.numeric,4);
    return [agent.value,summary.sum];
  };
  assert.deepEqual(readSurface(),[17.6,71.6]);
  s.apply(set('C5',20));
  assert.deepEqual(readSurface(),[20,74]);
  assert.ok(s.undo());
  assert.deepEqual(readSurface(),[17.6,71.6]);
  s.close();
  const pending=blank();
  pending.apply(formula('A1','_xlfn.NOLOCAL(7)'));
  const summary=pending.readWorkbookView({view:'selection-summary',sheet:sheetId,ranges:['A1','A1:B1']});
  assert.equal(summary.unavailable,1);
  assert.equal(summary.numeric,0);
  pending.close();
});
test('K102 K104 K106 K108 K110 hidden axes, split panes, repeated titles, clipped drawing and repeatable page coordinates',t=>{
  const layout={defaultRowHeight:15,columnDigitWidth:7,rows:[{row:10,hidden:true},{row:51,height:25}],
    columns:[{min:3,max:3,hidden:true}]};
  const axes=sheetAxes(layout);
  for(const scale of [.75,1,1.25,2])for(const axis of [axes.rows,axes.columns]){
    for(let i=1;i<=110;i++){
      if(!axis.size(i))continue;
      const middle=(axis.offset(i)+axis.size(i)/2)*scale;
      assert.equal(axis.at(middle/scale),i);
    }
  }
  assert.equal(axes.rows.at(axes.rows.offset(10)),11);
  assert.equal(axes.columns.at(axes.columns.offset(3)),4);
  assert.equal(sheetSplitPanes({pane:{state:'split',xSplit:960,ySplit:600}},axes).panes.length,4);
  const print=(layout,rightToLeft=false)=>createSheetPrintLayout({name:'Sheet1',maxRow:110,maxColumn:5,fitToPage:false,
    layout,rightToLeft,area:'Sheet1!$A$1:$E$110',titles:'Sheet1!$1:$2',
    printSettings:{pageSetup:{paperSize:9},rowBreaks:{breaks:[{position:20,manual:true}]}}});
  const drawing={id:'image',kind:'image',anchor:{kind:'oneCell',from:{row:20,column:1},width:40,height:45}};
  const book=print(layout);
  const pages=Array.from({length:book.count},(_,i)=>book.page(i+1));
  const visible=[];
  for(const [i,page] of pages.entries()){
    assert.deepEqual(page,print(layout).page(i+1));
    assert.deepEqual(page.rows.slice(0,2).map(r=>r.index),[1,2]);
    assert.ok(!page.columns.some(c=>c.index===3 && c.size));
    visible.push(...page.rows.filter(row=>row.index>2&&row.size).map(r=>r.index));
  }
  assert.deepEqual(visible,Array.from({length:108},(_,i)=>i+3).filter(n=>n!==10));
  const objects=pages.flatMap(page=>pageObjects(page,axes,[drawing]));
  assert.deepEqual(objects.map(o=>[o.height,o.clipY]),[[20,0],[25,20]]);
  assert.ok(pageObjects(print(layout,true).page(1),axes,[drawing])[0].left>0);
  const changes=print({...layout,defaultRowHeight:24});
  assert.ok(changes.count>book.count);
  const s=load('91');
  const page=s.readWorkbookView({view:'print',sheet:sheetId,page:1,range:'A1:J20'});
  assert.ok(page.objects.some(o=>o.kind==='image'&&o.resourceId&&o.sourceWidth===158));
  assert.equal(s.state().dirty,false);
  t.diagnostic(JSON.stringify({paper:'A4',dpi:96,layout,breaks:pages.map(p=>[p.gridStart,p.gridEnd]),objects,
    changedHeightPages:changes.count,actualObjects:page.objects.map(item=>[item.kind,item.width,item.height])}));
  s.close();
});

import {unzipSync,zipSync} from 'fflate';
test('K002 K025 K026 K114 conflicting representation or unsafe unfamiliar range is atomic, unrelated extensions survive',()=>{
  const bytes=unzipSync(blank().serialize());
  const sheet='xl/worksheets/sheet1.xml';
  const extension='<extLst><ext uri="{A1BF708C-7185-4A44-AB43-000000000002}"><audit:entry xmlns:audit="urn:sample-audit" ref="C5:D8">abc</audit:entry></ext></extLst>';
  bytes[sheet]=Buffer.from(Buffer.from(bytes[sheet]).toString().replace('</worksheet>',extension+'</worksheet>'));
  const s=open('ext.xlsx',zipSync(bytes));
  const before=s.ast();
  assert.throws(()=>s.apply({...set('A1',1),xml:'other representation'}),{code:'XLSX_OWNERSHIP_CONFLICT'});
  assert.throws(()=>s.apply({kind:'sheet.insertRows',sheetId,beforeRow:4,count:1}),error=>{
    assert.equal(error.code,'XLSX_OPAQUE_REFERENCE');
    assert.equal(error.binding.range,'C5:D8');
    assert.equal(error.partPath,sheet);
    return true;
  });
  assert.equal(before,s.ast());
  s.apply(set('A1',1));
  const saved=s.compile();
  assert.deepEqual(saved.report.unplanned,[]);
  assert.ok(Buffer.from(unzipSync(saved.bytes)[sheet]).toString().includes(extension));
  assert.equal(read(open('ext.xlsx',saved.bytes),'A1').value,1);
  s.close();
});

test('K051 K052 K053 K054 K055 K060 K135 cycles, convergence, divergent iteration, blank range and a diamond with one sink',()=>{
  const s=blank();
  s.apply({kind:'workbook.addSheet',name:'Details'});
  const second='workbook:sheet:2';
  const commands=[
    formula('B1','A1+1'),formula('C1','A1+2'),formula('D1','B1+C1'),formula('E1','SUM(A:A)'),
    formula('F1','F1+1'),formula('G1','H1'),formula('H1','G1'),formula('I1','Details!A1'),
    {...formula('A1','Sheet1!I1'),sheet:second},formula('J1','40+2'),
  ];
  s.apply({kind:'document.batch',commands});
  for(const addr of ['F1','G1','H1','I1'])assert.equal(read(s,addr).value,'#NUM!',addr);
  assert.equal(read(s,'J1').value,42);
  const result=s.apply(set('A1',5));
  assert.equal(read(s,'D1').value,13);
  assert.equal(read(s,'E1').value,5);
  assert.equal(result.calculations[0].evaluatedFormulas,4);
  assert.deepEqual(query(s,{scope:'impact',sheetId,cell:'A1'}).items.map(x=>x.cell).sort(),['A1','B1','C1','D1','E1']);
  s.apply(set('A10000',3));
  assert.equal(read(s,'E1').value,8);
  s.apply(formula('B1','Z1+1'));
  s.apply(set('A1',9));
  assert.equal(read(s,'B1').value,1);
  assert.equal(read(s,'D1').value,12);
  assert.ok(query(s,{scope:'impact',sheetId,cell:'G1'}).items.length<=2);
  s.close();
  for(const diverges of [false,true]){
    const book=blank();
    book.apply({kind:'workbook.setCalculation',iterate:true,iterationCount:30,iterationDelta:0.00001});
    book.apply({...formula('A1',diverges?'A1+1':'(A1+1)/2'),value:0});
    const issue=query(book,{scope:'diagnostics'}).items.find(item=>item.kind==='iteration-limit');
    if(diverges){
      assert.equal(issue.code,'XLSX_ITERATION_LIMIT');
      assert.equal(issue.iterations,30);
      assert.equal(issue.delta,1);
    }else{
      assert.ok(Math.abs(read(book,'A1').value-1)<0.00001);
      assert.equal(issue,undefined);
    }
    book.close();
  }
});
test('K059 K111 K125 interleaved progress cannot publish an older calculation after a newer edit',()=>{
  let active=false;
  const s=blank('latest.xlsx',{onProgress:({phase})=>{
    if(active && phase==='calculate'){active=false;s.apply(set('A1',9));}
  }});
  s.apply(formula('B1','A1+1'));
  const rev=s.state();
  active=true;
  assert.throws(()=>s.apply(set('A1',7)),{code:'XLSX_STALE_REVISION'});
  assert.equal(read(s,'A1').value,9);
  assert.equal(read(s,'B1').value,10);
  assert.equal(s.state().generation,rev.generation+1);
  assert.ok(s.undo());
  assert.equal(read(s,'B1').value,1);
  s.close();
});

test('K002 K018 K046 schema ownership, typed outcomes and formula offsets are atomic',()=>{
  const s=blank(),snapshot=s.ast();
  const owners=query(s,{scope:'capabilities'}).ownership;
  assert.ok(owners.theme.includes('colors') && owners.drawing.includes('anchor') && owners.readOnly.includes('sourceEntries'));
  for (const command of [
    {kind:'workbook.setThemeColors',colors:{accent1:'0066CC',rawXml:'second'}},
    {kind:'sheet.setDrawingAnchor',sheetId,anchor:{resourceHandle:'override'}},
    {kind:'sheet.setRangeStyle',sheetId,style:{sourceSpan:{}},range:'C2:D3'},
    {kind:'document.batch',commands:[set('B2',2)],workbookAst:{}}]) {
    assert.throws(()=>s.apply(command),e=>e.code==='XLSX_OWNERSHIP_CONFLICT' && e.fields.length===1);
  }
  assert.throws(()=>s.apply({kind:'sheet.noSuchAction',sheetId}),{code:'XLSX_UNSUPPORTED_COMMAND'});
  for(const expression of ['A1+','SUM(1,2','1+*3']) {
    assert.throws(()=>s.apply({kind:'document.batch',commands:[set('A1',3),formula('B1',expression)]}),
      e=>e.code==='XLSX_FORMULA_SYNTAX' && e.offset>=0 && e.endOffset<=expression.length && e.commandIndex===1 && e.cell==='B1');
  }
  assert.equal(s.ast(),snapshot);
  const result=s.apply(set('A1',4));
  assert.equal(result.status,'success');
  assert.equal(result.generation,s.state().generation);
  assert.equal(s.apply(set('A1',4)).status,'unchanged');
  s.apply(formula('D2','_xlfn.UNKNOWNLOCAL(A1)'));
  assert.equal(read(open('x.xlsx',s.serialize()),'D2').formula.text,'_xlfn.UNKNOWNLOCAL(A1)');
});

test('K022 cycle components, inbound and outbound OPC references, missing and external targets',()=>{
  const archive=unzipSync(blank().serialize());
  const rel=(id,path,external=false)=>'<Relationship Id="'+id+'" Type="urn:example:edge" Target="'+path+'"'+(external?' TargetMode="External"':'')+'/>';
  const wrap=parts=>Buffer.from('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+parts+'</Relationships>');
  for (const name of ['a','b','c']) archive['custom/'+name+'.xml']=Buffer.from('<root/>');
  archive['custom/_rels/a.xml.rels']=wrap(rel('ab','b.xml')+rel('external','https://example.invalid/never-read',true));
  archive['custom/_rels/b.xml.rels']=wrap(rel('ba','a.xml')+rel('missing','gone.xml'));
  archive['custom/_rels/c.xml.rels']=wrap(rel('loop','c.xml'));
  const bytes=zipSync(archive);
  const s=open('cycles.xlsx',bytes);
  const index=query(s,{scope:'package',limit:100});
  assert.equal(index.cycleCount,2);
  const rows=part=>query(s,{scope:'package',part:'custom/'+part+'.xml'}).items;
  assert.equal(rows('a').find(r=>r.id==='ba').direction,'incoming');
  assert.equal(rows('a').find(r=>r.id==='external').mode,'External');
  assert.equal(rows('b').find(r=>r.id==='missing').issue,'missing-target');
  assert.equal(index.items.find(p=>p.path==='custom/b.xml').cycleId,'custom/a.xml');
  assert.equal(rows('c').length,1);
  assert.deepEqual(Buffer.from(bytes),s.serialize());
  archive['custom/_rels/b.xml.rels']=wrap(rel('dup','a.xml')+rel('dup','c.xml'));
  assert.throws(()=>open('bad.xlsx',zipSync(archive)),/dup/iu);
});

test('K084 plan, cancel, stale confirmation, single use and undo a destructive merge',()=>{
  const s=blank(),command={kind:'sheet.mergeCells',sheetId,range:'A1:B2'};
  s.apply(set('A1','retain'));s.apply(set('B2','covered'));
  assert.throws(()=>s.apply(command),{code:'XLSX_MERGE_CONFIRMATION'});
  const first=s.prepare(command);
  assert.equal(first.status,'confirmation');
  assert.deepEqual(first.issues[0].cells,['B2']);
  assert.throws(()=>s.commit(first.token),{code:'XLSX_MERGE_CONFIRMATION'});
  assert.equal(s.cancel(first.token),true);
  assert.throws(()=>s.commit(first.token,{approved:true}),{code:'XLSX_STALE_PLAN'});
  const second=s.prepare(command);
  s.apply(set('B2','replacement'));
  assert.throws(()=>s.commit(second.token,{approved:true}),{code:'XLSX_STALE_PLAN'});
  const third=s.prepare(command);
  assert.equal(s.commit(third.token,{approved:true}).changed,true);
  assert.throws(()=>s.commit(third.token,{approved:true}),{code:'XLSX_STALE_PLAN'});
  assert.equal(current(s,'B2'),undefined);
  assert.equal(read(open('merged.xlsx',s.serialize()),'A1').value,'retain');
  s.undo();
  assert.equal(read(s,'B2').value,'replacement');
});

test('K082 cached or pending formulas cannot silently become pasted values',()=>{
  const s=blank();
  const source={sourceSheetId:sheetId,destinationSheetId:sheetId,destinationCell:'D2',paste:'values'};
  s.apply({...formula('B2','_xlfn.UNKNOWNLOCAL(1)'),value:17});
  const old=s.ast();
  assert.throws(()=>s.apply({kind:'sheet.copyCell',sourceCell:'B2',...source}),{code:'XLSX_VALUE_UNAVAILABLE'});
  assert.throws(()=>s.apply({kind:'sheet.copyRange',range:'A1:B2',...source}),{code:'XLSX_VALUE_UNAVAILABLE'});
  const copy=s.readWorkbookView({view:'foreign-clipboard',sheet:sheetId,range:'B2'}).content;
  assert.throws(()=>blank().readWorkbookView({view:'foreign-paste',source:copy,mode:'values',sheet:sheetId,cell:'A1'}),{code:'XLSX_VALUE_UNAVAILABLE'});
  assert.equal(s.ast(),old);
  s.apply(set('A1',4));s.apply(formula('B2','A1*3'));
  s.apply({kind:'sheet.copyRange',range:'B2:C2',...source});
  assert.equal(read(s,'D2').value,12);
  assert.equal(read(s,'D2').formula,undefined);
  s.apply({kind:'workbook.setCalculation',mode:'manual'});
  s.apply(set('A1',6));
  assert.throws(()=>s.apply({kind:'sheet.copyCell',sourceCell:'B2',...source}),{code:'XLSX_VALUE_UNAVAILABLE'});
});

test('K086 stable row permutation retains formulas, styles, notes, thread and link after reopen',()=>{
  const s=load('78');
  const sheet=book=>book.ast().worksheets.get(sheetId);
  const sort={kind:'sheet.sortRange',sheetId,range:'A1:F3',hasHeader:true,keys:[{column:1,order:'descending'}]};
  assert.throws(()=>s.apply(sort),/合并/u);
  s.apply({kind:'sheet.unmergeCells',sheetId,range:'E3:F3'});
  const before=s.ast();
  s.apply(sort);
  for(const book of [s,open('sorted.xlsx',s.serialize())]){
    const m=sheet(book);
    assert.equal(m.hyperlinks[0].reference,'E3');
    assert.equal(m.comments.find(c=>c.author.name==='Mia Inspector').reference,'C3');
    assert.equal(m.comments.find(c=>c.reference==='C3').presentation.anchor.from.row,2);
    assert.deepEqual(m.threadedComments.map(c=>c.reference),['D2','D2']);
    assert.equal(read(book,'B3').formula.text,'A3*2');
    assert.equal(current(book,'B3').styleIndex,before.worksheets.get(sheetId).cells.find(c=>c.reference==='B2').styleIndex);
    assert.equal(read(book,'A3').value,4);
  }
  assert.ok(s.undo());
  assert.equal(s.ast(),before);
  s.apply(set('A3',4));
  s.apply(sort);
  assert.equal(sheet(s).hyperlinks[0].reference,'E2');
  assert.equal(sheet(s).threadedComments[0].reference,'D3');
});

test('K128 replay byte budget releases older images and redo records while preserving the saved document',t=>{
  const bytes=readFileSync(join(samples,'xlsx-97-new-floating.png'));
  const s=blank('history.xlsx',{historyByteLimit:2200});
  const add=i=>s.apply({kind:'sheet.addImage',sheetId,name:'photo-'+i,anchor:{kind:'oneCell',from:{row:2+i,column:3},width:60,height:36},
    mimeType:'image/png',dataBase64:bytes.toString('base64')});
  for (let i=0;i<16;i++) {
    add(i);
    assert.ok(s.historyInfo().bytes<=2200);
  }
  const info=s.historyInfo();
  assert.ok(info.discarded>0 && info.undo>0);
  const count=s=>s.ast().worksheets.get(sheetId).drawings.length;
  const saved=s.serialize();
  assert.equal(count(open('saved.xlsx',saved)),16);
  while(s.undo()) {}
  assert.equal(count(s),info.discarded);
  while(s.redo()) {}
  assert.equal(count(s),16);
  s.undo();
  s.apply(set('L2','fork'));
  assert.equal(s.historyInfo().redo,0);
  assert.ok(s.historyInfo().bytes<info.bytes);
  assert.equal(count(open('fork.xlsx',s.serialize())),15);
  t.diagnostic(JSON.stringify(info));
});

test('K050 K077 K078 K094 reference owners before and after row insertion, persistence, paging and reversal',()=>{
  for(const [name,index,required] of [
    ['03',1,['print-area','print-titles','row-break']],
    ['04',1,['table','note','thread','merge','format','validation']],
    ['78',1,['note','thread','sparkline','hyperlink','format']],
    ['91',2,['chart-series','anchor']],
    ['97',1,['anchor']],
  ]){
    const s=load(name);
    const selector={scope:'references',limit:100};
    const refs=book=>query(book,selector).items.map(({kind,slot,partPath,address})=>[kind,slot,partPath,address]);
    const before=refs(s);
    const edit=s.apply({kind:'sheet.insertRows',sheetId:'workbook:sheet:'+index,beforeRow:1,count:1});
    const changes=[];
    const generation=s.state().generation;
    for(let offset=0;offset<edit.summary.referenceCount;offset+=2)
      changes.push(...s.changes({generation,section:'references',offset,limit:2}).items);
    assert.equal(changes.length,edit.referenceChanges.length);
    for (const kind of required){
      const row=changes.find(row=>row.kind===kind);
      assert.ok(row?.before && row.after && row.partPath,name+' '+kind);
      assert.notDeepEqual(row.before,row.after);
      if (kind==='chart-series') assert.equal(row.cache,'refresh-required');
    }
    assert.notDeepEqual(before,refs(s));
    const again=open(name+'.xlsx',s.serialize());
    assert.deepEqual(refs(again),refs(s),name);
    s.undo();
    assert.throws(()=>s.changes({generation,section:'references'}),{code:'XLSX_STALE_REVISION'});
    assert.deepEqual(refs(s),before);
  }
});

test('K078 K096 shared pivot cache detects source changes and blocks unsafe axis edits across consumers',()=>{
  const s=load('117');
  const status=book=>query(book,{scope:'references'}).items.filter(r=>r.kind.startsWith('pivot-')).map(r=>r.address.cache);
  const current=['current','current','current'],stale=['stale','stale','stale'];
  assert.deepEqual(status(s),current);
  s.apply({kind:'sheet.insertRows',sheetId:'workbook:sheet:1',beforeRow:1,count:1});
  assert.equal(s.ast().workbook.advancedData.pivotCacheDefinitions[0].source.reference,'A2:E8');
  assert.deepEqual(status(s),current);
  assert.ok(s.undo());
  for(const index of [2,3]){
    assert.throws(()=>s.apply({kind:'sheet.insertRows',sheetId:'workbook:sheet:'+index,beforeRow:1,count:1}),
      error=>error.code==='XLSX_BOUND_OBJECT' && !!error.objectId && !!error.partPath);
  }
  s.apply(set('D2',70));
  assert.deepEqual(status(s),stale);
  const before=s.ast(),copy=open('stale.xlsx',s.serialize());
  assert.deepEqual(status(copy),stale);
  const refresh={kind:'sheet.refreshPivotCache',sheetId:'workbook:sheet:2',pivotId:before.workbook.advancedData.pivotTables[0].id};
  assert.throws(()=>s.apply({kind:'document.batch',commands:[refresh,{kind:'sheet.unsupported'}]}),{code:'XLSX_UNSUPPORTED_COMMAND'});
  assert.equal(s.ast(),before);
  assert.deepEqual(status(s),stale);
  s.apply(refresh);
  assert.deepEqual(status(s),current);
  assert.deepEqual(status(open('updated.xlsx',s.serialize())),current);
  s.undo();
  assert.deepEqual(status(s),stale);
  s.undo();
  assert.deepEqual(status(s),current);
});

test('K061 K066 function signatures, localized numbers, Unicode and multiple literal delimiters',()=>{
  const s=blank('text.xlsx',{formulaEnvironment:{locale:'de-DE'}});
  const inventory=[];
  for(let offset=0;offset<600;offset+=100)inventory.push(...query(s,{scope:'functions',limit:100,offset}).items);
  assert.equal(inventory.length,544);
  assert.equal(new Set(inventory.map(r=>r.name)).size,544);
  for(const name of ['CALL','REGISTER.ID','TRANSLATE','DETECTLANGUAGE','LONGTEXT'])
    assert.equal(inventory.find(r=>r.name===name).support,'preserve-only');
  for(const name of ['EUROCONVERT','FORMATNUMBER'])
    assert.equal(inventory.find(r=>r.name===name).support,'recalculate');
  assert.equal(inventory.find(r=>r.name==='IMAGE').support,'preserve-only');
  assert.equal(inventory.find(r=>r.name==='ENTITY').support,'recalculate');
  assert.equal(localFunctions(inventory).length,legacyNames.length+additions.size);
  for(const row of inventory){
    if(row.parameters==='opaque-provider') {
      assert.equal(row.support,'preserve-only');
      continue;
    }
    assert.ok(row.parse && row.preserve && row.minimumArguments>=0 && row.maximumArguments>=row.minimumArguments,row.name);
  }
  const cases=[
    ['NUMBERVALUE("1.234,56")',1234.56],['NUMBERVALUE("  10%%",".",",")',.001],
    ['NUMBERVALUE("1,2.3",",",".")','#VALUE!'],['NUMBERVALUE("5.2.1",".",",")','#VALUE!'],
    ['UNICODE("😀中文")',128512],['UNICHAR(128512)','😀'],['UNICHAR(0)','#VALUE!'],['UNICODE("")','#VALUE!'],
    ['ASC("ＡＢ１２")','AB12'],['LENB("汉字AB")',6],
    ['TEXTBEFORE("one<>two<>三","<>",-1)','one<>two'],['TEXTAFTER("one<>two<>三","<>",2)','三'],
    ['TEXTAFTER("x-A-B","-a-",1,1)','B'],['TEXTBEFORE("无分隔","::",1,0,0,"后备")','后备'],
    ['INDEX(TEXTSPLIT("a||b||c","||"),1,3)','c'],['INDEX(TEXTSPLIT("a::b;甲","::",";",FALSE,0,"空"),2,2)','空'],
    ['INDEX(TEXTSPLIT("a;B|中",{";","|"}),1,2)','B'],['INDEX(TEXTSPLIT("a"&CHAR(10)&"b",,CHAR(10)),2,1)','b'],
    ['TEXT(12.5,"0.00")','12.50'],['ISNUMBER(TEXT(12.5,"0.00"))',false],
  ];
  s.apply({kind:'document.batch',commands:cases.map(([text],i)=>formula('A'+(i+1),text))});
  for(const book of [s,open('strings.xlsx',s.serialize())]){
    cases.forEach(([expr,expected],index)=>{
      const cell=current(book,'A'+(index+1));
      assert.equal(cell.content.value??cell.content.code,expected,expr);
    });
  }
  const split=blank();
  split.apply(formula('A1','TEXTSPLIT("甲::乙::丙","::")'));
  assert.equal(read(split,'C1').value,'丙');
  assert.equal(read(open('split.xlsx',split.serialize()),'B1').value,'乙');
});

test('K049 local variables, nested closures and worksheet renaming do not capture each other',()=>{
  const s=blank();
  s.apply(set('B2',7));
  const oldName=s.ast().workbook.sheets[0].name;
  const expression="LET(rate,3,fn,LAMBDA(v,v+rate),LET(rate,50,fn('"+oldName+"'!B2)+rate))";
  s.apply(formula('A2',expression));
  assert.equal(read(s,'A2').value,60);
  s.apply({kind:'workbook.renameSheet',sheetId,name:'rate'});
  s.apply(set('B2',10));
  assert.equal(read(s,'A2').value,63);
  const reopened=open('named.xlsx',s.serialize());
  assert.equal(read(reopened,'A2').value,63);
  const stored="_xlfn.LET(_xlpm.rate,3,_xlpm.fn,_xlfn.LAMBDA(_xlpm.v,_xlpm.v+_xlpm.rate),_xlfn.LET(_xlpm.rate,50,_xlpm.fn('rate'!B2)+_xlpm.rate))";
  assert.equal(read(s,'A2').formula.text,stored);
  assert.equal(read(reopened,'A2').formula.text,stored);
});

test('K039 K089 differential number format uses current cross-sheet values for grid, CSV, print and Agent',()=>{
  const source=load('04');
  source.apply({kind:'workbook.addSheet',name:'Threshold'});
  const threshold='workbook:sheet:2';
  const change=value=>({...set('A1',value),sheet:threshold});
  source.apply(change(16));
  const zip=unzipSync(source.serialize());
  const patch=(file,find,replace)=>{
    const old=Buffer.from(zip[file]).toString(),updated=old.replace(find,replace);
    assert.notEqual(updated,old);
    zip[file]=Buffer.from(updated);
  };
  patch('xl/styles.xml','</x:dxf>','<x:numFmt numFmtId="190" formatCode="0.00%"/></x:dxf>');
  patch('xl/worksheets/sheet1.xml','<x:formula>24</x:formula>','<x:formula>Threshold!$A$1</x:formula>');
  const s=open('conditional.xlsx',zipSync(zip));
  const check=(book,percent)=>{
    const cell=read(book,'C5');
    const grid=book.readWorkbookView({view:'grid',sheet:sheetId,rowStart:5,rowCount:1,columnStart:3,columnCount:1}).rows[0].cells[0];
    const paper=book.readWorkbookView({view:'print',sheet:sheetId,page:1}).cells.find(r=>r.index===5).cells.find(c=>c.ref==='C5');
    assert.equal(cell.formattedValue.endsWith('%'),percent);
    assert.equal(cell.formattedValue,String(grid.value));
    assert.equal(cell.formattedValue,String(paper.value));
    assert.equal(book.exportDelimited({sheetId,range:'C5',formatted:true}).bytes.toString(),'"'+cell.formattedValue+'"\r\n');
  };
  const style=current(s,'C5').styleIndex;
  check(s,true);
  s.apply(change(23));check(s,false);
  s.apply(set('C5',26));check(s,true);
  assert.equal(current(s,'C5').styleIndex,style);
  const copy=open('conditional.xlsx',s.serialize());
  check(copy,true);
  copy.apply(change(40));check(copy,false);
  s.undo();check(s,false);
});

test('K058 environment epoch updates only affected formulas and their consumers',()=>{
  const formulaEnvironment={locale:'en-US',externalVersion:1,clockVersion:1};
  const s=blank('locale.xlsx',{formulaEnvironment});
  s.apply({kind:'document.batch',commands:[set('A1',1),formula('B1','NUMBERVALUE("1,234")'),formula('C1','B1*2'),
    formula('D1','SUM(2,3)'),formula('E1','A1+10')]});
  assert.equal(read(s,'C1').value,2468);
  formulaEnvironment.locale='de-DE';
  const changed=s.apply(set('A1',2));
  assert.equal(read(s,'C1').value,2.468);
  assert.equal(changed.calculations[0].evaluatedFormulas,3);
  const stable=s.apply(set('A1',3));
  assert.equal(stable.calculations[0].evaluatedFormulas,1);
  formulaEnvironment.externalVersion++;
  const external=s.apply(set('A1',4));
  assert.equal(external.calculations[0].evaluatedFormulas,1);
  assert.equal(read(s,'D1').value,5);
});

const { sheetTextFont,sheetTextLayout,resolveSheetFont } = await installed('xlsx-shared/dist/text-layout.js');
import {createCanvas,GlobalFonts} from '@napi-rs/canvas';
test('K104 K108 K110 text metrics, fallback, different font sets and actual page breaks',t=>{
  const native=createCanvas(1,1).getContext('2d');
  const available=['Arial','Menlo','DejaVu Sans','DejaVu Sans Mono','Liberation Sans','Helvetica','Times New Roman']
    .filter(name=>GlobalFonts.has(name));
  assert.ok(available.length>=2);
  const style=Object.freeze({fontFamily:'Nonexistent Mokrew Test Face',fontSize:12,whiteSpace:'pre-wrap',textRotation:12,indent:1});
  const runs=[{text:'Wii WWW iii 中文'}, {text:'\nLatin mixed runs 😀 新的一行',style:{fontWeight:700,fontSize:16}}];
  const phrase=runs.map(r=>r.text).join('');
  const probe=(family,dpi)=>{
    const resolution=resolveSheetFont(style.fontFamily,face=>face===family && GlobalFonts.has(face),[family]);
    assert.equal(resolution.substituted,true);
    const layout=sheetTextLayout(phrase,style,{runs},135,(text,s)=>{
      native.font=sheetTextFont({...s,fontFamily:resolution.family,fontSize:s.fontSize*dpi/96});
      return {width:native.measureText(text).width*96/dpi,height:s.fontSize*1.45};
    });
    const print=createSheetPrintLayout({name:'Metrics',maxRow:58,maxColumn:3,area:'Metrics!$A$1:$C$58',
      layout:{defaultRowHeight:Math.ceil(layout.boxHeight),columnDigitWidth:7,defaultColumnWidth:10},printSettings:{
        pageSetup:{paperSize:9},rowBreaks:{breaks:[{position:15,manual:true},{position:38,manual:true}]}}});
    const pages=Array.from({length:print.count},(_,i)=>print.page(i+1));
    const rows=pages.flatMap(p=>p.rows.map(r=>r.index));
    assert.deepEqual(rows,Array.from({length:58},(_,i)=>i+1));
    for(const mark of [15,38])assert.ok(pages.some(p=>p.rows.at(-1).index===mark));
    return {resolution,dpi,width:layout.boxWidth,height:layout.boxHeight,lines:layout.lines.length,
      breaks:pages.map(p=>p.rows.at(-1).index),scale:layout.scale};
  };
  const a=probe(available[0],96),b=probe(available[1],120);
  assert.deepEqual(probe(available[0],96),a);
  assert.equal(style.fontFamily,'Nonexistent Mokrew Test Face');
  assert.ok(a.width!==b.width || a.height!==b.height);
  t.diagnostic(JSON.stringify({a,b,delta:{width:b.width-a.width,height:b.height-a.height,pages:b.breaks.length-a.breaks.length}}));
});

test('K022 K023 K028 deferred resource stays compressed across grid edits, validates on demand and fails safely',()=>{
  const parts=unzipSync(blank().serialize());
  const path='xl/media/payload.png';
  let seed=313;
  const data=Buffer.from(Array.from({length:210000},()=>((seed=Math.imul(seed,1664525)+1013904223>>>0)>>>24)));
  parts[path]=data;
  parts['[Content_Types].xml']=Buffer.from(Buffer.from(parts['[Content_Types].xml']).toString().replace('</Types>',
    '<Default Extension="png" ContentType="image/png"/></Types>'));
  const options={preview:false,deferredResources:true};
  for (const level of [0,6]) {
    const bytes=Buffer.from(zipSync(parts,{level}));
    const s=open('resource.xlsx',bytes,options);
    assert.equal(s.resourceStatus(path).state,'unloaded');
    assert.equal(s.resourceStatus('xl/media/absent.png').state,'missing');
    const part=query(s,{scope:'package',part:path}).part;
    assert.equal(part.compressedSha256.length,64);
    s.apply(set('A1',11));assert.equal(read(s,'A1').value,11);
    assert.equal(s.resourceStatus(path).state,'unloaded');
    const saved=s.serialize();
    assert.deepEqual(Buffer.from(unzipSync(saved)[path]),data);
    const copy=s.readPart(path);
    assert.equal(s.resourceStatus(path).state,'loaded');
    copy.fill(0);
    assert.deepEqual(s.readPart(path),data);
    if(level===0){
      const pos=bytes.indexOf(data.subarray(0,64));
      assert.ok(pos>0);
      bytes[pos]^=1;
      const bad=open('bad.xlsx',bytes,options);
      assert.equal(bad.resourceStatus(path).state,'unloaded');
      bad.apply(set('A1',9));
      assert.throws(()=>bad.readPart(path),{code:'XLSX_RESOURCE_FAILED',partPath:path});
      assert.equal(bad.resourceStatus(path).state,'failed');
      assert.throws(()=>bad.serialize(),{code:'XLSX_RESOURCE_FAILED'});
      assert.equal(read(bad,'A1').value,9);
      assert.throws(()=>open('eager.xlsx',bytes),/checksum/u);
    }
  }
});

test('K038 unknown rich metadata remains attached to its copied value after the original is cleared',()=>{
  for(const type of ['_localImage','_unsupportedLocal']){
    const parts=unzipSync(load('97').serialize()),key='xl/richData/station-structures.xml';
    parts[key]=Buffer.from(Buffer.from(parts[key]).toString().replace('_localImage',type));
    const s=open('rich.xlsx',zipSync(parts));
    const initial=s.ast();
    const values=book=>book.ast().worksheets.get(sheetId).cells.filter(c=>c.metadata?.richValue)
      .map(c=>[c.reference,c.metadata.richValue.type,c.metadata.richValue.entries[0].raw]);
    s.apply({kind:'sheet.copyCell',sourceSheetId:sheetId,destinationSheetId:sheetId,sourceCell:'B2',destinationCell:'B5',paste:'all'});
    assert.deepEqual(values(s),[['B2',type,'0'],['B5',type,'0']]);
    s.apply(set('B2',null));
    s.apply({kind:'sheet.insertRows',sheetId,beforeRow:1,count:1});
    const copy=open('rich.xlsx',s.serialize());
    for (const book of [s,copy]) assert.deepEqual(values(book),[['B6',type,'0']]);
    assert.deepEqual(Buffer.from(unzipSync(copy.serialize())[key]),parts[key]);
    s.undo();s.undo();s.undo();
    assert.equal(s.ast(),initial);
  }
});

test('K094 fixed, move-only and resize policies on insertion, deletion, rotation and reopen',()=>{
  for(const policy of ['absolute','oneCell','twoCell']){
    const original=load('97'),part=original.ast().worksheets.get(sheetId).drawings[0].drawingPartPath;
    const zip=unzipSync(original.serialize());
    const xml=Buffer.from(zip[part]).toString()
      .replace('<xdr:oneCellAnchor>','<xdr:twoCellAnchor editAs="'+policy+'">')
      .replace('<xdr:ext cx="1143000" cy="609600"/>','<xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>')
      .replace('</xdr:oneCellAnchor>','</xdr:twoCellAnchor>');
    zip[part]=Buffer.from(xml);
    const s=open('geometry.xlsx',zipSync(zip));
    const geometry=book=>{
      const m=book.ast().worksheets.get(sheetId),a=m.drawings[0].anchorSource;
      assert.equal(m.drawings.length,3);
      assert.equal(a.editAs,policy);
      return [a.from.row,a.to.row];
    };
    assert.deepEqual(geometry(s),[4,9]);
    s.apply({kind:'sheet.insertRows',sheetId,beforeRow:7,count:2});
    assert.deepEqual(geometry(s),[4,policy==='twoCell'?11:9]);
    s.apply({kind:'sheet.insertRows',sheetId,beforeRow:3,count:1});
    assert.deepEqual(geometry(s),policy==='absolute'?[4,9]:[5,policy==='twoCell'?12:10]);
    assert.deepEqual(geometry(open('moved.xlsx',s.serialize())),geometry(s));
    s.apply({kind:'sheet.deleteRows',sheetId,startRow:3,count:1});
    s.apply({kind:'sheet.deleteRows',sheetId,startRow:7,count:2});
    assert.deepEqual(geometry(s),[4,9]);
  }
});

test('K099 local source hash and expected columns, preview cancel, stale destination and rollback',()=>{
  const s=blank(),initial=s.ast();
  const edit={kind:'workbook.importDelimitedSheet',name:'Incoming',values:[['Key','Value'],['001',10]],expectedColumns:2};
  assert.throws(()=>s.apply({...edit,values:[['Key','Value'],[1]]}),{code:'XLSX_SOURCE_COLUMNS'});
  assert.throws(()=>s.apply({...edit,values:[['Key','Value'],['bad',Infinity]]}),/finite/u);
  const preview=s.prepare(edit);
  const manifest=preview.summary.imports[0];
  assert.deepEqual(manifest.types,['string','number']);
  assert.equal(manifest.version.length,64);
  const checked={...edit,sourceSha256:manifest.version};
  assert.equal(s.cancel(preview.token),true);
  assert.throws(()=>s.commit(preview.token),{code:'XLSX_STALE_PLAN'});
  assert.throws(()=>s.apply({...checked,values:[['Key','Value'],['001',9]]}),{code:'XLSX_SOURCE_CHANGED'});
  assert.equal(s.ast(),initial);
  const plan=s.prepare(checked);
  s.apply(set('A1',1));
  assert.throws(()=>s.commit(plan.token),{code:'XLSX_STALE_PLAN'});
  const before=s.ast();
  s.apply({kind:'document.batch',commands:[checked,formula('B2','Incoming!B2*2')]});
  assert.equal(read(s,'B2').value,20);
  assert.equal(read(open('data.xlsx',s.serialize()),'B2').value,20);
  s.undo();
  assert.equal(s.ast(),before);
});

const { rewriteFormulaHost } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaHosts.js');
const { rewriteXlsxFormulaSheetReference } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaReferences.js');
const { sheetDrawingBox,sheetDrawingHit } = await installed('document/dist/sheet-layout.js');
const mainNS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
function rowsFile(rows) {
  const files=unzipSync(blank().serialize());
  files['xl/worksheets/sheet1.xml']=Buffer.from('<worksheet xmlns="'+mainNS+'"><sheetData>'+rows+'</sheetData></worksheet>');
  return zipSync(files);
}
test('K028 UTF-8 row spans, multibyte inline data, missing rows and cold save',()=>{
  const value='合计😀é &amp; 预算'.repeat(760);
  const rows=Array.from({length:22},(_,i)=>'<row r="'+(i+1)+'"><c r="A'+(i+1)+'" t="inlineStr"><is><t>'+value+i+'</t></is></c></row>').join('');
  const s=open('long.xlsx',rowsFile(rows),{paged:true,preview:false});
  assert.equal(s.rowStatus(sheetId,12).state,'unloaded');
  assert.equal(s.rowStatus(sheetId,30).state,'empty');
  assert.equal(s.rowStatus('missing',1).state,'unsupported');
  assert.equal(read(s,'A12').value,value.replaceAll('&amp;','&')+'11');
  assert.equal(s.rowStatus(sheetId,12).state,'loaded');
  assert.equal(s.rowStatus(sheetId,8).state,'unloaded');
  s.apply(set('B1',72));
  const bytes=s.serialize();
  assert.equal(s.rowStatus(sheetId,8).state,'unloaded');
  const after=open('after.xlsx',bytes,{paged:true,preview:false});
  assert.equal(read(after,'A8').value,value.replaceAll('&amp;','&')+'7');
  assert.equal(read(after,'B1').value,72);
});
test('K050 each formula host reads one text stream, preserving unknown namespaces and external links',()=>{
  const rewrite=t=>rewriteXlsxFormulaSheetReference(t,'Old','New');
  const field=(name,value)=>({name:{namespaceUri:'',localName:name},value});
  const host=(localName,namespaceUri=mainNS,attributes=[])=>({name:{localName,namespaceUri},attributes,
    children:[{kind:'text',value:'Ol'},{kind:'comment',value:'trace'},{kind:'cdata',value:'d!A1+"Old!A1"'}]});
  for(const element of [...['f','definedName','formula','formula1','formula2','calculatedColumnFormula','totalsRowFormula'].map(k=>host(k)),
    host('f','http://schemas.microsoft.com/office/excel/2006/main'),
    host('f','http://schemas.openxmlformats.org/drawingml/2006/chart')]){
    assert.ok(rewriteFormulaHost(element,rewrite));
    assert.equal(element.children[0].value,"'New'!A1+\"Old!A1\"");
    assert.equal(element.children[1].value,'trace');
    assert.equal(element.children[2].value,'');
  }
  const ext=host('f','urn:opaque',[field('formula','Old!B3')]);
  assert.equal(rewriteFormulaHost(ext,rewrite),false);
  assert.equal(ext.attributes[0].value,'Old!B3');
  const threshold=host('cfvo',mainNS,[field('type','formula'),field('val','Old!B2')]);
  assert.ok(rewriteFormulaHost(threshold,rewrite));
  assert.equal(threshold.attributes[1].value,"'New'!B2");
  assert.equal(rewriteFormulaHost(host('hyperlink',mainNS,[field('id','rId2'),field('location','Old!B2')]),rewrite),false);
});
test('K106 drawing geometry, frozen clips, rotation, zoom, RTL and read-only hit results',()=>{
  const axes=sheetAxes({columns:[{min:2,max:2,hidden:true}],rows:[{row:2,hidden:true}]});
  const frozen={row:1,column:1}, anchor={kind:'oneCell',from:{column:4,row:5},width:100,height:30};
  const box=sheetDrawingBox(axes,anchor,frozen),before=structuredClone(anchor);
  for(const zoom of [.5,1,1.75,3]) for(const rightToLeft of [false,true]){
    const viewport={frozen,zoom,width:1800,height:1000,scrollX:8,scrollY:10,rightToLeft};
    const point=(x,y)=>({x:rightToLeft?1800-zoom*x:zoom*x,y:zoom*y});
    const hit=sheetDrawingHit(axes,anchor,90,viewport,point(box.start.x+42,box.start.y+35));
    assert.equal(hit.column,4);assert.equal(hit.row,5);
    assert.ok(Math.abs(hit.localY-15)<1e-8);
    assert.equal(sheetDrawingHit(axes,anchor,0,viewport,point(box.start.x+42,box.start.y+35)),undefined);
    const pinned={kind:'absolute',x:0,y:0,width:42,height:36};
    const fixed=sheetDrawingHit(axes,pinned,0,viewport,point(9,9));
    assert.ok(fixed.fixedColumn && fixed.fixedRow);
    assert.equal(sheetDrawingHit(axes,anchor,0,{...viewport,scrollX:box.start.x},point(9,box.start.y)),undefined);
  }
  assert.deepEqual(anchor,before);
});
test('K137 bounded selection queries, fast viewport jumps, latest revision and abort',async t=>{
  const rows=Array.from({length:7000},(_,i)=>'<row r="'+(i+1)+'"><c r="A'+(i+1)+'"><v>'+(i+1)+'</v></c></row>').join('');
  const s=open('read.xlsx',rowsFile(rows),{paged:true});
  const windows=[],times=[],first={view:'selection-summary',sheet:sheetId,ranges:['A1:XFD1048576'],windowed:true,formats:true};
  let sum=0,count=0,page;
  do {
    const start=performance.now();
    page=s.readWorkbookView({...first,nextRow:page?.nextRow,expected:page?.expected});
    assert.ok(page.scanned<=16384);
    sum+=page.sum;count+=page.count;
    times.push(performance.now()-start);
  } while(page.nextRow);
  assert.equal(count,7000);assert.equal(sum,24503500);
  assert.equal(times.length,4);
  const jump=async(row,signal)=>{
    const start=performance.now();
    const view=await s.readWorkbookWindow({view:'grid',sheet:sheetId,rowStart:row,columnStart:1,rowCount:12,columnCount:2,measured:true},signal);
    windows.push([row,view.scanned,Buffer.byteLength(JSON.stringify(view)),performance.now()-start]);
    return view;
  };
  const cancelled=new AbortController(),active=new AbortController();
  const old=jump(3,cancelled.signal);
  cancelled.abort();
  await assert.rejects(old,{name:'AbortError'});
  for(const row of [6900,11,3725,6988]) await jump(row,active.signal);
  assert.equal(windows.length,4);
  for(const [,scanned,bytes] of windows)assert.ok(scanned<=12 && bytes<64000);
  const prior=s.readWorkbookView(first);
  const pending=jump(10,active.signal);
  s.apply(set('A1',80));
  await assert.rejects(pending,{code:'XLSX_STALE_REVISION'});
  assert.equal(windows.length,4);
  const agent=await s.readWorkbookWindow({view:'xlsx-agent-ast',selector:{scope:'range',sheetId,range:'A1:A7000',limit:10}});
  assert.equal(agent.xlsx.items.length,10);
  assert.throws(()=>s.readWorkbookView({...first,nextRow:prior.nextRow,expected:prior.expected}),{code:'XLSX_STALE_REVISION'});
  t.diagnostic(JSON.stringify({summaryMs:times,windows}));
});

test('K106 K137 native drawing hit and conditional display timings on a pinned AST',async t=>{
  const book=load('97'),outline=book.readWorkbookView({view:'workbench'}).workbook.sheets[0];
  const axes=sheetAxes(outline.layout),drawing=outline.drawings[0],snapshot=book.serialize();
  const frozen={row:2,column:1};
  const {start,width,height}=sheetDrawingBox(axes,drawing.anchor,frozen);
  for(const zoom of [.75,1.5,2]) {
    const viewport={frozen,zoom,width:1500,height:1200,scrollX:17,scrollY:9};
    const {hit}=await book.readWorkbookWindow({view:'drawing-hit',sheet:sheetId,point:{
      x:zoom*(start.x+width/2-17),y:zoom*(start.y+height/2-9)},viewport});
    assert.equal(hit?.id,drawing.id);
    assert.equal(hit.column,4);assert.equal(hit.row,5);
  }
  assert.deepEqual(book.serialize(),snapshot);
  const rules=load('04'),metrics=[];
  for(let i=0;i<3;i++){
    const now=performance.now();
    const projection=await rules.readWorkbookWindow({view:'grid',sheet:sheetId,rowStart:1,rowCount:10,columnStart:1,columnCount:7,measured:true});
    assert.ok(projection.scanned>0 && projection.rows.length<=10);
    metrics.push([performance.now()-now,projection.scanned,Buffer.byteLength(JSON.stringify(projection))]);
  }
  t.diagnostic(JSON.stringify({conditionalGrid:metrics}));
});
