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
import {resolve} from 'node:path';
import {unzipSync,zipSync} from 'fflate';

import { installed } from '../document-check.mjs';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxPart } from '../xlsx-session.mjs';
const { applyXlsxCommand } = await xlsxPart('spreadsheet/commandProtocol.js');

const file='delimited.xlsx', sheetId='workbook:sheet:1', second='workbook:sheet:2';
const set=(cell,value)=>({kind:'sheet.setCell',sheet:sheetId,cell,value});
const matrix=(startCell,values)=>({kind:'sheet.setRange',sheet:sheetId,startCell,values});
const batch=(...commands)=>({kind:'document.batch',commands});
const formula=(cell,text)=>({...set(cell,null),formula:{kind:'normal',text}});
const split={kind:'sheet.textToColumns',sheetId,range:'B2:B4',destination:'D2',delimiter:',',qualifier:'"',
  columns:['auto','text','skip','number','date','text','logical','text']};
const values=[
  ['0014,"Canal, 2",omit,27.5,2024/2/29,"first\r\nnext",True,'],
  ['12345678901234567,"two ""quotes""",omit,,2024-03-01,=2+3,0,tail'],
  ['-0009,末行,omit,-2.5e2,2025.1.9'],
];
const preview=(s,op=split)=>s.readWorkbookView({...op,view:'textToColumns'});
const review=(s,op)=>s.readWorkbookView({view:'delimitedTarget',sheetId:op.sheet,startCell:op.startCell,rowCount:op.values.length,columnCount:op.values[0].length});
const cell=(s,cell,sheet=sheetId)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;
const value=(s,ref,id)=>cell(s,ref,id)?.value??null;
const snapshot=(s,cols,row,id)=>Array.from(cols,col=>value(s,col+row,id));
const unchanged=(s,fn)=>{
  const ast=s.ast(),state=s.state(),trail=s.auditTrail();
  fn();
  assert.equal(s.ast(),ast);assert.deepEqual(s.state(),state);assert.deepEqual(s.auditTrail(),trail);
};
function inspect(s,verify){
  verify(s);
  for(const mode of ['incremental','full']){
    const saved=open(file,s.compile({mode}).bytes,{preview:false});
    try{verify(saved)}finally{saved.close()}
  }
}
function verify(doc){
  assert.deepEqual(snapshot(doc,'DEFHIJ',2),['0014','Canal, 2',27.5,'first\nnext',true,null]);
  assert.deepEqual(snapshot(doc,'DEFHIJ',3),['12345678901234567','two "quotes"',null,'=2+3',false,'tail']);
  assert.deepEqual(snapshot(doc,'DEFHIJ',4),['-0009','末行',-250,null,null,null]);
  assert.equal(cell(doc,'H3').formula,undefined);
  assert.equal(cell(doc,'G2').formattedValue,'2024-02-29');
  assert.equal(cell(doc,'G3').formattedValue,'2024-03-01');
  assert.equal(cell(doc,'G4').formattedValue,'2025-01-09');
  if(!doc.ast().preview.deferred){
    const grid=doc.readWorkbookView({view:'grid',sheet:sheetId,rowStart:2,rowCount:3,columnStart:7,columnCount:1});
    assert.deepEqual(grid.rows.map(row=>row.cells[0].value),['2024-02-29','2024-03-01','2025-01-09']);
  }
  assert.equal(value(doc,'K2'),'outside');
}
for(const conformance of ['strict','transitional'])test('C-087 quoted delimiters and line breaks, typed and skipped fields, null padding, undo '+conformance,()=>{
  const s=blank(file,{preview:true});
  try{
    s.apply(batch(matrix('B2',values),set('K2','outside'),set('F3',12),formula('J4','""')));
    s.apply({kind:'document.setConformance',conformance});
    const plan=preview(s);
    assert.equal(plan.rowCount,3);
    assert.deepEqual(plan.collisions,['F3','J4']);
    assert.deepEqual(plan.rows[0].fields.map(i=>i.value),['0014','Canal, 2',27.5,'2024-02-29T00:00:00.000Z','first\nnext',true,null]);
    unchanged(s,()=>assert.throws(()=>s.apply(split),/overwrite F3, J4/u));
    const edit={...split,allowOverwrite:true,targetDigest:plan.targetDigest};
    const previous = s.ast();
    s.apply(edit);
    assert.notEqual(s.ast(), previous);
    assert.equal(s.ast().worksheets.get(sheetId).id, sheetId);
    inspect(s,verify);
    assert.ok(s.undo());
    assert.equal(value(s,'F3'),12);
    assert.equal(cell(s,'J4').formula.text,'""');
    assert.ok(s.redo());verify(s);
  }finally{s.close()}
});

test('C-087 fixed width by code point, custom separators, collapse, no qualifier and safe in-place split',()=>{
  const s=blank(file);
  try{
    s.apply(batch(set('A1','甲🌙007终'),set('A2',"a🔹🔹'b🔹c'🔹d"),set('A3','"left,right",1')));
    const op={...split,range:'A1',destination:'A1',breaks:[2,5],columns:[]};
    assert.deepEqual(preview(s,op).collisions,[]);
    s.apply(op);
    s.apply({...split,range:'A2',destination:'A2',delimiter:'🔹',qualifier:"'",collapse:true,columns:[]});
    s.apply({...split,range:'A3',destination:'A3',qualifier:'none',columns:[]});
    inspect(s,doc=>{
      assert.deepEqual(snapshot(doc,'ABC',1),['甲🌙','007','终']);
      assert.deepEqual(snapshot(doc,'ABC',2),['a','b🔹c','d']);
      assert.deepEqual(snapshot(doc,'ABC',3),['"left','right"','1']);
    });
  }finally{s.close()}
});

test('C-087 reject malformed input, source or target changes, grouped ranges and stale formula reads',()=>{
  const s=blank(file);
  try{
    s.apply(matrix('B2',values));
    const reject=(op,why)=>unchanged(s,()=>{
      assert.throws(()=>preview(s,op),why);
      assert.throws(()=>s.apply(op),why);
    });
    for(const [raw,pattern] of [['"oops',/Unclosed/],['"done" suffix',/Unexpected/],['x\ny',/line break/]]){
      s.apply(set('B3',raw));reject(split,pattern);assert.ok(s.undo());
    }
    reject({...split,columns:['skip','skip','skip','skip','skip','skip','skip','skip']},/at least one/u);
    reject({...split,columns:['number','number']},/B2.*E2/u);
    reject({...split,destination:'XFD2'},/exceeds/u);
    reject({...split,breaks:[2,1]},/increasing/u);
    s.apply({kind:'sheet.mergeCells',sheetId,range:'E3:F3'});reject(split,/merged range/u);assert.ok(s.undo());
    const edit={...split,targetDigest:preview(s).targetDigest,allowOverwrite:true};
    for(const change of [set('B2',values[1][0]),set('E3','new'),set('J3','new')]){
      s.apply(change);
      unchanged(s,()=>assert.throws(()=>s.apply(edit),{code:'XLSX_IMPORT_CHANGED'}));
      assert.ok(s.undo());
    }
    const shifted={...split,destination:'B3'};
    assert.deepEqual(preview(s,shifted).collisions,['B3','B4']);
    s.apply(batch(set('A1','x'),formula('B2','A1&",quoted"')));
    s.apply({kind:'workbook.setCalculation',mode:'manual'});
    s.apply(set('A1','y'));
    reject(split,{code:'XLSX_VALUE_UNAVAILABLE'});
    s.apply({kind:'workbook.recalculate'});
    assert.equal(preview(s).rows[0].fields[0].value,'y');
  }finally{s.close()}
});

test('U-G23 multiple delimiters, Unicode separators, compact dates and a digest bound to date order',()=>{
  const s=blank(file);
  try{
    const source=['0002,"A;Ω",;12;02/03/2024','0003🔹"D,T";13🔹04052023'];
    s.apply(matrix('B3',source.map(x=>[x])));
    const op={kind:'sheet.textToColumns',sheetId,range:'B3:B4',destination:'D3',
      delimiters:[';',',','🔹'],qualifier:'"',collapse:true,defaultType:'auto',columns:['auto','text','auto','date'],
      dateOrders:['YMD','YMD','YMD','DMY']};
    const raw=preview(s,{...op,previewSource:true});
    assert.deepEqual(raw.rows.map(x=>x.text),source);
    const review=preview(s,op);
    assert.equal(review.rows[0].fields[3].value.slice(0,10),'2024-03-02');
    assert.equal(review.rows[1].fields[3].value.slice(0,10),'2023-05-04');
    assert.equal(review.rows[1].fields[2].type,'number');
    unchanged(s,()=>{
      assert.throws(()=>s.apply({...op,dateOrders:['YMD','YMD','YMD','MDY'],targetDigest:review.targetDigest}),{code:'XLSX_IMPORT_CHANGED'});
      assert.throws(()=>preview(s,{...op,delimiters:['"']}),/delimiter/u);
      assert.throws(()=>preview(s,{...op,delimiters:['x','ab']}),/delimiter/u);
      assert.throws(()=>preview(s,{...op,dateOrders:['MMD']}),/date order/u);
    });
    s.apply({...op,targetDigest:review.targetDigest});
    inspect(s,doc=>{
      assert.deepEqual(snapshot(doc,'DEF',3),['0002','A;Ω',12]);
      assert.deepEqual(snapshot(doc,'DEF',4),['0003','D,T',13]);
      assert.equal(cell(doc,'G3').formattedValue,'2024-03-02');
      assert.equal(cell(doc,'G4').formattedValue,'2023-05-04');
    });
    s.undo();
    assert.equal(value(s,'B3'),source[0]);
    assert.equal(value(s,'D3'),null);
  }finally{s.close()}
});

test('U-G23 smart split preserves punctuation, reversible boundaries, keyword position and type options',()=>{
  const s=blank(file);
  try{
    const text='00024;"Wharf; gate";007';
    s.apply(set('B13',text));
    const args={kind:'sheet.textToColumns',sheetId,range:'B13',destination:'B13',
      columns:['text','auto','auto'],smart:{mode:'automatic'}};
    const tokens=options=>preview(s,{...args,...options}).rows[0].fields.map(f=>f.token);
    const automatic=['00024',';"Wharf; gate','";007'];
    assert.deepEqual(tokens({}),automatic);
    assert.deepEqual(tokens({smart:{mode:'automatic',joined:[1]}}),['00024;"Wharf; gate','";007']);
    assert.deepEqual(tokens({smart:{mode:'kind',kinds:['digit']}}),['00024',';"Wharf; gate";007']);
    assert.deepEqual(tokens({smart:{mode:'keyword',keywords:[';']}}),['00024;','"Wharf;',' gate";','007']);
    assert.deepEqual(tokens({smart:{mode:'keyword',keywords:[';'],before:true}}),['00024',';"Wharf','; gate"',';007']);
    assert.deepEqual(tokens({smart:{mode:'keyword',keywords:[';'],keep:false}}),['00024','"Wharf',' gate"','007']);
    const plan=preview(s,args);s.apply({...args,targetDigest:plan.targetDigest});
    inspect(s,doc=>{
      assert.deepEqual(snapshot(doc,'BCD',13),automatic);
      if(doc!==s)assert.equal(doc.ast().worksheets.get(sheetId).cellPresentations.get('B13').resolvedStyle.numberFormat.code,'@');
    });
    assert.ok(s.undo());assert.equal(value(s,'B13'),text);
    s.apply(set('B13','2.5-\n-14\n2026-01-07'));
    const custom={smart:undefined,delimiters:['\n'],allowLineBreaks:true,columns:[],detectDates:true,defaultType:'auto'};
    const values=op=>preview(s,{...args,...custom,...op}).rows[0].fields.map(f=>f.value);
    assert.deepEqual(values({}),['2.5-',-14,46029]);
    assert.deepEqual(values({trailingMinus:true}),[-2.5,-14,46029]);
    assert.deepEqual(tokens({...custom,joinAfter:[1]}),['2.5-\n-14','2026-01-07']);
    unchanged(s,()=>{
      assert.throws(()=>tokens({smart:{mode:'keyword',keywords:['']}}),/keyword/u);
      assert.throws(()=>tokens({smart:{mode:'kind',kinds:['other']}}),/character class/u);
      assert.throws(()=>tokens({smart:{mode:'automatic',joined:[-1]}}),/boundaries/u);
    });
  }finally{s.close()}
});

test('C-087 date-system boundaries agree in preview and persisted date columns',()=>{
  for(const dateSystem of ['1900','1904']){
    const s=blank(file);
    try{
      s.apply({kind:'workbook.setProperties',dateSystem});
      const date={...split,range:'B2',columns:['date']};
      for(const text of ['2025-02-29','2026-13-01',dateSystem==='1900'?'1899-12-31':'1900-02-29']){
        s.apply(set('B2',text));
        unchanged(s,()=>{
          assert.throws(()=>preview(s,date),/B2.*D2/u);
          assert.throws(()=>s.apply(date),/B2.*D2/u);
        });
      }
      const text=dateSystem==='1900'?'1900-02-29':'1904-01-01';
      s.apply(set('B2',text));
      s.apply(date);
      inspect(s,doc=>assert.equal(cell(doc,'D2').formattedValue,text));
    }finally{s.close()}
  }
});

test('C-087 occupied destination, invalidated approval, blank clearing, outside cells, rollback and undo',()=>{
  const s=blank(file,{preview:false});
  try{
    s.apply(batch(set('D2','first'),set('E2','clear'),set('C2','before'),set('F2','after'),formula('E3','""')));
    const write=matrix('D2',[['0007',null],['=1+1',true]]);
    const plan=review(s,write);
    assert.deepEqual(plan.collisions,['D2','E2','E3']);
    assert.equal(plan.destination,'D2:E3');
    const target={targetDigest:plan.targetDigest};
    unchanged(s,()=>assert.throws(()=>s.apply({...write,delimitedTarget:target}),/overwrite/u));
    const op={...write,delimitedTarget:{...target,allowOverwrite:true}};
    unchanged(s,()=>assert.throws(()=>s.apply(batch(set('D2','changed'),op)),{code:'XLSX_IMPORT_CHANGED'}));
    s.apply(set('A1','unrelated'));
    s.apply(op);
    inspect(s,doc=>{
      assert.deepEqual(snapshot(doc,'CDEF',2),['before','0007',null,'after']);
      assert.deepEqual(snapshot(doc,'DE',3),['=1+1',true]);
      assert.equal(cell(doc,'D3').formula,undefined);
    });
    assert.ok(s.undo());assert.equal(value(s,'E2'),'clear');assert.equal(cell(s,'E3').formula.text,'""');
    const changed={...op,startCell:'D3'};
    unchanged(s,()=>assert.throws(()=>s.apply(changed),{code:'XLSX_IMPORT_CHANGED'}));
  }finally{s.close()}
});

test('C-087 archive adapter follows the same quote, type, destination and overwrite plan',()=>{
  const s=blank(file);
  try{
    s.apply(batch(matrix('B2',values),set('K2','outside'),set('F3','old')));
    const parts=new Map(Object.entries(unzipSync(s.serialize())));
    const archive=()=>Buffer.from(zipSync(Object.fromEntries(parts)));
    assert.throws(()=>applyXlsxCommand(parts,split),/overwrite F3/u);
    applyXlsxCommand(parts,{...split,allowOverwrite:true});
    const doc=open(file,archive());
    try{
      verify(doc);
      const op=matrix('F3',[['quoted']]);
      const target=review(doc,op);
      applyXlsxCommand(parts,{...op,delimitedTarget:{targetDigest:target.targetDigest}});
      assert.throws(()=>applyXlsxCommand(parts,{...op,delimitedTarget:{targetDigest:target.targetDigest,allowOverwrite:true}}),
        {code:'XLSX_IMPORT_CHANGED'});
    }finally{doc.close()}
  }finally{s.close()}
});

test('C-087 Agent reviews and edits unsaved split and CSV records, saves and reads a new AST',async()=>{
  const { RunningTree } = await installed('tree/dist/startup.js');
  const {mkdirSync,mkdtempSync,realpathSync,rmSync,writeFileSync}=await import('node:fs');
  const {tmpdir}=await import('node:os');
  const temp=realpathSync(mkdtempSync(resolve(tmpdir(),'mokrew-delimited-agent-')));
  const old=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=resolve(temp,'home');
  let tree;
  try{
    const project=resolve(temp,'project'),path=resolve(project,file);
    mkdirSync(project);
    const s=blank(file);
    try{
      s.apply(batch(matrix('B2',values),set('F3','prior'),set('K2','outside')));
      writeFileSync(path,s.serialize());
    }finally{s.close()}
    tree=new RunningTree(resolve(temp,'runtime'));
    const {id:workspace}=await tree.dispatch('workspace.add',{name:'Delimited',path:project});
    const openFile=()=>tree.dispatch('document.open',{workspace,path});
    let {id}=await openFile();
    const tool=async(name,input)=>{
      let result=await tree.dispatch('tool.invoke',{workspace,name,input:{id,...input}});
      if(result.detailResource)result=JSON.parse(tree.resources.bytes(result.detailResource).toString());
      if(!result.ok)throw Error(result.text);
      return JSON.parse(result.text);
    };
    const read=async(cell,sheet=sheetId)=>tool('document_read',{xlsx:{scope:'cell',sheetId:sheet,cell}});
    const edit=async command=>tool('document_edit',{revision:(await read('B2')).document.revision,command});
    const inspect=async fields=>(await tree.dispatch('document.preview',{id,...fields})).content;
    const {kind:_,...params}=split;
    const plan=await inspect({view:'textToColumns',...params});
    assert.deepEqual(plan.collisions,['F3']);
    const prior=await read('F3');
    await assert.rejects(edit(split),/overwrite F3/u);
    assert.equal((await read('F3')).document.revision,prior.document.revision);
    await edit({...split,targetDigest:plan.targetDigest,allowOverwrite:true});
    await edit({kind:'workbook.importDelimitedSheet',name:'Incoming',expectedColumns:3,
      values:[['Code','Value','Date'],['0007','=1+1',45351]],dateFormat:{ranges:['C2'],numberFormat:'yyyy/mm/dd'}});
    const review=await inspect({view:'delimitedTarget',sheetId,startCell:'P2',rowCount:1,columnCount:2});
    await edit({...matrix('P2',[['0001','end']]),delimitedTarget:{targetDigest:review.targetDigest}});
    const check=async()=>{
      assert.equal((await read('G2')).content.xlsx.cell.formattedValue,'2024-02-29');
      assert.equal((await read('P2')).content.xlsx.cell.value,'0001');
      assert.equal((await read('A2',second)).content.xlsx.cell.value,'0007');
      const literal=(await read('B2',second)).content.xlsx.cell;
      assert.equal(literal.value,'=1+1');assert.equal(literal.formula,undefined);
      assert.equal((await read('C2',second)).content.xlsx.cell.formattedValue,'2024/02/29');
    };
    await check();
    await tool('document_save',{});
    await tree.dispatch('document.discard',{id});
    ({id}=await openFile());
    await check();
    const {readFileSync}=await import('node:fs');
    const disk=open(file,readFileSync(path),{preview:false});
    try{verify(disk)}finally{disk.close()}
  }finally{
    if(tree)await tree.close();
    if(old===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=old;
    rmSync(temp,{recursive:true,force:true,maxRetries:3});
  }
});
