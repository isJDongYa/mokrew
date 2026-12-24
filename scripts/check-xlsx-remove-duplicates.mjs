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
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync,strFromU8,zipSync} from 'fflate';

const runtime=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const load=name=>import(pathToFileURL(resolve(runtime,name+'.js')).href);
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open}=await load('session');
const sheetId='workbook:sheet:1', file='duplicates.xlsx';
const set=(cell,value)=>({kind:'sheet.setCell',sheet:sheetId,cell,value});
const matrix=(startCell,values)=>({kind:'sheet.setRange',sheet:sheetId,startCell,values});
const formula=(cell,text)=>({...set(cell,null),formula:{kind:'normal',text}});
const shared=(cell,text)=>({kind:'sheet.setSharedString',sheetId,cell,item:{kind:'plain',text}});
const style=(range,numberFormat)=>({kind:'sheet.setRangeStyle',sheetId,range,style:{numberFormat}});
const remove=(range,columns,hasHeader=true)=>({kind:'sheet.removeDuplicates',sheetId,range,columns,hasHeader});
const batch=(...commands)=>({kind:'document.batch',commands});
const preview=(s,command)=>s.readWorkbookView({...command,view:'duplicateRows'});
const model=s=>s.ast().worksheets.get(sheetId);
const cell=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
const value=(s,ref)=>cell(s,ref)?.value??null;
const display=(s,ref)=>cell(s,ref)?.formattedValue??'';
const decimal=new Intl.NumberFormat(undefined,{numberingSystem:'latn',minimumFractionDigits:2});
const inspect=(s,p,verify)=>{
  verify(s);
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes;
    const saved=open(file,bytes,{preview:p});
    try{verify(saved,unzipSync(bytes))}finally{saved.close()}
  }
};
function unchanged(s,fn) {
  const ast=s.ast(),state=s.state(),trail=s.auditTrail();
  fn();
  assert.equal(s.ast(),ast);
  assert.deepEqual(s.state(),state);
  assert.deepEqual(s.auditTrail(),trail);
}
const op=remove('B2:E15',[1,3]);
function prepare(s) {
  s.apply(batch(matrix('A2',[
    ['a2','Key','Note','Part','Value','f2'],
    ['a3','Alpha','first',1,3,'f3'],
    ['a4','alpha','case',1,4,'f4'],
    ['a5','Alpha','precision',1,5,'f5'],
    ['a6','Alpha','rounded',1.004,6,'f6'],
    ['a7','Alpha','different formula',null,7,'f7'],
    ['a8','Alpha','other',null,8,'f8'],
    ['a9',null,'missing',null,9,'f9'],
    ['a10',null,'empty formula',null,10,'f10'],
    ['a11',' ','one space',null,11,'f11'],
    ['a12','Date','date 1',60,12,'f12'],
    ['a13','Date','date 2',60,13,'f13'],
    ['a14','Date','date formula',null,14,'f14'],
    ['a15','Alpha','other formula',null,15,'f15'],
  ]),formula('D3','2-1'),formula('D7','3-2'),formula('D8','1+1'),formula('B10','""'),
    formula('D14','120/2'),formula('D15','4/2'),formula('G1','SUM(E3:E15)'),set('C16','outside'),
    style('D5:D6','0.00'),style('D12','yyyy-mm-dd'),style('D13','dd/mm/yyyy'),style('D14','yyyy-mm-dd')));
}
function verify(s) {
  const expected=['first','precision','other','missing','one space','date 1','date 2'];
  assert.deepEqual(Array.from({length:7},(_,i)=>value(s,'C'+(3+i))),expected);
  assert.equal(value(s,'B2'),'Key');
  assert.equal(value(s,'C16'),'outside');
  assert.equal(display(s,'D3'),'1');
  assert.equal(display(s,'D4'),decimal.format(1));
  assert.equal(display(s,'D5'),'2');
  assert.equal(display(s,'D8'),'1900-02-29');
  assert.equal(display(s,'D9'),'29/02/1900');
  assert.equal(cell(s,'D3').formula.text,'2-1');
  assert.equal(cell(s,'D5').formula.text,'1+1');
  assert.equal(value(s,'G1'),61);
  for(let i=2;i<=15;i++) {
    assert.equal(value(s,'A'+i),'a'+i);
    assert.equal(value(s,'F'+i),'f'+i);
    if(i>=10)for(const col of 'BCDE')assert.equal(value(s,col+i),null,col+i);
  }
}
for (const p of [true,false]) {
  test('C-084 displayed multi-column keys, formulas, first row, header, outside values, undo, preview='+p,()=>{
    const s=blank(file,{preview:p});
    try {
      prepare(s);
      assert.ok(s.ast().numberFormatRanges.length);
      unchanged(s,()=>{
        const result=preview(s,op);
        assert.deepEqual([result.removed,result.retained],[6,7]);
        assert.deepEqual(result.groups.map(g=>g.rows),[[3,4,7],[5,6],[8,15],[9,10],[12,14]]);
        assert.equal(result.groups[1].values[1],decimal.format(1));
        assert.equal(preview(s,{...op,caseSensitive:true}).removed,5);
        assert.equal(preview(s,{...op,columns:undefined}).removed,0);
      });
      s.apply(op);
      inspect(s,p,doc=>{
        verify(doc);
        if(p) {
          const rows=doc.readWorkbookView({view:'grid',sheet:sheetId,rowStart:3,rowCount:7,columnStart:4,columnCount:1}).rows;
          const grid=new Map(rows.flatMap(r=>r.cells.map(c=>[c.ref,c.value])));
          assert.equal(grid.get('D4'),decimal.format(1));
          assert.equal(grid.get('D9'),'29/02/1900');
        }
      });
      assert.ok(s.undo());
      assert.equal(value(s,'C4'),'case');
      assert.equal(value(s,'G1'),117);
      assert.equal(display(s,'D5'),decimal.format(1));
      assert.equal(preview(s,op).removed,6);
      assert.ok(s.redo());
      verify(s);
    }finally{s.close()}
  });

  test('C-084 sparse rows, blank key, no header, shared string references and extent, preview='+p,()=>{
    const s=blank(file,{preview:p});
    try {
      s.apply(batch(shared('B3','same'),shared('B4','same'),shared('B8','tail'),set('C4','remove'),
        set('C8','last'),set('C6','blank duplicate')));
      const cmd=remove('B3:C8',[1],false);
      assert.deepEqual(preview(s,cmd).groups.map(g=>g.rows),[[3,4],[5,6,7]]);
      s.apply(cmd);
      inspect(s,p,(doc,parts)=>{
        assert.equal(value(doc,'B3'),'same');assert.equal(value(doc,'B4'),null);
        assert.equal(value(doc,'B5'),'tail');assert.equal(value(doc,'C5'),'last');
        assert.equal(value(doc,'C4'),null);
        assert.deepEqual(doc.ast().sharedStrings.map(i=>i.referenceCount),[1,1]);
        assert.deepEqual(model(doc).rows.map(r=>r.index),[3,5]);
        assert.equal(model(doc).dimension.reference,'B3:C5');
        if(parts)assert.match(strFromU8(parts['xl/sharedStrings.xml']),/\bcount="2"/u);
      });
      assert.ok(s.undo());assert.deepEqual(s.ast().sharedStrings.map(i=>i.referenceCount),[2,1]);
      assert.equal(value(s,'C8'),'last');
      assert.ok(s.redo());
      assert.equal(value(s,'C5'),'last');
    }finally{s.close()}
  });
}

test('C-084 type boundaries, spaces and separators, no-op and qualified formula translation',()=>{
  const s=blank(file);
  try{
    s.apply(batch({kind:'workbook.addSheet',name:'Other Data'},
      {kind:'sheet.setCell',sheet:'workbook:sheet:2',cell:'A1',value:4},
      matrix('B2',[[17,'a|b','first'],['17','a|b','identifier'],[17,'A|B','case'],['17|a','b','not a collision'],
        ['17 ','a|b','space'],[true,'z','boolean'],['TRUE','z','text'],[12,'z','last']]),
      formula('D9',"B9+'Other Data'!$A$1")));
    const cmd=remove('B2:D9',[1,2],false);
    assert.deepEqual(preview(s,cmd).groups.map(g=>g.rows),[[2,4]]);
    s.apply(cmd);
    inspect(s,true,doc=>{
      assert.deepEqual(Array.from({length:7},(_,i)=>value(doc,'D'+(i+2))),
        ['first','identifier','not a collision','space','boolean','text',16]);
      assert.equal(cell(doc,'D8').formula.text,"B8+'Other Data'!$A$1");
      assert.equal(value(doc,'D9'),null);
    });
    const revision=s.state().revision;
    s.apply(cmd);
    assert.equal(s.state().revision,revision);
    assert.equal(preview(s,remove('B2:D2',[1])).retained,0);
  }finally{s.close()}
});

test('C-084 conditional number formats, adjacent writes, calculation and repeated removal',()=>{
  const source=blank(file);
  let bytes;
  try{
    source.apply(batch(matrix('A1',[['Key','ID'],[1,'first'],[1,'precision'],[1,'merge'],[2,'last']]),
      {kind:'sheet.setConditionalFormattingRule',sheetId,type:'expression',priority:1,ranges:['A3'],
        formulas:['A3>0'],format:{bold:true}},formula('C1','SUM(A2:A5)')));
    const parts=unzipSync(source.serialize()),path='xl/styles.xml';
    const xml=strFromU8(parts[path]);
    const changed=xml.replace(/<\/(\w+:)?dxf>/u,(_,prefix='')=>
      '<'+prefix+'numFmt numFmtId="164" formatCode="0.00"/></'+prefix+'dxf>');
    assert.notEqual(xml,changed);
    parts[path]=Buffer.from(changed);
    bytes=Buffer.from(zipSync(parts));
  }finally{source.close()}
  const s=open(file,bytes);
  try{
    const cmd=remove('A1:B5',[1]);
    assert.deepEqual(preview(s,cmd).groups.map(g=>g.rows),[[2,4]]);
    s.apply(cmd);
    assert.equal(value(s,'B4'),'last');
    s.apply(batch(set('A4',1),remove('A1:B4',[1])));
    inspect(s,true,doc=>{
      assert.equal(value(doc,'B2'),'first');assert.equal(value(doc,'B3'),'precision');
      assert.equal(display(doc,'A3'),decimal.format(1));
      assert.equal(value(doc,'B4'),null);
      assert.equal(value(doc,'C1'),2);
    });
  }finally{s.close()}
});

test('C-084 reject invalid keys, outlines, subtotals, merges and stale manual results before touching records',()=>{
  const s=blank(file);
  try{
    s.apply(matrix('B2',[['Key','ID'],[1,'first'],[1,'second'],[2,'last']]));
    const cmd=remove('B2:C5',[1]);
    const reject=(command,expected)=>unchanged(s,()=>{
      assert.throws(()=>preview(s,command),expected);
      assert.throws(()=>s.apply(command),expected);
    });
    for(const columns of [[],[0],[1,1],[3],[1.5],['1']])reject({...cmd,columns},/duplicate columns/u);
    s.apply({kind:'sheet.setRowProperties',sheetId,row:4,outlineLevel:1});
    reject(cmd,{code:'XLSX_OUTLINED_DATA'});assert.ok(s.undo());
    s.apply(formula('C5','SUBTOTAL(9,B3:B4)'));
    reject(cmd,{code:'XLSX_OUTLINED_DATA'});assert.ok(s.undo());
    s.apply(formula('C5','"SUBTOTAL("'));
    assert.equal(preview(s,cmd).removed,1);assert.ok(s.undo());
    s.apply({kind:'sheet.mergeCells',sheetId,range:'C4:C5',discardCoveredContent:true});
    reject(cmd,/merged cells/u);assert.ok(s.undo());
    s.apply(batch(set('D1',0),formula('B4','D1+1')));
    assert.equal(preview(s,cmd).removed,1);
    s.apply({kind:'workbook.setCalculation',mode:'manual'});
    s.apply(set('D1',5));
    reject(cmd,{code:'XLSX_VALUE_UNAVAILABLE'});
    s.apply({kind:'workbook.recalculate'});
    assert.equal(preview(s,cmd).removed,0);
  }finally{s.close()}
});

test('C-084 same-key records in a batch observe current results and retain earlier styles in both OOXML dialects',()=>{
  for(const conformance of ['strict','transitional']){
    const s=blank(file,{preview:false});
    try{
      s.apply(batch(matrix('A1',[['Key','Payload'],[1,1],[2,2],[1,3],[1,4]]),
        set('D1',2),formula('A3','D1+1')));
      s.apply({kind:'document.setConformance',conformance});
      s.apply(batch(set('D1',0),style('A4','0.00'),remove('A1:B5',[1])));
      inspect(s,false,doc=>{
        assert.equal(doc.ast().workbook.conformance,conformance);
        assert.equal(display(doc,'A2'),'1');
        assert.equal(display(doc,'A3'),decimal.format(1));
        assert.equal(value(doc,'B3'),3);assert.equal(value(doc,'B4'),null);
      });
      assert.ok(s.undo());assert.equal(value(s,'A3'),3);
      assert.equal(value(s,'D1'),2);assert.equal(display(s,'A4'),'1');
    }finally{s.close()}
  }
});

test('C-084 archive adapter retains formulas and styled cells with the same AST planner',async()=>{
  const {applyXlsxRemoveDuplicatesEdit}=await load('spreadsheet/dataToolsEditor');
  const s=blank(file);
  try{
    prepare(s);
    const parts=new Map(Object.entries(unzipSync(s.serialize())));
    applyXlsxRemoveDuplicatesEdit(parts,op);
    const doc=open(file,Buffer.from(zipSync(Object.fromEntries(parts))));
    try{
      doc.apply({kind:'workbook.recalculate'});
      verify(doc);
    }finally{doc.close()}
  }finally{s.close()}
});

if(process.env.XLSX_TEST_CHROME)test('C-084 browser key selection, no-key cancellation, case switch, headers and submit',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-data-tools',async function run(){
    try{
      const check=(ok,why)=>{if(!ok)throw Error(why)};
      const anchor=document.createElement('button');
      document.body.append(anchor);
      let dialog,command,last,release;
      const app={language:'zh-CN',tr:key=>key,popups:{
        open:(_,el)=>{dialog=el;document.body.append(el)},close:()=>dialog.remove(),
      }};
      const read=async input=>{
        last=input;
        const columns=input.columns??[1,2,3,4];
        if(columns.join(',')==='3')await new Promise(resolve=>{release=resolve});
        return {columns,headers:['Key','Note','Part','Value'],retained:7,removed:6,
          groups:[{values:['Alpha','1.00'],rows:[5,6]}]};
      };
      tools.openSheetDataTool(app,anchor,'remove','workbook:sheet:1','B2:E15',read,
        async input=>{command=input},()=>{},()=>{});
      const tick=()=>new Promise(resolve=>setTimeout(resolve,0));
      const box=i=>dialog.querySelector('[data-data-key-column="'+i+'"]');
      const submit=dialog.querySelector('[type="submit"]');
      await tick();
      check(last.view==='duplicateRows'&&last.hasHeader&&dialog.textContent.includes('B · Key'),'header');
      box(2).click();await tick();box(4).click();await tick();
      check(last.columns.join(',')==='1,3'&&dialog.textContent.includes('1.00'),'formatted multi-key preview');
      box(1).click();box(3).click();release();await tick();
      check(submit.disabled&&!dialog.querySelector('input[data-data-key-column]:checked')&&
        dialog.textContent.includes('至少一列'),'stale preview revived empty keys');
      box(1).click();await tick();box(3).click();await tick();
      const toggle=caption=>Array.from(dialog.querySelectorAll('label')).find(i=>i.textContent===caption).querySelector('input').click();
      toggle('区分大小写');await tick();
      toggle('数据包含表头');await tick();
      check(!last.hasHeader&&last.caseSensitive&&!dialog.textContent.includes('B · Key'),'options');
      submit.click();await tick();
      check(command.kind==='sheet.removeDuplicates'&&command.sheetId==='workbook:sheet:1'&&
        command.range==='B2:E15'&&command.columns.join(',')==='1,3'&&!command.hasHeader&&
        command.caseSensitive&&!dialog.isConnected,'submit');
      document.body.innerText='UI_OK';
    }catch(error){document.body.innerText='UI_ERROR '+error.stack}
  });
});

if(process.env.MOKREW_XLSX_AGENT_TEST)test('C-084 Agent reads unsaved formats, removes duplicates, saves and reopens',async()=>{
  const {RunningTree}=await import(pathToFileURL(resolve(runtime,'../../../../tree/dist/startup.js')).href);
  const {mkdirSync,mkdtempSync,realpathSync,rmSync,writeFileSync}=await import('node:fs');
  const {tmpdir}=await import('node:os');
  const temp=realpathSync(mkdtempSync(resolve(tmpdir(),'mokrew-duplicates-agent-')));
  const old=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=resolve(temp,'home');
  let tree;
  try{
    const project=resolve(temp,'project'),path=resolve(project,file);
    mkdirSync(project);
    const s=blank(file);
    try{
      prepare(s);
      s.apply(style('D5:D6','General'));
      writeFileSync(path,s.serialize());
    }finally{s.close()}
    tree=new RunningTree(resolve(temp,'runtime'));
    const {id:workspace}=await tree.dispatch('workspace.add',{name:'Duplicates',path:project});
    const openFile=()=>tree.dispatch('document.open',{workspace,path});
    let {id}=await openFile();
    const tool=async(name,input)=>{
      let result=await tree.dispatch('tool.invoke',{workspace,name,input:{id,...input}});
      if(result.detailResource)result=JSON.parse(tree.resources.bytes(result.detailResource).toString());
      if(!result.ok)throw Error(result.text);
      return JSON.parse(result.text);
    };
    const read=async cell=>tool('document_read',{xlsx:{scope:'cell',sheetId,cell}});
    const edit=async command=>tool('document_edit',{revision:(await read('D5')).document.revision,command});
    assert.equal((await read('D5')).content.xlsx.cell.formattedValue,'1');
    await edit(style('D5:D6','0.00'));
    const before=await read('D5');
    assert.equal(before.content.xlsx.cell.formattedValue,decimal.format(1));
    await assert.rejects(edit({...op,columns:[1,1]}),/duplicate columns|列/u);
    assert.equal((await read('D5')).document.revision,before.document.revision);
    await edit(op);
    assert.equal((await read('D4')).content.xlsx.cell.formattedValue,decimal.format(1));
    assert.equal((await read('C4')).content.xlsx.cell.value,'precision');
    assert.equal((await read('G1')).content.xlsx.cell.value,61);
    await tool('document_save',{});
    await tree.dispatch('document.discard',{id});
    ({id}=await openFile());
    assert.equal((await read('D4')).content.xlsx.cell.formattedValue,decimal.format(1));
    const disk=open(file,readFileSync(path),{preview:false});
    try{verify(disk)}finally{disk.close()}
  }finally{
    if(tree)await tree.close();
    if(old===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=old;
    rmSync(temp,{recursive:true,force:true,maxRetries:3});
  }
});

test('C-084 header equals first row, case-sensitive deletion, pending style with no duplicates and rollback',()=>{
  const s=blank(file);
  try{
    s.apply(batch(matrix('A1',[['Key','Header'],['Key','first'],['key','second'],['Key','third']]),
      matrix('D1',[[1],[1]]),style('D2','0.00')));
    const cmd=remove('A1:B4',[1]);
    const compare=remove('D1:D2',[1],false);
    unchanged(s,()=>{
      assert.equal(preview(s,compare).removed,0);
      s.apply(compare);
    });
    unchanged(s,()=>{
      assert.throws(()=>s.apply(batch(set('A2','Changed'),style('B2','@'),{...cmd,columns:[1,1]})),/duplicate columns/u);
    });
    s.apply({...cmd,caseSensitive:true});
    inspect(s,true,doc=>{
      assert.deepEqual([1,2,3,4].map(i=>value(doc,'B'+i)),['Header','first','second',null]);
      assert.equal(display(doc,'D2'),decimal.format(1));
    });
    assert.ok(s.undo());
    s.apply(cmd);
    inspect(s,true,doc=>assert.deepEqual([1,2,3,4].map(i=>value(doc,'B'+i)),['Header','first',null,null]));
  }finally{s.close()}
});

test('C-084 imported formula cache must match the active revision before deletion',()=>{
  const source=blank(file);
  let bytes;
  try{
    source.apply(batch(matrix('A1',[['Key','Row'],[1,'first'],[null,'keep']]),formula('A3','4-2')));
    const parts=unzipSync(source.serialize()),path='xl/worksheets/sheet1.xml';
    const xml=strFromU8(parts[path]);
    const changed=xml.replace('4-2','3-2');
    assert.notEqual(xml,changed);
    parts[path]=Buffer.from(changed);
    bytes=Buffer.from(zipSync(parts));
  }finally{source.close()}
  const s=open(file,bytes);
  try{
    const cmd=remove('A1:B3',[1]);
    unchanged(s,()=>{
      assert.throws(()=>preview(s,cmd),{code:'XLSX_VALUE_UNAVAILABLE',reason:'stale-cache'});
      assert.throws(()=>s.apply(cmd),{code:'XLSX_VALUE_UNAVAILABLE',reason:'stale-cache'});
    });
    s.apply({kind:'workbook.recalculate'});
    assert.equal(preview(s,cmd).removed,1);
    s.apply(cmd);
    inspect(s,true,doc=>assert.deepEqual([value(doc,'B2'),value(doc,'B3')],['first',null]));
  }finally{s.close()}
});

test('C-084 overlapping pending rectangles preserve both sides and the header without editing the source tree',()=>{
  const s=blank(file);
  try{
    s.apply(batch(matrix('A1',[
      [1,2,3,4],[1,5,20,4],[1,5,30,4],[1,6,40,4],[1,6,50,4],[1,8,60,4],[1,9,70,4],
    ]),style('A1:D7','0.00'),style('A4:D5','0%'),style('C4','0.0%'),style('B6:C6','0%')));
    const origin=s.ast().source;
    const formats=s.ast().numberFormatRanges;
    const revision=s.state().revision;
    s.apply(remove('B1:C6',[1]));
    assert.equal(s.ast().source,origin);
    assert.equal(s.state().revision,revision+1);
    inspect(s,true,doc=>{
      assert.equal(display(doc,'A4'),'100%');assert.equal(display(doc,'D5'),'400%');
      assert.equal(display(doc,'A6'),decimal.format(1));assert.equal(display(doc,'D6'),decimal.format(4));
      assert.equal(display(doc,'B1'),decimal.format(2));assert.equal(display(doc,'C1'),decimal.format(3));
      assert.equal(display(doc,'B2'),decimal.format(5));assert.equal(display(doc,'C2'),decimal.format(20));
      assert.equal(display(doc,'B3'),'600%');
      const one=new Intl.NumberFormat(undefined,{minimumFractionDigits:1,useGrouping:false});
      assert.equal(display(doc,'C3'),one.format(4000)+'%');
      assert.equal(display(doc,'B4'),'800%');assert.equal(display(doc,'C4'),'6000%');
      assert.equal(display(doc,'B5'),'');assert.equal(display(doc,'C6'),'');
      assert.equal(display(doc,'C7'),decimal.format(70));
      const styleAt=cell=>doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'details',sheetId,cell}}).xlsx.numberFormat;
      assert.equal(styleAt('B5'),'0%');assert.equal(styleAt('C6'),'0%');
    });
    assert.ok(s.undo());
    assert.deepEqual(s.ast().numberFormatRanges,formats);
    assert.equal(value(s,'C5'),50);
  }finally{s.close()}
});
