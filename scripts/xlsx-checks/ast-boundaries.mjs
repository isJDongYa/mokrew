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
import { installed, packageFile, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('xlsx', 'ast-boundaries');
import { pathToFileURL } from 'node:url';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { join } from 'node:path';
import { test } from 'node:test';
const { readWorkbookAst } = await installed('growth.documents/dist/xlsx-read.js');

const root = checkFiles.fixtures;
const file='xlsx-05-formula-references-and-errors.xlsx';
const bytes=readFileSync(join(root,file));
const base=pathToFileURL(packageFile('growth.document.xlsx/dist') + '/');
const guarded = [
  'parseXlsxWorkbookAst','compileXlsxArchive','materializeXlsxWorkbookAst',
  'writeXlsxWorkbookChanges','writeXlsxPartTree','readWorkbookView','xlsxXmlPartBytes','serializeXlsxXmlTree',
  'readXlsxAgentView','readXlsxAgentSelection','applyXlsxTransaction','compatibilityPage','sheetDependencies',
];
const instrumented = new Set();
const trace = [];
let phase = 'open';
let action = '';

// Instrument only this test process's built runtime. No production switch,
// disk patch, mocked workbook or replacement parser is involved.
globalThis.traceXlsxBoundary = name => {
  trace.push([phase,action,name]);
  if (phase === 'read' && !['readXlsxAgentView','readXlsxAgentSelection','compatibilityPage','sheetDependencies'].includes(name) ||
      phase === 'edit' && name !== 'applyXlsxTransaction' ||
      phase === 'derive' && !['readWorkbookView','writeXlsxPartTree'].includes(name)) {
    throw new Error([phase,action,name].join(' / '));
  }
};
const hook=registerHooks({
  load(url,context,next) {
    const loaded=next(url,context);
    if (!url.includes('/engine/xlsxRuntime/') || loaded.format!=='module') return loaded;
    let src=Buffer.from(loaded.source).toString();
    for (const name of guarded) {
      const prefix='export function '+name+'(';
      if (!src.includes(prefix)) continue;
      instrumented.add(name);
      src=src.replace(prefix,'function original_'+name+'(')+
        '\nexport function '+name+'(...args) {globalThis.traceXlsxBoundary("'+name+'"); return original_'+name+'(...args)}\n';
    }
    return {...loaded,source:src};
  },
});
const {create} = await import(new URL('format.js',base));
const format = create();
const source={id:'boundary',name:file,path:join(root,file),bytes,history:[],cursor:0,cleanCursor:0,version:'test',revision:0};
const first='workbook:sheet:1',second='workbook:sheet:2';

test('XLSX-K-006/007/009/151 reads and domain edits cannot reparse, render or emit compiled parts',async t=>{
  t.after(()=>{hook.deregister();format.close(source.id);delete globalThis.traceXlsxBoundary});
  await format.open(source);
  assert.deepEqual([...instrumented].sort(),[...guarded].sort());
  const read=async args=>{
    action=args.xlsx?.scope ?? 'default';
    const at=trace.length;
    const result=await readWorkbookAst(args,source,request=>format.project(source.id,request));
    // The change journal lives inside the active session and reads no document contents.
    if (action==='changeLog') {
      assert.deepEqual(trace.slice(at),[]);
      assert.equal(result.xlsx.scope,action);
      assert.equal(result.xlsx.gap,false);
    } else {
      const reader=action==='compatibility'?'compatibilityPage':
        action==='dependencies'&&!args.xlsx.cell?'sheetDependencies':'readXlsxAgentView';
      assert.deepEqual(trace.slice(at),[['read',action,reader]]);
    }
    return result.xlsx;
  };
  phase='read';
  assert.equal((await read({})).items[1].id,second);
  await assert.rejects(read({sheet:second}), /xlsx/u);
  assert.equal((await read({xlsx:{scope:'sheet',sheetId:second}})).sheet.id,second);
  for (const xlsx of [
    {scope:'overview'},{scope:'sheet',sheetId:first},{scope:'range',sheetId:first,range:'B:C'},
    {scope:'cell',sheetId:first,cell:'C4'},{scope:'search',query:'SUM',target:'formula'},
    {scope:'names'},{scope:'tables',sheetId:first},{scope:'objects',sheetId:second},
    {scope:'compatibility'},{scope:'dependencies',sheetId:first},{scope:'dependencies',sheetId:first,cell:'C4'},
    {scope:'changeLog',since:0},
    {scope:'calculation',sheetId:first,cell:'C4'},
    {scope:'extensions'},{scope:'diagnostics'},{scope:'package'},{scope:'package',part:'xl/workbook.xml'},
  ]) await read({xlsx});
  await assert.rejects(read({view:'workbench'}),/AST/u);
  phase='edit';
  const commands=[
    {kind:'sheet.setCell',sheet:second,cell:'B4',value:0},
    {kind:'sheet.setCell',sheet:first,cell:'J3',value:null,formula:{kind:'normal',text:'Inputs!B4+10'}},
    {kind:'sheet.insertRows',sheetId:second,beforeRow:5,count:3},
    {kind:'sheet.setRange',sheet:second,startCell:'B5',values:[[1],[2],[3]]},
    {kind:'sheet.setHyperlink',sheetId:first,range:'J4',location:'Inputs!B8'},
    {kind:'sheet.setHyperlink',sheetId:first,range:'J5',target:'https://example.com/book'},
    {kind:'workbook.renameSheet',sheetId:second,name:'Data Notes'},
    {kind:'sheet.setRange',sheet:first,startCell:'L2',values:[[1,'keep'],[1,'drop'],[1,'different display']]},
    {kind:'sheet.setRangeStyle',sheetId:first,range:'L4',style:{numberFormat:'0.00'}},
    {kind:'sheet.removeDuplicates',sheetId:first,range:'L2:M4',columns:[1],hasHeader:false},
    {kind:'sheet.setRange',sheet:first,startCell:'P1',values:[['Key','Amount'],['a',2],['a',4],['b',5]]},
    {kind:'sheet.categorizedSubtotal',sheetId:first,range:'P1:Q4',groupColumn:1,columns:[2],destination:'S24',operation:'SUM'},
    {kind:'sheet.consolidateRanges',sheetId:first,destination:'U2',operation:'SUM',
      sources:[{sheetId:first,range:'Q2'},{sheetId:first,range:'Q3'}]},
    {kind:'sheet.setCell',sheet:first,cell:'W1',value:'"East,1",002'},
    {kind:'sheet.textToColumns',sheetId:first,range:'W1',destination:'X1',delimiter:',',qualifier:'"',columns:['text','auto']},
  ];
  action='preflight';
  await format.project(source.id,{view:'validateInput',command:commands[0]});
  for (const command of commands) {
    action=command.kind;
    const at=trace.length;
    assert.equal(format.apply(source.id,command).changed,true);
    assert.deepEqual(trace.slice(at),[['edit',action,'applyXlsxTransaction']]);
    source.revision++;source.cursor++;
  }
  action='undo';
  assert.equal(format.undo(source.id),true);
  action='redo';
  assert.equal(format.redo(source.id),true);
  action='recalculate';
  format.apply(source.id,{kind:'workbook.recalculate'});
  action='intentional edit compile';
  await assert.rejects(format.serialize(source.id,false),/edit \/ intentional edit compile \/ compileXlsxArchive/);
  phase='read';
  const {cell}=await read({xlsx:{scope:'cell',sheetId:first,cell:'C4'}});
  assert.equal(cell.formula.text,"SUM('Data Notes'!B4:B9)");
  assert.equal(cell.value,49);
  action='selected ranges';
  const result=await format.project(source.id,{view:'selection-reference',sheet:first,ranges:['C4'],materialize:true});
  assert.equal(result.text,'49');
  assert.equal(trace.at(-1).at(-1),'readXlsxAgentSelection');
  // The injected failure proves the guard really catches a forbidden call.
  action='intentional compile';
  await assert.rejects(format.serialize(source.id,false),/read \/ intentional compile \/ compileXlsxArchive/);
  phase='compile';
  action='explicit save';
  const out=await format.serialize(source.id,false);
  assert.ok(trace.some(([phase,,name])=>phase==='compile' && name==='writeXlsxPartTree'));
  assert.deepEqual(readFileSync(source.path),bytes);
  phase='open';
  const cleanId='independent';
  await format.open({...source,id:cleanId,bytes:out,cursor:0,cleanCursor:0});
  phase='read';
  action='reopened cell';
  const check=await format.project(cleanId,{view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:first,cell:'C4'}});
  assert.equal(check.xlsx.cell.value,49);
  action='reopened duplicate rows';
  const record=await format.project(cleanId,{view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:first,cell:'M3'}});
  assert.equal(record.xlsx.cell.value,'different display');
  action='reopened reports and split fields';
  for(const [cell,expected] of [['T27',6],['T30',11],['U2',6],['X1','East,1'],['Y1','002']]){
    const result=await format.project(cleanId,{view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:first,cell}});
    assert.equal(result.xlsx.cell.value,expected);
  }
  format.close(cleanId);
  phase='open';
  const {createEmptyXlsxDocumentSession}=await import(new URL('engine/xlsxRuntime/session.js',base));
  const book=createEmptyXlsxDocumentSession('output.xlsx',{preview:false});
  try{
    book.apply({kind:'sheet.setCell',sheet:first,cell:'A2',value:'printed'});
    phase='derive';action='C-113 deferred print and delimited output';
    const expected=book.state();
    const page=book.readWorkbookView({view:'print',sheet:first,page:1,expected});
    assert.equal(page.cells.flatMap(row=>row.cells).find(c=>c.ref==='A2').value,'printed');
    assert.equal(book.exportDelimited({sheetId:first,range:'A2',expected}).bytes.toString(),'"printed"\r\n');
  }finally{book.close()}
  t.diagnostic(JSON.stringify(trace.filter(([phase])=>phase==='edit'||phase==='read'||phase==='derive')));
});
