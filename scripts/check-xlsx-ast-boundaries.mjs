import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { readWorkbookAst } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/xlsx-read.js';

const root = join(resolve(process.argv[2] ?? '../../test_echo_code/test1'),'__echoink_document_fixtures__','xlsx');
const file='xlsx-05-formula-references-and-errors.xlsx';
const bytes=readFileSync(join(root,file));
const base=new URL('../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/',import.meta.url);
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
      phase === 'edit' && name !== 'applyXlsxTransaction') {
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
    action=args.xlsx?.scope ?? (args.sheet ? 'legacy sheet' : 'default');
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
  assert.equal((await read({sheet:second})).sheet.id,second);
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
  format.close(cleanId);
  t.diagnostic(JSON.stringify(trace.filter(([phase])=>phase==='edit'||phase==='read')));
});
