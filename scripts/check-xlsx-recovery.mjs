import {spawnSync} from 'node:child_process';
import assert from 'node:assert/strict';
import * as fs from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {Documents} from '../dist/tree/node_modules/@mokrew/growth.documents/dist/documents.js';
import {create} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/format.js';
import {Store,atomicWrite,atomicWriteNew} from '../dist/tree/node_modules/@mokrew/storage/dist/index.js';
const sample=join(resolve(process.argv[2]??'../../test_echo_code/test1'),'__echoink_document_fixtures__/xlsx/xlsx-05-formula-references-and-errors.xlsx');
const sheet='workbook:sheet:2';
function initialize(dir) {
  const store=new Store(join(dir,'profile'));
  const tools=new Map(),native=create();
  const path=join(dir,'work.xlsx');
  const context={session:{id:'local',workspaceId:'xlsx-test',turns:[]},signal:new AbortController().signal};
  const docs=new Documents(store,{},{
    path:(_,target)=>{assert.equal(target,path);return path;},
    register:tool=>tools.set(tool.name,tool),
    plan:(_,retry,execute)=>({execute}),
  },{...fs,atomicWrite,atomicWriteNew},{},()=>native,()=>context);
  const read=async id=>(await (await tools.get('document_read').prepare({id,xlsx:{scope:'cell',sheetId:sheet,cell:'B4'}},context)).execute()).value;
  return {path,context,store,docs,read,close:async()=>{await docs.close();store.close();}};
}

if(process.env.MOKREW_CRASH_CHILD==='1'){
  const {docs,path,context}=initialize(process.argv[3]);
  const {id}=await docs.open({path},context);
  await docs.mode(id,true);
  await docs.command(id,{command:{kind:'document.batch',commands:[
    {kind:'sheet.setCell',sheet,cell:'B4',value:71},{kind:'sheet.setCell',sheet,cell:'B5',value:72},
  ]}});
  // Exit before close, save or cleanup. Only the child owns this temporary store.
  process.exit(71);
}
for(const mode of ['resume','history','baseline'])test('K117 K127 K130 independent restart after abrupt process exit · '+mode,async t=>{
  const dir=fs.mkdtempSync(join(tmpdir(),'mokrew-xlsx-recovery-'));
  t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
  const file=join(dir,'work.xlsx');
  fs.copyFileSync(sample,file);
  const result=spawnSync(process.execPath,[process.argv[1],process.argv[2]??'../../test_echo_code/test1',dir],
    {encoding:'utf8',env:{...process.env,MOKREW_CRASH_CHILD:'1'}});
  assert.equal(result.status,71,result.stderr);
  assert.deepEqual(fs.readFileSync(file),fs.readFileSync(sample));
  const restart=initialize(dir);
  try {
    const {docs,read,store}=restart;
    const [{id,recoveryBase}]=store.read().documents;
    assert.ok(recoveryBase);
    if(mode==='baseline')fs.appendFileSync(join(docs.folder,recoveryBase),'bad');
    if(mode==='history')store.write(data=>{data.documents[0].history[0].commands[0].value=999;});
    docs.recover();
    if(mode==='resume'){
      const snapshot=await read(id);
      assert.equal(snapshot.content.xlsx.cell.value,71);
      assert.equal(snapshot.content.xlsx.origin.dirty,true);
      await docs.command(id,{direction:'undo',revision:snapshot.document.revision});
      assert.equal((await read(id)).content.xlsx.cell.value,12);
     }else await assert.rejects(read(id),error=>{
      const expected=mode==='baseline'?'XLSX_RECOVERY_BASE':'XLSX_RECOVERY_HISTORY';
      assert.equal(error.cause.code,expected);
      assert.equal(error.result.value.error.code,expected);
      return true;
    });
    assert.deepEqual(fs.readFileSync(file),fs.readFileSync(sample));
  }finally {await restart.close();}
});
