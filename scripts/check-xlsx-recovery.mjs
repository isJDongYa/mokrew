import fsMutable from 'node:fs';
import {syncBuiltinESMExports} from 'node:module';
import {createXlsxDocumentSession,createXlsxDocumentSessionWithPassword} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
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
const localPassword='local-roundtrip-only';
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
  },{...fs,atomicWrite,atomicWriteNew},store.vault,()=>native,()=>context);
  const read=async id=>(await (await tools.get('document_read').prepare({id,xlsx:{scope:'cell',sheetId:sheet,cell:'B4'}},context)).execute()).value;
  return {path,context,store,docs,read,native,close:async()=>{await docs.close();store.close();}};
}

if(process.env.MOKREW_CRASH_CHILD==='1'){
  const {docs,path,context,native}=initialize(process.argv[3]);
  const encrypted=process.env.MOKREW_SAVE_VARIANT==='protected-copy';
  const target=encrypted?join(process.argv[3],'copy.xlsx'):path;
  const {id}=await docs.open({path,...(encrypted?{password:localPassword}:{})},context);
  await docs.mode(id,true);
  await docs.command(id,{command:{kind:'document.batch',commands:[
    {kind:'sheet.setCell',sheet,cell:'B4',value:71},{kind:'sheet.setCell',sheet,cell:'B5',value:72},
  ]}});
  const stage=process.env.MOKREW_SAVE_STAGE;
  if(stage){
    // Intercept the real child process only. Its profile and workbook are private.
    const action=encrypted?'linkSync':'renameSync';
    const rename=fsMutable[action];
    fsMutable[action]=(from,to)=>{
      if(to===target && stage==='staged'){
        assert.ok(fs.statSync(from).size);
        process.exit(72);
      }
      rename(from,to);
      if(to===target && stage==='replaced')process.exit(72);
    };
    syncBuiltinESMExports();
    const serialize=native.serialize.bind(native);
    native.serialize=async(...args)=>{
      const bytes=await serialize(...args);
      if(stage==='compiled')process.exit(72);
      return bytes;
    };
    const ack=native.saved.bind(native);
    native.saved=(...args)=>{
      if(stage==='recorded')process.exit(72);
      ack(...args);
      if(stage==='accepted')process.exit(72);
    };
    // Save As switches file identity. Its acknowledgement is the first
    // successful read from the new path, not saved() on the old engine.
    if(encrypted){
      const recover=docs.recoverSave.bind(docs);
      docs.recoverSave=entry=>{
        const result=recover(entry);
        if(stage==='recorded' && result.path===target)process.exit(72);
        return result;
      };
    }
    await docs.save(id,target);
    if(encrypted && stage==='accepted'){
      const projected=await (await docs.engine(docs.get(id))).project(id,{
        view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell:'B4'}});
      assert.equal(projected.xlsx.cell.value,71);
      process.exit(72);
    }
    throw new Error('Missing interruption '+stage);
  }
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

for(const stage of ['compiled','staged','replaced','recorded','accepted']){
  test('K2-052 restart across physical save boundary · '+stage,async t=>{
    const dir=fs.mkdtempSync(join(tmpdir(),'mokrew-xlsx-save-'));
    t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
    const file=join(dir,'work.xlsx');
    fs.copyFileSync(sample,file);
    const child=spawnSync(process.execPath,[process.argv[1],process.argv[2]??'../../test_echo_code/test1',dir],{
      encoding:'utf8',env:{...process.env,MOKREW_CRASH_CHILD:'1',MOKREW_SAVE_STAGE:stage}});
    assert.equal(child.status,72,child.stderr);
    const published=!['compiled','staged'].includes(stage);
    const bytes=fs.readFileSync(file);
    const disk=createXlsxDocumentSession('check.xlsx',bytes);
    try{
      const cell=disk.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell:'B4'}});
      assert.equal(cell.xlsx.cell.value,published?71:12);
      if(!published)assert.deepEqual(bytes,fs.readFileSync(sample));
    }finally{disk.close()}
    const app=initialize(dir);
    try {
      app.docs.recover();
      const [{id,pending}]=app.store.read().documents;
      assert.equal(pending,undefined);
      const restored=await app.read(id);
      assert.equal(restored.content.xlsx.cell.value,71);
      assert.equal(restored.content.xlsx.origin.dirty,!published);
      if(!published)await app.docs.save(id);
      assert.equal((await app.read(id)).content.xlsx.origin.dirty,false);
    }finally{await app.close()}
  });
}

for(const variant of ['protected-copy','external'])for(const stage of ['compiled','staged','replaced','recorded','accepted']){
  test('K2-052 independent restart · '+variant+' · '+stage,async t=>{
    const dir=fs.mkdtempSync(join(tmpdir(),'mokrew-xlsx-identity-'));
    t.after(()=>fs.rmSync(dir,{recursive:true,force:true}));
    const file=join(dir,'work.xlsx'), copy=join(dir,'copy.xlsx'), conflict=join(dir,'conflict.xlsx');
    const encrypted=variant==='protected-copy';
    const book=createXlsxDocumentSession('work.xlsx',fs.readFileSync(sample));
    const original=encrypted?Buffer.from(book.serializeEncrypted({password:localPassword})):fs.readFileSync(sample);
    fs.writeFileSync(file,original);
    const child=spawnSync(process.execPath,[process.argv[1],process.argv[2]??'../../test_echo_code/test1',dir],{
      encoding:'utf8',env:{...process.env,MOKREW_CRASH_CHILD:'1',MOKREW_SAVE_STAGE:stage,MOKREW_SAVE_VARIANT:variant}});
    assert.equal(child.status,72,child.stderr);
    const published=!['compiled','staged'].includes(stage);
    const acknowledged=['recorded','accepted'].includes(stage);
    const external=()=>{
      book.apply({kind:'sheet.setCell',sheet,cell:'B4',value:136});
      return Buffer.from(book.serialize());
    };
    if(encrypted){
      assert.deepEqual(fs.readFileSync(file),original);
      assert.equal(fs.existsSync(copy),published);
    } else fs.writeFileSync(file,external());
    const app=initialize(dir);
    let retries=0;
    try {
      app.docs.recover();
      const [record]=app.store.read().documents;
      const {id,pending,path}=record;
      assert.equal(pending,undefined);
      assert.equal(path,encrypted&&published?copy:file);
      if(encrypted){
        const vault=join(app.store.paths.credentials,'entries');
        assert.deepEqual(record.history,[]);
        assert.ok(record.password);
        assert.equal(!!record.protectedHistory,!published);
        assert.equal(fs.readdirSync(vault).length,published?1:2);
        const saved=await app.read(id);
        assert.equal(saved.content.xlsx.cell.value,71);
        assert.equal(saved.content.xlsx.origin.dirty,!published);
        if(!published){retries++;await app.docs.save(id,copy)}
        assert.equal(retries,Number(!published));
        const data=fs.readFileSync(copy);
        assert.equal(data.subarray(0,8).toString('hex'),'d0cf11e0a1b11ae1');
        assert.deepEqual(fs.readFileSync(file),original);
        for(const name of fs.readdirSync(dir).filter(n=>n.endsWith('.tmp')))
          assert.equal(fs.readFileSync(join(dir,name)).subarray(0,8).toString('hex'),'d0cf11e0a1b11ae1');
        await app.docs.discard(id);
        assert.equal(fs.readdirSync(vault).length,0);
        const other=initializeReader(copy,data);
        assert.equal(await other,71);
      } else {
        const externalBytes=fs.readFileSync(file);
        const restored=await app.read(id);
        assert.equal(restored.content.xlsx.origin.dirty,!acknowledged);
        if(!acknowledged){
          assert.equal(restored.content.xlsx.cell.value,71);
          await assert.rejects(app.docs.save(id),/外部修改/u);
          assert.deepEqual(fs.readFileSync(file),externalBytes);
          retries++;
          await app.docs.save(id,conflict);
          assert.equal(app.docs.get(id).path,conflict);
          assert.equal((await app.read(id)).content.xlsx.origin.dirty,false);
          assert.equal(await initializeReader(conflict,fs.readFileSync(conflict),false),71);
        } else {
          assert.equal(restored.content.xlsx.cell.value,136);
          assert.equal(record.cursor,0);
        }
        assert.equal(retries,Number(!acknowledged));
        assert.deepEqual(fs.readFileSync(file),externalBytes);
      }
    }finally{book.close();await app.close()}
  });
}
async function initializeReader(path,bytes,encrypted=true){
  const doc=encrypted?await createXlsxDocumentSessionWithPassword(path,bytes,{password:localPassword}):createXlsxDocumentSession(path,bytes);
  try{return doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell:'B4'}}).xlsx.cell.value}
  finally{doc.close()}
}
