import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL,fileURLToPath} from 'node:url';

const fixture='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

async function child(raw) {
  const {root,workspace,id,phase}=JSON.parse(raw);
  const began=performance.now();
  let firstReadMs;
  const runtime=new RunningTree(join(root,'state'));
  const owner=runtime.tree.startById('mokrew.documents');
  const document=state=>state.documents.find(entry=>entry.id===id);
  const current=()=>document(owner.store.read());
  const replace=fn=>owner.store.write(state=>{fn(document(state))});
  const invoke=(name,args={})=>runtime.dispatch(name,{workspace,id,...args});
  const read=async()=>{
    let reply=await runtime.dispatch('tool.invoke',{workspace,name:'document_read',input:{id,pdf:{scope:'text'}}});
    if(reply.detailResource) reply=JSON.parse(runtime.resources.bytes(reply.detailResource));
    if(!reply.ok) throw new Error(reply.text);
    return JSON.parse(reply.text).content;
  };
  try {
    const path=join(owner.folder,current().recoveryBase);
    const original=readFileSync(path);
    const initial=structuredClone(current());
    assert.equal('base-'+sha(original),initial.recoveryBase);
    assert.equal(initial.cursor,1);
    assert.equal(initial.history.length,2);
    const status=await invoke('document.status');
    assert.ok(status.dirty && status.canRedo);
    if(phase==='baseline'){
      const damaged=Buffer.from(original);
      damaged[50]^=1;
      writeFileSync(path,damaged);
      try {
        await assert.rejects(invoke('document.preview',{page:1}),/基线摘要不符/u);
        await assert.rejects(read(),/基线摘要不符/u);
        assert.deepEqual(current(),initial);
        assert.deepEqual(readFileSync(path),damaged);
      } finally { writeFileSync(path,original); }
    } else if(phase==='history') {
      for(const reason of ['redo','schema','missing']){
        replace(d=>{
          if(reason==='redo') d.history[1].text='Administrative tampering';
          else if(reason==='schema') d.pdfTransactions[1].replay.version++;
          else d.history.pop();
        });
        try {
          const snapshot=structuredClone(current());
          await assert.rejects(invoke('document.preview',{page:1}),/恢复命令/u);
          await assert.rejects(read(),/恢复命令/u);
          assert.deepEqual(readFileSync(path),original);
          assert.deepEqual(current(),snapshot);
        } finally {
          replace(d=>Object.assign(d,structuredClone(initial)));
        }
      }
    } else {
      assert.equal((await read()).items[1].text,'UPPER BLUE TIDE LOWER');
      firstReadMs=performance.now()-began;
      if(phase==='retry'){
      await invoke('document.command',{direction:'redo'});
      const value=await read();
      assert.ok(value.items.some(r=>r.text==='Second change'));
      await invoke('document.command',{direction:'undo'});
      assert.equal((await read()).items[1].text,'UPPER BLUE TIDE LOWER');
      await invoke('document.command',{direction:'redo'});
      await invoke('document.save');
      assert.equal((await invoke('document.status')).dirty,false);
      }
    }
    process.stdout.write(JSON.stringify({pid:process.pid,phase,baseline:sha(original),cursor:initial.cursor,
      steps:initial.history.length,firstReadMs,peak:process.resourceUsage().maxRSS*1024,retained:phase!=='retry'})+'\n');
  } finally { await runtime.close(); }
}

if(process.env.MOKREW_PDF_RECOVERY_WITNESS){
  await child(process.env.MOKREW_PDF_RECOVERY_WITNESS);
} else test('PDF-K-047/219 process restart detects damaged base, redo command, version and count without deleting evidence',async()=>{
  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-recovery-')));
  const folder=join(root,'workspace');
  const out=resolve(process.argv[3]);
  mkdirSync(folder);
  mkdirSync(out,{recursive:true});
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const file=join(folder,'copy.pdf');
  const source=join(resolve(process.argv[2]),fixture);
  copyFileSync(source,file);
  const runtime=new RunningTree(join(root,'state'));
  try {
    const {id:workspace}=await runtime.dispatch('workspace.add',{path:folder});
    const {id}=await runtime.dispatch('document.open',{workspace,path:file});
    const send=(name,args={})=>runtime.dispatch(name,{workspace,id,...args});
    await send('document.mode',{edit:true});
    let result=await runtime.dispatch('tool.invoke',{workspace,name:'document_read',input:{id}});
    if(result.detailResource) result=JSON.parse(runtime.resources.bytes(result.detailResource));
    const target=JSON.parse(result.text).content.items[1].editTarget;
    await send('document.pdfEdit',{revision:JSON.parse(result.text).document.revision,edit:{operation:'replaceText',pageNumber:1,target,text:'UPPER BLUE TIDE LOWER'}});
    await send('document.command',{command:{kind:'pdf.appendText',text:'Second change',pageNumber:1,x:20,y:95}});
    await send('document.command',{direction:'undo'});
    await runtime.close();
    const steps=[],restarts=[];
    for(const phase of ['baseline','history','read','read','read','read','retry']) {
      const log=execFileSync(process.execPath,[fileURLToPath(import.meta.url)],{encoding:'utf8',timeout:60000,
        env:{...process.env,MOKREW_PDF_RECOVERY_WITNESS:JSON.stringify({root,workspace,id,phase})}});
      const item=JSON.parse(log.trim().split('\n').at(-1));
      if(phase!=='read')steps.push(item);
      if(item.firstReadMs!==undefined)restarts.push(item);
      if(phase!=='retry') assert.deepEqual(readFileSync(file),readFileSync(source));
    }
    assert.equal(new Set(steps.map(s=>s.pid)).size,3);
    assert.equal(new Set(restarts.map(s=>s.pid)).size,5);
    assert.ok(restarts.every(r=>r.firstReadMs>=0 && r.firstReadMs<60000));
    const output=join(out,'recovered.pdf');
    copyFileSync(file,output);
    execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',
      'import pymupdf,sys;doc=pymupdf.open(sys.argv[1]);text=doc[0].get_text();assert "UPPER BLUE TIDE LOWER" in text and "Second change" in text and "Administrative tampering" not in text and not doc.is_repaired',output]);
    writeFileSync(join(out,'recovery.json'),JSON.stringify({fixture,steps,restarts,output:sha(readFileSync(output))},null,2));
  } finally {
    await runtime.close().catch(()=>{});
    rmSync(root,{recursive:true,force:true});
  }
});
