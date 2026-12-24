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
// Record single interactive samples and compare the persisted packages after closing each session.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {copyFileSync as copy,readFileSync as read,writeFileSync as write} from 'node:fs';
import {createRequire} from 'node:module';
import {arch,cpus,loadavg,platform,release,totalmem} from 'node:os';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync} from 'fflate';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

const name='arch07-D417-space-e422755bd627.docx';
export const routeFiles=[name];
const paragraphId='word:para:E0000000',initial='ALPHA 417',changed='ALPHA 419';
const other='CONTROL   /   Second paragraph  ';
const selector={scope:'paragraph',id:paragraphId};
const replace=text=>({kind:'word.editTextSelection',paragraphId,startOffset:8,endOffset:9,text});
const command=replace('9');
const surface='.document-body .office-page[data-document-page="1"]';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const parts=bytes=>Object.fromEntries(Object.entries(unzipSync(bytes)).filter(([path])=>!path.endsWith('/'))
  .map(([path,entry])=>[path,sha(entry)]).sort(([a],[b])=>a.localeCompare(b,'en')));
const get=session=>session.read(selector).word;
function checkParagraph(p,text) {
  assert.equal(p.id,paragraphId);
  assert.equal(p.text,text);
  assert.deepEqual(p.runs.map(r=>[r.text,!!r.bold,r.fontSize,r.color]),[
    ['ALPHA ',true,26,undefined],[text.slice(6),false,26,'#006A7C'],
  ]);
}
function snapshot(session,text) {
  const paragraphs=session.ast().word.blocks;
  assert.equal(paragraphs.length,3);
  const rows=paragraphs.map(p=>session.read({scope:'paragraph',id:p.id}).word);
  checkParagraph(rows[0],text);
  assert.equal(rows[1].text,other);
  assert.equal(rows[2].text,'');
  return rows.map(p=>({id:p.id,text:p.text,runs:p.runs.map(r=>({text:r.text,start:r.startOffset,end:r.endOffset,
    bold:r.bold,fontSize:r.fontSize,color:r.color,fontFamily:r.fontFamily,directFormat:r.directFormat}))}));
}

export async function checkRouteBaseline(ctx) {
  const {project,tree,activeDocument,host,workspace,resize,openOffice,saveDocument,reopenSavedOffice,call,shot,
    hit,ui,evaluate,until,passed,savedChecklistSamples:out}=ctx;
  assert.ok(out);
  const {createDocxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js')));
  const userFile=join(project,name),original=assertTestCopy(project,name);
  const engineFile=join(project,'route-engine.docx'),agentFile=join(project,'route-agent.docx');
  copy(userFile,engineFile);copy(userFile,agentFile);
  const build=read(join(tree,'tree-lock.sha256'),'utf8').trim(),source=original.hash,sourceParts=parts(read(userFile));
  assert.equal(sha(read(join(tree,'tree-lock.json'))),build);
  const lanes=[],cpu=cpus();
  const measured=process.env.MOKREW_DOCX_ROUTE_DRY_RUN!=='1';
  const report={name,source,build,command,lanes,measured,environment:{loadBefore:loadavg(),platform:platform(),release:release(),arch:arch(),cpu:cpu[0]?.model,
    cores:cpu.length,memory:totalmem(),node:process.version,electron:createRequire(import.meta.url)('electron/package.json').version},
    timing:{samples:measured?1:0,unit:'ms',clock:'performance.now',order:['open','read','edit','save'],
      excluded:'mode selection, caret placement, history, reopening, comparison and continued editing',
      engine:'filesystem and native session, AST paragraph, AST transaction, compile and flush',
      ui:'file tree to mounted paper, visible title, inline replacement to committed paint, save to clean tab',
      agent:'document_open, document_read, document_edit, document_save'}};
  const timer=lane=>{
    const ms={};
    lanes.push({lane,ms});
    return async(key,fn)=>{
      if(!measured)return fn();
      const start=performance.now();
      const result=await fn();
      ms[key]=performance.now()-start;
      return result;
    };
  };
  let baseline,expected;
  const verify=path=>{
    const lane=lanes.at(-1),bytes=read(path);
    const native=open(path,bytes);
    try {
      lane.digest=sha(bytes);
      assert.notEqual(lane.digest,source);
      const state=snapshot(native,changed);
      assert.deepEqual(state,expected);
      lane.semantic=sha(JSON.stringify(state));
      const entries=parts(bytes);
      baseline??=entries;
      assert.deepEqual(entries,baseline);
      assert.deepEqual(Object.keys(entries),Object.keys(sourceParts));
      lane.changed=Object.keys(entries).filter(k=>entries[k]!==sourceParts[k]);
      assert.deepEqual(lane.changed,['word/document.xml']);
      lane.count=Object.keys(entries).length;
      lane.parts=sha(JSON.stringify(entries));
      assert.ok(native.apply(replace('8')).changed);checkParagraph(get(native),'ALPHA 418');
      assert.ok(native.undo());assert.deepEqual(snapshot(native,changed),state);
      if(measured) {
        assert.deepEqual(Object.keys(lane.ms),report.timing.order);
        assert.ok(Object.values(lane.ms).every(n=>Number.isFinite(n)&&n>0));
      }
      report.environment.loadAfter=loadavg();
      lane.file='saved-'+lane.lane+'.docx';
      write(join(out,lane.file),bytes);
      write(join(out,'routes.json'),JSON.stringify(report,null,2));
      console.log(JSON.stringify(lane));
    } finally {native.close();}
  };

  const engine=timer('engine');
  const s=await engine('open',()=>open(engineFile,read(engineFile)));
  try {
    checkParagraph(await engine('read',()=>get(s)),initial);
    const before=snapshot(s,initial),root=s.ast();
    const receipt=await engine('edit',()=>s.apply(command));
    assert.ok(receipt.changed);assert.notEqual(s.ast(),root);
    expected=snapshot(s,changed);
    assert.deepEqual(before.slice(1),expected.slice(1));
    report.expected=expected;
    assert.ok(s.undo());assert.deepEqual(snapshot(s,initial),before);
    assert.ok(s.redo());assert.deepEqual(snapshot(s,changed),expected);
    assert.equal(sha(read(engineFile)),source);
    await engine('save',()=>write(engineFile,s.serialize(),{flush:true}));
  } finally {s.close();}
  verify(engineFile);

  await resize(1620,970);
  const manual=timer('ui');
  await manual('open',()=>openOffice(name,surface));
  const id=await activeDocument(),status=()=>host.runtime.dispatch('document.status',{id});
  const target=ui(surface+' p[data-paragraph="'+paragraphId+'"]');
  const show=text=>until(()=>evaluate(`(()=>{
    const p=${target};
    if(!p||p.textContent!==${JSON.stringify(text)})return false;
    const bounds=p.getBoundingClientRect();
    return p.checkVisibility({checkOpacity:true,checkVisibilityCSS:true})&&
      bounds.width>0&&bounds.height>0&&bounds.top>=0&&bounds.bottom<innerHeight;
  })()`),'paint the visible paragraph '+text);
  await manual('read',()=>show(initial));
  await shot('routes-original');
  await hit('enable DOCX editing','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate(target+'?.isContentEditable'),'title is editable');
  const start=await status();
  await evaluate(`(()=>{
    const p=${target};
    p.closest('[contenteditable=true]').focus();
    const point=offset=>{
      const nodes=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
      for(let n=nodes.nextNode();n;n=nodes.nextNode()){
        if(offset<=n.length)return [n,offset];
        offset-=n.length;
      }
      throw Error('Missing title character');
    };
    getSelection().setBaseAndExtent(...point(8),...point(9));
  })()`);
  await until(()=>evaluate('getSelection().toString()==="7"'),'select just the last title digit');
  await manual('edit',async()=>{
    await call('Input.insertText',{text:'9'});
    await show(changed);
    await until(async()=>(await status()).dirty,'publish the replacement');
  });
  assert.equal((await status()).revision,start.revision+1);
  for(const [label,text,cursor] of [['撤销',initial,start.cursor],['重做',changed,start.cursor+1]]){
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
    await until(async()=>(await status()).cursor===cursor,'current history '+label);
    await show(text);
  }
  assert.equal(original.check(),source);
  await manual('save',()=>saveDocument());
  assert.equal((await status()).dirty,false);
  await reopenSavedOffice(name,surface);
  await show(changed);
  await shot('routes-reopened');
  assert.notEqual(original.check(),source);
  verify(userFile);

  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok,true,result.text);
    return result.value??JSON.parse(result.text);
  };
  const agent=timer('agent');
  assert.equal(sha(read(agentFile)),source);
  const {id:agentId}=await agent('open',()=>invoke('document_open',{path:agentFile}));
  assert.ok(agentId&&agentId!==id);
  const mode=await host.runtime.dispatch('document.mode',{id:agentId,edit:true});
  assert.equal(mode.mode,'edit');
  const query=(word=selector)=>invoke('document_read',{id:agentId,word});
  let current=await agent('read',query);
  checkParagraph(current.content.word,initial);
  assert.equal(current.document.id,agentId);
  assert.equal(current.document.revision,mode.revision);
  const revision=current.document.revision;
  const receipt=await agent('edit',()=>invoke('document_edit',{id:agentId,revision,command}));
  assert.equal(receipt.revision,revision+1);
  current=await query();
  checkParagraph(current.content.word,changed);
  for(const [direction,text] of [['undo',initial],['redo',changed]]){
    await host.runtime.dispatch('document.command',{id:agentId,direction,revision:current.document.revision});
    current=await query();
    checkParagraph(current.content.word,text);
  }
  for(const {id,text} of expected.slice(1))assert.equal((await query({scope:'paragraph',id})).content.word.text,text);
  assert.equal(sha(read(agentFile)),source);
  await agent('save',()=>invoke('document_save',{id:agentId,revision:current.document.revision}));
  await host.runtime.dispatch('document.discard',{id:agentId});
  const saved=await invoke('document_read',{path:agentFile,word:selector});
  assert.notEqual(saved.document?.id,agentId);
  assert.ok(['saved','file','disk'].includes(saved.content.origin?.kind??saved.source?.kind??saved.document?.source));
  checkParagraph(saved.content.word,changed);
  verify(agentFile);
  if(measured)passed('DOCX-07-CP-08');
}
