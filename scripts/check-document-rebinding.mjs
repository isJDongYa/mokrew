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
import { tree } from './document-check.mjs';
// Run from a format's checkout: node <this script> <format> <417 fixture directory>
import { fixtureEngine } from './document-service-fixture.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';

const [format,folder]=process.argv.slice(2);
const name={docx:'D417.docx',xlsx:'X417.xlsx',pptx:'P417.pptx',pdf:'R417.pdf'}[format];
const load=(pkg,module)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',module+'.js')));
const {RunningTree}=await load('tree','startup');
const {documentEngine}=await load('contracts','document-engine');
const {start,release}=await load('growth.document.'+format,'index');
const contract=documentEngine(format), consumer='mokrew.documents';
const installed=await fixtureEngine(format);
const area=mkdtempSync(join(realpathSync('tmp/arch07'),'rebind-'));
console.log(area);
const project=join(area,'workspace'),path=join(project,name);
mkdirSync(project);
copyFileSync(join(folder,name),path);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR=project;
const hash=()=>createHash('sha256').update(readFileSync(path)).digest('hex');
const original=hash();
const trace={name,original,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),steps:[]};
const record=(phase,data)=>{
  trace.steps.push({phase,...data});
  writeFileSync(join(area,'report.json'),JSON.stringify(trace,null,2));
};
const app=new RunningTree(join(area,'state'));
try {
  const workspace=(await app.dispatch('workspace.add',{path:project})).id;
  const open=()=>app.dispatch('document.open',{path,workspace});
  let {id}=await open();
  const call=(op,args={})=>app.dispatch('document.'+op,{workspace,id,...args});
  const status=()=>call('status');
  const bond=()=>app.tree.seed.facts().findLast(b=>b.consumer===consumer&&b.trait===contract.id&&!b.revoked);
  const prior=bond();
  const identity=()=>({provider:bond().provider,generation:bond().generation,transaction:bond().transaction});
  const label=n=>format==='docx'?'ALPHA 41'+n:format==='xlsx'?(n===7?417:4170+n):'ALPHA 417'+(n===7?'':n);
  let pause;
  const entered=Promise.withResolvers(),resume=Promise.withResolvers();
  const select=async n=>{
    const request={
      docx:{word:{scope:'paragraph',id:'word:para:E0000000'}},
      xlsx:{xlsx:{scope:'cell',sheetId:'workbook:sheet:1',cell:'A1'}},
      pptx:{pptx:{scope:'slide',page:1}},
      pdf:{pdf:{scope:'text',page:1}},
    }[format];
    let result=await app.dispatch('tool.invoke',{workspace,name:'document_read',input:{id,...request}});
    if (result.detailResource) result=JSON.parse(app.resources.bytes(result.detailResource));
    assert.equal(result.ok,true,result.text);
    const {document,content}=result.value ?? JSON.parse(result.text);
    const value=content.word?.text ?? content.xlsx?.cell.value ?? content.pptx?.shapes.items[0].text ?? content.items[0].text;
    if (n!==null) assert.equal(value,label(n));
    record('selection',{value,revision:document.revision,binding:document.binding,historyNode:document.historyNode,...identity()});
    return next=>({
      docx:{kind:'word.editTextSelection',paragraphId:content.word?.id,startOffset:8,endOffset:9,text:String(next)},
      xlsx:{kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'A1',value:label(next)},
      pptx:{kind:'presentation.replaceText',slideId:'256',search:value,replacement:label(next)},
      pdf:{kind:'pdf.replaceText',pageNumber:1,target:content.items?.[0]?.editTarget,text:label(next)},
    })[format];
  };
  const change=async(from,to)=>call('command',{revision:(await status()).revision,command:(await select(from))(to)});
  await call('mode',{edit:true});
  await change(null,2);
  const previous=await status();
  const service=app.tree.startById(consumer);
  const old=service.formatEngine(format);
  for (const incompatible of [true,false]) {
    const candidate='fixture.'+format+(incompatible?'.old':'.new');
    app.tree.register({
      child:installed.child, declaration:{...installed.declaration,id:candidate,provides:[contract]},
      start(wiring) {
        const engine=start(wiring,{store:app.store});
        const serialize=engine.serialize.bind(engine);
        engine.serialize=async (...args)=>{
          const bytes=await serialize(...args);
          if (pause && args[0]===id && args[2]?.saveId) {
            pause=false;
            entered.resolve({bytes:Buffer.from(bytes),saveId:args[2].saveId});
            await resume.promise;
          }
          return bytes;
        };
        const open=engine.open.bind(engine);
        engine.open=async source=>{
          const count=source.history.length;
          record('candidate',{candidate,count,cursor:source.cursor,original:hash()});
          if (incompatible && count) throw new Error('Candidate supports only empty v1 history');
          await open(source);
          if (source.id===id && count) {
            const view={docx:'word',xlsx:'xlsx',pptx:'pptx',pdf:'pdf'}[format]+'-agent-ast';
            const selector={docx:{scope:'paragraph',id:'word:para:E0000000'},
              xlsx:{scope:'cell',sheetId:'workbook:sheet:1',cell:'A1'},
              pptx:{scope:'slide',page:1},pdf:{scope:'text',page:1}}[format];
            const content=await engine.project(id,{view,selector});
            const text=content.word?.text ?? content.xlsx?.cell.value ?? content.pptx?.shapes.items[0].text ?? content.items[0].text;
            assert.equal(text,label(3));
            const dependent=[];
            if (format==='xlsx') {
              for (const [cell,formula,expected] of [['B1','A1+1',text+1],['C1','B1*2',(text+1)*2]]) {
                const result=await engine.project(id,{view,selector:{...selector,cell}});
                assert.equal(result.xlsx.cell.formula.text,formula);
                assert.equal(result.xlsx.cell.value,expected);
                dependent.push({cell,formula,value:result.xlsx.cell.value});
              }
            }
            record('before-activation',{candidate,text,dependent,oldGeneration:prior.generation,count});
          }
        };
        return engine;
      },
      release,
    });
    if (incompatible) {
      await assert.rejects(app.tree.replace(consumer,contract,candidate),/only empty v1 history/);
      assert.equal(bond().transaction,prior.transaction);
      assert.deepEqual(await status(),previous);
      assert.ok(!app.tree.instances().some(x=>x.id===candidate));
      await change(2,3);
      assert.equal(hash(),original);
      record('retained',{...identity(),status:await status()});
    } else {
      const last=await status();
      const saveId='old-binding';
      const output=await old.serialize(id,false,{saveId});
      await app.tree.replace(consumer,contract,candidate);
      assert.equal(app.tree.seed.lookup(prior.transaction).state,'revoked');
      assert.ok(bond().generation>prior.generation);
      assert.equal(bond().provider,candidate);
      const following=await select(3);
      const next=await status();
      assert.notEqual(last.binding,next.binding);
      assert.equal(next.historyNode,last.historyNode);
      assert.equal(next.revision,last.revision);
      assert.equal(next.dirty,true);
      await assert.rejects(async()=>old.saved(id,output,saveId),e=>{
        record('old-receipt',{message:e.message});
        return /Bond 已失效/u.test(e.message);
      });
      await assert.rejects(async()=>old.apply(id,following(4)),e=>{
        record('old-edit',{message:e.message});
        return /Bond 已失效/u.test(e.message);
      });
      assert.deepEqual(await status(),next);
      assert.equal(hash(),original);
      await change(3,4);
      const saved=await call('save');
      assert.equal(saved.dirty,false);
      await call('discard');
      id=(await open()).id;
      await select(4);
      assert.equal(saved.version,hash());
      record('verified',{...identity(),sha:hash(),saved});
      copyFileSync(path,join(area,'replacement-'+name));
    }
  }
  await call('mode',{edit:true});
  let current=4;
  for (let i=1;i<=11;i++) {
    const next=i===11?7:i%2?2:3;
    await change(current,next);
    current=next;
  }
  const frozen=await status();
  assert.equal(frozen.revision,12);
  record('freezing',{frozen});
  const next=format==='docx'?9:2;
  const command=(await select(7))(next);
  pause=true;
  const publish=call('save',{revision:frozen.revision});
  const ticket=await Promise.race([entered.promise,publish.then(()=>assert.fail('no compilation barrier'))]);
  let editing;
  try {
    const tail=service.sessions.tails.get(id);
    let observed=false;
    editing=call('command',{revision:frozen.revision,command}).then(
      value=>({value}),error=>({error:error.message})).finally(()=>{observed=true});
    if (format==='pdf') {
      const result=await editing;
      assert.ok(!result.error,result.error);
      const beforeRelease=await status();
      assert.equal(beforeRelease.revision,13);
      assert.equal(beforeRelease.dirty,true);
      record('concurrent',{ticket:ticket.saveId,beforeRelease});
    } else {
      // Examine the queue itself while the real compiled buffer is blocked.
      // A timer would not prove that the command was already admitted.
      for (let n=0;n<100 && service.sessions.tails.get(id)===tail;n++)
        await new Promise(resolve=>setImmediate(resolve));
      assert.notEqual(service.sessions.tails.get(id),tail);
      assert.equal(observed,false);
      assert.equal((await status()).revision,frozen.revision);
      record('serialized',{ticket:ticket.saveId,queued:true,revision:frozen.revision});
    }
  } finally {resume.resolve()}
  await publish;
  const result=await editing;
  if (result.error) {
    assert.notEqual(format,'pdf');
    assert.match(result.error,/版本|过期|修订|重新/u);
    record('reread',{reason:result.error});
    await change(7,next);
  }
  const active=await status();
  assert.equal(active.dirty,true);
  assert.equal(active.savedNode,frozen.historyNode);
  assert.notEqual(active.historyNode,frozen.historyNode);
  assert.deepEqual(readFileSync(path),ticket.bytes);
  copyFileSync(path,join(area,'frozen-'+name));
  const version=hash();
  await select(next);
  await call('command',{revision:active.revision,direction:'undo'});
  assert.equal((await status()).dirty,false);
  await select(7);
  await call('command',{revision:(await status()).revision,direction:'redo'});
  await select(next);
  const final=await call('save');
  assert.equal(final.dirty,false);
  await call('discard');
  id=(await open()).id;
  await select(next);
  record('snapshot-verified',{version,active,latest:hash()});
} finally {await app.close()}
