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
import { installed } from '../document-check.mjs';
// Run with a built worktree, the copied fixtures root and an output directory.
// Only the isolated child process exits without closing its document runtime.
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { channel } from 'node:diagnostics_channel';
import { createHash } from 'node:crypto';
import { mkdirSync, mkdtempSync, readFileSync, realpathSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const { RunningTree } = await installed('tree/dist/startup.js');
const name='docx-04-multilingual-formatting.docx';
const donor='docx-23-valve-marker-pictures.docx';
const view=async(call,id,scope)=>(await call('document.preview',{id,view:'word-agent-ast',selector:{scope}})).content.word;
const image=async(call,id)=>{
  const [part]=(await view(call,id,'resources')).items.filter(p=>p.path.endsWith('.png'));
  if (!part)return;
  return (await call('document.resource',{id,resource:part.path,nodeRef:part.nodeRef})).base64;
};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const command=(paragraphId,text)=>({kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:0,text});
const runtimeAt=root=>{
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'default-workspace');
  return new RunningTree(join(root,'app-data'));
};
const query=async(call,id,paragraphId)=>(await call('document.preview',{id,view:'word-agent-ast',
  selector:{scope:'paragraph',id:paragraphId}})).content.word.text;
const dir=process.argv[3]&&resolve(process.argv[3]);

if(process.argv[2]==='--abrupt-exit'){
  const stage=process.argv[4];
  const runtime=runtimeAt(dir);
  const project=join(dir,'project');
  const ws=await runtime.dispatch('workspace.add',{path:project,name:'Recovery test'});
  const scope={workspace:ws.id,homeWorkspace:ws.id};
  const call=(action,args)=>runtime.dispatch(action,{...scope,...args});
  const {id}=await call('document.open',{path:join(project,name)});
  await call('document.mode',{id,edit:true});
  const paragraph=(await call('document.preview',{id})).content.word.blocks[1];
  let resource;
  if(stage==='cross-document-paste'){
    const from=await call('document.open',{path:join(project,donor)});
    const base64=await image(call,from.id);
    resource=hash(Buffer.from(base64,'base64'));
    // The text + bitmap paste path sends a single atomic batch. The donor
    // is closed before the destination is recovered in another process.
    await call('document.discard',{id:from.id});
    await call('document.command',{id,command:{kind:'document.batch',commands:[
      command(paragraph.id,'未保存'),
      {kind:'word.insertImage',paragraphId:paragraph.id,offset:3,mimeType:'image/png',
        fileName:'Clipboard image 1.png',base64,width:32,height:20},
    ]}});
  }else await call('document.command',{id,command:command(paragraph.id,'未保存')});
  const draft=await query(call,id,paragraph.id);
  assert.equal(draft,'未保存'+paragraph.text);
  const state=await call('document.status',{id});
  assert.equal(state.dirty,true);
  const stop=()=>{
    writeFileSync(join(dir,'stop.json'),JSON.stringify({stage,scope,id,draft,resource,original:paragraph.text,
      paragraphId:paragraph.id,revision:state.revision,cursor:state.cursor},null,2));
    process.exit(73);
  };
  if(stage==='after-command')stop();
  if(stage==='cross-document-paste'){
    channel('mokrew.docx.engine').subscribe(event=>{if(event.stage==='command-end')stop()});
    await call('document.command',{id,command:{...command(paragraph.id,'未提交的草稿'),expectedLength:draft.length}});
    throw new Error('Pending command was not intercepted before publication');
  }
  channel('mokrew.docx.engine').subscribe(event=>{if(event.stage===stage)stop()});
  await call('document.save',{id});
  throw new Error('Requested interruption point was never reached');
}else{
  if(!dir||!process.argv[2])throw new Error('Expected a fixture copy directory and an output directory');
  const source=resolve(process.argv[2],'__echoink_document_fixtures__','docx',name);
  const original=readFileSync(source),reports=[];
  mkdirSync(dir,{recursive:true});
  const donorBytes=readFileSync(join(resolve(process.argv[2]),'__echoink_document_fixtures__','docx',donor));
  for(const stage of ['after-command','cross-document-paste','compile-archive']){
    const root=realpathSync(mkdtempSync(join(dir,stage+'-')));
    const project=join(root,'project'),path=join(project,name);
    mkdirSync(project);
    writeFileSync(path,original);
    if(stage==='cross-document-paste')writeFileSync(join(project,donor),donorBytes);
    const child=spawnSync(process.execPath,[fileURLToPath(import.meta.url),'--abrupt-exit',root,stage],{
      encoding:'utf8',timeout:60000,env:{...process.env,TMPDIR:root,MOKREW_DEFAULT_WORKSPACE_DIR:join(root,'default-workspace')}});
    assert.equal(child.status,73,child.stderr);
    assert.deepEqual(readFileSync(path),original);
    const stopped=JSON.parse(readFileSync(join(root,'stop.json')));
    const {scope,id,paragraphId,draft}=stopped;
    const app=runtimeAt(root);
    try{
      const call=(action,args)=>app.dispatch(action,{...scope,...args});
      const status=()=>call('document.status',{id});
      const restored=await status();
      assert.equal(restored.dirty,true);
      assert.equal(restored.cursor,stopped.cursor);
      assert.equal(await query(call,id,paragraphId),draft);
      const verifyImage=async doc=>{
        if(stopped.resource)assert.equal(hash(Buffer.from(await image(call,doc),'base64')),stopped.resource);
      };
      await verifyImage(id);
      await call('document.command',{id,direction:'undo'});
      if(stopped.resource)assert.equal(await image(call,id),undefined);
      assert.equal(await query(call,id,paragraphId),stopped.original);
      await call('document.command',{id,direction:'redo'});
      await verifyImage(id);
      assert.equal(await query(call,id,paragraphId),draft);
      await call('document.command',{id,command:{...command(paragraphId,'恢复'),expectedLength:draft.length}});
      assert.deepEqual(readFileSync(path),original);
      await call('document.save',{id});
      assert.equal((await status()).dirty,false);
      await call('document.discard',{id});
      const cold=await call('document.open',{path});
      assert.equal(await query(call,cold.id,paragraphId),'恢复'+draft);
      await verifyImage(cold.id);
      if(stopped.resource)assert.deepEqual(readFileSync(join(project,donor)),donorBytes);
      reports.push({stage,resourceSha256:stopped.resource,source:hash(original),recovered:hash(readFileSync(path)),revision:restored.revision,root});
    }finally{await app.close()}
  }
  assert.deepEqual(original,readFileSync(source));
  writeFileSync(join(dir,'recovery.json'),JSON.stringify(reports,null,2));
  console.log('DOCX-K-263 recovered and continued editing after',reports.map(r=>r.stage));
}
