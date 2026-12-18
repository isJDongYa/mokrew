import {test,after} from 'node:test';
import {registerHooks,syncBuiltinESMExports} from 'node:module';
import fs from 'node:fs';
import assert from 'node:assert/strict';
import {copyFileSync,existsSync,mkdtempSync,readFileSync,writeFileSync,mkdirSync,realpathSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const load=(pkg,name)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',name+'.js')));
const traces=[];
const symbol=Symbol.for('mokrew.pdf.agent.query');
globalThis[symbol]=(ast,scope)=>traces.push({scope,documentId:ast.documentId,revision:ast.revision});
const hooks=registerHooks({load(url,context,next){
  const result=next(url,context);
  if(!url.endsWith('/document/pdfAgentAst.js') || result.format!=='module') return result;
  const source=Buffer.from(result.source).toString();
  const paths=['const actual = authorizePdfAgentAst(ast, options);',
    "const actual = authorizePdfAgentAst(ast, options, request.scope === 'capabilities');"];
  let instrumented=source;
  for (const path of paths) {
    assert.equal(source.split(path).length,2);
    instrumented=instrumented.replace(path,path+'globalThis[Symbol.for("mokrew.pdf.agent.query")](ast,value.scope);');
  }
  return {...result,source:instrumented};
}});
after(()=>{hooks.deregister();delete globalThis[symbol]});
const {RunningTree}=await load('tree','startup');
const {pdfReadSelectorSchema}=await load('growth.documents','pdf-read');
const fixture='pdf-50-canal-native-links-bookmarks-and-text.pdf';
const scopes={
  selection:{page:1,point:[26,80],intent:'read'},
  'text-sources':{page:1},'ocr-candidates':{page:1},signatures:{},layers:{},capabilities:{},overview:{},page:{page:1},text:{page:1},search:{query:'RED TIDE'},objects:{},annotations:{},fields:{},
  outline:{},attachments:{},paragraphs:{},tables:{},node:{nodeId:'pdf:content:7:0:0:op:19',path:[0]},
  'content-stream':{objectNumber:7},object:{objectNumber:7,path:['dictionary']},diagnostics:{},compilation:{},
};
test('PDF-K-011/014/015/016/019/020 Agent tools recheck live references, snapshot authority and saved-only goal checks',async()=>{
  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-pdf-access-')));
  const project=join(root,'files'),alt=join(project,'archive');
  for(const p of [project,alt,out]) mkdirSync(p,{recursive:true});
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'runtime'));
  const evidence={fixture,scopes:[],negative:[],origins:[]};
  try {
    const {id:workspace}=await runtime.dispatch('workspace.add',{path:project,name:'Authorization'});
    const {id:session}=await runtime.dispatch('session.new',{workspace,name:'PDF authorization'});
    const path=join(project,'document.pdf'),sameName=join(alt,'document.pdf');
    copyFileSync(join(fixtures,fixture),path);
    copyFileSync(join(fixtures,'pdf-09-page-organization.pdf'),sameName);
    const {id}=await runtime.dispatch('document.open',{path,workspace,editor:true});
    await runtime.dispatch('document.mode',{workspace,id,edit:true});
    const owner=runtime.tree.startById('mokrew.documents');
    const tools=owner.tools;
    const base=owner.context({workspace,session},new AbortController().signal);
    // Supply an ephemeral turn envelope to the real session tool planner. No
    // outgoing model call or changes to the user's conversation are involved.
    const ctx={...base,callId:'pdf-access-check',turnId:'test',session:{...base.session,turns:[]}};
    const grant=()=>{ctx.session.turns=[{input:{references:[{kind:'document',documentId:id}]},steps:[]}]};
    const revoke=()=>{ctx.session.turns=[]};
    const prepare=(name,input)=>tools.prepare(name,input,ctx);
    const unpack=async plan=>{
      let result=await plan.execute();
      if(result.detailResource) result=JSON.parse(runtime.resources.bytes(result.detailResource).toString());
      if(!result.ok) throw new Error(result.text);
      return result;
    };
    const tool=async(name,args)=>unpack(await prepare(name,args));
    const read=async input=>{
      const start=traces.length;
      const value=JSON.parse((await tool('document_read',input)).text).content;
      const route=traces.slice(start);
      assert.equal(route.length,1,'every successful content read must cross exactly one authenticated AST query');
      assert.equal(route[0].scope,input.pdf?.scope??'text');
      assert.equal(route[0].revision,value.revision);
      if(value.origin.kind==='session') assert.equal(route[0].documentId,value.documentId);
      return value;
    };
    assert.deepEqual(Object.keys(scopes).sort(),[...pdfReadSelectorSchema.properties.scope.enum].sort());
    for(const [scope,params] of Object.entries(scopes)) {
      const input={id,pdf:{scope,...params}};
      const denied=traces.length;
      await assert.rejects(read(input),/引用|打开/u);
      assert.equal(traces.length,denied);
      grant();
      const value=await read(input);
      assert.equal(value.scope,scope);
      assert.equal(value.origin.kind,'session');
      assert.ok(value.snapshot && value.documentId && value.revision===0);
      const plan=await prepare('document_read',input);
      revoke();
      await assert.rejects(unpack(plan),/引用|打开/u);
      assert.equal(traces.length,denied+1);
      evidence.scopes.push({scope,origin:value.origin,revision:value.revision,unauthorized:'rejected',revoked:'rejected'});
    }
    grant();
    const large=await (await prepare('document_read',{id,pdf:{scope:'text',glyphDetails:true,fontDiagnostics:true}})).execute();
    assert.ok(large.detailResource,'exercise a real paginated PDF detail');
    const resource=large.detailResource;
    const detail=runtime.resources.bytes(resource).toString('utf8');
    assert.equal(JSON.parse(JSON.parse(detail).text).content.scope,'text');
    assert.ok(!runtime.store.read().resources.some(asset=>asset.id===resource));
    const start=await tool('file_read',{resource,maxBytes:1000});
    assert.ok(start.page.nextCursor && start.text && detail.startsWith(start.text));
    const resumeDetail={resource,cursor:start.page.nextCursor,maxBytes:1000};
    const next=await prepare('file_read',resumeDetail);
    await assert.rejects(tools.prepare('file_read',resumeDetail,{...ctx,session:{...ctx.session,id:session+'2'}}),/会话/);
    await assert.rejects(tools.prepare('file_read',resumeDetail,{...ctx,session:{...ctx.session,workspaceId:'different'}}),/会话|工作区/);
    revoke();
    await assert.rejects(unpack(next),/引用|打开/);
    await assert.rejects(tool('file_read',resumeDetail),/引用|打开/);
    assert.throws(()=>runtime.resources.bytes(resource),/引用|打开/);
    grant();
    const again=await tool('file_read',resumeDetail);
    assert.ok(again.text && detail.startsWith(start.text+again.text));
    evidence.detail={bytes:Buffer.byteLength(detail),first:start.page.bytes,next:again.page.bytes,denied:[
      'other-session','other-workspace','prepared-then-revoked','revoked-cursor','revoked-bytes'],persisted:false};
    const first=await read({id,pdf:{scope:'text',limit:1}});
    const resume={id,pdf:{scope:'text',limit:1,cursor:first.nextCursor}};
    assert.ok(first.nextCursor);
    const plan=await prepare('document_read',resume);
    revoke();
    await assert.rejects(unpack(plan),/引用|打开/u);
    await assert.rejects(read(resume),/引用|打开/u);
    await assert.rejects(tool('document_render',{id,page:1}),/引用|打开/u);
    grant();
    const current=await read({id});
    for (const change of [{page:2},{order:'geometry'},{rect:[20,0,275,200]}]) {
      await assert.rejects(read({...resume,pdf:{...resume.pdf,...change}}),/游标/);
    }
    evidence.cursorRejected=['page','order','rectangle'];
    await assert.rejects(tool('document_read',{id,word:{scope:'paragraphs'}}),/格式|PDF|word/iu);
    evidence.negative.push('word-selector-on-pdf');
    const bounded={scope:'text',maxBytes:5000,timeoutMs:30000};
    const small=await read({id,pdf:bounded});
    assert.equal(small.reason,'byte-limit');
    assert.equal(small.complete,false);
    assert.deepEqual(small.returned,{offset:0,count:1});
    const tail=await read({id,pdf:{...bounded,cursor:small.nextCursor}});
    assert.equal(tail.complete,true);
    assert.deepEqual([...small.items,...tail.items],current.items);
    await assert.rejects(read({id,pdf:{...bounded,maxBytes:5001,cursor:small.nextCursor}}),/游标/u);
    const originalProvider=owner.provider;
    const engine=originalProvider.call(owner,'pdf');
    const provider={...engine};
    const {open:openEngine,close:closeEngine,project:projectEngine}=engine;
    owner.provider=format=>format==='pdf'?provider:originalProvider.call(owner,format);
    const held=new Set();
    let started=0,ended=0;
    provider.open=async function(input){
      if (input.id!==id) { held.add(input.id); started++; }
      return openEngine.call(engine,input);
    };
    provider.close=function(key){
      if (held.delete(key)) ended++;
      return closeEngine.call(engine,key);
    };
    try {
      await assert.rejects(read({path,pdf:{scope:'text',maxBytes:1024}}),/字节/u);
      assert.equal(held.size,0);
      const actorSignal=ctx.signal,abort=new AbortController();
      ctx.signal=abort.signal;
      provider.project=async function(key,...params){
        if(held.has(key)) abort.abort();
        return projectEngine.call(engine,key,...params);
      };
      try {
        await assert.rejects(read({path,pdf:{scope:'text'}}),/abort|取消|中止/iu);
      } finally {ctx.signal=actorSignal;provider.project=projectEngine}
      assert.equal(held.size,0);
      const savedRetry=await read({path,pdf:{scope:'text'}});
      assert.equal(savedRetry.origin.kind,'saved');
      assert.equal(held.size,0);
      assert.equal(started,3);
      assert.equal(ended,3);
      evidence.transientSessions={started,ended,live:held.size};
    } finally {
      owner.provider=originalProvider;
    }
    evidence.budget={maxBytes:5000,first:small.returned,second:tail.returned,wrongCursor:'denied',savedRetry:'ok'};
    const before=current.items[1];
    const write={id,revision:current.origin.revision,edit:{operation:'replaceText',target:before.editTarget,
      pageNumber:1,text:'UPPER BLUE TIDE LOWER'}};
    ctx.session.permissionMode='read-only';
    await assert.rejects(prepare('document_edit',write),/只读/u);
    ctx.session.permissionMode='approval';
    const edit=await prepare('document_edit',write);
    revoke();
    await assert.rejects(unpack(edit),/引用|打开/u);
    grant();
    assert.equal((await read({id})).snapshot,current.snapshot);
    const prior=structuredClone(owner.history(owner.get(id)));
    const priorView=owner.view(owner.get(id));
    await assert.rejects(tool('document_edit',{...write,revision:write.revision+1}),/版本|修订/);
    assert.deepEqual(owner.history(owner.get(id)),prior);
    assert.deepEqual(owner.view(owner.get(id)),priorView);
    evidence.staleWrite={revision:write.revision,attempt:write.revision+1,cursor:priorView.cursor,history:prior.length};
    await tool('document_edit',write);
    await assert.rejects(tool('file_read',resumeDetail),/快照/);
    evidence.detail.denied.push('previous-revision');
    const active=await read({id,page:1});
    assert.equal(active.items[1].text,'UPPER BLUE TIDE LOWER');
    const [live,disk]=await Promise.all([tool('document_open',{path}),tool('document_read',{path})]);
    assert.equal(live.value.id,id);
    assert.equal(live.value.dirty,true);
    assert.equal(live.value.source,'session');
    const savedRead=JSON.parse(disk.text);
    assert.equal(savedRead.document.source,'disk');
    assert.equal(savedRead.content.origin.kind,'saved');
    assert.equal(savedRead.content.items[1].text,'UPPER RED TIDE LOWER');
    assert.notEqual(savedRead.content.documentId,id);
    assert.notEqual(savedRead.content.snapshot,active.snapshot);
    await assert.rejects(tool('document_edit',{...write,id:savedRead.content.documentId}),/找不到|会话|不存在|关闭/);
    evidence.sources={live:live.value,saved:savedRead.document,version:savedRead.content.origin,
      savedId:savedRead.content.documentId,activeText:active.items[1].text,savedText:savedRead.content.items[1].text};
    const temporary=path+'.unavailable';
    fs.renameSync(path,temporary);
    try {
      assert.ok(!existsSync(path));
      const detached=await read({id});
      assert.deepEqual(detached,active);
      await assert.rejects(read({path}),/找不到|不存在|访问|ENOENT/);
      evidence.detached={readById:detached.origin,readByPath:'rejected',snapshot:detached.snapshot};
    } finally {fs.renameSync(temporary,path)}
    const {resolveInputReferences}=await load('growth.sessions','reference-input');
    const {versionOf}=await load('contracts','file-text');
    const sessionOwner=runtime.tree.startById('mokrew.sessions');
    const resolveRef=reference=>resolveInputReferences(sessionOwner,runtime.store.read(),ctx.session,undefined,[reference],ctx.signal,true);
    const reference={kind:'document',documentId:id,revision:owner.get(id).revision,
      anchor:{format:'pdf',page:1,targets:[{type:'text',address:active.items[1].astSelection}]}};
    const addressStart=traces.length;
    const selection=await resolveRef(reference);
    assert.deepEqual(traces.slice(addressStart).map(entry=>entry.scope),['selection']);
    assert.equal(selection.references[0].excerpt,active.items[1].text);
    const range=(start,end)=>({...reference,anchor:{...reference.anchor,text:{start,end}}});
    const excerptStart=traces.length;
    const excerpt=(await resolveRef(range(6,9))).references[0].excerpt;
    assert.equal(excerpt,active.items[1].text.slice(6,9));
    assert.equal(excerpt.length,3);
    assert.deepEqual(traces.slice(excerptStart).map(entry=>entry.scope),['selection']);
    await assert.rejects(resolveRef(range(6,active.items[1].text.length+1)));
    await assert.rejects(resolveRef(range(9,6)));
    evidence.characterSelection={start:6,end:9,excerpt,scope:'selection',invalidRanges:2};
    await assert.rejects(resolveRef({...reference,revision:reference.revision+1}),/失效/);
    await assert.rejects(resolveRef({...reference,revision:current.origin.revision,
      anchor:{...reference.anchor,targets:[{type:'text',address:before.astSelection}]}}),/失效/);
    evidence.staleSelection={old:before.text,current:selection.references[0].excerpt,expired:true};
    const source=readFileSync(path);
    const alternate=join(project,'attachment.txt');
    copyFileSync(path,alternate);
    const disguise=join(project,'sheet.svg');
    copyFileSync(path,disguise);
    const forbidden=[];
    for(const file of [path,alternate,disguise]) {
      const meta=await tool('file_inspect',{path:file,preview:true,textStats:true});
      assert.equal(meta.value.kind,'document');
      assert.equal(meta.value.format,'pdf');
      assert.ok(!('base64' in meta.value) && !('words' in meta.value));
      await assert.rejects(tool('file_read',{path:file}),/文本/);
      await assert.rejects(tool('image_view',{path:file}),/图片/);
      await assert.rejects(resolveRef({kind:'text',path:file,version:versionOf(source),
        start:{line:1,column:1},end:{line:1,column:6}}),/PDF/);
      forbidden.push(file.split('/').at(-1));
    }
    const relative=await tool('file_inspect',{path:'sheet.svg',relativeTo:path,preview:true});
    assert.equal(relative.value.format,'pdf');
    assert.ok(!relative.value.base64);
    const listing=await tool('file_search',{path:project,kind:'content',query:'RED TIDE'});
    assert.equal(listing.value.count,0);
    assert.ok(listing.summary.skipped>=3);
    const route=owner.tools.scope(ctx);
    for (const name of ['doc.pdf','renamed.txt']) {
      const asset=runtime.resources.create(name,source,route,'text/plain');
      assert.equal(asset.mime,'application/pdf');
      await assert.rejects(tool('file_read',{resource:asset.id}),/document_read/);
      assert.equal((await resolveRef({kind:'resource',id:asset.id})).contents.length,0);
      const opened=await tool('document_open',{resource:asset.id});
      const projected=await read({id:opened.value.id});
      assert.equal(projected.items[1].text,'UPPER RED TIDE LOWER');
      assert.ok(projected.snapshot && projected.documentId);
      evidence.scopes.push({scope:'resource:'+name,origin:projected.origin,revision:projected.revision,raw:'rejected'});
    }
    const plain=runtime.resources.create('memo.txt',Buffer.from('dock 17'),route,'text/plain');
    assert.equal((await tool('file_read',{resource:plain.id})).text,'dock 17');
    assert.equal((await resolveRef({kind:'resource',id:plain.id})).contents[0].text,'dock 17');
    evidence.fileTools={forbidden,metadataOnly:true,contentIndexSkipped:listing.summary.skipped,
      astExcerpt:selection.references[0].excerpt,plainTextControl:true};
    const saved=await read({path});
    assert.equal(saved.items[1].text,'UPPER RED TIDE LOWER');
    const remote=await read({path:sameName});
    assert.equal(remote.items[0].text,'Foreword');
    assert.notEqual(remote.snapshot,saved.snapshot);
    await assert.rejects(read({path:sameName,pdf:{scope:'text',snapshot:saved.snapshot}}),/快照/u);
    ctx.session.goalChecker=true;
    await assert.rejects(read({id}),/已保存/u);
    const goal=await read({path});
    assert.equal(goal.items[1].text,'UPPER RED TIDE LOWER');
    assert.equal(goal.origin.kind,'saved');
    ctx.session.goalChecker=false;
    const signedPath=join(project,'signed.pdf');
    copyFileSync(join(fixtures,'pdf-32-embedded-rfc3161-timestamp.pdf'),signedPath);
    const signed=await read({path:signedPath,pdf:{scope:'text',page:1}});
    assert.equal(signed.origin.kind,'saved');
    assert.ok(signed.items.length && signed.items.every(item=>!item.editTarget));
    const dest=join(project,'new.pdf');
    const create=(args={})=>tool('document_create',{path:dest,...args});
    const preview=async args=>JSON.parse((await create({...args,previewOnly:true})).text);
    assert.equal((await preview({})).structure.pages.length,1);
    const template=await preview({templatePath:path});
    assert.equal(template.structure.root,'1 0 R');
    assert.equal(template.structure.pages.length,3);
    assert.deepEqual(template.structure.pages[0].mediaBox,[0,0,300,480]);
    assert.deepEqual(template.structure.pages[0].resources,['Font']);
    assert.ok(template.templateVersion);
    await assert.rejects(create({templatePath:signedPath}),/签名/u);
    await assert.rejects(create({templatePath:sameName,templateVersion:template.templateVersion}),/版本/u);
    await assert.rejects(create({templatePath:join(root,'outside.pdf')}));
    assert.equal(existsSync(dest),false);
    const templateSource=readFileSync(path);
    let staging;
    const originalLink=fs.linkSync;
    fs.linkSync=(from,to)=>{
      if(to===dest) {
        staging=from;
        assert.equal(readFileSync(from).subarray(0,5).toString(),'%PDF-');
        throw Object.assign(new Error('EIO template publish'),{code:'EIO'});
      }
      return originalLink(from,to);
    };
    syncBuiltinESMExports();
    try {
      await assert.rejects(create({templatePath:path,templateVersion:template.templateVersion}),/EIO template publish/);
    } finally {fs.linkSync=originalLink;syncBuiltinESMExports()}
    assert.ok(staging);
    assert.equal(existsSync(staging),false);
    assert.equal(existsSync(dest),false);
    await create({templatePath:path,templateVersion:template.templateVersion});
    const created=readFileSync(dest);
    assert.notDeepEqual(created,templateSource);
    assert.deepEqual((await preview({templatePath:dest})).structure,template.structure);
    assert.equal((await read({path:dest})).items[1].text,'UPPER RED TIDE LOWER');
    await assert.rejects(create({templatePath:path}));
    const blank=join(project,'blank.pdf');
    const blankArgs={path:blank};
    const blankReceipt=await tool('document_create',blankArgs);
    const blankBytes=readFileSync(blank);
    assert.equal(blankReceipt.value.version,versionOf(blankBytes));
    const blankAst=await read({path:blank,pdf:{scope:'overview'}});
    assert.equal(blankAst.origin.version,blankReceipt.value.version);
    assert.equal(blankAst.revision,0);
    assert.equal(blankAst.pageCount,1);
    const beforeCollision=fs.readdirSync(project);
    await assert.rejects(tool('document_create',blankArgs),/存在|覆盖|EEXIST/);
    assert.deepEqual(fs.readdirSync(project),beforeCollision);
    assert.deepEqual(readFileSync(blank),blankBytes);
    copyFileSync(blank,join(out,'blank.pdf'));
    evidence.blank={...blankReceipt.value,ast:blankAst,collision:'rejected without temporary file'};
    assert.deepEqual(readFileSync(path),templateSource);
    assert.deepEqual(readFileSync(dest),created);
    copyFileSync(dest,join(out,'from-template.pdf'));
    evidence.template={...template,negative:['signed','stale','outside-workspace','overwrite','publish-failed-stage-removed'],savedTextOnly:true};
    evidence.trace=traces;
    evidence.origins=[current,active,saved,remote,goal,signed].map(r=>({origin:r.origin,revision:r.revision,snapshot:r.snapshot}));
    evidence.negative.push('revoked-cursor','revoked-render','revoked-write','goal-active','same-name-other-source');
    writeFileSync(join(out,'authority.json'),JSON.stringify(evidence,null,2));
  } finally {
    await runtime.close();
    rmSync(root,{recursive:true,force:true});
  }
});
