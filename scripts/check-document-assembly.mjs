// Use <samples> unified to test the installed build directly, including the
// four active engines and their shared document helpers. For separate builds,
// pass the sample directory, docx/xlsx/pptx/pdf/together/without-<format>,
// then the DOCX, XLSX, PPTX and PDF worktree roots (in that order).
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, cpSync, constants, mkdirSync, mkdtempSync, readdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { packageEvidence } from '../dist/tree/node_modules/@mokrew/growth/dist/manifest.js';

const fixtures = {docx:'D417.docx',xlsx:'X417.xlsx',pptx:'P417.pptx',pdf:'R417.pdf'};
const formats = Object.keys(fixtures);
const [samples,mode,...roots] = process.argv.slice(2);
const unified = mode === 'unified';
const trees = unified ? {} : Object.fromEntries(formats.map((format,i)=>[format,realpathSync(roots[i])]));
const absent = mode.startsWith('without-') ? mode.slice(8) : undefined;
const isolated = formats.includes(mode);
assert.ok(unified || isolated || mode==='together' || formats.includes(absent));
const base = isolated ? trees[mode] : realpathSync('.');
const root = join(base,'tmp','arch07');
mkdirSync(root,{recursive:true});
const result = mkdtempSync(join(root,mode+'-'));
const project = join(result,'workspace');
mkdirSync(project);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = project;
const sha = data=>createHash('sha256').update(data).digest('hex');
const digest = file=>sha(readFileSync(file));
const json = file=>JSON.parse(readFileSync(file,'utf8'));
const write = (name,data)=>writeFileSync(join(result,name+'.json'),JSON.stringify(data,null,2)+'\n');
const directory = path=>join(path,'dist/tree');
const release = path=>{
  const lock = join(path,'tree-lock.json');
  assert.equal(digest(lock),readFileSync(join(path,'tree-lock.sha256'),'utf8').trim());
  return json(lock);
};
const build = path=>digest(join(directory(path),'tree-lock.json'));
const report = {mode,result,host:build(base),sources:{},steps:[]};
const record = (event,data)=>{report.steps.push({event,...data}); write('report',report)};
console.log(result);

// Construct a test-only release. Preserve each format's compiled document
// helpers privately and verify their hashes together with the provider.
// No edits to any installed release, package, entry point or production lock.
function assemble() {
  if (isolated || unified) {
    release(directory(base));
    return directory(base);
  }
  const dest = join(result,'assembly');
  const copy = (from,to)=>cpSync(from,to,{recursive:true,mode:constants.COPYFILE_FICLONE});
  copy(directory(base),dest);
  const manifest = release(dest);
  const modules = 'node_modules/';
  for (const format of formats) {
    const name = '@mokrew/growth.document.'+format;
    const target = join(dest,modules,name);
    const prefix = modules+name+'/';
    manifest.components = manifest.components.filter(part=>part.package!==name);
    for (const file of Object.keys(manifest.materials)) if (file.startsWith(prefix)) delete manifest.materials[file];
    delete manifest.packages[name];
    rmSync(target,{recursive:true});
    if (absent===format) continue;
    const path = directory(trees[format]);
    const source = release(path);
    report.sources[format] = build(trees[format]);
    const item = source.components.find(part=>part.package===name);
    manifest.components.push(item);
    const files = [];
    for (const dependency of [name,'@mokrew/document','@mokrew/contracts']) {
      const nested = dependency===name ? '' : modules+dependency+'/';
      const sourcePrefix = modules+dependency+'/';
      copy(join(path,sourcePrefix),join(target,nested));
      for (const file of source.packages[dependency].files) {
        const hash = source.materials[sourcePrefix+file];
        assert.equal(digest(join(target,nested,file)),hash);
        files.push([nested+file,hash]);
        manifest.materials[prefix+nested+file] = hash;
      }
    }
    // Some providers gained dependencies since the common ancestor. Use the
    // versions installed by their own lockfiles, never install into the host.
    const hostLock = json(join(base,'package-lock.json')).packages;
    const engineLock = json(join(trees[format],'package-lock.json')).packages;
    const dependencies = json(join(target,'package.json')).dependencies;
    for (const [dependency,version] of Object.entries(dependencies)) {
      const nested = modules+dependency;
      if (dependency.startsWith('@mokrew/') || hostLock[nested]?.version===version) continue;
      const external=join(trees[format],nested);
      assert.equal(json(join(external,'package.json')).version,engineLock[nested].version);
      copy(external,join(target,nested));
      for (const entry of readdirSync(external,{recursive:true,withFileTypes:true})) {
        if (!entry.isFile()) continue;
        const file=nested+'/'+join(entry.parentPath,entry.name).slice(external.length+1);
        const hash=digest(join(target,file));
        files.push([file,hash]);
        manifest.materials[prefix+file]=hash;
      }
    }
    manifest.packages[name] = {version:item.declaration.version,files:files.map(([file])=>file),evidence:packageEvidence(files)};
  }
  const lock = join(dest,'tree-lock.json');
  writeFileSync(lock,JSON.stringify(manifest,null,2)+'\n');
  writeFileSync(join(dest,'tree-lock.sha256'),digest(lock));
  return dest;
}
const assembly = assemble();
report.assembly = digest(join(assembly,'tree-lock.json'));
const { RunningTree } = await import(pathToFileURL(join(assembly,'node_modules/@mokrew/tree/dist/startup.js')));
const files = Object.fromEntries(formats.map(f=>[f,join(project,fixtures[f])]));
const inputs = {};
for (const f of formats) {
  const sample = join(samples,fixtures[f]);
  copyFileSync(sample,files[f]);
  inputs[f] = digest(sample);
}
record('originals',inputs);
let app,workspace;
async function boot(name) {
  app = new RunningTree(join(result,name));
  workspace = (await app.dispatch('workspace.add',{path:project})).id;
}
async function agent(name,input) {
  let reply = await app.dispatch('tool.invoke',{name,workspace,input});
  if (reply.detailResource) reply = JSON.parse(app.resources.bytes(reply.detailResource).toString('utf8'));
  if (!reply.ok) throw new Error(reply.text);
  return reply.value ?? JSON.parse(reply.text);
}
const active = ()=>app.tree.instances().filter(i=>i.id.startsWith('mokrew.document.')).map(i=>i.id).sort();
const open = f=>app.dispatch('document.open',{path:files[f],workspace});
const call = (id,name,args={})=>app.dispatch('document.'+name,{id,workspace,...args});
const number = (f,n)=>f==='docx' ? ['417','419','418'][n] : ['417','4172','4173'][n];

async function read(f,id,label,n) {
  const query = request=>agent('document_read',{id,...request});
  let value,command,detail;
  if (f==='docx') {
    const paragraphId=(await query({})).content.word.firstEditablePosition.paragraphId;
    detail=await query({word:{scope:'paragraph',id:paragraphId}});
    value=detail.content.word.text;
    const startOffset=value.indexOf('41')+2;
    command=x=>({kind:'word.editTextSelection',paragraphId,startOffset,endOffset:startOffset+1,text:number(f,x).slice(-1)});
  } else if (f==='xlsx') {
    const sheet=(await query({})).content.xlsx.items.find(sheet=>sheet.name==='Data').id;
    const cell=cell=>query({xlsx:{scope:'cell',sheetId:sheet,cell}});
    detail=await cell('A1');
    const dependent=await cell('B1');
    assert.equal(dependent.document.revision,detail.document.revision);
    write(f+'-'+label+'-B1',dependent);
    value=String(detail.content.xlsx.cell.value);
    command=x=>({kind:'sheet.setCell',sheet,cell:'A1',value:Number(number(f,x))});
  } else if (f==='pptx') {
    const slide=await query({pptx:{scope:'slide',page:1}});
    const slideId=slide.content.pptx.slide.slideId;
    const {shapeId}=slide.content.pptx.shapes.items.find(item=>item.name==='Native marker');
    detail=await query({pptx:{scope:'shape',slideId,shapeId,snapshot:slide.content.snapshot,detail:true}});
    value=detail.content.pptx.shape.text;
    command=x=>({kind:'presentation.replaceText',slideId,search:value,replacement:value.replace(/417\d?/u,number(f,x))});
  } else {
    detail=await query({pdf:{scope:'text'}});
    const first=detail.content.items[0];
    value=first.text;
    command=x=>({kind:'pdf.replaceText',pageNumber:1,target:first.editTarget,text:value.replace(/417\d?/u,number(f,x))});
  }
  write(f+'-'+label,detail);
  assert.equal(value.match(/41\d+/u)?.[0],number(f,n),String(value));
  const revision=detail.document.revision;
  record(label,{f,id,value,revision,source:detail.source?.kind,sha:digest(files[f])});
  return {command,revision};
}
const keys = state=>({cursor:state.cursor,revision:state.revision,historyNode:state.historyNode,dirty:state.dirty});
async function edit(f,id) {
  await call(id,'mode',{edit:true});
  const before=await call(id,'status');
  const first=await read(f,id,'agent-query',0);
  assert.deepEqual(keys(await call(id,'status')),keys(before));
  const request={id,revision:first.revision,requestId:'one',command:first.command(1)};
  const run=input=>agent('document_edit',input);
  await run(request);
  const after=await call(id,'status');
  assert.equal(after.cursor,before.cursor+1);
  await run(request);
  assert.deepEqual(keys(await call(id,'status')),keys(after));
  await assert.rejects(run({...request,command:first.command(2)}),error=>{
    record('reuse-conflict',{f,error:error.message});
    return /请求|标识|冲突|不同|request/iu.test(error.message);
  });
  assert.deepEqual(keys(await call(id,'status')),keys(after));
  await read(f,id,'unpublished',1);
  assert.equal(digest(files[f]),inputs[f]);
  const saved=await call(id,'save',{revision:after.revision});
  assert.equal(saved.dirty,false);
  copyFileSync(files[f],join(result,'saved-'+fixtures[f]));
  const move=async direction=>{
    await call(id,'command',{direction,revision:(await call(id,'status')).revision});
    return call(id,'status');
  };
  assert.equal((await move('undo')).dirty,true);
  await read(f,id,'undo',0);
  assert.equal((await move('redo')).historyNode,saved.historyNode);
  await read(f,id,'redo',1);
  await move('undo');
  const prior=await read(f,id,'old-root',0);
  await call(id,'command',{revision:prior.revision,command:prior.command(2)});
  const branch=await call(id,'status');
  assert.equal(branch.cursor,saved.cursor);
  assert.notEqual(branch.historyNode,saved.historyNode);
  assert.equal(branch.dirty,true);
  assert.equal(branch.canRedo,false);
  await assert.rejects(run({...request,requestId:'stale'}));
  assert.deepEqual(keys(await call(id,'status')),keys(branch));
  await read(f,id,'fork',2);
  record('lineage',{f,saved:keys(saved),branch:keys(branch)});
  // Keep the first saved edit as the cold-open control.
  await call(id,'discard',{revision:branch.revision});
}
// Switch only one format's display target with all four providers live.
async function checkDisplayIsolation(handles) {
  const target={product:'desktop-sheets',platform:'macos',language:'zh-CN',version:'12.1.29182',fonts:'local',purpose:'display'};
  const standard={...target,product:'standard'};
  const engine=f=>app.tree.startById('mokrew.document.'+f);
  const root=f=>engine(f).get(handles[f]).native.ast();
  const roots=Object.fromEntries(formats.map(f=>[f,root(f)]));
  // Exercise the renderer as well as the public AST view. A generic render
  // fallback can lose a format's page route while direct queries still work.
  const presentation=engine('pptx'), id=handles.pptx;
  const signal=new AbortController().signal;
  const beforePage=keys(await call(id,'status'));
  const expected=await presentation.project(id,{view:'pptx-agent-page',selector:{page:1}},signal);
  const rendered=await presentation.render(id,1,signal);
  assert.equal(sha(rendered.bytes),sha(expected.bytes));
  const png=Buffer.from(rendered.bytes);
  assert.deepEqual([png.readUInt32BE(16),png.readUInt32BE(20)],[1280,720]);
  assert.equal(root('pptx'),roots.pptx);
  assert.deepEqual(keys(await call(id,'status')),beforePage);
  writeFileSync(join(result,'presentation-page.png'),png);
  record('presentation-page',{sha:sha(png),width:1280,height:720,revision:beforePage.revision});
  const observe=async()=>Object.fromEntries(await Promise.all(formats.map(async f=>{
    const id=handles[f],state=keys(await call(id,'status'));
    const defaultPolicy=await engine(f).project(id,{view:'document-policy',target:standard});
    const profile=await engine(f).project(id,{view:'document-policy',target});
    assert.equal(root(f),roots[f]);
    return [f,{state,defaultPolicy,profile,original:digest(files[f])}];
  })));
  const before=await observe();
  const windows=[];
  for(const t of [standard,standard,target,target,standard]) {
    const result=await engine('xlsx').project(handles.xlsx,{view:'grid',sheet:'workbook:sheet:1',target:t,
      rowStart:1,columnStart:1,rowCount:10,columnCount:8});
    assert.deepEqual(result.window.target,t);
    windows.push(result.window);
    assert.deepEqual(await observe(),before);
  }
  assert.deepEqual(windows.map(w=>w.cacheHit),[false,true,false,true,false]);
  assert.deepEqual(windows.map(w=>w.functions),['standard','standard','spreadsheet-compatibility-v1','spreadsheet-compatibility-v1','standard']);
  assert.deepEqual(windows[0],windows.at(-1));
  write('display-isolation',{before,windows,after:await observe()});
  const reader={...target,product:'desktop-pdf'};
  const tile={x:71,y:128,width:412,height:136};
  const tiles=[];
  for(const t of [standard,standard,reader,reader,standard]){
    const view=await engine('pdf').project(handles.pdf,{view:'pdf-display-tile',page:1,scale:1.5,tile,target:t});
    const {bytes,...metadata}=view;
    assert.deepEqual(view.target,t);
    assert.deepEqual(view.extent,tile);
    assert.equal(view.revision,roots.pdf.revision);
    assert.equal(Buffer.from(bytes.subarray(1,4)).toString(),'PNG');
    tiles.push({...metadata,sha:createHash('sha256').update(bytes).digest('hex')});
    assert.deepEqual(await observe(),before);
  }
  assert.deepEqual(tiles.map(v=>v.cacheHit),[false,true,false,true,false]);
  assert.deepEqual(tiles[0],tiles.at(-1));
  for (const v of tiles){
    assert.deepEqual(v.transforms,tiles[0].transforms);
    assert.equal(v.sha,tiles[0].sha);
  }
  write('pdf-isolation',{before,tiles,after:await observe()});
  const slideTarget={...target,product:'desktop-slides'};
  const marker=roots.pptx.presentation.slides[0].elements.find(item=>item.name==='Native marker');
  const samples=[];
  for (const selected of [standard,slideTarget,{...slideTarget,version:'unmeasured'},
    {...slideTarget,platform:'linux'},{...slideTarget,purpose:'compatible-copy'},standard]) {
    const providers={};
    for (const format of formats) {
      const policy=await engine(format).project(handles[format],{view:'document-policy',target:selected});
      assert.deepEqual(policy.target,selected);
      providers[format]=policy.decisions;
      if(format!=='pptx')assert.deepEqual(policy.decisions,before[format].defaultPolicy.decisions);
    }
    const inspect=await engine('pptx').project(handles.pptx,{view:'pptx-agent-ast',target:selected,
      selector:{scope:'layout',page:1,shapeId:marker.id,detail:true,characterLimit:32}});
    const box=inspect.pptx.boxes.items[0];
    assert.ok(box.lines.length && box.characters.items.length);
    samples.push({selected,providers,snapshot:inspect.snapshot,lines:box.lines,characters:box.characters.items});
    assert.deepEqual(await observe(),before);
  }
  assert.equal(new Set(samples.map(s=>s.snapshot)).size,1);
  assert.deepEqual(samples[0],samples.at(-1));
  const rule=(s,name)=>s.providers.pptx.find(d=>d.rule===name);
  assert.deepEqual(samples.map(s=>rule(s,'normal-autofit').basis),
    ['standard','observed','standard','standard','standard','standard']);
  for (const sample of samples) {
    assert.deepEqual(rule(sample,'master-text'),
      {rule:'master-text',behavior:'explicit-run-before-layout-and-master',basis:'document'});
  }
  write('slide-isolation',{before,samples,after:await observe()});
  const wordTarget={...target,product:'desktop-word'};
  const wordSamples=[];
  for(const selected of [standard,wordTarget,{...wordTarget,version:'unmeasured'},
    {...wordTarget,platform:'linux'},{...wordTarget,purpose:'compatible-copy'},standard]){
    const providers={};
    for(const format of formats){
      const outcome=await engine(format).project(handles[format],{view:'document-policy',target:selected});
      assert.deepEqual(outcome.target,selected);
      providers[format]=outcome.decisions;
      if(format!=='docx')assert.deepEqual(outcome.decisions,before[format].defaultPolicy.decisions);
    }
    wordSamples.push({selected,providers});
    assert.deepEqual(await observe(),before);
  }
  assert.deepEqual(wordSamples.map(s=>s.providers.docx.find(d=>d.rule==='implicit-digits')?.basis),
    ['standard','observed','standard','standard','standard','standard']);
  assert.deepEqual(wordSamples[0],wordSamples.at(-1));
  write('word-isolation',{before,samples:wordSamples,after:await observe()});
}
try {
  await boot('author');
  const selected = isolated ? [mode] : formats.filter(f=>f!==absent);
  assert.deepEqual(active(),[]);
  const handles={};
  for (const f of selected) {
    const {id}=await open(f);
    handles[f]=id;
    const trait='mokrew.document.engine.'+f;
    const bond=app.tree.seed.facts().findLast(b=>b.trait===trait && b.state==='active');
    assert.equal(bond?.provider,'mokrew.document.'+f);
    record('open',{f,id,active:active(),trait,provider:bond.provider,evidence:bond.expression.provider.evidence});
    if (absent) break;
  }
  assert.deepEqual(active(),Object.keys(handles).map(f=>'mokrew.document.'+f).sort());
  if ((unified || mode==='together') && process.env.MOKREW_CHECK_DISPLAY_TARGET==='1') await checkDisplayIsolation(handles);
  if (absent) {
    const other=selected[0], id=handles[other];
    const before=keys(await call(id,'status'));
    await assert.rejects(open(absent),error=>{
      record('absent',{format:absent,other,error:error.message});
      return error.message.includes(absent.toUpperCase()) && /不可用/u.test(error.message);
    });
    assert.deepEqual(keys(await call(id,'status')),before);
    assert.equal(digest(files[absent]),inputs[absent]);
    await call(id,'mode',{edit:true});
    const command=other==='docx'?{kind:'word.insertParagraph',text:'Still editable'}:{kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'A1',value:4172};
    await call(id,'command',{revision:(await call(id,'status')).revision,command});
    const saved=await call(id,'save');
    assert.equal(saved.dirty,false);
    assert.notEqual(digest(files[other]),inputs[other]);
    record('unaffected',{other,sha:digest(files[other]),status:keys(saved),active:active()});
  } else {
    for (const f of selected) {
      if (isolated) await edit(f,handles[f]);
      else {
        const id=handles[f];
        await call(id,'mode',{edit:true});
        const command={docx:{kind:'word.insertParagraph',text:'Combined witness'},xlsx:{kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'A1',value:4172},
          pptx:{kind:'presentation.addSlide',name:'Combined witness'},pdf:{kind:'pdf.duplicatePage',pageNumber:1,position:2}}[f];
        await call(id,'command',{revision:(await call(id,'status')).revision,command});
        const saved=await call(id,'save');
        assert.equal(saved.dirty,false);
        assert.notEqual(digest(files[f]),inputs[f]);
        assert.equal(saved.historyNode,saved.savedNode);
        assert.equal(saved.version,digest(files[f]));
        record('publish',{f,status:keys(saved),sha:digest(files[f])});
      }
    }
    assert.deepEqual(active(),selected.map(f=>'mokrew.document.'+f).sort());
    await app.close();
    await boot('cold');
    for (const f of selected) {
      const opened=await open(f);
      assert.equal(opened.version,digest(files[f]));
      assert.equal(opened.dirty,false);
      if (isolated) {
        const next=await read(f,opened.id,'cold',1);
        const editing=await call(opened.id,'mode',{edit:true});
        await call(opened.id,'command',{revision:editing.revision,command:next.command(2)});
        await read(f,opened.id,'cold-edit',2);
      } else {
        const readback=await agent('document_read',{id:opened.id,...(f==='xlsx'?{xlsx:{scope:'cell',sheetId:'workbook:sheet:1',cell:'A1'}}:f==='pdf'?{pdf:{scope:'overview'}}:{})});
        write('cold-'+f,readback);
        if (f==='pdf') assert.equal(readback.content.pageCount,2);
        else assert.match(JSON.stringify(readback.content),f==='xlsx'?/4172/u:/Combined witness/u);
      }
      record('reopen',{f,sha:opened.version,active:active()});
    }
  }
  for (const f of formats) assert.equal(digest(join(samples,fixtures[f])),inputs[f]);
  report.success=true;
  write('report',report);
  console.log(mode,'passed');
} finally {await app?.close()}
