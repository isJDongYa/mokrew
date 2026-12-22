// Run in a format checkout after session417. Pass a previous built release
// (containing dist/tree and source.txt) and the directory of the original 417s.
import {unzipSync} from 'fflate';
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, statSync, writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';

const [previous,fixtures,phase,area]=process.argv.slice(2);
const root=realpathSync('tmp/arch07');
const read=path=>JSON.parse(readFileSync(path,'utf8'));
const out=area ?? mkdtempSync(join(root,'legacy-'));
assert.ok(out.startsWith(root+'/legacy-') && realpathSync(out)===out);
const write=(key,obj)=>writeFileSync(join(out,key+'.json'),JSON.stringify(obj,null,2)+'\n');
const ui=read(process.env.MOKREW_SESSION_EVIDENCE ?? join(root,'session417/files/session.json'));
const fmt=ui.name.split('.').pop();
const name={docx:'D417.docx',xlsx:'X417.xlsx',pptx:'P417.pptx',pdf:'R417.pdf'}[fmt];
const fixture=join(fixtures,name);
const project=join(out,'workspace'),path=join(project,name);
const digest=data=>createHash('sha256').update(data).digest('hex');
const file=p=>digest(readFileSync(p));
const lock=base=>file(join(base,'dist/tree/tree-lock.json'));
const draft=()=>read(join(out,'draft.json'));
const original=ui.original;
const command=ui.steps.find(x=>x.step==='agent-transaction').events[0].command;
const version=readFileSync(join(previous,'source.txt'),'utf8').trim();
const target=fmt==='docx'?'ALPHA 419':fmt==='xlsx'?4172:'ALPHA 4172';
const initial=fmt==='xlsx'?417:'ALPHA 417';
if (!phase) {
  console.log(out);
  assert.equal(file(fixture),original);
  assert.equal(ui.build,lock('.'));
  assert.notEqual(ui.build,lock(previous));
  mkdirSync(project);
  copyFileSync(fixture,path);
  for (const [stage,expected] of [['draft',41],['replay',0],['cold',0]]) {
    const child=spawnSync(process.execPath,[process.argv[1],previous,fixtures,stage,out],
      {stdio:'inherit',timeout:90000});
    assert.equal(child.status,expected,stage+' exit '+(child.error?.message ?? child.signal ?? child.status));
    assert.equal(file(fixture),original);
  }
  const saved=file(path);
  assert.equal(saved,ui.steps.at(-1).output);
  write('verified',{fmt,original,output:saved,previous:version,before:lock(previous),build:lock('.'),command});
  console.log('verified',fmt,version.slice(0,9),saved);
} else {
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=project;
  const tree=resolve(phase==='draft'?previous:'.','dist/tree');
  const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
  const app=new RunningTree(join(out,phase==='cold'?'independent':'state'));
  const workspace=(await app.dispatch('workspace.add',{path:project})).id;
  const id=phase==='replay'?draft().id:(await app.dispatch('document.open',{workspace,path})).id;
  const call=(op,args={})=>app.dispatch('document.'+op,{workspace,id,...args});
  const status=()=>call('status');
  const owner=app.tree.startById('mokrew.documents');
  // A recovered tab is loaded on first use. Go through the normal host route.
  await status();
  if (phase!=='draft') await call('preview',{page:1});
  if (phase==='draft') {
    const mode=await call('mode',{edit:true});
    await call('command',{command,revision:mode.revision});
  }
  const state=await status();
  const engine=owner.formatEngine(fmt);
  const entry=()=>owner.store.read().documents.find(d=>d.id===id);
  const source={sha:file(path),mtime:statSync(path).mtimeMs};
  assert.equal(state.dirty,phase!=='cold');
  if (phase!=='cold') {
    assert.equal(state.cursor,1);
    assert.equal(source.sha,original);
  }
  if (phase==='replay') {
    assert.equal(state.revision,draft().state.revision);
    assert.deepEqual(source,draft().source);
  }
  const select=async expected=>{
    const selector={
      docx:{scope:'paragraph',id:'word:para:E0000000'},
      xlsx:{scope:'cell',sheetId:'workbook:sheet:1',cell:'A1'},
      pptx:{scope:'slide',page:1},pdf:{scope:'text',page:1},
    }[fmt];
    const view=(fmt==='docx'?'word':fmt)+'-agent-ast';
    const result=await engine.project(id,{view,selector,snapshotKey:JSON.stringify([id,(await status()).revision])});
    const value=result.word?.text ?? result.xlsx?.cell.value ?? result.pptx?.shapes.items[0].text ?? result.items[0].text;
    assert.equal(value,expected);
    return value;
  };
  const snapshot=JSON.stringify(entry());
  const value=await select(target);
  const options=fmt==='xlsx'?{sheet:'workbook:sheet:1',rowStart:1,columnStart:1,rowCount:2,columnCount:3}:{page:1};
  const preview=await engine.project(id,options);
  const data=JSON.stringify(preview);
  const pageValue=fmt==='docx'?preview.word.blocks[0].text
    :fmt==='xlsx'?preview.rows[0].cells[0].value
    :fmt==='pptx'?preview.presentation.slides[0].elements[0].text
    :preview.pages[0].textItems[0].text;
  assert.equal(pageValue,target);
  if (fmt==='xlsx') assert.deepEqual(preview.rows[0].cells.map(c=>c.value),[4172,4173,8346]);
  write(phase+'-page',preview);
  const page={value:pageValue,keys:Object.keys(preview),bytes:Buffer.byteLength(data),sha:digest(data)};
  if (fmt==='pdf') {
    const image=await engine.render(id,1,new AbortController().signal);
    assert.match(image.mimeType,/^image\//u);
    assert.ok(image.bytes.length>100);
    page.resource={mime:image.mimeType,sha:digest(image.bytes),bytes:image.bytes.length};
    writeFileSync(join(out,phase+'.png'),image.bytes);
  }
  if (phase==='replay') {
    // Keep the complete old page as the reference. For a known 417 input
    // derive the newly exposed fields independently from its source XML.
    const old=read(join(out,'draft-page.json'));
    const current=JSON.parse(data);
    if (fmt==='docx' && !old.word.settings.proofState) {
      const settings=Buffer.from(unzipSync(readFileSync(fixture))['word/settings.xml']).toString('utf8');
      assert.ok(settings.includes('<w:zoom w:val="bestFit"/>'));
      assert.ok(settings.includes('<w:proofState w:spelling="clean" w:grammar="clean"/>'));
      assert.equal(old.word.settings.diagnostics,undefined);
      old.word.settings.proofState={spelling:'clean',grammar:'clean'};
      old.word.settings.diagnostics=[{part:'word/settings.xml',code:'missing-zoom-percent'}];
    }
    if (fmt==='pptx') {
      const master=old.presentation.masters[0];
      if (master.elements[0].textBody.properties.fontScale===100) {
        const archive=unzipSync(readFileSync(fixture));
        const source=Buffer.from(archive[master.partPath]).toString('utf8');
        assert.equal(source.split('<a:normAutofit/>').length-1,2);
        const implicit=element=>{
          const props=element.textBody.properties;
          assert.equal(props.fontScale,100);
          assert.equal(props.lineSpaceReduction,0);
          delete props.fontScale;
          delete props.lineSpaceReduction;
        };
        const placeholders=master.elements.filter(e=>e.textBody?.properties.overflow==='text-autofit');
        assert.equal(placeholders.length,2);
        placeholders.forEach(implicit);
        let inherited=0;
        for (const layout of old.presentation.layouts) for (const shape of layout.effectiveElements) {
          if (shape.textBody?.properties.overflow!=='text-autofit') continue;
          const parent=shape.placeholderSources.master;
          assert.equal(parent.partPath,master.partPath);
          assert.ok(placeholders.some(item=>item.id===parent.shapeId));
          assert.equal(shape.placeholderSources.autofit,undefined);
          implicit(shape);
          shape.placeholderSources.autofit='master';
          inherited++;
        }
        assert.equal(inherited,24);
      }
      assert.equal(typeof current.snapshot,'string');
      delete old.snapshot;
      delete current.snapshot;
    }
    assert.deepEqual(current,old);
    const defaults={product:'standard',version:'1',platform:'macOS',language:'zh-CN',fonts:'host',purpose:'display'};
    const policy=target=>engine.project(id,{view:'document-policy',target});
    const standard=await policy(defaults);
    const other=await policy({...defaults,product:'alternate-reader',version:'1.0'});
    const restored=await policy(defaults);
    assert.notEqual(standard.key,other.key);
    assert.deepEqual(standard,restored);
    assert.ok(standard.decisions.length);
    await assert.rejects(policy({...defaults,version:''}),/版本|version/);
    assert.equal(digest(JSON.stringify(await engine.project(id,options))),page.sha);
    write('policies',{standard,other,restored});
  }
  await select(target);
  assert.equal(JSON.stringify(entry()),snapshot);
  assert.deepEqual(await status(),state);
  assert.deepEqual({sha:file(path),mtime:statSync(path).mtimeMs},source);
  const result={id,state,source,value,page,unchanged:true};
  if (phase==='draft') {
    write(phase,result);
    process.exit(41);
  }
  assert.equal(value,draft().value);
  if (fmt==='pdf') assert.deepEqual(page.resource,draft().page.resource);
  if (fmt==='docx') {
    // Retain the byte-for-byte check of all fields exposed by the previous
    // release. The two additional fields are checked above using settings.xml.
    const baseline=read(join(out,'draft-page.json'));
    const common=JSON.parse(data);
    for (const field of ['proofState','diagnostics']) {
      if (!(field in baseline.word.settings)) delete common.word.settings[field];
    }
    assert.equal(digest(JSON.stringify(common)),draft().page.sha);
    if (phase==='cold') assert.equal(page.sha,read(join(out,'replay.json')).page.sha);
  }
  if (fmt==='xlsx') assert.equal(page.sha,draft().page.sha);
  if (phase==='replay') {
    await call('command',{revision:state.revision,direction:'undo'});
    result.undo=await select(initial);
    await call('command',{revision:(await status()).revision,direction:'redo'});
    result.redo=await select(target);
    await call('save');
    result.saved=await status();
    assert.equal(result.saved.dirty,false);
    assert.equal(result.saved.version,file(path));
  }
  write(phase,result);
  await app.close();
}
