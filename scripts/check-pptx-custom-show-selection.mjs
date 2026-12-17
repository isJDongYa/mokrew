// P054: actual document tools, independent read windows and an inactive show.
// Use a disposable local project. Inputs and expected values come from the AST.
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { changedParts, sha256 } from './pptx-external-agent-roundtrip.mjs';

const [fixtureRoot, out] = process.argv.slice(2).map(p => resolve(p));
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { RunningTree } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
const name = 'pptx-09-native-show-settings.pptx';
const source = join(fixtureRoot, name);
const bytes = readFileSync(source);
mkdirSync(out);
const area = join(out,'project');
mkdirSync(area);
const path = join(area,name);
writeFileSync(path,bytes,{flag:'wx'});
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(out,'home');
const engine = new RunningTree(join(out,'state'));
const record = { build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(), source:sha256(bytes),
  reads:[], rejected:[], states:[] };
try {
  const { id:workspace } = await engine.dispatch('workspace.add',{path:area});
  const open = async () => (await engine.dispatch('document.open',{workspace,path})).id;
  let id=await open();
  const invoke=async (name,input) => {
    let result=await engine.dispatch('tool.invoke',{workspace,name,input:{id,...input}});
    if(result.detailResource)result=JSON.parse(engine.resources.bytes(result.detailResource).toString());
    assert.ok(result.ok,result.text);
    return JSON.parse(result.text);
  };
  const state=()=>engine.dispatch('document.status',{id});
  const read=async pptx=>{
    const result=await invoke('document_read',{pptx});
    assert.equal(result.document.readSource,'live');
    assert.equal(result.document.revision,(await state()).revision);
    assert.ok(result.content.snapshot);
    return result.content;
  };
  const selector={scope:'slides',detail:true};
  const list=await read(selector);
  const first=list.pptx.customShows.items[0];
  const base=list.pptx.slides.items, ids=base.map(s=>s.slideId);
  assert.equal(first.id,'1');
  assert.deepEqual(ids,['256','257','258','259','260']);
  const routes=[ids[0],ids[3],ids[4]];
  const extra=Array.from({length:113},(_,i)=>ids[[2,4,2,1,0,3][i%6]]);
  const checkRange=async (name,values,limit)=>{
    const before=await state();
    const roster=await read(selector);
    const { snapshot }=roster;
    const byName=roster.pptx.customShows.items.filter(s=>s.name===name);
    assert.equal(byName.length,1);
    const show=byName[0];
    assert.deepEqual(roster.pptx.showOrder.items.map(s=>s.page),[2,4]);
    assert.equal(show.count,values.length);
    const current=[], windows=[];
    let offset=0;
    do {
      const q=await read({...selector,customShowId:show.id,snapshot,offset,limit});
      assert.equal(q.snapshot,snapshot);
      const {members,customShow}=q.pptx;
      assert.deepEqual(customShow,show);
      assert.equal(members.total,values.length);assert.equal(members.offset,offset);
      assert.equal(members.items.length,Math.min(limit,values.length-offset));
      current.push(...members.items);
      assert.equal(members.nextOffset,current.length<values.length?current.length:undefined);
      windows.push([offset,members.items.length]);
      offset=members.nextOffset;
    } while(offset!==undefined);
    assert.deepEqual(current,values.map((s,i)=>{
      const page=ids.indexOf(s);
      return {position:i+1,slideId:s,page:page+1,hidden:base[page].hidden,nodeId:base[page].nodeId};
    }));
    assert.deepEqual(await state(),before);
    record.reads.push({name,revision:before.revision,windows,show,members:current});
    return {snapshot,customShowId:show.id};
  };
  const invalid=async (label,pptx,pattern)=>{
    const before=await state();
    await assert.rejects(()=>read(pptx),pattern);
    assert.deepEqual(await state(),before);
    record.rejected.push({label,revision:before.revision});
  };
  const bad={...selector,customShowId:first.id};
  for(const [label,value,pattern] of [
    ['unknown',{customShowId:'Unknown'},/找不到/],
    ['unsupported scope',{scope:'overview'},/customShowId/],
    ['missing details',{detail:false},/customShowId/],
    ['slide ID',{slideId:ids[0]},/customShowId/],
    ['page and show',{page:1},/customShowId/],
    ['shape and show',{shapeId:'2'},/customShowId/],
    ['index and show',{indexOnly:true},/indexOnly/],
    ['continuation without snapshot',{offset:1},/snapshot/],
  ])await invalid(label,{...bad,...value},pattern);
  const initial=await checkRange(first.name,routes,1);
  const nextName='Repeated and hidden members';
  const start=await state();
  await invoke('document_edit',{enterEdit:true,revision:start.revision,
    command:{kind:'presentation.addCustomShow',name:nextName,slideIds:extra}});
  const live=await state();
  assert.equal(live.revision,start.revision+1);
  await invalid('stale after edit',{...selector,...initial,offset:1},/快照/);
  const current=await checkRange(nextName,extra,17);
  await checkRange(first.name,routes,2);
  await engine.dispatch('document.command',{id,direction:'undo',revision:live.revision});
  const undo=await state();
  await invalid('stale following undo',{...selector,...current,offset:17},/快照/);
  await invalid('removed by undo',{...selector,customShowId:current.customShowId},/找不到/);
  await checkRange(first.name,routes,1);
  await engine.dispatch('document.command',{id,direction:'redo',revision:undo.revision});
  const redo=await state();
  await invalid('stale following redo',{...selector,...current,offset:17},/快照/);
  const final=await checkRange(nextName,extra,100);
  assert.deepEqual(readFileSync(path),bytes);
  await invoke('document_save',{revision:redo.revision});
  const saved=readFileSync(path);
  const parts=changedParts(bytes,saved);
  assert.deepEqual(parts,['ppt/presentation.xml']);
  await engine.dispatch('document.discard',{id});
  const oldId=id;
  id=await open();assert.notEqual(id,oldId);
  const reopened=await state();
  assert.equal(reopened.revision,0);assert.equal(reopened.dirty,false);
  await invalid('closed session',{...selector,...final,offset:100},/快照/);
  await checkRange(first.name,routes,2);
  await checkRange(nextName,extra,13);
  assert.deepEqual(readFileSync(source),bytes);
  assert.deepEqual(readFileSync(path),saved);
  record.states=[start,live,undo,redo,reopened].map(({revision,cursor,dirty})=>({revision,cursor,dirty}));
  Object.assign(record,{parts,saved:sha256(saved)});
  await engine.dispatch('document.discard',{id});
  writeFileSync(join(out,'report.json'),JSON.stringify(record,null,2)+'\n',{flag:'wx'});
  console.log(record.reads.length,'reads,',record.rejected.length,'rejections,',record.saved);
} finally {await engine.close()}
