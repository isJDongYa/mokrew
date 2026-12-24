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
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { after, before, test } from 'node:test';
import { unzipSync } from 'fflate';
import { createAgentWorkspace, invokeDocumentTool, readToolResult } from '../document-agent-fixture.mjs';
import { derive } from '../pptx-derive-performance.mjs';
import { changedParts, sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { decks } from './support/deck.mjs';
import { nestedCenter } from './support/nested-center.mjs';
import { changeChartPoint, slideSamples } from './support/slide-samples.mjs';

const { read:fixture, output, build } = decks('agent-operations');
const area = createAgentWorkspace(output);
let runtime, workspace;
const checks = [], samples = new Map();
before(async () => {
  runtime = await area.restart();
  ({id:workspace} = await runtime.dispatch('workspace.add', {path:area.project}));
});
after(async () => {
  await area.close();
  writeFileSync(join(output,'report.json'), JSON.stringify({build, checks}, null, 2)+'\n');
  for (const [code,bytes] of samples) {
    if (slideSamples[code]) assert.equal(sha256(fixture(slideSamples[code])), sha256(bytes));
  }
});
function sample(code) {
  if (!samples.has(code)) samples.set(code, slideSamples[code] ? fixture(slideSamples[code])
    : derive(Number(code.slice(1)), sample('P101'), new Date(2026,11,16,10,23,14)));
  return samples.get(code);
}
const page1 = {scope:'slide',page:1,limit:4};
const hide = (slideId, hidden = true) => ({kind:'presentation.setSlideHidden', slideId, hidden});
const stale = /版本|修订|快照|刷新|过期/u;

async function openCopy(t,code) {
  const original = sample(code), path = join(area.project, code+'-'+checks.length+'.pptx');
  const record = {test:t.name, code, input:sha256(original), commands:[], saves:[]};
  checks.push(record);
  writeFileSync(path,original,{flag:'wx'});
  let id, native, committed = original;
  const call = (action,args) => runtime.dispatch('document.'+action, {id,...args});
  const status = () => call('status');
  const tool = (name,args) => readToolResult(runtime,workspace,name,{id,...args});
  const open = async () => {
    ({id} = await call('open',{workspace,path}));
    native = runtime.tree.startById('mokrew.document.pptx').get(id).native;
    assert.ok(native.ast().presentation.slides.length > 0);
    assert.equal(native.state().dirty,false);
  };
  const close = async () => {
    if (id) await call('discard');
    id = undefined;
  };
  t.after(close);
  await open();
  const reopen = async () => {
    const prior = id;
    await close();
    await open();
    assert.notEqual(id,prior);
    return prior;
  };
  const disk = () => assert.equal(sha256(readFileSync(path)),sha256(committed));
  const deck = () => native.ast().presentation;
  const stable = async check => {
    const ast = native.ast(), before = native.state(), state = await status();
    try { return await check() }
    finally {
      assert.equal(native.ast(),ast);
      assert.deepEqual(native.state(),before);
      const live = await status();
      for (const key of ['revision','dirty','canUndo','canRedo','cursor','cleanCursor','astRevision']) {
        assert.equal(live[key],state[key],key);
      }
    }
  };
  const read = (pptx = page1) => stable(async () => {
    const {document,content} = await tool('document_read',{pptx});
    assert.equal(document.readSource,'live');
    assert.equal(document.revision,(await status()).revision);
    assert.equal(content.revision,native.state().revision);
    assert.ok(content.snapshot);
    return content;
  });
  const trial = async command => {
    const {revision} = await status();
    const {preflight} = await stable(() => tool('document_edit',{command,revision,dryRun:true,enterEdit:true}));
    assert.ok(preflight.valid && preflight.wouldChange);
  };
  const edit = async (command,route = 'tool',requestId) => {
    if (route === 'command' && (await status()).mode !== 'edit') await call('mode',{edit:true,revision:(await status()).revision});
    const {revision} = await status(), previous = native.ast();
    const result = route === 'command' ? await call('command',{command,revision})
      : await tool('document_edit',{command,revision,enterEdit:true,requestId:requestId ?? 'change-'+record.commands.length});
    const current = await status();
    assert.equal(current.revision,revision+1);
    assert.notEqual(native.ast(),previous);
    assert.ok(current.dirty && current.canUndo);
    record.commands.push({route,command:command.kind,revision:current.revision});
    disk();
    return result;
  };
  const undo = async () => {
    const {revision} = await status();
    await call('command',{direction:'undo', revision});
    assert.equal((await status()).revision,revision+1);
    disk();
  };
  const save = async () => {
    const {revision} = await status();
    const result = await tool('document_save',{revision});
    const current = await status(), bytes = readFileSync(path);
    const changed = changedParts(committed,bytes);
    assert.ok(!current.dirty && !native.state().dirty && !result.dirty);
    assert.ok(current.revision > revision);
    assert.equal(current.revision,result.revision);
    assert.equal(current.version,sha256(bytes));
    assert.equal(result.version,current.version);
    committed = bytes;
    record.saves.push({changed,version:result.version,revision:result.revision});
    return {changed,bytes};
  };
  return {path, original, id, native, record, deck, call, status, tool, stable, read, trial, edit, undo, disk, save, close, reopen};
}

function verifyVisibility(saved,slide) {
  assert.deepEqual(saved.changed,[slide.sourcePart]);
  const xml = Buffer.from(unzipSync(saved.bytes)[slide.sourcePart]).toString();
  const marker = /<(?:\w+:)?sld\s[^>]*?\bshow=['"]([^'"]+)/u.exec(xml)?.[1];
  assert.equal(['0','false'].includes(marker),slide.hidden);
}

for (const code of ['P046','P115']) test('A-01 A-08 A-12 '+code+' | released handles and persisted visibility', async t => {
  const c = await openCopy(t,code);
  const first = (await c.read()).pptx.slide;
  assert.equal(first.page,1);
  const old = await c.reopen();
  await assert.rejects(() => c.tool('document_read',{id:old,pptx:page1}));
  await c.edit(hide(first.slideId,!first.hidden));
  const live = (await c.read()).pptx.slide;
  assert.notEqual(live.hidden,first.hidden);
  c.disk();
  const saved = await c.save();
  await c.reopen();
  const final = (await c.read()).pptx.slide;
  assert.equal(final.slideId,first.slideId);
  assert.equal(final.hidden,live.hidden);
  verifyVisibility(saved,final);
});

test('A-02 P046 | native projection, command preview and tool serialization agree twice', async t => {
  const c = await openCopy(t,'P046');
  const json = value => JSON.parse(JSON.stringify(value));
  for (const selector of [page1,{scope:'slides',limit:12,detail:true}]) {
    const args = {view:'pptx-agent-ast', selector};
    for (let i=0; i<2; i++) await c.stable(async () => {
      const result = await c.read(selector);
      assert.deepEqual(json(c.native.preview(args).pptx),result.pptx);
      assert.deepEqual(json((await c.call('preview',args)).content.pptx),result.pptx);
    });
  }
  c.disk();
});

async function pages(c,selector,read = c.read) {
  const rows = [], ids = c.deck().slides.map(s => s.id);
  let snapshot;
  do {
    const result = await read({...selector,snapshot,scope:'slides',offset:rows.length});
    snapshot ??= result.snapshot;
    assert.equal(result.snapshot,snapshot);
    const {slides} = result.pptx;
    assert.equal(slides.total,ids.length);
    assert.equal(slides.offset,rows.length);
    assert.equal(slides.items.length,Math.min(selector.limit,ids.length-rows.length));
    rows.push(...slides.items);
    assert.equal(slides.nextOffset,rows.length < ids.length ? rows.length : undefined);
  } while (rows.length < ids.length);
  assert.equal(new Set(ids).size,ids.length);
  assert.deepEqual(rows.map(s => s.slideId),ids);
  return rows;
}

test('A-03 B300 | reject stale windows and relocate both complete and index-only reads', async t => {
  const c = await openCopy(t,'B300');
  const list = {scope:'slides',limit:16};
  const old = await c.read(list), first = old.pptx.slides.items[0];
  await c.edit(hide(first.slideId,!first.hidden),'command');
  await assert.rejects(() => c.read({...list,offset:16,snapshot:old.snapshot}),stale);
  const fresh = await c.read({scope:'slide',slideId:first.slideId});
  assert.notEqual(fresh.snapshot,old.snapshot);
  assert.notEqual(fresh.pptx.slide.hidden,first.hidden);
  const complete = await pages(c,list);
  assert.equal(complete.length,300);
  assert.ok(complete.every(slide => slide.layout && slide.master && slide.theme && slide.background));
  for (const limit of [4,10]) assert.deepEqual(await pages(c,{limit}),complete);
  const index = await pages(c,{...list,indexOnly:true});
  for (const [i,s] of c.deck().slides.entries()) {
    assert.equal(typeof complete[i].name,'string');
    assert.deepEqual(index[i],{slideId:s.id,nodeId:'pptx:slide:'+s.id,page:i+1,
      name:complete[i].name,hidden:s.hidden===true,sourcePart:s.partPath});
  }
  const implicit = await c.read(list);
  assert.deepEqual(await c.read({...list,indexOnly:false}),implicit);
  assert.deepEqual(implicit.pptx.slides.items,complete.slice(0,16));
  const show = (await c.read({...list,detail:true})).pptx;
  assert.deepEqual(show.slides,implicit.pptx.slides);
  assert.ok(show.showOrder);
  for (const invalid of [{detail:true},{indexOnly:'true'},{scope:'overview'},{offset:16},
    {offset:16,snapshot:old.snapshot},{limit:101}]) {
    await assert.rejects(() => c.read({...list,indexOnly:true,...invalid}));
  }
  c.disk();
  Object.assign(c.record,{rows:index.length,index:sha256(JSON.stringify(index)),summary:sha256(JSON.stringify(complete))});
});

for (const code of ['B30','B100','B300']) test('A-04 '+code+' | 32 dry runs, edits and live reads', async t => {
  const c = await openCopy(t,code);
  const initial = (await c.read()).pptx.slide;
  const {revision} = await c.status();
  for (let i=1; i<=32; i++) {
    const command = hide(initial.slideId,i%2 ? !initial.hidden : initial.hidden);
    await c.trial(command);
    await c.edit(command);
    const current = (await c.read()).pptx.slide;
    assert.equal(current.slideId,initial.slideId);
    assert.equal(current.hidden,command.hidden);
    assert.equal((await c.status()).revision,revision+i);
  }
});

for (const mode of ['single','batch']) test('A-05 P046 | '+mode+' undo depth and failed transaction', async t => {
  const c = await openCopy(t,'P046');
  const commands = c.deck().slides.slice(0,4).map(s => hide(s.id));
  const batch = commands => ({kind:'document.batch',commands});
  assert.equal(commands.length,4);
  const work = mode === 'single' ? commands : [batch(commands)];
  for (const command of work) await c.edit(command);
  assert.ok(c.deck().slides.slice(0,4).every(s => s.hidden));
  for (let i=0; i<work.length; i++) await c.undo();
  assert.ok(!(await c.status()).canUndo);
  await assert.rejects(() => c.stable(async () => c.tool('document_edit',{
    command:batch([...commands,hide('987654321')]),revision:(await c.status()).revision})));
  assert.ok(c.deck().slides.every(s => !s.hidden));
  c.disk();
});

test('A-06 P046 | successful and failed requests at the 128-entry replay limit', async t => {
  const c = await openCopy(t,'P046');
  const request = {command:hide('256'),enterEdit:true,revision:(await c.status()).revision,requestId:'first'};
  const accepted = await c.edit(request.command,'tool',request.requestId);
  const repeat = args => c.tool('document_edit',{...request,...args});
  const next = {command:hide('257'),requestId:'retry'};
  const {revision} = await c.status();
  await c.stable(async () => {
    const replay = await repeat();
    assert.equal(accepted.revision,replay.revision);
    for (let i=0; i<80; i++) {
      assert.deepEqual(await repeat(),replay);
      await assert.rejects(() => repeat(next),stale);
    }
    assert.deepEqual(await Promise.all([repeat(),repeat()]),[replay,replay]);
    await assert.rejects(() => repeat({command:next.command}),/已用于其他/u);
    for (let i=1; i<128; i++) {
      assert.equal((await repeat({requestId:'same-'+i,revision})).revision,revision);
    }
    assert.deepEqual(await repeat(),replay);
    const pending = {requestId:'pending'};
    await assert.rejects(() => repeat({...pending,command:next.command}),stale);
    assert.deepEqual(await repeat(),replay);
    await assert.rejects(() => repeat({...pending,revision,command:hide('987654321')}));
    assert.deepEqual(await repeat(),replay);
    const apply = () => repeat({...pending,revision});
    const [a,b] = await Promise.all([apply(),apply()]);
    assert.equal(a.revision,revision);
    assert.deepEqual(b,a);
    await assert.rejects(() => repeat(),stale);
    assert.deepEqual(await apply(),a);
    await assert.rejects(() => repeat({...pending,revision,command:next.command}),/已用于其他/u);
  });
  assert.ok((await c.read()).pptx.slide.hidden);
  await c.undo();
  assert.ok(!(await c.read()).pptx.slide.hidden && !(await c.status()).canUndo);
  await c.edit(next.command,'tool',next.requestId);
  assert.ok(c.deck().slides[1].hidden);
  await c.undo();
  assert.ok(!c.deck().slides[1].hidden && !(await c.status()).canUndo);
  c.record.replayWindow = 128;
});

test('A-07 A-10 P046 | shared edits survive a disk conflict in a separate recovery file', async t => {
  const c = await openCopy(t,'P046');
  await c.edit(hide('256'),'command');
  assert.equal((await c.read()).pptx.slide.hidden,true);
  await c.edit(hide('257'));
  const view = await c.stable(() => c.call('preview',{view:'workbench'}));
  assert.ok(view.content.presentation.slides.slice(0,2).every(s => s.hidden));
  c.disk();
  const replacement = sample('P047');
  writeFileSync(c.path,replacement);
  const {revision} = await c.status();
  await assert.rejects(() => c.stable(() => c.tool('document_save',{revision})),/磁盘|外部/u);
  assert.deepEqual(readFileSync(c.path),replacement);
  assert.ok((await c.status()).dirty);
  const path = c.path+'.recovered.pptx';
  const saved = await c.tool('document_save',{revision,path});
  assert.deepEqual(readFileSync(c.path),replacement);
  assert.equal(saved.dirty,false);
  assert.equal(saved.version,sha256(readFileSync(path)));
  await c.close();
  for (const page of [1,2,3]) {
    const result = await c.tool('document_read',{path,pptx:{scope:'slide',page}});
    assert.equal(result.document.readSource,'saved');
    assert.equal(result.content.pptx.slide.hidden,page < 3);
  }
  Object.assign(c.record,{replacement:sha256(replacement),recovered:saved.version});
});

test('A-09 P046 | stale intent can be retried after locating the target at the saved revision', async t => {
  const c = await openCopy(t,'P046');
  await c.edit(hide('256'));
  const {revision} = await c.status(), requestId = 'retry-after-save';
  await c.save();
  const {revision:valid} = await c.status();
  await assert.rejects(() => c.stable(() => c.tool('document_edit',{
    revision,requestId,enterEdit:true,command:hide('257')})),stale);
  const target = (await c.read({scope:'slide',slideId:'257'})).pptx.slide;
  assert.equal(target.page,2);
  assert.equal(target.hidden,false);
  await c.edit(hide(target.slideId),'tool',requestId);
  assert.ok(c.deck().slides[1].hidden);
  assert.equal((await c.status()).revision,valid+1);
  await c.undo();
  assert.ok(!c.deck().slides[1].hidden && c.deck().slides[0].hidden);
});

test('A-11 P115 | detailed windows cross two external resources without losing any slides', async t => {
  const c = await openCopy(t,'P115');
  const small = await c.read({scope:'slides',limit:1});
  assert.equal(small.pptx.slides.items.length,1);
  const window = (await c.read({scope:'slides',limit:4,detail:true})).pptx.slides;
  assert.equal(window.items.length,4);
  assert.equal(window.nextOffset,4);
  const resources = [];
  const rows = await c.stable(() => pages(c,{limit:100,detail:true},async pptx => {
    const reply = await runtime.dispatch('tool.invoke',{workspace,name:'document_read',input:{id:c.id,pptx}});
    assert.ok(reply.detailResource);
    const bytes = runtime.resources.bytes(reply.detailResource);
    resources.push(sha256(bytes));
    const envelope = JSON.parse(bytes.toString());
    assert.ok(envelope.ok);
    const {content,document} = JSON.parse(envelope.text);
    assert.equal(document.readSource,'live');
    assert.equal(document.revision,(await c.status()).revision);
    assert.equal(content.revision,c.native.state().revision);
    return content;
  }));
  assert.equal(rows.length,160);
  assert.equal(new Set(resources).size,2);
  assert.deepEqual(window.items,rows.slice(0,4));
  c.disk();
  c.record.resources = resources;
});

test('A-13 P130 | relocate a grouped shape and verify the saved image at its new center', async t => {
  const c = await openCopy(t,'P130');
  const target = {slideId:'258',shapeId:'71'};
  async function locate() {
    const {snapshot} = await c.read({scope:'slide',slideId:target.slideId});
    const center = nestedCenter(c.deck().slides[2]);
    const query = {scope:'region',slideId:target.slideId,snapshot,region:{x:center.x-2,y:center.y-2,width:4,height:4}};
    const {hits} = (await c.read(query)).pptx;
    const hit = hits.items.find(item => item.shapeId === target.shapeId);
    assert.deepEqual(hit.groupPath,['79','78']);
    const {shape} = (await c.read({scope:'shape',...target})).pptx;
    assert.deepEqual(shape.groupPath,hit.groupPath);
    const pixels = await c.stable(async () => {
      const {id,astRevision} = await c.status();
      const result = await invokeDocumentTool(runtime,workspace,'document_render',{id,page:3,width:960,snapshot});
      const metadata = JSON.parse(result.text);
      assert.equal(metadata.snapshot,snapshot);
      assert.equal(metadata.revision,astRevision);
      assert.equal(sha256(runtime.resources.bytes(result.resources[0])),metadata.sha256);
      return metadata.sha256;
    });
    return {query,center,pixels,bounds:shape.bounds};
  }
  const initial = await locate();
  const bounds = {...initial.bounds,x:initial.bounds.x+127000};
  const command = {kind:'presentation.setShapeTransform',...target,bounds};
  const {capabilities} = (await c.read({scope:'capabilities',...target})).pptx;
  assert.ok(capabilities.operations.some(op => op.command === command.kind && op.status === 'candidate'));
  await c.trial(command);
  await c.edit(command);
  await assert.rejects(() => c.read(initial.query),stale);
  const live = await locate();
  assert.equal(live.bounds.x,bounds.x);
  assert.notDeepEqual(live.center,initial.center);
  assert.notEqual(live.pixels,initial.pixels);
  assert.deepEqual((await c.save()).changed,['ppt/slides/slide3.xml']);
  await c.reopen();
  const fresh = await locate();
  assert.deepEqual(fresh.center,live.center);
  assert.equal(fresh.pixels,live.pixels);
  c.record.locations = [initial,live,fresh].map(({center,pixels}) => ({center,pixels}));
});

for (const code of ['P078','P138']) test('A-14 '+code+' | chart B3, cached point and shared workbook ownership', async t => {
  const c = await openCopy(t,code);
  const shared = code === 'P138', prior = shared ? 38 : 39;
  const target = {slideId:'257',shapeId:shared ? '5' : '6'};
  async function point(slideId,value) {
    const query = {scope:'chart',...target,slideId,seriesIndex:0,pointIndex:1};
    const cached = (await c.read(query)).pptx.chart;
    assert.equal(cached.series.selectedPoint.value,value);
    const linked = (await c.read({...query,detail:true})).pptx.chart;
    assert.equal(linked.source.kind,'embedded');
    assert.equal(linked.pointSource.reference,'B3');
    assert.equal(linked.pointSource.value,value);
    assert.ok(linked.pointSource.matchesCache);
    return linked.source.partPath;
  }
  const source = await point('257',prior);
  if (shared) assert.equal(await point('258',prior),source);
  const change = changeChartPoint(c.deck(),target);
  await c.trial(change);
  await c.edit(change);
  await point('257',71);
  if (shared) await point('258',prior);
  const {changed,bytes} = await c.save();
  await c.reopen();
  const workbook = await point('257',71), parts = unzipSync(bytes);
  assert.ok(changed.includes(workbook));
  if (shared) {
    assert.equal(await point('258',prior),source);
    assert.notEqual(workbook,source);
    assert.deepEqual(parts[source],unzipSync(c.original)[source]);
  }
  const xml = Buffer.from(unzipSync(parts[workbook])['xl/worksheets/sheet1.xml']).toString();
  assert.match(xml,/<(?:\w+:)?c\b[^>]*?r="B3"[^>]*>\s*<(?:\w+:)?v>71(?:\.0+)?<\//u);
  Object.assign(c.record,{source,workbook,prior,B3:71});
});

for (const mode of ['separate','combined']) for (const rename of [false,true]) {
  test('A-15 B300 | '+mode+' saves ending with '+(rename ? 'rename' : 'restored visibility'), async t => {
    const c = await openCopy(t,'B300');
    const first = (await c.read()).pptx.slide, name = 'Checked at four';
    const shapeId = c.deck().slides[0].elements[0].id;
    const prior = c.deck().slides[0].elements[0].name;
    for (let i=1; i<=4; i++) {
      const hidden = i%2 || (i===4 && rename) ? !first.hidden : first.hidden;
      const op = i===4 && rename ? {kind:'presentation.setShapeName',slideId:first.slideId,shapeId,name}
        : hide(first.slideId,hidden);
      await c.edit(op);
      const live = (await c.read()).pptx.slide;
      assert.equal(live.hidden,hidden);
      if (mode === 'separate' || i===4) {
        const saved = await c.save();
        if (saved.changed.length) verifyVisibility(saved,live);
        else assert.ok(!rename && mode === 'combined' && i===4);
        assert.equal((await c.read()).pptx.slide.hidden,hidden);
      }
    }
    await c.reopen();
    assert.equal((await c.read()).pptx.slide.hidden,rename ? !first.hidden : first.hidden);
    assert.equal(c.deck().slides[0].elements[0].name,rename ? name : prior);
  });
}
