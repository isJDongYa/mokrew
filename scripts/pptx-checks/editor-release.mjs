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
import { randomUUID } from 'node:crypto';
import { readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { withAgentWorkspace } from '../document-agent-fixture.mjs';
import { treeLock } from '../document-check.mjs';
import { derive } from '../pptx-derive-performance.mjs';
import { sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { decks } from './support/deck.mjs';

const { build, output, read } = decks('editor-release');
const { formats } = JSON.parse(readFileSync(treeLock, 'utf8')).selection;
const original = read('pptx-01-operations-briefing.pptx');
const replacement = read('pptx-02-shapes-groups-and-layering.pptx');
const checks = [], reopened = [];

await withAgentWorkspace(output, async (area, engine) => {
  const { id: workspace } = await engine.dispatch('workspace.add', {path:area});
  const provider = engine.tree.startById('mokrew.document.pptx');
  const doc = (op, data) => engine.dispatch('document.' + op, {workspace, ...data});
  const slide = (id, page) => doc('preview', {id, view:'pptx-agent-ast', selector:{scope:'slide', page}});
  const documents = engine.tree.startById('mokrew.documents');
  const large = read('pptx-70-large-composite-geometry.pptx');
  const derived = derive(300, read('pptx-55-audio-video-captions.pptx'), new Date(2026,11,16,10,23,14));
  const sources = {B300:[derived,300], P046:[original,12], P115:[large,160]};
  const prior = new Map(), seen = new WeakSet();
  async function openAndRelease(key, stage, content = key) {
    const [bytes, count] = sources[content], path = join(area, key + '.pptx'), client = randomUUID();
    if (stage !== 'reopen') writeFileSync(path, bytes, {flag:stage === 'first' ? 'wx' : 'w'});
    const {id, revision, version, dirty} = await doc('open', {path, editor:true, pptxEditorClient:client});
    const native = provider.get(id).native, ast = native.ast();
    for (const value of [native, ast]) {
      assert.ok(!seen.has(value));
      seen.add(value);
    }
    assert.ok(!dirty);
    const slides = ast.presentation.slides;
    assert.equal(slides.length, count);
    const identity = sha256(Buffer.from(JSON.stringify(slides.map(s => [s.id, s.relationshipId, s.partPath]))));
    const state = {id, revision, version, identity};
    const before = prior.get(key);
    if (stage === 'first') prior.set(key, state);
    else if (stage === 'reopen') assert.deepEqual(state, before);
    else {
      assert.equal(id, before.id);
      assert.ok(revision > before.revision);
      assert.notEqual(version, before.version);
      assert.equal(identity, prior.get(content).identity);
    }
    assert.equal((await doc('preview', {id, view:'workbench'})).content.presentation.slides.length, count);
    assert.deepEqual(await doc('releasePptxEditor', {id, client, revision}), {released:true});
    assert.throws(() => provider.get(id), /文档未打开/u);
    assert.ok(Object.values(native.retainedState()).every(value => value === 0));
    for (const pool of [documents.engines, documents.originals, documents.sourceStamps]) assert.equal(pool.size, 0);
    const saved = engine.store.read().documents.find(d => d.id === id);
    assert.equal(saved.path, path);
    assert.equal(saved.version, version);
    assert.equal(saved.history.length, 0);
    assert.equal(sha256(readFileSync(path)), sha256(bytes));
    reopened.push({key, stage, content, count, ...state});
  }
  for (const stage of ['first', 'reopen']) for (const key of Object.keys(sources)) await openAndRelease(key, stage);
  await openAndRelease('P046', 'changed', 'P115');

  // Exchange a private working copy after the disk read, before parsing completes.
  const files = documents.files, path = join(area, 'latest.pptx');
  const reads = [];
  let exchange = false;
  documents.files = {...files, readFileSync(file, ...args) {
    const bytes = files.readFileSync(file, ...args);
    if (file === path) {
      reads.push(sha256(bytes));
      if (exchange) {
        exchange = false;
        writeFileSync(path + '.next', original, {flag:'wx'});
        renameSync(path + '.next', path);
      }
    }
    return bytes;
  }};
  try {
    writeFileSync(path, large, {flag:'wx'});
    const inspect = async count => {
      const {id} = await doc('open', {path});
      const result = await slide(id, 1), ast = provider.get(id).native.ast();
      assert.equal(ast.presentation.slides.length, count);
      assert.equal(result.content.pptx.slide.slideId, ast.presentation.slides[0].id);
      return {id, ast};
    };
    const first = await inspect(160);
    assert.deepEqual(reads, [sha256(large)]);
    for (let repeat = 0; repeat < 2; repeat++) {
      const before = reads.length, same = await inspect(160);
      assert.equal(same.id, first.id);
      assert.strictEqual(same.ast, first.ast);
      if (repeat) assert.equal(reads.length, before);
      assert.equal(documents.sourceStamps.has(first.id), true);
    }
    await doc('discard', {id:first.id});
    const before = reads.length, fresh = await inspect(160);
    assert.notEqual(fresh.id, first.id);
    assert.notStrictEqual(fresh.ast, first.ast);
    assert.equal(reads.length, before + 1);
    assert.ok(reads.every(digest => digest === sha256(large)));
    await doc('discard', {id:fresh.id});
    exchange = true;
    const captured = await inspect(160);
    assert.equal(exchange, false);
    const changed = await inspect(12);
    assert.equal(changed.id, captured.id);
    assert.notStrictEqual(changed.ast, captured.ast);
    assert.equal(sha256(readFileSync(path)), sha256(original));
    await doc('discard', {id:changed.id});
    checks.push('repeat-open', 'discard-open', 'replace-during-read');
  } finally { documents.files = files; }
  async function check(name, act) {
    const path = join(area, name + '.pptx');
    writeFileSync(path, original);
    const open = pptxEditorClient => doc('open', {path, editor:true, pptxEditorClient});
    const client = randomUUID();
    const {id, revision} = await open(client);
    const instance = provider.get(id).native;
    const stored = () => assert.ok(engine.store.read().documents.some(d => d.id === id), name);
    const released = () => {
      stored();
      assert.throws(() => provider.get(id), /文档未打开/u);
      assert.ok(Object.values(instance.retainedState()).every(value => value === 0));
    };
    const release = async (token, version = revision, expected = false) => {
      const result = await doc('releasePptxEditor', {id, client:token, revision:version});
      assert.deepEqual(result, {released:expected}, name);
      if (expected) released();
      else {
        stored();
        assert.equal(provider.get(id).native, instance, name);
      }
    };
    const status = () => doc('status', {id});
    const change = (direction, version) => doc('command', {id, direction, revision:version});
    const edit = async () => {
      await doc('mode', {id, edit:true});
      return doc('command', {id, revision:(await status()).revision,
        command:{kind:'presentation.setSlideHidden', slideId:'256', hidden:true}});
    };
    await act({id, path, client, open, release, released, status, change, edit, revision});
    checks.push(name);
  }

  await check('two-windows', async ({id, open, client, release, status, revision}) => {
    const second = randomUUID();
    assert.equal((await open(second)).id, id);
    await release(randomUUID());
    await release(client);
    await release(client);
    await release(second, revision, true);
    assert.equal((await open(randomUUID())).id, id);
    assert.equal((await status()).revision, revision);
    assert.equal((await slide(id, 1)).content.pptx.slide.slideId, '256');
  });
  await check('invalid-owner', async ({open, client, release, revision, status}) => {
    const before = await status();
    for (const token of [undefined, null, '', 'invalid']) {
      await assert.rejects(open(token), /持有者标识/u);
      assert.deepEqual(await status(), before);
    }
    await release(client, revision, true);
  });
  await check('stale', ({client, release, revision}) => release(client, revision + 1));
  await check('changed-source', async ({path, client, release}) => {
    writeFileSync(path, replacement);
    await release(client);
  });
  await check('missing-source', async ({path, client, release}) => {
    unlinkSync(path);
    await release(client);
  });
  await check('dirty', async ({client, release, edit, status}) => {
    const {revision} = await edit();
    await release(client, revision);
    assert.ok((await status()).dirty);
  });
  await check('redo-history', async ({client, release, edit, change, status}) => {
    const {revision} = await edit();
    await change('undo', revision);
    const state = await status();
    assert.ok(state.canRedo && !state.dirty);
    await release(client, state.revision);
    await change('redo', state.revision);
    assert.ok((await status()).dirty);
  });
  await check('saved-history', async ({id, client, release, edit, change, status}) => {
    const {revision} = await edit();
    await doc('save', {id, revision});
    const state = await status();
    assert.ok(!state.dirty && state.canUndo);
    await release(client, state.revision);
    await change('undo', state.revision);
    assert.ok((await status()).dirty);
  });
  await check('workspace', async ({id, path, client, release}) => {
    await engine.dispatch('workbench.save', {kind:'editors', slot:'home:' + workspace, workspace,
      value:{files:[{type:'document', resource:id, name:'workspace.pptx', localFile:path, path, workspaceId:workspace}]}});
    await release(client);
  });

  // Pause only at the provider boundary. The request still runs against the installed engine.
  async function whileProjecting(run, close) {
    const project = provider.driver.projection;
    const entered = Promise.withResolvers(), resume = Promise.withResolvers();
    provider.driver.projection = async function (...args) {
      entered.resolve();
      await resume.promise;
      return project.apply(this, args);
    };
    const pending = Promise.resolve().then(run);
    try {
      await Promise.race([entered.promise, pending.then(() => assert.fail('projection did not run'))]);
      await close();
    } finally {
      provider.driver.projection = project;
      resume.resolve();
      await pending;
    }
  }
  await check('projecting', async ({id, client, release, released}) => {
    await whileProjecting(() => doc('preview', {id, view:'pptx-agent-page', selector:{page:1, width:320}}),
      () => release(client));
    released();
  });
  await check('cross-document-assembly', async ({id, revision, client, release, released}) => {
    const path = join(area, 'another.pptx');
    writeFileSync(path, replacement);
    const second = await doc('open', {path, editor:true, pptxEditorClient:randomUUID()});
    const target = join(area, 'assembled.pptx');
    await whileProjecting(() => doc('save', {id:second.id, path:target, copy:'pptx-assembly',
      sources:[{id:second.id, revision:second.revision, pages:[1]}, {id, revision, pages:[1]}]}),
      () => release(client));
    released();
    const copy = await doc('open', {path:target});
    const archive = readFileSync(target);
    const parts = unzipSync(archive);
    const titles = ['Native shape order', 'North Bay operations'];
    for (const [index, title] of titles.entries()) {
      const page = await slide(copy.id, index + 1);
      assert.equal(page.document.id, copy.id);
      const {slide: meta, shapes} = page.content.pptx;
      assert.equal(meta.page, index + 1);
      assert.ok(shapes.items.some(shape => shape.text === title && shape.sourcePart === meta.sourcePart), title);
      assert.ok(strFromU8(parts[meta.sourcePart]).includes(title));
    }
    writeFileSync(join(output, 'assembled.pptx'), archive);
  });

  const others = {
    pdf:'comparison-28-painted-stroke-styles.pdf',
    docx:'comparison-31-native-book-fold-reverse.docx',
    xlsx:'comparison-28-rtl-worksheet-and-split-view.xlsx',
  };
  for (const [format, sample] of Object.entries(others)) {
    if (!formats.includes(format)) continue;
    const path = join(area, 'other.' + format), client = randomUUID();
    writeFileSync(path, read('../' + format + '/' + sample));
    const {id, revision} = await doc('open', {path, editor:true, pptxEditorClient:client});
    const before = await doc('status', {id});
    assert.equal(before.format, format);
    assert.deepEqual(await doc('releasePptxEditor', {id, client, revision}), {released:false});
    assert.deepEqual(await doc('status', {id}), before);
    await doc('discard', {id, revision});
    checks.push(format + '-unaffected');
  }
});
writeFileSync(join(output, 'report.json'), JSON.stringify({build, formats, checks, reopened}, null, 2) + '\n');
console.log(checks);
