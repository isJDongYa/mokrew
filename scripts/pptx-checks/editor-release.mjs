import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { readFileSync, unlinkSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { withAgentWorkspace } from '../document-agent-fixture.mjs';
import { treeLock } from '../document-check.mjs';
import { decks } from './support/deck.mjs';

const { build, output, read } = decks('editor-release');
const { formats } = JSON.parse(readFileSync(treeLock, 'utf8')).selection;
const original = read('pptx-01-operations-briefing.pptx');
const replacement = read('pptx-02-shapes-groups-and-layering.pptx');
const checks = [];

await withAgentWorkspace(output, async (area, engine) => {
  const { id: workspace } = await engine.dispatch('workspace.add', {path:area});
  const provider = engine.tree.startById('mokrew.document.pptx');
  const doc = (op, data) => engine.dispatch('document.' + op, {workspace, ...data});
  const slide = (id, page) => doc('preview', {id, view:'pptx-agent-ast', selector:{scope:'slide', page}});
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
writeFileSync(join(output, 'report.json'), JSON.stringify({build, formats, checks}, null, 2) + '\n');
console.log(checks);
