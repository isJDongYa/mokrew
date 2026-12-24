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
import { AsyncLocalStorage } from 'node:async_hooks';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { withAgentWorkspace } from '../document-agent-fixture.mjs';
import { decks } from './support/deck.mjs';

const { read, build, output } = decks('overlapping-saves');
const original = read('pptx-01-operations-briefing.pptx');
const replacement = read('pptx-55-audio-video-captions.pptx');
const sha = bytes => createHash('sha256').update(bytes).digest('hex');

await withAgentWorkspace(output, async (root, engine) => {
  const { id: workspace } = await engine.dispatch('workspace.add', { path:root });
  const call = (action, args) => engine.dispatch(action, { workspace, ...args });
  const path = join(root,'working.pptx');
  writeFileSync(path,original);
  const { id } = await call('document.open',{ path });
  const status = () => call('document.status',{ id });
  const first = async id => {
    const reply = await call('tool.invoke',{ name:'document_read',input:{ id,pptx:{ scope:'slides',limit:1 } } });
    assert.ok(reply.ok, reply.text);
    assert.equal(reply.value.document.id,id);
    assert.equal(reply.value.document.readSource,'live');
    return reply.value.content.pptx.slides.items[0];
  };
  const slide = await first(id);
  const command = { kind:'presentation.setSlideHidden',slideId:slide.slideId,hidden:!slide.hidden };
  const edit = await call('tool.invoke',{ name:'document_edit',input:{
    id,enterEdit:true,requestId:'flip-title',revision:(await status()).revision,command
  } });
  assert.ok(edit.ok, edit.text);
  const pending = await status();
  const { revision } = pending;
  assert.ok(pending.dirty);
  assert.equal((await first(id)).hidden,command.hidden);
  assert.ok(readFileSync(path).equals(original));
  writeFileSync(path,replacement);

  // Observe both requests on the real document service without delaying either.
  const service = engine.tree.startById('mokrew.documents');
  const saved = Object.getOwnPropertyDescriptor(service,'save');
  const save = service.save;
  const source = new AsyncLocalStorage();
  const order = [];
  service.save = async function (document,...args) {
    const task = source.getStore();
    if (!task || document !== id) return save.call(this,document,...args);
    assert.equal(task.entered,undefined);
    task.entered = true;
    order.push(task.name+' enter');
    try { return await save.call(this,document,...args); }
    catch (error) { task.code = error.code; throw error; }
    finally { order.push(task.name+' leave'); }
  };
  const submit = name => source.run({ name },async () => {
    order.push(name+' submitted');
    if (name === 'manual') {
      await assert.rejects(call('document.save',{ id,revision }),{ code:'pptx-save-conflict' });
    } else {
      await assert.rejects(call('tool.invoke',{ name:'document_save',input:{ id,revision } }), error => {
        assert.equal(error.cause.code,'pptx-save-conflict');
        assert.equal(error.result.ok,false);
        assert.match(error.result.text,/磁盘|外部/u);
        return true;
      });
    }
    assert.equal(source.getStore().code,'pptx-save-conflict');
    order.push(name+' finished');
  });
  try {
    for (const pair of [['manual','agent'],['agent','manual']]) {
      const start = order.length;
      const results = await Promise.allSettled(pair.map(submit));
      for (const result of results) if (result.status === 'rejected') throw result.reason;
      const events = order.slice(start);
      assert.ok(events.indexOf(pair[1]+' submitted') < events.indexOf(pair[0]+' finished'));
      assert.equal(events.length,8);
      assert.ok(readFileSync(path).equals(replacement));
      const state = await status();
      assert.equal(state.revision,revision);
      assert.equal(state.cursor,pending.cursor);
      assert.equal(state.dirty,true);
      assert.equal((await first(id)).hidden,command.hidden);
    }
  } finally {
    if (saved) Object.defineProperty(service,'save',saved);
    else delete service.save;
    source.disable();
  }

  const draft = join(root,'draft.pptx');
  await call('document.save',{ id,revision,path:draft });
  await call('document.discard',{ id });
  const reopened = await call('document.open',{ path:draft });
  assert.equal((await first(reopened.id)).hidden,command.hidden);
  assert.ok(readFileSync(path).equals(replacement));
  const copy = readFileSync(draft);
  assert.ok(!copy.equals(original) && !copy.equals(replacement));
  writeFileSync(join(output,'draft.pptx'),copy);
  writeFileSync(join(output,'order.json'),JSON.stringify({
    build,revision,order,disk:sha(replacement),original:sha(original),draft:sha(copy),hidden:command.hidden
  },null,2)+'\n');
  console.log('Both request orders retained the external bytes and the reopened AST draft.');
});
