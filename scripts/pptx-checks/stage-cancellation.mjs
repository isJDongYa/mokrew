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
import { createHash } from 'node:crypto';
import { writeFileSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { join } from 'node:path';
import { setImmediate as nextTurn } from 'node:timers/promises';
import { installed } from '../document-check.mjs';
import { derive } from '../pptx-derive-performance.mjs';
import { decks, session } from './support/deck.mjs';

const { build, read, output } = decks('stage-cancellation');
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const media = read('pptx-55-audio-video-captions.pptx');
const input = derive(300, media, new Date(2026,11,16,10,23,14));
const other = read('pptx-01-operations-briefing.pptx');
const report = {build, input:sha(input), other:sha(other), trials:[]};

// Observe the installed parser and painter in this process. The probes never
// yield or insert cancellation checks. Only the engine can stop the work.
const hooks = registerHooks({
  load(url, context, next) {
    const result = next(url, context);
    const anchors = url.endsWith('/opc/readBudget.js') ? [
      ['expand(part, size) {', 'globalThis.__slideProgress?.("expand",part);'],
      ['element(part, depth, number) {', 'if(number===1)globalThis.__slideProgress?.("parse",part);'],
    ] : url.endsWith('/render/pageRaster.js') ? [
      ['for (const shape of shapes ?? []) {', 'globalThis.__slideProgress?.("paint",shape.id);'],
    ] : [];
    if (!anchors.length) return result;
    let source = Buffer.from(result.source).toString();
    for (const [anchor, probe] of anchors) {
      assert.equal(source.split(anchor).length, 2, anchor);
      source = source.replace(anchor, anchor + probe);
    }
    return {...result, source};
  },
});
const { create } = await installed('growth.document.pptx/dist/format.js');
const { createPptxDocumentSession:open } = await session();
hooks.deregister();

const id = 'reused';
const source = (name, bytes) => ({id, name, bytes, history:[], cursor:0, cleanCursor:0});
const page = {view:'pptx-agent-page', selector:{page:150, width:960}};
const retryPage = {view:'pptx-agent-page', selector:{page:1, width:320}};
const overview = {view:'pptx-agent-ast', selector:{scope:'overview'}};
const provider = create();
const closed = () => assert.rejects(provider.project(id, overview), /文档未打开/u);
function verifyPage(result, slideId) {
  assert.equal(result.metadata.slideId, slideId);
  assert.equal(result.metadata.sha256, sha(result.bytes));
  assert.ok(!result.metadata.incomplete);
  return result.metadata.sha256;
}

async function retry(native) {
  if (native) {
    const doc = open('other.pptx', other);
    try {
      const slides = doc.ast().presentation.slides;
      assert.equal(slides.length, 12);
      assert.equal(sha(doc.serialize()), report.other);
      return verifyPage(doc.preview(retryPage), slides[0].id);
    } finally { doc.close() }
  }
  const done = new AbortController();
  await provider.open(source('other.pptx', other), done.signal);
  done.abort(); // A completed open no longer owns the next request.
  try {
    const info = await provider.project(id, overview);
    assert.equal(info.revision, 0);
    assert.equal(info.pptx.slides.total, 12);
    const first = await provider.project(id, {view:'pptx-agent-ast', selector:{scope:'slide', page:1}});
    const rendered = await provider.project(id, retryPage, new AbortController().signal);
    assert.equal(sha(await provider.serialize(id, true)), report.other);
    return verifyPage(rendered, first.pptx.slide.slideId);
  } finally { provider.close(id); await closed() }
}

async function check(route, phase, target) {
  const native = route === 'native', queued = route === 'event';
  const controller = new AbortController();
  const {signal} = controller;
  const trial = {route, phase, target};
  let count = 0, event, live, opened = false;
  const abort = () => {
    trial.handled = count;
    controller.abort();
  };
  globalThis.__slideProgress = (stage, part) => {
    if (stage !== phase) return;
    if (queued && phase === 'parse' && !/^ppt\/slides\/slide\d+\.xml$/u.test(part)) return;
    if (++count !== target) return;
    trial.trigger = part;
    if (queued) event = nextTurn().then(abort);
    else abort();
  };
  try {
    if (phase === 'pre') abort();
    await assert.rejects(async () => {
      if (native) live = open('deck.pptx', input, {signal});
      else await provider.open(source('deck.pptx', input), signal);
      opened = true;
      if (phase === 'paint') {
        if (native) live.preview({...page, signal});
        else await provider.project(id, page, signal);
      }
    }, error => {
      assert.equal(error, signal.reason);
      assert.equal(error.name, 'AbortError');
      return true;
    });
    if (queued) {
      assert.ok(event);
      await event;
      assert.ok(phase === 'paint' ? count <= 8 : count < (phase === 'parse' ? 300 : 639));
    } else assert.equal(count, target);
    assert.equal(opened, phase === 'paint');
    assert.equal(count, trial.handled);
    if (live) assert.equal(live.pageCacheStats().count, 0);
    if (opened && !native) provider.close(id);
    await closed();
    await nextTurn();
    assert.equal(count, trial.handled);
  } finally {
    delete globalThis.__slideProgress;
    live?.close();
    if (live) assert.ok(Object.values(live.retainedState()).every(value => value === 0));
    provider.close(id);
  }
  trial.reopened = await retry(native);
  assert.equal(sha(input), report.input);
  assert.equal(sha(other), report.other);
  report.trials.push(trial);
}
await check('provider', 'pre', 0);
for (const route of ['native', 'provider', 'event']) {
  await check(route, 'expand', 100);
  await check(route, 'parse', route === 'event' ? 25 : 100);
  await check(route, 'paint', route === 'event' ? 1 : 4);
}
assert.equal(new Set(report.trials.map(row => row.reopened)).size, 1);
writeFileSync(join(output, 'cancellation.json'), JSON.stringify(report, null, 2) + '\n');
console.log(report.trials.length, 'open, parse, render and reuse checks');
