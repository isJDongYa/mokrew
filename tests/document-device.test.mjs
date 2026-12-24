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
import {test} from 'node:test';
import {DocumentDevice, NativeFormat} from '../dist/tree/node_modules/@mokrew/document/dist/native.js';

test('device withdrawal while awaiting a layout discards positions and leaves authored text available', async () => {
  let active = true;
  const started = Promise.withResolvers(), release = Promise.withResolvers();
  const denied = {code:'DOCUMENT_DEVICE_UNAVAILABLE'};
  const canvas = {context() {
    if (!active) throw new Error('retired');
    return Promise.resolve({});
  }};
  const device = new DocumentDevice(canvas, '字体测量', request => request.view === 'layout');
  const engine = new NativeFormat('docx', {device, open:async () => undefined,
    projection:async (_value,request) => {
      if (request.view !== 'layout') return 'text';
      started.resolve();
      await release.promise;
      return {page:1};
    }});
  await engine.open({id:'d',name:'d.docx',bytes:new Uint8Array(),history:[],cursor:0,cleanCursor:0});
  const late = engine.project('d',{view:'layout'});
  await started.promise;
  active = false;
  release.resolve();
  await assert.rejects(late,denied);
  await assert.rejects(engine.project('d',{view:'layout'}),denied);
  assert.equal(await engine.project('d',{view:'content'}),'text');
  assert.equal((await engine.project('d',{view:'document-device'})).available,false);
  await engine.release();
});

test('unbound devices deny drawing without starting work or overriding cancellation', async () => {
  const device = new DocumentDevice(undefined,'绘制',()=>true);
  assert.equal(await device.available(),false);
  await assert.rejects(device.run(()=>assert.fail('unexpected draw')), {code:'DOCUMENT_DEVICE_UNAVAILABLE'});
  await assert.rejects(device.run(()=>assert.fail('unexpected draw'),AbortSignal.abort()), {name:'AbortError'});
});
