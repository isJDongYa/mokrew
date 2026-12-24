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
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { ContextBuilder, estimate } from '../dist/tree/node_modules/@mokrew/growth.agent/dist/context.js';
import { ComputerUse } from '../dist/tree/node_modules/@mokrew/growth.computer/dist/computer.js';
import { NativeComputer } from '../dist/tree/node_modules/@mokrew/growth.computer/dist/native.js';
import { files } from '../dist/tree/node_modules/@mokrew/sand.file/dist/files.js';
import { open as processes } from '../dist/tree/node_modules/@mokrew/sand.process/dist/index.js';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';

const readTools = ['computer_status', 'computer_windows', 'computer_inspect', 'computer_screenshot'];
const writeTools = ['computer_focus', 'computer_act'];
const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jAFkAAAAASUVORK5CYII=', 'base64');
const display = 'left-monitor';
const geometry = { x: -1440, y: -180, width: 1440, height: 900, pixelWidth: 720, pixelHeight: 450, activeWindow: '42' };

test('the Linux X11 driver captures the isolated virtual display',
  { skip: process.platform !== 'linux' || process.env.MOKREW_TEST_X11_CAPTURE !== '1' }, async t => {
    const folder = mkdtempSync(join(tmpdir(), 'mokrew-x11-test-'));
    const driver = new NativeComputer(folder, files, processes());
    t.after(async () => { await driver.close(); rmSync(folder, { recursive: true, force: true }); });
    const signal = AbortSignal.timeout(15_000);
    const status = await driver.call('status', {}, signal);
    assert.equal(status.capture, true, status.detail);
    assert.equal(status.input, true, status.detail);
    const frame = await driver.capture(status.displays[0].id, signal);
    assert.ok(frame.bytes.length > 24);
    assert.ok(frame.geometry.pixelWidth > 0 && frame.geometry.pixelHeight > 0);
  });

function context({ id = 'session-a', turnId = 'turn-a', permissionMode = 'full', signal } = {}) {
  return { session: { id, workspaceId: 'workspace-a', permissionMode }, turnId, callId: 'model-call',
    signal: signal ?? new AbortController().signal };
}

function fixture({ platform = 'win32', handleCall = async () => ({ ok: true }),
  captureFrame = async () => ({ geometry, bytes: png }) } = {}) {
  const resources = [];
  const calls = [];
  const captures = [];
  const toolkit = {
    plan(ctx, readOnly, execute, approvalTargets) {
      return { canRetry: readOnly, approvalTargets, execute: () => { ctx.signal.throwIfAborted(); return execute(); } };
    },
    scope(ctx) { return { sessionId: ctx.session.id, workspaceId: ctx.session.workspaceId }; },
  };
  const driver = {
    platform,
    call(action, args, signal) { calls.push({ action, args }); return handleCall(action, args, signal); },
    capture(displayId, signal, windowId) { captures.push(displayId); return captureFrame(displayId, signal, windowId); },
  };
  const owner = new ComputerUse(driver, toolkit, {
    create(name, bytes, scope, mime) {
      const id = `screenshot-${resources.length + 1}`;
      resources.push({ id, name, bytes, scope, mime });
      return { id };
    },
  });
  const registrations = new Map(owner.entries().map(tool => [tool.name, tool]));
  return { owner, registrations, resources, calls, captures,
    async invoke(name, args, ctx) { return registrations.get(name).prepare(args, ctx).execute(); } };
}

test('the actual desktop capabilities determine the Agent catalogue', async () => {
  let status = { capture: false, windowList: false, input: false, accessibility: false };
  const { owner, registrations } = fixture({ platform: 'linux', handleCall: async () => status });
  const names = () => [...registrations.values()].filter(tool => tool.enabled()).map(tool => tool.name);
  const signal = AbortSignal.timeout(1000);
  await owner.warm({}, signal);
  assert.deepEqual(names(), ['computer_status']);
  status = { capture: true, windowList: false, input: true, accessibility: false };
  await owner.status(signal);
  assert.deepEqual(names(), ['computer_status', 'computer_screenshot', 'computer_act']);
  status = { capture: true, windowList: true, input: true, accessibility: true };
  await owner.status(signal);
  assert.deepEqual(names(), [...readTools, ...writeTools]);
});

test('Wayland input approval and coordinates are tied to the shared display session', async () => {
  const { invoke, calls, registrations } = fixture({ platform: 'linux',
    captureFrame: async () => ({ geometry: { ...geometry, x: 0, y: 0, activeWindow: null,
      display: 'wayland-shared', controlTarget: 'wayland-shared' }, bytes: png }) });
  const ctx = context({ permissionMode: 'approval' });
  const frame = (await invoke('computer_screenshot', {}, ctx)).value;
  const input = { frameId: frame.frameId, action: 'press', keys: ['enter'] };
  const plan = registrations.get('computer_act').prepare(input, ctx);
  assert.equal(JSON.parse(plan.approvalTargets[0].value)[1], 'wayland-shared');
  await plan.execute();
  const pressed = calls.find(call => call.action === 'press');
  assert.equal(pressed.args.expectedControl, 'wayland-shared');
  assert.equal(pressed.args.expectedWindow, undefined);
});

test('desktop tool registration separates observation and input and requires a model tool call', async () => {
  const { registrations, invoke, calls } = fixture();
  assert.deepEqual([...registrations.keys()], [...readTools, ...writeTools]);
  for (const name of readTools) assert.equal(registrations.get(name).readOnly, true, name);
  for (const name of writeTools) {
    assert.equal(registrations.get(name).readOnly, false, name);
    await assert.rejects(invoke(name, {}, context({ permissionMode: 'read-only' })), /只读/);
  }
  for (const name of registrations.keys()) {
    await assert.rejects(invoke(name, {}, { ...context(), callId: undefined }), /Agent/);
    await assert.rejects(invoke(name, {}, context({ id: 'workbench' })), /Agent/);
  }
  assert.deepEqual(calls, []);
  assert.equal(registrations.get('computer_screenshot').prepare({}, context()).canRetry, true);
  assert.equal(registrations.get('computer_act').prepare({}, context()).canRetry, false);
});

test('a read-only desktop screenshot returns a frame and a session-scoped PNG resource', async () => {
  const { invoke, resources, captures } = fixture();
  const shot = await invoke('computer_screenshot', { display }, context({ permissionMode: 'read-only' }));
  assert.equal(shot.ok, true);
  assert.match(shot.value.frameId, /^[\da-f-]{36}$/);
  assert.deepEqual(shot.value, { frameId: shot.value.frameId, display, width: 720, height: 450, activeWindow: '42' });
  assert.deepEqual(JSON.parse(shot.text), shot.value);
  assert.deepEqual(shot.resources, ['screenshot-1']);
  assert.deepEqual(resources, [{ id: 'screenshot-1', name: '桌面截图.png', bytes: png,
    scope: { sessionId: 'session-a', workspaceId: 'workspace-a' }, mime: 'image/png' }]);
  assert.deepEqual(captures, [display]);
});

test('window focus and input share one scoped approval target, with native window restrictions', async () => {
  const { invoke, registrations, calls } = fixture({ platform: 'darwin', async handleCall(action) {
    if (action === 'windows') return { windows: [
      { id: '42', app: 'Fixture', title: 'First', owner: '1001' },
      { id: '77', app: 'Fixture', title: 'Second', owner: '1001' },
    ] };
    return { ok: true };
  } });
  const ctx = context({ permissionMode: 'approval' });
  const prepare = (name, args) => registrations.get(name).prepare(args, ctx);
  await assert.rejects(invoke('computer_focus', { windowId: '42' }, ctx), /先列出窗口/);
  await invoke('computer_windows', {}, ctx);
  const focus = prepare('computer_focus', { windowId: '42' });
  const other = prepare('computer_focus', { windowId: '77' });
  assert.equal(focus.approvalTargets[0].capability, 'computer.control');
  assert.notEqual(focus.approvalTargets[0].value, other.approvalTargets[0].value);
  const { value } = await focus.execute();
  const click = prepare('computer_act', { action: 'click', frameId: value.frameId, x: 10, y: 25 });
  assert.deepEqual(click.approvalTargets, focus.approvalTargets);
  const after = await click.execute();
  const type = prepare('computer_act', { action: 'type', frameId: after.value.frameId, text: 'fixture' });
  assert.deepEqual(type.approvalTargets, focus.approvalTargets);
  assert.deepEqual(calls.at(-1), { action: 'click', args: {
    x: -1420, y: -130, button: 'left', count: 1, expectedWindow: '42', expectedOwner: '1001', windowScoped: true,
  } });
  assert.equal(calls.find(call => call.action === 'focus').args.expectedOwner, '1001');
});

test('a macOS window screenshot is observation-only and invalidates the previous display frame', async () => {
  const requestedWindows = [];
  const { invoke, calls, resources } = fixture({ platform: 'darwin', async captureFrame(_displayId, _signal, windowId) {
    requestedWindows.push(windowId);
    return { geometry: windowId ? { windowId, coordinateSpace: 'window', pixelWidth: 600, pixelHeight: 300 } : geometry,
      bytes: png };
  } });
  const ctx = context();
  const displayShot = await invoke('computer_screenshot', {}, ctx);
  await assert.rejects(invoke('computer_screenshot', { display, windowId: '42' }, ctx), /显示器/);
  const windowShot = await invoke('computer_screenshot', { windowId: '42' }, ctx);
  assert.deepEqual(requestedWindows, [undefined, '42']);
  assert.deepEqual(windowShot.value, { windowId: '42', width: 600, height: 300, coordinateSpace: 'window' });
  assert.deepEqual(windowShot.resources, ['screenshot-2']);
  assert.equal(resources[1].name, '窗口截图.png');
  await assert.rejects(invoke('computer_act', {
    action: 'click', frameId: displayShot.value.frameId, x: 0, y: 0,
  }, ctx), /最新截图/);
  const windows = fixture();
  await assert.rejects(windows.invoke('computer_screenshot', { windowId: '42' }, ctx), /macOS/);
  assert.deepEqual(windows.captures, []);
  assert.deepEqual(calls, []);
});

test('desktop input rejects frames from another session, another turn, or an older capture', async () => {
  const { invoke, calls } = fixture();
  const owner = context();
  const first = await invoke('computer_screenshot', {}, owner);
  const click = { action: 'click', frameId: first.value.frameId, x: 10, y: 10 };
  await assert.rejects(invoke('computer_act', click, context({ id: 'session-b' })), /最新截图/);
  await assert.rejects(invoke('computer_act', click, context({ turnId: 'turn-b' })), /最新截图/);
  await invoke('computer_screenshot', {}, owner);
  await assert.rejects(invoke('computer_act', click, owner), /最新截图/);
  assert.deepEqual(calls, []);
});

test('desktop input validates action-specific fields before affecting the native driver', async () => {
  const { invoke, calls } = fixture();
  const ctx = context();
  const { value: { frameId } } = await invoke('computer_screenshot', {}, ctx);
  for (const [args, error] of [
    [{ action: 'copy' }, /未知桌面操作/],
    [{ action: 'click', x: 720, y: 0 }, /x超出范围/],
    [{ action: 'click', x: 0, y: -1 }, /y超出范围/],
    [{ action: 'click', x: 0, y: 0, count: 3 }, /点击次数超出范围/],
    [{ action: 'drag', x: 0, y: 0, toX: 1, toY: 450 }, /toY超出范围/],
    [{ action: 'scroll', x: 0, y: 0 }, /滚动量不能为零/],
    [{ action: 'scroll', x: 0, y: 0, deltaX: 1.5 }, /deltaX超出范围/],
    [{ action: 'press', keys: ['a', 'control'] }, /修饰键/],
    [{ action: 'type', text: 'ok\0no' }, /输入文字/],
    [{ action: 'type', text: '文字', x: 10 }, /不适用的参数/],
  ]) await assert.rejects(invoke('computer_act', { frameId, ...args }, ctx), error);
  assert.deepEqual(calls, []);
});

test('desktop actions convert screenshot pixels to negative monitor coordinates and require the observed window', async () => {
  const { invoke, calls, captures } = fixture();
  const ctx = context();
  const first = await invoke('computer_screenshot', { display }, ctx);
  const click = { action: 'click', frameId: first.value.frameId, x: 360, y: 225, button: 'right', count: 2 };
  const second = await invoke('computer_act', click, ctx);
  const drag = { action: 'drag', frameId: second.value.frameId, x: 0, y: 0, toX: 719, toY: 449 };
  const third = await invoke('computer_act', drag, ctx);
  const scroll = { action: 'scroll', frameId: third.value.frameId, x: 1, y: 1, deltaX: -3, deltaY: 4 };
  await invoke('computer_act', scroll, ctx);
  assert.notEqual(second.value.frameId, first.value.frameId);
  assert.deepEqual(second.resources, ['screenshot-2']);
  assert.deepEqual(captures, [display, display, display, display]);
  assert.deepEqual(calls, [
    { action: 'click', args: { x: -720, y: 270, button: 'right', count: 2, expectedWindow: '42' } },
    { action: 'drag', args: { x: -1440, y: -180, toX: -2, toY: 718, expectedWindow: '42' } },
    { action: 'scroll', args: { x: -1438, y: -178, deltaX: -3, deltaY: 4, expectedWindow: '42' } },
  ]);
});

test('desktop operations serialize across sessions and skip a queued operation after cancellation', { timeout: 5000 }, async t => {
  const started = Promise.withResolvers();
  const release = Promise.withResolvers();
  t.after(() => release.resolve());
  const { invoke, calls } = fixture({ async handleCall(action) {
    if (action === 'focus') {
      started.resolve();
      await release.promise;
    }
    return { ok: true };
  } });
  const first = invoke('computer_focus', { windowId: '42' }, context());
  await started.promise;
  const controller = new AbortController();
  const queued = invoke('computer_windows', {}, context({ id: 'session-b', signal: controller.signal }));
  const later = invoke('computer_windows', {}, context({ id: 'session-c' }));
  await new Promise(resolve => setImmediate(resolve));
  assert.deepEqual(calls.map(call => call.action), ['focus']);
  controller.abort(new Error('cancel queued operation'));
  release.resolve();
  await assert.rejects(queued, /cancel queued operation/);
  assert.equal((await first).ok, true);
  assert.equal((await later).ok, true);
  assert.deepEqual(calls.map(call => call.action), ['focus', 'windows']);
});

test('desktop input reports an applied operation when the follow-up screenshot fails and consumes older frames', async () => {
  let captureCount = 0;
  const { invoke, calls, resources } = fixture({ async captureFrame() {
    if (++captureCount === 3) throw new Error('sample capture failed');
    return { geometry, bytes: png };
  } });
  const primary = context();
  const secondary = context({ id: 'session-b' });
  const inputFor = result => ({ action: 'type', frameId: result.value.frameId, text: '测试' });
  const first = inputFor(await invoke('computer_screenshot', {}, primary));
  const other = inputFor(await invoke('computer_screenshot', {}, secondary));
  const applied = await invoke('computer_act', first, primary);
  assert.equal(applied.ok, true);
  assert.match(applied.text, /已执行.*更新截图失败.*sample capture failed/);
  assert.equal(applied.resources, undefined);
  await assert.rejects(invoke('computer_act', first, primary), /最新截图/);
  await assert.rejects(invoke('computer_act', other, secondary), /最新截图/);
  assert.deepEqual(calls, [{ action: 'type', args: { text: '测试', expectedWindow: '42' } }]);
  assert.equal(resources.length, 2);
});

test('model context sends the latest desktop image and retains tool transcripts and unrelated previews', async () => {
  const { createCanvas } = await import('@napi-rs/canvas');
  const imageIds = ['previous-turn', 'first-shot', 'focused-shot', 'latest-shot', 'rendered-chart'];
  const imageBytes = new Map(imageIds.map((id, index) => {
    const canvas = id === 'latest-shot' ? createCanvas(1440, 900) : createCanvas(640, 360);
    const drawing = canvas.getContext('2d');
    drawing.fillStyle = `rgb(${40 * index}, 0, 0)`;
    drawing.fillRect(0, 0, canvas.width, canvas.height);
    return [id, canvas.toBuffer('image/png')];
  }));
  const readBytes = [];
  const ctx = context();
  const scope = { sessionId: ctx.session.id, workspaceId: ctx.session.workspaceId };
  const builder = new ContextBuilder({
    get(id, actualScope) {
      assert.deepEqual(actualScope, scope);
      assert.ok(imageBytes.has(id));
      return { id, name: id + '.png', mime: 'image/png' };
    },
    bytes(id, actualScope) {
      assert.deepEqual(actualScope, scope);
      readBytes.push(id);
      return imageBytes.get(id);
    },
  }, () => '运行端说明');
  const selector = { providerId: 'fixture', modelId: 'vision' };
  const model = { id: 'vision', label: 'Vision', vision: true, contextWindow: 16384, outputLimit: 1024, thinking: {} };
  const call = (name, id, value) => ({ id, name, state: 'done', input: { fixture: id },
    result: { ok: true, text: 'Result ' + id, resources: [id], value } });
  const calls = [
    call('computer_screenshot', 'previous-turn', { width: 640, height: 360 }),
    call('computer_screenshot', 'first-shot', { width: 640, height: 360 }),
    call('computer_focus', 'focused-shot', { width: 640, height: 360 }),
    call('computer_act', 'latest-shot', { width: 1440, height: 900 }),
    call('image_render', 'rendered-chart'),
  ];
  const turn = (id, items) => ({ id, model: selector, input: { source: { kind: 'user' }, text: id, prompt: id, references: [] },
    steps: items.map(tool => ({ kind: 'assistant', text: '', tools: [tool] })) });
  const session = { ...ctx.session, activeTurnId: 'active', turns: [turn('complete', calls.slice(0, 1)), turn('active', calls.slice(1))] };
  const { requestBudget } = await import('../dist/tree/node_modules/@mokrew/growth.models.providers/dist/model-wire.js');
  const target = { model, budget: output => requestBudget({ url: 'http://localhost/v1', protocol: 'openai-chat' }, model, undefined, output) };
  const { messages, system, estimate: tokens } = await builder.build(session, selector, target, [], ctx.signal,
    () => assert.fail('Fixture should fit without a summary'));
  assert.equal(system, '运行端说明');
  assert.deepEqual(readBytes, ['latest-shot', 'rendered-chart']);
  assert.equal(messages.filter(message => message.text?.includes('[CURRENT PERMISSION MODE]')).length, 1);
  assert.match(messages.find(message => message.text?.startsWith('active')).text,
    /^active\n\n\[CURRENT PERMISSION MODE\]\nfull\n\[\/CURRENT PERMISSION MODE\]$/);
  const previews = messages.flatMap(message => message.images ?? []);
  assert.deepEqual(previews.map(image => image.data), readBytes.map(id => imageBytes.get(id).toString('base64')));
  assert.deepEqual(previews[0].dimensions, { width: 1440, height: 900 });
  assert.deepEqual(messages.filter(message => message.role === 'tool'), calls.map(({ id, name, result }) => ({
    role: 'tool', callId: id, name, result,
  })));
  assert.deepEqual(messages.flatMap(message => message.calls ?? []), calls.map(({ id, name, input }) => ({ id, name, input })));
  const small = messages.map(message => message.images ? { ...message, images: message.images.map(image =>
    image.dimensions ? { ...image, dimensions: { width: 360, height: 225 } } : image) } : message);
  assert.ok(tokens > estimate(system, small, []));
});

test('the installed runtime dispatches desktop status and exposes permission-filtered Agent tools', { timeout: 35000 }, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-computer-test-'));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(folder, 'workspace');
  let runtime;
  t.after(async () => {
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    try { await runtime?.close(); } finally { rmSync(folder, { recursive: true, force: true }); }
  });
  runtime = new RunningTree(join(folder, 'data'));
  const status = await runtime.dispatch('computer.status', {});
  assert.equal(status.platform, process.platform);
  for (const key of ['capture', 'input', 'windowList', 'accessibility', 'permissionSettings']) {
    assert.equal(typeof status[key], 'boolean', key);
  }
  const desktop = mode => runtime.tools.available(mode).map(tool => tool.name).filter(name => name.startsWith('computer_'));
  const readable = ['computer_status', ...(status.windowList ? ['computer_windows'] : []),
    ...(status.accessibility ? ['computer_inspect'] : []), ...(status.capture ? ['computer_screenshot'] : [])];
  // A service without a graphical session still answers status directly but
  // must never advertise desktop tools to an Agent, even with full access.
  const headless = process.env.MOKREW_HEADLESS === '1' || (process.platform === 'linux'
    ? !process.env.DISPLAY && !process.env.WAYLAND_DISPLAY
    : Boolean(process.env.SSH_CONNECTION));
  const invokeStatus = () => runtime.dispatch('tool.invoke', { name: 'computer_status', input: {} });
  if (headless) {
    assert.deepEqual(desktop('read-only'), []);
    assert.deepEqual(desktop('full'), []);
    await assert.rejects(invokeStatus(), /当前会话的工具不可用 computer_status/u);
    return;
  }
  assert.deepEqual(desktop('read-only'), readable);
  const mutations = status.capture && status.input ? [...(status.windowList ? ['computer_focus'] : []), 'computer_act'] : [];
  assert.deepEqual(desktop('full'), [...readable, ...mutations]);
  await assert.rejects(invokeStatus(), /Agent/);
});
