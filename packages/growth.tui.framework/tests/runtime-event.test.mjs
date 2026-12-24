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
import test from 'node:test';
import assert from 'node:assert/strict';
import {
  Buffer,
  EventLoop,
  FrameScheduler,
  ManualRuntimeClock,
  RuntimeLoop,
  RuntimeEventQueue,
  TerminalRuntime,
  batch,
  message,
  rect,
  style,
} from '../dist/index.js';

test('terminal runtime starts and destroys alternate screen safely', () => {
  const writes = [];
  const stdin = {
    rawMode: false,
    setRawMode(value) {
      this.rawMode = value;
    },
    resume() {},
    pause() {},
  };

  const runtime = new TerminalRuntime({
    stdin,
    stdout: { columns: 20, rows: 5, write: (chunk) => writes.push(chunk) },
    screenMode: 'alternate',
  });

  runtime.start();
  runtime.destroy();

  assert.equal(stdin.rawMode, false);
  assert.match(writes.join(''), /\x1b\[\?1049h/);
  assert.match(writes.join(''), /\x1b\[\?25l/);
  assert.match(writes.join(''), /\x1b\[>11u/);
  assert.match(writes.join(''), /\x1b\[>4;2m/);
  assert.match(writes.join(''), /\x1b\[>4;0m/);
  assert.match(writes.join(''), /\x1b\[<u/);
  assert.match(writes.join(''), /\x1b\[\?25h/);
  assert.match(writes.join(''), /\x1b\[\?1049l/);
});

test('terminal runtime can isolate the viewport from terminal scrollback', () => {
  const writes = [];
  const runtime = new TerminalRuntime({
    stdout: { columns: 20, rows: 5, write: (chunk) => writes.push(chunk) },
    screenMode: 'alternate',
    captureMouse: true,
    clearScrollback: true,
  });

  runtime.start();
  runtime.destroy();
  const output = writes.join('');

  assert.match(output, /\x1b\[3J/);
  assert.match(output, /\x1b\[\?1000h/);
  assert.match(output, /\x1b\[\?1006h/);
  assert.match(output, /\x1b\[\?1007h/);
  assert.match(output, /\x1b\[\?1007l/);
  assert.match(output, /\x1b\[\?1006l/);
  assert.match(output, /\x1b\[\?1000l/);
  assert.ok(output.indexOf('\x1b[?1000h') < output.indexOf('\x1b[?1000l'));
});

test('terminal runtime tracks cursor and full redraws', () => {
  const writes = [];
  const runtime = new TerminalRuntime({
    stdout: { columns: 4, rows: 1, write: (chunk) => writes.push(chunk) },
  });
  const buffer = Buffer.empty(4, 1);
  buffer.writeText(0, 0, 'A', style({ fg: 'red' }));

  runtime.draw(buffer, { cursor: { x: 1, y: 0, visible: true } });
  runtime.forceFullRedraw();
  runtime.draw(buffer);

  assert.match(writes[0], /\x1b\[1;2H\x1b\[\?25h/);
  assert.match(writes[1], /\x1b\[2J/);
});

test('terminal runtime applies default screen colors before clearing the screen', () => {
  const writes = [];
  const runtime = new TerminalRuntime({
    stdout: { columns: 4, rows: 1, write: (chunk) => writes.push(chunk) },
    defaultStyle: style({ fg: '#d7dadf', bg: '#2f2f2f' }),
    screenMode: 'alternate',
  });

  runtime.start();
  runtime.forceFullRedraw();
  runtime.destroy();
  const output = writes.join('');

  assert.match(output, /\x1b\[38;2;215;218;223;48;2;47;47;47m\x1b\[2J\x1b\[H/);
  assert.match(output, /\x1b\[0m/);
});

test('terminal runtime uses reported terminal color depth when drawing', () => {
  const writes = [];
  const runtime = new TerminalRuntime({
    stdout: {
      columns: 2,
      rows: 1,
      getColorDepth: () => 8,
      write: (chunk) => writes.push(chunk),
    },
  });
  const buffer = Buffer.empty(2, 1);
  buffer.writeText(0, 0, 'A', style({ fg: '#f3a43b', bg: '#2f2f2f' }));

  runtime.draw(buffer);
  const output = writes.join('');

  assert.match(output, /\x1b\[38;5;\d+;48;5;\d+m/);
  assert.doesNotMatch(output, /38;2/);
  assert.doesNotMatch(output, /48;2/);
});

test('event loop dispatches messages and commands in order', async () => {
  const seen = [];
  const loop = new EventLoop({
    state: { count: 0 },
    update(state, event) {
      seen.push(event.type);
      if (event.type === 'inc') {
        return [{ count: state.count + 1 }, message({ type: 'done' })];
      }
      return [state];
    },
    view(state) {
      const buffer = Buffer.empty(8, 1);
      buffer.writeText(0, 0, String(state.count));
      return buffer;
    },
  });

  await loop.dispatch({ type: 'inc' });
  await loop.dispatch(batch(message({ type: 'inc' }), message({ type: 'inc' })));

  assert.equal(loop.state.count, 3);
  assert.deepEqual(seen, ['inc', 'done', 'inc', 'inc', 'done', 'done']);
  assert.equal(loop.view().toPlainTextLines()[0], '3       ');
});

test('commands may produce event arrays or defer another command without losing order', async () => {
  const seen = [];
  const loop = new EventLoop({
    state: 0,
    update(state, event) { seen.push(event.type); return [state + 1] },
    view: () => Buffer.empty(1, 1),
  });
  await loop.dispatch(async () => [{ type: 'first' }, { type: 'second' }]);
  await loop.dispatch(() => [message({ type: 'third' }), message({ type: 'fourth' })]);
  assert.deepEqual(seen, ['first', 'second', 'third', 'fourth']);
});

test('runtime event queue drains input before normal and background events', () => {
  const queue = new RuntimeEventQueue();

  queue.enqueue({ type: 'stream' });
  queue.enqueue({ type: 'background-done' }, { priority: 'background' });
  queue.enqueue({ type: 'key' }, { priority: 'input' });

  assert.equal(queue.size, 3);
  assert.deepEqual(queue.drain().map((event) => event.type), ['key', 'stream', 'background-done']);
  assert.equal(queue.size, 0);
});

test('frame scheduler coalesces stream renders and lets input render immediately', () => {
  const timers = [];
  const cleared = new Set();
  const rendered = [];
  const scheduler = new FrameScheduler({
    maxFps: 30,
    render: () => rendered.push('frame'),
    setTimer(callback) {
      timers.push(callback);
      return callback;
    },
    clearTimer(timer) {
      cleared.add(timer);
    },
  });

  scheduler.requestFrame({ reason: 'stream' });
  scheduler.requestFrame({ reason: 'stream' });
  assert.equal(rendered.length, 0);
  assert.equal(timers.length, 1);

  timers.shift()();
  assert.equal(rendered.length, 1);

  scheduler.requestFrame({ reason: 'stream' });
  assert.equal(timers.length, 1);
  scheduler.requestFrame({ reason: 'key', priority: 'input' });

  assert.equal(rendered.length, 2);
  assert.ok(cleared.has(timers[0]));
  assert.equal(scheduler.isDirty, false);
});

test('runtime loop owns lifecycle, event priority, frame scheduling, and metrics', () => {
  const clock = new ManualRuntimeClock();
  const seen = [];
  const rendered = [];
  const loop = new RuntimeLoop({
    state: { count: 0, stream: '' },
    maxFps: 20,
    now: () => clock.now,
    setTimer: (callback, delayMs) => clock.setTimer(callback, delayMs),
    clearTimer: (timer) => clock.clearTimer(timer),
    eventPriority(event) {
      return event.type === 'key' ? 'input' : 'normal';
    },
    collapseEvents(previous, next) {
      if (previous.type === 'stream' && next.type === 'stream') {
        return { type: 'stream', text: `${previous.text}${next.text}` };
      }
      return null;
    },
    update(state, event) {
      seen.push(event.type);
      if (event.type === 'key') {
        return { state: { ...state, count: state.count + 1 }, render: true, framePriority: 'input' };
      }
      if (event.type === 'stream') {
        return { state: { ...state, stream: state.stream + event.text }, render: true };
      }
      return state;
    },
    render(state) {
      rendered.push(`${state.count}:${state.stream}`);
    },
  });

  assert.equal(loop.lifecycle, 'idle');
  loop.start();
  assert.equal(loop.lifecycle, 'running');

  loop.dispatchMany([{ type: 'stream', text: 'a' }, { type: 'stream', text: 'b' }]);
  assert.deepEqual(seen, ['stream']);
  assert.equal(loop.state.stream, 'ab');
  assert.equal(rendered.length, 0);
  assert.equal(loop.metrics.eventsCoalesced, 1);

  loop.dispatch({ type: 'key' });
  assert.deepEqual(seen, ['stream', 'key']);
  assert.deepEqual(rendered, ['1:ab']);

  clock.advance(50);
  assert.deepEqual(rendered, ['1:ab']);
  assert.equal(loop.metrics.eventsProcessed, 2);
  assert.equal(loop.metrics.framesRendered, 1);

  loop.stop();
  assert.equal(loop.lifecycle, 'stopped');
  loop.dispose();
  assert.equal(loop.lifecycle, 'disposed');
});

test('runtime loop runs background tasks and ignores cancelled task results', async () => {
  const clock = new ManualRuntimeClock();
  const seen = [];
  let resolveTask;
  const taskPromise = new Promise((resolve) => {
    resolveTask = resolve;
  });
  const loop = new RuntimeLoop({
    state: { done: 0 },
    now: () => clock.now,
    setTimer: (callback, delayMs) => clock.setTimer(callback, delayMs),
    clearTimer: (timer) => clock.clearTimer(timer),
    update(state, event) {
      seen.push(event.type);
      if (event.type === 'start') {
        return {
          state,
          effects: {
            kind: 'task',
            id: 'load',
            run: () => taskPromise,
          },
        };
      }
      if (event.type === 'done') {
        return { state: { done: state.done + 1 }, render: true };
      }
      return state;
    },
    render() {},
  });

  loop.start();
  loop.dispatch({ type: 'start' });
  assert.equal(loop.metrics.tasksStarted, 1);

  loop.cancelTask('load');
  resolveTask({ type: 'done' });
  await Promise.resolve();
  await Promise.resolve();

  assert.deepEqual(seen, ['start']);
  assert.equal(loop.state.done, 0);
  assert.equal(loop.metrics.tasksCancelled, 1);
});

test('runtime loop schedules tick timers and exposes deterministic test clocks', () => {
  const clock = new ManualRuntimeClock();
  const loop = new RuntimeLoop({
    state: { ticks: 0 },
    now: () => clock.now,
    setTimer: (callback, delayMs) => clock.setTimer(callback, delayMs),
    clearTimer: (timer) => clock.clearTimer(timer),
    update(state, event) {
      if (event.type === 'start') {
        return {
          state,
          effects: {
            kind: 'timer',
            id: 'tick',
            delayMs: 100,
            repeat: true,
            event: { type: 'tick' },
          },
        };
      }
      if (event.type === 'tick') {
        return { state: { ticks: state.ticks + 1 }, render: true };
      }
      return state;
    },
    render() {},
  });

  loop.start();
  loop.dispatch({ type: 'start' });
  clock.advance(99);
  assert.equal(loop.state.ticks, 0);

  clock.advance(1);
  assert.equal(loop.state.ticks, 1);
  assert.equal(loop.metrics.timersFired, 1);

  clock.advance(200);
  assert.equal(loop.state.ticks, 3);
  assert.equal(loop.metrics.timersFired, 3);

  loop.cancelTimer('tick');
  clock.advance(100);
  assert.equal(loop.state.ticks, 3);
});
