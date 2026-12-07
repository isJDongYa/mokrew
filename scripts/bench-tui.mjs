import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';
import { pathToFileURL } from 'node:url';
import { spawn as pty } from 'node-pty';
import { tuiScreen } from './tui-screen.mjs';

const counts = [1000, 10000];
const samples = 40;
const sustainMs = Number(process.env.MOKREW_TUI_SOAK_MS ?? 0);
const remoteDelay = Number(process.env.MOKREW_TUI_REMOTE_DELAY_MS ?? 0);
const directory = resolve(process.argv[2] ?? 'dist/tree');
const moduleAt = path => import(pathToFileURL(join(directory, 'node_modules/@mokrew', path)).href);
const { Host, storagePaths } = await moduleAt('tree/dist/transport.js');
const { initialLayout, showSession } = await moduleAt('workbench/dist/workbench.js');
const time = new Date(0).toISOString();
const columns = 120;
const rows = 40;

function percentile(values, percentile) {
  const sorted = values.toSorted((a, b) => a - b);
  return Number(sorted[Math.ceil(sorted.length * percentile) - 1].toFixed(2));
}

async function measure(messages) {
  const home = mkdtempSync(join(tmpdir(), 'mokrew-tui-bench-'));
  const data = join(home, 'data');
  const surface = join(home, 'surface');
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(home, 'workspace');
  process.env.MOKREW_SURFACE_DIR = surface;
  const host = await Host.open(data);
  let terminal;
  let screen;
  let stream;
  try {
    if (remoteDelay > 0) {
      const dispatch = host.runtime.dispatch.bind(host.runtime);
      host.runtime.dispatch = async (action, args, signal, entry) => {
        if (action === 'runtime.snapshot' || action === 'workbench.save') await sleep(remoteDelay, undefined, { signal });
        return dispatch(action, args, signal, entry);
      };
    }
    const session = await host.runtime.dispatch('session.new', { name: 'Benchmark session' });
    const activeId = 'bench-active';
    host.runtime.store.write(next => {
      const current = next.sessions.find(item => item.id === session.id);
      current.turns = Array.from({ length: messages / 2 }, (_, index) => {
        const line = String(index + 1).padStart(5, '0');
        return {
          id: 'turn-' + line,
          status: 'complete', stage: 'model', startedAt: time, endedAt: time,
          input: { requestId: 'request-' + line, text: 'Prompt ' + line + ' 检查结果', references: [], at: time, prompt: '', source: { kind: 'user' } },
          steps: [{ kind: 'assistant', text: 'History ' + line + ' · Example history payload used to measure the cost of a terminal viewport.', tools: [] }],
          supplements: [], cancelledSupplements: [], children: [],
        };
      });
      current.turns.push({
        id: activeId, status: 'running', stage: 'model', startedAt: time, supplements: [], cancelledSupplements: [], children: [],
        input: { requestId: 'live-request', text: 'Benchmark active request', references: [], at: time, prompt: '', source: { kind: 'user' } },
        steps: [],
      });
      current.activeTurnId = activeId;
    });
    const path = storagePaths(data).tui;
    mkdirSync(path, { recursive: true });
    writeFileSync(join(path, encodeURIComponent(host.runtime.snapshot().tree) + '.json'), JSON.stringify({
      layout: showSession(initialLayout(), session), lang: 'en-US', theme: 'dark', folds: [],
    }));
    terminal = pty(process.execPath, [join(directory, 'cli.js'), 'tui'], {
      cols: columns, rows, name: 'xterm-256color', env: {
        ...process.env, MOKREW_DATA_DIR: data, MOKREW_SURFACE_DIR: surface,
        MOKREW_RUNTIME_URL: remoteDelay > 0 ? host.address.url : '',
        MOKREW_RUNTIME_TOKEN: remoteDelay > 0 ? host.token : '',
      },
    });
    screen = tuiScreen(terminal, columns, rows);
    const lastHistory = 'History ' + String(messages / 2).padStart(5, '0');
    await screen.wait(text => text.includes(lastHistory) || text.includes('Benchmark active request'), 'TUI did not open the fixture session');
    terminal.write('i');
    await sleep(200);
    const quietStart = screen.bytes;
    terminal.write('q');
    await screen.wait(text => text.includes('› q'), 'Idle input was not rendered');
    const keyBytes = screen.bytes - quietStart;
    terminal.write('\x7f');
    await screen.wait(text => !text.includes('› q'), 'Backspace was not rendered');
    await sleep(400);
    const idleStart = screen.bytes;
    await sleep(120);
    const idleBytes = screen.bytes - idleStart;

    const runtime = host.runtime.sessions;
    let deltaCount = 0;
    const start = performance.now();
    let text = 'Streaming fixture';
    let scrollPhase = false;
    stream = setInterval(() => {
      deltaCount += 1;
      // Model the end of a streamed turn periodically during sustained runs.
      if (deltaCount % 1500 === 0) text = 'Streaming fixture';
      text += deltaCount % 24 === 0 ? '\n' : ' delta';
      runtime.streams.set(session.id, {
        turnId: activeId, text: scrollPhase ? 'Scroll fixture ' + String(deltaCount).padStart(8, '0') : text, toolCalls: [],
      });
      for (const listener of runtime.listeners) listener();
    }, 10);
    await screen.wait(frame => frame.includes('Streaming fixture') || frame.includes('Preparing the reply'), 'Streaming output was not rendered');
    const keyTimes = [];
    for (let index = 0; index < samples; index += 1) {
      const key = index % 2 === 0 ? 'q' : '\x7f';
      const pressed = performance.now();
      terminal.write(key);
      await screen.wait(text => text.includes('› q') === (key === 'q'), 'Streaming input did not update the screen');
      keyTimes.push(performance.now() - pressed);
      await sleep(15);
    }
    terminal.write('\x1b');
    // The baseline readline parser waits up to 500 ms for a standalone Escape.
    await sleep(600);
    scrollPhase = true;
    const redesigned = screen.text().includes('Preparing the reply');
    if (redesigned) { terminal.write('\x1b[A'); await sleep(25) }
    else await screen.wait(frame => frame.includes('Scroll fixture'), 'Scrolling fixture was not rendered');
    const scrollTimes = [];
    const visibleHistory = () => Number(screen.text().match(/History (\d+)/u)?.[1]);
    for (let index = 0; index < samples; index += 1) {
      const before = visibleHistory();
      const pressed = performance.now();
      const up = index === 0 || index % 2 === 1;
      terminal.write(redesigned ? (up ? '-' : '+') : (up ? '\x1b[5~' : '\x1b[6~'));
      await screen.wait(() => {
        const current = visibleHistory();
        return up ? before - current >= 2 : current - before >= 2;
      }, 'Scrolling did not move the history viewport');
      scrollTimes.push(performance.now() - pressed);
      await sleep(10);
    }
    const scrolled = visibleHistory();
    if (process.argv.includes('--assert')) {
      text = 'New output while reading history';
      scrollPhase = false;
      await sleep(350);
      assert.equal(visibleHistory(), scrolled, 'Streaming moved the history reading position');
    }
    const elapsed = performance.now() - start;
    const sampledDeltas = deltaCount;
    scrollPhase = false;
    if (sustainMs && messages === counts.at(-1)) {
      const first = processUsage(terminal.pid);
      const firstDelta = deltaCount;
      const deadline = performance.now() + sustainMs;
      const usage = [];
      while (performance.now() < deadline) {
        await sleep(Math.min(5000, deadline - performance.now()));
        usage.push(processUsage(terminal.pid));
      }
      console.log(JSON.stringify({ soakMs: sustainMs, deltas: deltaCount - firstDelta, initial: first, final: usage.at(-1),
        peakRssKiB: Math.max(...usage.map(sample => sample.rssKiB ?? 0)) }));
    }
    const result = {
      messages, remoteDelay, deltasPerSecond: Math.round(sampledDeltas * 1000 / elapsed),
      sampledMs: Math.round(elapsed), keyP95: percentile(keyTimes, .95), keyP99: percentile(keyTimes, .99),
      scrollP95: percentile(scrollTimes, .95), scrollP99: percentile(scrollTimes, .99), keyBytes, idleBytes,
    };
    if (process.argv.includes('--assert')) {
      assert.equal(result.idleBytes, 0);
      assert.ok(result.keyP95 <= 50 && result.keyP99 <= 100, JSON.stringify(result));
      assert.ok(result.scrollP95 <= 50 && result.scrollP99 <= 100, JSON.stringify(result));
    }
    return result;
  } finally {
    clearInterval(stream);
    if (terminal) {
      const exit = new Promise(resolveExit => terminal.onExit(resolveExit));
      terminal.write('\x03');
      await Promise.race([exit, sleep(1500, undefined, { ref: false })]);
      try { terminal.kill() } catch { /* It may have already exited. */ }
    }
    screen?.dispose();
    await host.close();
    rmSync(home, { recursive: true, force: true });
  }
}

function processUsage(pid) {
  const report = spawnSync('ps', ['-o', '%cpu=,rss=', '-p', String(pid)], { encoding: 'utf8' });
  const [cpu, rssKiB] = report.stdout?.trim().split(/\s+/u).map(Number) ?? [];
  return { cpu, rssKiB };
}

for (const count of counts) console.log(JSON.stringify(await measure(count)));
