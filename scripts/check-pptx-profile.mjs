// node scripts/check-pptx-profile.mjs <pptx fixture folder> [evidence directory] [runs per size]
// Only a file explicitly provided via MOKREW_PPTX_PROFILE_FILE is measured as a local real deck.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { cpus, platform, release } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { registerHooks } from 'node:module';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const source = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-profile');
const runs = Number(process.argv[4] ?? 5);
const size = process.argv[5];
const hash = b => createHash('sha256').update(b).digest('hex');
const build = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
const file = fileURLToPath(import.meta.url);
const runtime = pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js'));
const metadata = { build, runs, platform: platform(), release: release(), cpu: cpus()[0]?.model, node: process.version };
const percentile = (numbers, p) => numbers.slice().sort((a, b) => a - b)[Math.ceil(p * numbers.length) - 1];
assert.ok(Number.isSafeInteger(runs) && runs >= 2 && runs <= 100);

if (!size) {
  mkdirSync(output, { recursive: true });
  const dir = mkdtempSync(join(output, 'profile-'));
  const report = { ...metadata, real: process.env.MOKREW_PPTX_PROFILE_FILE ? 'local' : 'missing', decks: [] };
  console.log(dir);
  for (const n of ['30', '100', '300', ...(process.env.MOKREW_PPTX_PROFILE_FILE ? ['real'] : [])]) {
    const child = spawnSync(process.execPath, ['--expose-gc', file, source, dir, String(runs), n], { stdio: 'inherit' });
    assert.equal(child.status, 0, n + ' page profile did not complete: ' + child.signal);
    report.decks.push(JSON.parse(readFileSync(join(dir, n + '.json'), 'utf8')));
    writeFileSync(join(dir, 'report.json'), JSON.stringify(report, null, 2) + '\n');
  }
  if (process.env.MOKREW_PPTX_PROFILE_BASELINE) {
    const previous = JSON.parse(readFileSync(process.env.MOKREW_PPTX_PROFILE_BASELINE, 'utf8'));
    for (const key of ['platform', 'release', 'node', 'cpu', 'runs']) assert.equal(report[key], previous[key], 'different environment: ' + key);
    const regressions = [];
    for (const deck of report.decks) {
      const base = previous.decks.find(d => d.input === deck.input);
      assert.ok(base, 'profile sample changed');
      for (const [key, value] of Object.entries(deck.warm)) {
        if (value.p95 > base.warm[key].budget) regressions.push({ size: deck.slides, key, measured: value.p95, budget: base.warm[key].budget });
      }
    }
    writeFileSync(join(dir, 'regressions.json'), JSON.stringify(regressions, null, 2));
    assert.deepEqual(regressions, []);
  }
} else {
  const counts = { decode: 0, resources: 0, compile: 0, archive: 0, raster: 0, textLayout: 0 };
  let counting = false;
  const seen = new Set();
  globalThis.__pptxProfile = key => { if (counting) counts[key]++ };
  registerHooks({ load(url, context, next) {
    const result = next(url, context);
    if (!result.source || !url.includes('/pptxRuntime/') && !url.endsWith('/opc/opc/package.js')) return result;
    const fields = { renderPage: 'raster', paintText: 'textLayout', readPptxResourceBytes: 'resources', decodePptxStaticPicture: 'decode', compilePptxArchive: 'compile', writeOoxmlArchive: 'archive' };
    const source = Buffer.from(result.source).toString().replace(/export function (\w+)\([^\n]*\) \{/gu, (match, name) => {
      if (!fields[name]) return match;
      seen.add(fields[name]);
      return match + 'globalThis.__pptxProfile("' + fields[name] + '");';
    });
    return { ...result, source };
  } });
  const { createPptxDocumentSession: open } = await import(runtime);
  assert.deepEqual(seen, new Set(Object.keys(counts)));
  function input() {
    if (size === 'real') return readFileSync(process.env.MOKREW_PPTX_PROFILE_FILE);
    const fresh = open('fixture.pptx', readFileSync(join(source, readdirSync(source).find(f => f.startsWith('pptx-07-')))));
    const slides = fresh.ast().presentation.slides;
    fresh.apply({ kind: 'document.batch', commands: Array.from({ length: Number(size) - slides.length }, (_, i) =>
      ({ kind: 'presentation.duplicateSlide', slideId: slides[0].id, position: slides.length + i })) });
    const data = fresh.serialize({ archiveMode: 'incremental' });
    fresh.close();
    return data;
  }
  const data = input();
  const samples = [];
  const inspect = (d, selector, signal) => d.preview({ view: 'pptx-agent-ast', selector, signal });
  // Count all newly allocated candidate containers and records. Stop at
  // shared subtrees, excluding the separately held byte store and primitives.
  function countNewNodes(root, seen = new WeakSet()) {
    let count = 0;
    function visit(value) {
      if (!value || typeof value !== 'object' || seen.has(value)) return;
      seen.add(value);
      count++;
      for (const child of Object.values(value)) visit(child);
    }
    visit(root);
    return { count, seen };
  }
  const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
  function sample(iteration) {
    const elapsed = {}, memory = {};
    function time(key, run) {
      const start = performance.now();
      const result = run();
      elapsed[key] = Number((performance.now() - start).toFixed(3));
      memory[key] = process.memoryUsage().rss;
      return result;
    }
    const d = time('open', () => open('profile.pptx', data));
    const old = d.ast(), slides = old.presentation.slides;
    const first = slides[0], last = slides.at(-1);
    assert.ok(first && last);
    const target = first.elements.find(n => n.type === 'shape' && n.text && !n.locks?.noTextEdit);
    const tail = last.elements.find(n => n.textBody?.paragraphs.length);
    const where = { slideId: last.id, shapeId: tail?.id, scope: tail ? 'text' : 'slide' };
    Object.keys(counts).forEach(key => { counts[key] = 0 });
    counting = true;
    const overview = time('overview', () => inspect(d, { scope: 'slides', limit: 10 }));
    assert.throws(() => inspect(d, where, AbortSignal.abort()), /abort/iu);
    const queried = time('query', () => inspect(d, where));
    const queryBytes = Buffer.byteLength(JSON.stringify([overview, queried]));
    const queryCounts = { ...counts };
    assert.equal(queryCounts.decode + queryCounts.resources, 0);
    const segment = target && graphemes.segment(target.text).containing(target.text.length - 1);
    const edit = target ? { kind: 'presentation.replaceText', slideId: first.id, search: target.text, replacement: target.text.slice(0, segment.index) + (segment.segment === '!' ? '?' : '!') } :
      { kind: 'presentation.setSlideHidden', slideId: first.id, hidden: !first.hidden };
    const receipt = time('edit', () => d.apply(edit));
    assert.ok(receipt.changed);
    const editCounts = Object.fromEntries(Object.keys(counts).map(key => [key, counts[key] - queryCounts[key]]));
    assert.equal(editCounts.compile + editCounts.archive + editCounts.raster + editCounts.textLayout, 0);
    const reused = slides.filter((s, i) => d.ast().presentation.slides[i] === s).length;
    assert.equal(reused, slides.length - 1);
    time('layout', () => inspect(d, { scope: 'layout', page: 1 }));
    const render = width => d.preview({ view: 'pptx-agent-page', selector: { page: 1, width } }).bytes;
    const thumbnail = time('thumbnail', () => render(240));
    const raster = time('render', () => render(1280));
    assert.equal(counts.compile + counts.archive, 0);
    const exportBytes = time('save', () => d.serialize({ archiveMode: 'incremental' })).byteLength;
    const compiled = { ...counts };
    assert.equal(counts.compile, 1);
    time('history', () => { for (let i = 0; i < 10; i++) { assert.ok(d.undo()); assert.ok(d.redo()) } });
    assert.deepEqual(compiled, counts);
    counting = false;
    const previous = countNewNodes(old);
    const allocatedNodes = countNewNodes(d.ast(), previous.seen).count;
    assert.ok(allocatedNodes > 0);
    time('close', () => d.close());
    return { iteration, cache: iteration ? 'repeat-open' : 'first-open-after-fixture', elapsed, memory, queryCounts, editCounts, allocatedNodes, originalNodes: previous.count, compiled,
      slides: slides.length, reused, changedNodes: receipt.changedNodeIds.length, queryBytes, thumbnailBytes: thumbnail.length, rasterBytes: raster.length, exportBytes };
  }
  for (let i = 0; i < runs; i++) {
    global.gc();
    const before = process.memoryUsage();
    const row = sample(i);
    global.gc();
    const after = process.memoryUsage();
    samples.push({ ...row, heapDeltaAfterClose: after.heapUsed - before.heapUsed, rssAfterClose: after.rss,
      processPeakBytes: process.resourceUsage().maxRSS * 1024 });
    console.log(size, i + 1, row.elapsed);
  }
  const warm = {};
  for (const key of Object.keys(samples[0].elapsed)) {
    const values = samples.slice(1).map(row => row.elapsed[key]);
    const p50 = percentile(values, 0.5), p95 = percentile(values, 0.95);
    warm[key] = { n: values.length, p50, p95, budget: Math.ceil(Math.max(p95 + 5, p95 * 1.5)), slowestIteration: values.indexOf(Math.max(...values)) + 1 };
  }
  const result = { ...metadata, input: hash(data), bytes: data.length, slides: samples[0].slides, samples, warm,
    notes: 'Milliseconds for local synchronous operations. Warm = repeated open, not OS cache control. Peak RSS includes fixture creation. Budget = max(1.5 × warm p95, warm p95 + 5 ms), opt-in comparison only.' };
  writeFileSync(join(output, size + '.json'), JSON.stringify(result, null, 2) + '\n');
}
