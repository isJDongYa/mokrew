// E-13. One child per sample and build. Keep the first cold open, then close
// and reopen the same content in the same process under a different filename.
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { cpus, platform, release } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const inputs = {
  P097: 'pptx-50-mtx-compressed-embedded-font.pptx',
  P101: 'pptx-55-audio-video-captions.pptx',
  P126: 'pptx-81-reusable-survey-prism-model.pptx',
};
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const [baseline, candidate, fixtures, report, sequence = 'ABBAABBAABBA'] = process.argv.slice(2);
if (!process.env.PPTX_RESOURCE_TRIAL) {
  assert.ok(report && /^(?:AB|BA)+$/u.test(sequence), 'Usage: baseline tree, candidate tree, fixtures, new output path, optional sequence');
  const builds = { A: resolve(baseline), B: resolve(candidate) };
  const rows = [];
  const runtime = {
    platform: platform(), release: release(), processor: cpus()[0].model, node: process.version,
    builds: Object.fromEntries(Object.entries(builds).map(([k, path]) => [k, readFileSync(join(path, 'tree-lock.sha256'), 'utf8').trim()])),
  };
  for (const id of Object.keys(inputs)) {
    let expected;
    for (const [index, key] of [...sequence].entries()) {
      const result = spawnSync(process.execPath, ['--expose-gc', fileURLToPath(import.meta.url), builds[key], id, fixtures], {
        env: { ...process.env, PPTX_RESOURCE_TRIAL: '1' }, timeout: 180000, encoding: 'utf8',
      });
      const trial = { id, key, index, status: result.status, signal: result.signal };
      if (result.status === 0) {
        trial.row = JSON.parse(result.stdout);
        expected ??= trial.row.resources;
        assert.deepEqual(trial.row.resources, expected);
        assert.equal(trial.row.sha256, sha(readFileSync(join(fixtures, inputs[id]))));
      } else {
        trial.error = String(result.error ?? result.stderr);
        process.exitCode = 1;
      }
      rows.push(trial);
      console.log(id, key, index, trial.error ?? 'ok');
    }
  }
  writeFileSync(report, JSON.stringify({ runtime, sequence, runs: rows }), { flag: 'wx' });
} else {
  const tree = baseline, id = candidate, name = inputs[id];
  const input = readFileSync(join(fixtures, name));
  const load = part => import(pathToFileURL(resolve(tree, 'node_modules/@mokrew', part)));
  const { createPptxDocumentSession: open } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
  const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
  const row = { id, sha256: sha(input), bytes: input.byteLength, passes: [] };
  const memory = () => ({ ...process.memoryUsage(), peak: process.resourceUsage().maxRSS * 1024 });
  function pass(label) {
    const source = Buffer.from(input);
    global.gc();
    const stages = [], before = memory(), resources = [];
    function measure(name, fn) {
      const at = performance.now();
      const value = fn();
      const ms = performance.now() - at;
      stages.push({ name, ms, memory: memory() });
      return value;
    }
    const opened = performance.now();
    const doc = measure('open', () => open(label + '-' + name, source));
    try {
      for (const { partPath } of doc.ast().source.resources) {
        const item = measure('first.' + partPath, () => doc.readPreviewResource(partPath));
        resources.push({ partPath, item });
      }
      const throughFirstMs = performance.now() - opened;
      for (const { partPath, item } of resources) {
        const next = measure('repeat.' + partPath, () => doc.readPreviewResource(partPath));
        assert.notEqual(item.bytes.buffer, input.buffer);
        assert.notEqual(item.bytes, next.bytes);
        assert.deepEqual(next, item);
      }
      assert.equal(resources.length, id === 'P101' ? 4 : 2);
      const values = resources.map(({ partPath, item }) => ({
        partPath, bytes: item.bytes.byteLength, sha256: sha(item.bytes), mimeType: item.mimeType,
      }));
      row.resources ??= values;
      assert.deepEqual(values, row.resources);
      row.passes.push({ label, before, stages, throughFirstMs });
    } finally {
      measure('close', () => doc.close());
      assert.ok(Object.values(doc.retainedState()).every(n => n === 0));
    }
  }
  pass('initial');
  pass('reopened');
  const parts = readOoxmlArchive(input);
  for (const item of row.resources) {
    const original = parts.get(item.partPath);
    assert.ok(original);
    const expected = item.partPath.endsWith('.fntdata')
      ? '30c0dcd407769157fa0dcaae11ad7a85d08f0a5e22baa2dd67a44486fe6c11de' : sha(original);
    assert.equal(item.sha256, expected);
  }
  process.stdout.write(JSON.stringify(row));
}
