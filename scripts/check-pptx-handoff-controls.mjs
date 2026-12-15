// AB-01 controls. Run against the isolated Mokrew build using a JSON map
// from case key to absolute source path. Only private copies enter the workspace.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { RunningTree } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/startup.js')));
const build = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
const manifest = JSON.parse(readFileSync(process.argv[2], 'utf8'));
const output = resolve(process.argv[3]);
mkdirSync(output, { recursive: true });
const hash = bytes => createHash('sha256').update(bytes).digest('hex');

async function check(source) {
  const original = readFileSync(source);
  const area = mkdtempSync(join(output, 'handoff-'));
  const input = join(area, 'input.pptx');
  const copy = join(area, 'copy.pptx');
  const home = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  writeFileSync(input, original);
  const engine = new RunningTree(join(area, 'state'));
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const stages = [];
    async function visit(path, saveAs) {
      const { id } = await engine.dispatch('document.open', { workspace, path });
      const invoke = async (name, args) => {
        let reply = await engine.dispatch('tool.invoke', { workspace, name, input: { id, ...args } });
        if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
        assert.equal(reply.ok, true, reply.text);
        return JSON.parse(reply.text);
      };
      let snapshot, revision, count;
      const pages = [];
      do {
        const pptx = { scope: 'slides', detail: true, offset: pages.length, limit: 20 };
        if (snapshot) pptx.snapshot = snapshot;
        const result = await invoke('document_read', { pptx });
        snapshot ??= result.content.snapshot;
        revision ??= result.document.revision;
        const { slides } = result.content.pptx;
        count ??= slides.total;
        assert.ok(snapshot && Number.isSafeInteger(count) && count > 0);
        assert.equal(result.content.snapshot, snapshot);
        assert.equal(result.document.revision, revision);
        assert.equal(slides.total, count);
        assert.ok(slides.items.length);
        for (const page of slides.items) {
          assert.ok(page.slideId);
          pages.push(page);
        }
      } while (pages.length < count);
      assert.equal(pages.length, count);
      assert.equal(revision, 0);
      if (saveAs) await invoke('document_save', { revision, path: copy });
      await engine.dispatch('document.discard', { id });
      assert.deepEqual(readFileSync(input), original);
      stages.push({ revision, count, digest: hash(JSON.stringify(pages)), file: hash(readFileSync(path)) });
      return pages;
    }
    const before = await visit(input, false);
    assert.deepEqual(await visit(input, true), before);
    assert.deepEqual(await visit(copy, false), before);
    assert.deepEqual(readFileSync(copy), original);
    assert.deepEqual(readFileSync(source), original);
    return { build, stages, output: hash(readFileSync(copy)), input: hash(original) };
  } finally {
    await engine.close();
    if (home === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = home;
    rmSync(area, { recursive: true, force: true });
  }
}

for (const [key, file] of Object.entries(manifest)) {
  assert.match(key, /^[a-zA-Z0-9_-]+$/);
  try {
    const report = await check(resolve(file));
    writeFileSync(join(output, key + '.json'), JSON.stringify(report, null, 2) + '\n', { flag: 'wx' });
    console.log(key, report.stages[0].count, report.output);
  } catch (error) {
    console.error(key, 'FAILED', error);
    process.exitCode = 1;
  }
}
