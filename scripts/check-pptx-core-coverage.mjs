// npm run build && npm run check:pptx-core -- /path/to/test1
// Each suite runs against an installed tree in a separate process. A command is
// counted only after its transaction returns successfully, never at dispatch.
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const root = fileURLToPath(new URL('../', import.meta.url));
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? join(root, 'dist/tree'));
const test1 = resolve(process.argv[2] ?? process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1');
const fixtures = join(test1, '__echoink_document_fixtures__', 'pptx');
assert.ok(existsSync(fixtures), 'Supply the test1 directory containing the PPTX fixtures');
const base = resolve(process.argv[3] ?? join(root, 'dist/test-results/pptx-core'));
mkdirSync(base, { recursive: true });
const output = mkdtempSync(join(base, 'coverage-'));
const { PPTX_COMMAND_CATALOG: catalog } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/presentation/commandProtocol.js')));
const suites = [
  'ast-command-matrix', 'core-ast', 'ast-identity', 'ast-transactions', 'ast-io', 'master-design', 'media',
  'native-chart-editing', 'comments', 'diagram-create', 'group-duplication', 'native-chart-appearance',
  'slide-roster', 'animation-edit', 'shape-merge', 'diagram-style', 'ink', 'native-picture-effects',
  'paper-fields', 'print', 'themes', 'backgrounds', 'dependency-bundle', 'diagram-structure', 'dirty-slide-copy',
  'office-math', 'package-editing', 'text-flow', 'transition-sound', 'annex-h', 'attachments', 'clipboard',
  'diagram-split', 'drawing-insertions', 'format-brush', 'masters', 'media-relationships', 'native-chart-series',
  'picture-batch', 'picture-lifecycle', 'picture-processing', 'presentation-graph', 'scene3d', 'shape-appearance',
  'import-slides', 'lifecycle', 'preview-revisions', 'chart-ownership', 'transitions',
];
const scripts = join(root, 'scripts');
async function run(suite) {
  const report = join(output, suite + '.jsonl');
  const input = ['ast-io', 'core-ast', 'preview-revisions'].includes(suite) ? test1 : fixtures;
  const artifact = join(output, suite);
  mkdirSync(artifact);
  const child = spawn(process.execPath, ['--import', pathToFileURL(join(scripts, 'pptx-ast-guard.mjs')).href,
    join(scripts, 'check-pptx-' + suite + '.mjs'), input, artifact], {
    cwd: root, env: { ...process.env, MOKREW_DOCUMENT_TREE: tree, MOKREW_PPTX_GUARD_REPORT: report },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  let log = '';
  for (const stream of [child.stdout, child.stderr]) {
    stream.setEncoding('utf8');
    stream.on('data', chunk => { log += chunk; });
  }
  const [status] = await once(child, 'close');
  writeFileSync(join(output, suite + '.log'), log);
  if (status !== 0) console.error(suite + ' failed\n' + log.slice(-1600));
  const evidence = existsSync(report) ? readFileSync(report, 'utf8').trim().split('\n').map(line => JSON.parse(line)) : [];
  return { suite, status, evidence };
}

console.log('Writing PPTX regression evidence to ' + output);
const pending = [...suites];
const results = [];
await Promise.all(Array.from({ length: 3 }, async () => {
  while (pending.length) results.push(await run(pending.shift()));
}));
const failures = results.filter(item => item.status !== 0).map(item => item.suite);
const coverage = catalog.map(({ kind, scope }) => {
  const scripts = results.filter(item => item.status === 0).flatMap(item =>
    item.evidence.filter(row => row.commands.includes(kind)).map(row => basename(row.script)));
  return { kind, scope, scripts: [...new Set(scripts)].sort() };
});
const missing = coverage.filter(row => !row.scripts.length).map(row => row.kind);
writeFileSync(join(output, 'report.json'), JSON.stringify({ suites, failures, missing, coverage }, null, 2) + '\n');
console.log('PPTX transaction coverage ' + (coverage.length - missing.length) + '/' + coverage.length);
assert.deepEqual(failures, []);
assert.deepEqual(missing, []);
