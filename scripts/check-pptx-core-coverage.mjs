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
// npm run build && npm run check:pptx-core -- /path/to/test1
// Each suite runs against an installed tree in a separate process. A command is
// counted only after its transaction returns successfully, never at dispatch.
import assert from 'node:assert/strict';
import { hasWorkbookEditor } from './pptx-checks/support/chart-sources.mjs';
import { collectPptxCorpus, writePptxReleaseEvidence } from './pptx-core-evidence.mjs';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const root = fileURLToPath(new URL('../', import.meta.url));
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? join(root, 'dist/tree'));
const xlsx = hasWorkbookEditor(tree);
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
  'native-chart-editing', 'chart-axis-ids', 'chart-extensions', 'chart-pivot', 'agent-page-review', 'comments', 'comment-task-owners', 'diagram-create', 'group-duplication', 'native-chart-appearance',
  'slide-roster', 'animation-edit', 'shape-merge', 'diagram-style', 'ink', 'native-picture-effects',
  'paper-fields', 'print', 'themes', 'backgrounds', 'dependency-bundle', 'diagram-structure', 'dirty-slide-copy',
  'office-math', 'package-editing', 'extended-properties', 'text-flow', 'transition-sound', 'annex-h', 'attachments', 'clipboard',
  'diagram-split', 'drawing-insertions', 'format-brush', 'masters', 'media-relationships', 'native-chart-series',
  'picture-batch', 'picture-lifecycle', 'picture-processing', 'presentation-graph', 'scene3d', 'shape-appearance',
  'import-slides', 'lifecycle', 'preview-revisions', 'chart-ownership', 'transitions',
  'timing', 'table-style-ast', 'table-track-identity', 'document-defaults', 'new-and-view', 'modify-verifier-lifecycle',
  'auxiliary-masters', 'chart-compatibility', 'companion-sorter', 'connector-anchors', 'cross-group-connectors',
  'delete-shape-timing', 'design-metadata', 'diagrams', 'drawing-actions', 'drawing-order', 'drawing-tree',
  'editor-controls', 'embedded-fonts', 'font-mtx', 'gradient-native', 'grouping',
  'image-only', 'interactive-sequence', 'large-geometry', 'layer-dependencies', 'layout-ast',
  'media-fallback', 'media-fidelity', 'metadata', 'native-model3d', 'native-drawing-data', 'objects',
  'ole-fallback', 'package', 'parser-ast', 'path-points', 'powerpoint-media-timing',
  'shape-adjustments', 'slide-notes', 'slide-relationships', 'table-style-presence', 'text-effects',
  'text-paint', 'transitional-compatibility', 'visual-reference', 'vml-group-clip', 'vml-source-inspection',
  'vml', 'wordart', 'geometry-boundaries', 'linked-range', 'local-rules', 'object-branches',
  'page-identities', 'playback-revisions', 'table-frames', 'fit-solver', 'fixed-fit', 'transaction-effects',
  'series-workbooks', 'scope-projections', 'font-index-rebuild',
];
const scripts = join(root, 'scripts');
async function run(suite) {
  const report = join(output, suite + '.jsonl');
  const artifact = join(output, suite);
  const input = ['ast-io', 'core-ast', 'preview-revisions'].includes(suite) ? test1
    : suite === 'new-and-view' ? artifact
    : suite === 'slide-notes' ? join(fixtures, 'regressions/pptx-94-native-notes-paragraph-navigation.pptx')
    : suite === 'modify-verifier-lifecycle' ? join(fixtures, 'regressions/xsd-modify-verifier/pptx-strict-portable-modify-verifier.pptx')
    : fixtures;
  mkdirSync(artifact);
  const child = spawn(process.execPath, ['--import', pathToFileURL(join(scripts, 'pptx-ast-guard.mjs')).href,
    join(scripts, 'check-pptx-' + suite + '.mjs'), input, artifact], {
    cwd: root, env: { ...process.env, MOKREW_TEST1_DIR: test1, MOKREW_DOCUMENT_TREE: tree, MOKREW_PPTX_GUARD_REPORT: report },
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  let log = '';
  for (const stream of [child.stdout, child.stderr]) {
    stream.setEncoding('utf8');
    stream.on('data', chunk => { log += chunk; });
  }
  let [status] = await once(child, 'close');
  if (suite === 'core-ast' && status === 0) {
    // Guarantee the writing process has exited. No in-memory model, render
    // cache or clipboard from that process can make the output appear valid.
    const cold = spawn(process.execPath, [join(scripts, 'pptx-edit-fidelity.mjs'), artifact], {
      cwd: root, env: { ...process.env, MOKREW_DOCUMENT_TREE: tree }, stdio: ['ignore', 'pipe', 'pipe'],
    });
    for (const stream of [cold.stdout,cold.stderr]) {
      stream.setEncoding('utf8');
      stream.on('data', chunk => { log += chunk; });
    }
    [status] = await once(cold, 'close');
  }
  writeFileSync(join(output, suite + '.log'), log);
  if (status !== 0) console.error(suite + ' failed\n' + log.slice(-1600));
  const evidence = existsSync(report) ? readFileSync(report, 'utf8').trim().split('\n').map(line => JSON.parse(line)) : [];
  return { suite, status, evidence };
}

console.log('Writing PPTX regression evidence to ' + output);
const pending = [...suites];
const results = [];
const workers = Number(process.env.MOKREW_PPTX_CORE_WORKERS ?? 3);
assert.ok(Number.isInteger(workers) && workers >= 1 && workers <= 3, 'Expected 1–3 PPTX check workers');
await Promise.all(Array.from({ length: workers }, async () => {
  while (pending.length) results.push(await run(pending.shift()));
}));
const failures = results.filter(item => item.status !== 0).map(item => item.suite);
const chartSuites = ['core-ast', 'ast-io', 'native-chart-series'];
const embedded = chartSuites.every(name => results.some(item => item.suite === name && item.status === 0)) ? 'passed' : 'incomplete';
const workbooks = { suites: chartSuites, embedded, crossFormat: xlsx ? embedded : 'xlsx-not-installed' };
console.log('PPTX embedded workbook checks ' + embedded + ', XLSX reader, schema and plot exchange ' + workbooks.crossFormat);
const coverage = catalog.map(({ kind, scope }) => {
  const scripts = results.filter(item => item.status === 0).flatMap(item =>
    item.evidence.filter(row => row.commands.includes(kind)).map(row => basename(row.script)));
  const traces = results.filter(item => item.status === 0).flatMap(item =>
    item.evidence.flatMap(row => row.traces ?? [])).filter(step => step.kind === kind);
  const collect = field => [...new Set(traces.flatMap(step => step[field] ?? []))].sort();
  return {
    kind, scope, scripts: [...new Set(scripts)].sort(), calls: traces.length,
    changed: traces.filter(step => step.changed).length, handlers: collect('handlers'),
    inputs: collect('inputs'), nodes: collect('nodes'), fields: collect('fields'),
    plannedParts: collect('parts'), inverse: collect('inverse'), output: 'explicit-compile-only',
  };
});
const missing = coverage.filter(row => !row.scripts.length).map(row => row.kind);
// The design directory may live outside the worktree. Opt into reconciliation
// with MOKREW_PPTX_CORE_CHECKLIST. Never infer feature acceptance from a
// command's presence in the transaction log.
function reconcileChecklist(file, catalog) {
  const source = readFileSync(file, 'utf8');
  const tasks = [...source.matchAll(/^- \[([ x])\] \*\*PPTX-K-(\d+) · (P[012]) · .+?<a id="k-(\d+)"><\/a>$/gmu)];
  const errors = [];
  const header = source.match(/\*\*(\d+) 个实现目标\*\*.*?P0 有 (\d+) 项.*?P1 有 (\d+) 项.*?P2 有 (\d+) 项/u);
  if (!header || Number(header[1]) !== tasks.length || !tasks.length) errors.push('checklist count mismatch');
  const priorities = {};
  for (const [index, [, , id, priority, anchor]] of tasks.entries()) {
    if (id !== anchor || Number(id) !== index + 1) errors.push('invalid item or anchor ' + id);
    priorities[priority] = (priorities[priority] ?? 0) + 1;
  }
  for (const [i, priority] of ['P0', 'P1', 'P2'].entries()) {
    if (Number(header?.[i + 2]) !== priorities[priority]) errors.push(priority + ' count mismatch');
  }
  const table = source.split('### 当前公开命令')[1]?.split('\n### ')[0] ?? '';
  const documented = new Map();
  for (const [, scope, count, names] of table.matchAll(/^\| ([a-z-]+) \| (\d+) \| (.+) \|$/gmu)) {
    const entries = [...names.matchAll(/\x60([a-zA-Z0-9.]+)\x60/gu)];
    if (entries.length !== Number(count)) errors.push('scope count mismatch ' + scope);
    for (const [, name] of entries) {
      const kind = name.includes('.') ? name : 'presentation.' + name;
      if (documented.has(kind)) errors.push('duplicate command ' + kind);
      documented.set(kind, scope);
    }
  }
  for (const { kind, scope } of catalog) {
    if (documented.get(kind) !== scope) errors.push('missing or incorrect scope ' + kind);
    documented.delete(kind);
  }
  for (const kind of documented.keys()) errors.push('unregistered command ' + kind);
  return { file: basename(file), tasks: tasks.length, priorities, checked: tasks.filter(item => item[1] === 'x').length, errors };
}
const checklistPath = process.env.MOKREW_PPTX_CORE_CHECKLIST;
const checklist = checklistPath ? reconcileChecklist(checklistPath, catalog) : undefined;
const passed = results.filter(item => item.status === 0).flatMap(item => item.evidence);
const preflight = [...new Set(passed.flatMap(row => row.preflight ?? []))].sort();
const registered = new Set(catalog.map(row => row.kind));
const unregistered = [...new Set(passed.flatMap(row => row.commands).filter(kind => !registered.has(kind)))].sort();
const untraced = coverage.filter(row => !row.calls || !row.handlers.length).map(row => row.kind);
const phases = {};
for (const row of passed) for (const [field, count] of Object.entries(row.phases ?? {})) phases[field] = (phases[field] ?? 0) + count;
const violations = results.flatMap(item => item.evidence.flatMap(row => row.violations ?? []));
const build = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
const blockers = [...failures, ...missing, ...unregistered, ...untraced, ...violations, ...(checklist?.errors ?? [])];
const inventory = await collectPptxCorpus(tree, fixtures, output, build, process.env.MOKREW_PPTX_LOCAL_CORPUS);
const findingsFile = process.env.MOKREW_PPTX_FINDINGS;
const findings = findingsFile ? JSON.parse(readFileSync(findingsFile,'utf8')) : [];
if (!Array.isArray(findings)) throw new Error('Expected an array of scoped PPTX findings');
const release = checklistPath ? writePptxReleaseEvidence(checklistPath, output, build, inventory, blockers,
  {findings,reviewer:process.env.MOKREW_PPTX_REVIEWER}) : undefined;
if (release) console.log('PPTX release ' + release.release + ', ' + release.pending + ' unverified, ' + release.rows + ' indexed inputs');
writeFileSync(join(output, 'report.json'), JSON.stringify({ build, release, suites, workbooks, failures, missing, coverage, preflight, unregistered, untraced, phases, violations, checklist }, null, 2) + '\n');
if (checklist) console.log('PPTX checklist ' + checklist.tasks + ' items, ' + checklist.errors.length + ' discrepancies');
console.log('PPTX transaction coverage ' + (coverage.length - missing.length) + '/' + coverage.length);
assert.deepEqual(failures, []);
assert.deepEqual(missing, []);
assert.deepEqual(unregistered, []);
assert.deepEqual(untraced, []);
assert.deepEqual(violations, []);
assert.equal(phases.transactions, phases.changed + phases.unchanged + phases.rejected);
for (const field of ['changed', 'unchanged', 'rejected', 'batches', 'dryRuns']) assert.ok(phases[field] > 0, 'unexercised transaction path ' + field);
assert.deepEqual(checklist?.errors ?? [], []);
