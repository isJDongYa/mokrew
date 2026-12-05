import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { basename, isAbsolute, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseArgs } from 'node:util';

const { values } = parseArgs({
  options: {
    design: { type: 'string', default: '../design' },
    test1: { type: 'string', default: process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1' },
    output: { type: 'string', default: 'dist/test-results/pptx-verification-history' },
    candidate: { type: 'string', multiple: true },
    supplements: { type: 'string' },
    partial: { type: 'string' },
    'metadata-build': { type: 'string' },
    'require-all-witnesses': { type: 'boolean' },
    'require-complete': { type: 'boolean' },
  },
});
const root = process.cwd();
const design = resolve(values.design);
const test1 = resolve(values.test1);
const output = resolve(values.output);
const artifacts = resolve('dist/test-results');
const hashPattern = /^[0-9a-f]{64}$/u;
const commitPattern = /^[0-9a-f]{40}$/u;
const itemPattern = /^- \[([ x])\] \*\*(PPTX-[A-Z]\d{3})\*\*/gmu;
const reportPattern = /^pptx-verification-batch-(\d+)\.json$/u;
const inputPathPattern = /(?:^|[\s'"])((?:\.\/)?(?:scripts|packages|dist\/test-results)\/[^\s'"<>|&;=]+\.(?:mjs|cjs|js|ts|py|zsh|sh|swift))(?=$|[\s'"])/gu;
const runnerPattern = /^(?:scripts\/|dist\/test-results\/).+\.(?:mjs|cjs|js|py|zsh|sh|swift)$/u;

const hashes = new Map();
const versions = new Map();
const knownCommits = new Map();
const sourceObjects = new Map();
const issueList = [];
const sampleDrift = [];
const historicalGaps = [];
const groups = {};
const claims = new Map();
const partialClaims = new Map();
const metadataIds = ['PPTX-V501', 'PPTX-V502'];
const metadataInput = fileURLToPath(import.meta.url);
const sessions = [];
const stableSnapshotDirs = new Set(['.git', 'node_modules', '.venv', '__pycache__']);

const digest = data => createHash('sha256').update(data).digest('hex');
const sortUnique = values => [...new Set(values)].sort();
const readJson = path => JSON.parse(readFileSync(path, 'utf8'));
const absolute = (path, base = root) => resolve(base, path);
const local = path => relative(root, path);
const isFile = path => existsSync(path) && statSync(path).isFile();

function fileDigest(path) {
  if (!hashes.has(path)) hashes.set(path, isFile(path) ? digest(readFileSync(path)) : null);
  return hashes.get(path);
}

function git(args) {
  try {
    return execFileSync('git', args, { cwd: root, maxBuffer: 64 * 1024 * 1024, stdio: ['ignore', 'pipe', 'ignore'] });
  } catch (error) {
    if (error.status === 128 || error.status === 1) return null;
    throw error;
  }
}

function resolveCommit(ref) {
  if (!ref || !commitPattern.test(ref)) return null;
  if (!knownCommits.has(ref)) {
    knownCommits.set(ref, git(['cat-file', '-e', ref + '^{commit}']) !== null ? ref : null);
  }
  return knownCommits.get(ref);
}

function trackedPath(path) {
  const normalized = isAbsolute(path) ? local(path) : path.replace(/^\.\//u, '');
  return /^(?:scripts|packages|tests)\//u.test(normalized) ? normalized : null;
}

function blob(ref, path) {
  const expression = ref + ':' + path;
  if (sourceObjects.has(expression)) return sourceObjects.get(expression);
  const object = git(['rev-parse', '--verify', expression])?.toString().trim();
  const bytes = object && git(['cat-file', 'blob', object]);
  const result = bytes ? { status: 'git', path, commit: ref, object, sha256: digest(bytes) } : null;
  sourceObjects.set(expression, result);
  return result;
}

function *artifactFiles(directory) {
  if (!existsSync(directory)) return;
  for (const entry of readdirSync(directory, { withFileTypes: true })) {
    const path = join(directory, entry.name);
    if (entry.isFile()) yield path;
    if (entry.isDirectory() && !stableSnapshotDirs.has(entry.name)) yield* artifactFiles(path);
  }
}

function snapshotIndex(expectedNames) {
  const entries = new Map();
  for (const path of artifactFiles(artifacts)) {
    const name = basename(path);
    if (!expectedNames.has(name)) continue;
    const matches = entries.get(name) ?? [];
    matches.push(path);
    entries.set(name, matches);
  }
  return entries;
}

function historicalEntry(path, expected, refs, snapshots) {
  const current = absolute(path);
  const currentSha = fileDigest(current);
  if (expected && expected === currentSha) return { status: 'current-exact', path, sha256: expected };
  const versioned = trackedPath(path);
  if (versioned && !isAbsolute(path)) {
    const versionsAtRun = refs.map(ref => blob(ref, versioned)).filter(Boolean);
    const exact = versionsAtRun.find(value => value.sha256 === expected);
    if (exact) return exact;
    if (!expected && versionsAtRun.length) return { ...versionsAtRun[0], status: 'recorded-at-version' };
    if (expected) {
      if (!versions.has(versioned)) {
        versions.set(versioned, git(['log', '--all', '--format=%H', '--', versioned])?.toString().trim().split('\n') ?? []);
      }
      for (const ref of versions.get(versioned)) {
        if (!ref || refs.includes(ref)) continue;
        const history = blob(ref, versioned);
        if (history?.sha256 === expected) return history;
      }
    }
  }
  if (expected) {
    const archived = (snapshots.get(basename(path)) ?? []).find(candidate => fileDigest(candidate) === expected);
    if (archived) return { status: 'archived-exact', path, archive: local(archived), sha256: expected };
  }
  return { status: expected ? 'digest-recorded' : 'entry-recorded', path,
    ...(expected ? { sha256: expected } : {}), ...(currentSha ? { currentSha256: currentSha } : {}) };
}

function pathsInEntry(expression) {
  const trimmed = expression.trim();
  if (isFile(absolute(trimmed)) || /^(?:\/|\.\.?\/)?(?:scripts|packages|dist\/test-results)\//u.test(trimmed)
      && !/\s/u.test(trimmed)) return [trimmed];
  return Array.from(trimmed.matchAll(inputPathPattern), ([, path]) => path.replace(/^\.\//u, ''));
}

function commandReferences(group) {
  const commands = [...group.entry, ...(group.execution ? [group.execution] : [])];
  const names = sortUnique(commands.flatMap(pathsInEntry).concat(group.scripts ?? [], Object.keys(group.entrySha256 ?? {})));
  return { commands, names };
}

function buildVersion(report, group) {
  const identityPath = group.buildIdentity;
  const identity = identityPath && isFile(absolute(identityPath))
    ? readFileSync(absolute(identityPath), 'utf8').trim() : '';
  const identityCommit = identity.match(/(?:^|\n)([0-9a-f]{40})(?:\s|$)/u)?.[1];
  const identityLock = identity.match(/(?:^|\n)([0-9a-f]{64})(?:\s|$)/u)?.[1];
  const lock = group.treeLockSha256 ?? identityLock;
  const recorded = [identityCommit, group.commit, group.integratedInCommit, group.runnerCommit, report.codeCommit, report.evidenceCommit,
    ...(group.supportingBuilds ?? []).map(build => build.commit)].filter(Boolean);
  const refs = [...new Set(recorded.map(resolveCommit).filter(Boolean))];
  const problems = [];
  if (!refs.length) problems.push('no-resolvable-build-commit');
  if (!hashPattern.test(lock ?? '')) problems.push('no-tree-lock-digest');
  if (identityPath && !identity) problems.push('missing-build-identity');
  if (identityLock && lock !== identityLock) problems.push('identity-lock-mismatch');
  if (recorded.some(ref => !resolveCommit(ref))) problems.push('unresolvable-recorded-commit');
  return {
    commit: resolveCommit(identityCommit) ?? resolveCommit(group.commit) ?? resolveCommit(report.codeCommit),
    treeLockSha256: lock, refs, identity: identityPath, runnerCommit: resolveCommit(group.runnerCommit),
    identitySha256: identityPath && fileDigest(absolute(identityPath)),
    workingProductDiffSha256: group.workingProductDiffSha256,
    supportingBuilds: group.supportingBuilds,
    problems,
  };
}

function groupedSupplement(record, expectedPath, current) {
  if (!record || record.fixture !== expectedPath || current !== record.sha256) return null;
  const identity = buildVersion({}, record);
  if (identity.problems.length || !record.entry.length || !record.evidence.length) return null;
  const verifiedEntry = record.entry.every(path => fileDigest(absolute(path)) === record.entrySha256[path]);
  const verifiedEvidence = record.evidence.every(path => fileDigest(absolute(path)) === record.evidenceSha256[path]);
  return verifiedEntry && verifiedEvidence ? { ...record, buildVersion: identity } : null;
}

function sampleReceipts(key, group, supplement) {
  const expected = group.sampleSha256 ?? group.sha256 ?? {};
  return group.test1.map(path => {
    const sampleFile = resolve(test1, path);
    const rel = relative(test1, sampleFile);
    const current = !isAbsolute(path) && !rel.startsWith('../') ? fileDigest(sampleFile) : null;
    const recorded = expected[path];
    if (!current || !hashPattern.test(recorded ?? '')) {
      issueList.push({ group: key, kind: 'missing-or-unverified-sample', path, current, expected: recorded });
      return { path, status: 'unverified', expected: recorded, current };
    }
    if (current === recorded) return { path, status: 'exact', sha256: current };
    const reread = groupedSupplement(supplement, path, current);
    const receipt = { path, status: reread ? 'current-sample-reverified' : 'changed-after-run',
      originalSha256: recorded, currentSha256: current, ...(reread ? { reread } : {}) };
    sampleDrift.push({ group: key, ...receipt });
    if (!reread) issueList.push({ group: key, kind: 'sample-changed-without-reverification', path, recorded, current });
    return receipt;
  });
}

const checklistFile = join(design, 'pptx-checklist.md');
const checklist = [...readFileSync(checklistFile, 'utf8').matchAll(itemPattern)];
const allItems = new Set(checklist.map(([, , id]) => id));
const checked = new Set(checklist.filter(([, selected]) => selected === 'x').map(([, , id]) => id));
if (checklist.length !== allItems.size || allItems.size !== 951) throw new Error('Unexpected PPTX checklist catalog');
const authoritative = readdirSync(design).filter(name => reportPattern.test(name)).sort().map(name => join(design, name));
const publishedDigests = new Set(authoritative.map(fileDigest));
const candidate = (values.candidate ?? []).map(path => absolute(path)).filter(path => !publishedDigests.has(fileDigest(path)));
const reportFiles = [...authoritative, ...candidate].map((path, index) => ({
  path, batch: index + 1, isCandidate: candidate.includes(path), report: readJson(path),
}));
const supplements = new Map((values.supplements ? readJson(absolute(values.supplements)) : [])
  .map(record => [record.group, record]));
const partial = values.partial ? readJson(absolute(values.partial)) : [];
const inputGroups = reportFiles.flatMap(({ report }) => report.groups).concat(partial);
const names = new Set(inputGroups.flatMap(group => [
  ...Object.keys(group.entrySha256 ?? {}), ...Object.keys(group.evidenceSha256 ?? {}),
].map(path => basename(path))));
const snapshots = snapshotIndex(names);

function recordGroup(report, group, key, coverage) {
  const version = buildVersion(report, group);
  for (const problem of version.problems) issueList.push({ group: key, kind: problem });
  const sources = sampleReceipts(key, group, supplements.get(key));
  if (!sources.length && !group.metadataProof?.reason) issueList.push({ group: key, kind: 'no-test1-or-direct-metadata-coverage' });
  const { commands, names } = commandReferences(group);
  const entries = names.map(name => historicalEntry(name, group.entrySha256?.[name], version.refs, snapshots));
  const evidence = group.evidence.map(name => historicalEntry(name, group.evidenceSha256?.[name], version.refs, snapshots));
  const retained = evidence.filter(value => ['current-exact', 'git', 'archived-exact'].includes(value.status));
  if (!retained.length) issueList.push({ group: key, kind: 'no-hash-matched-evidence' });

  if (entries.some(value => !value.path || value.sha256 && !hashPattern.test(value.sha256))) {
    issueList.push({ group: key, kind: 'invalid-entry-digest' });
  }
  const entryPaths = entries.filter(({ path }) => runnerPattern.test(path));
  if (!entryPaths.length) issueList.push({ group: key, kind: 'no-runnable-entry' });
  const namedEntries = new Set(entryPaths.filter(value => value.status !== 'entry-recorded' || value.currentSha256).map(value => value.path));
  if (!namedEntries.size) issueList.push({ group: key, kind: 'runner-cannot-be-located' });
  for (const value of [...entries, ...evidence]) {
    if (['digest-recorded', 'entry-recorded'].includes(value.status)) {
      historicalGaps.push({ group: key, category: entries.includes(value) ? 'entry' : 'evidence', ...value });
    }
  }
  groups[key] = { coverage, label: group.label, items: group.items, reportedExperiment: group.observed, version, commands,
    entries, sources, evidence, ...(group.metadataProof ? { metadataProof: group.metadataProof } : {}) };
}

for (const { path, batch, isCandidate, report } of reportFiles) {
  const expectedBaseline = claims.size;
  if (report.baseline !== expectedBaseline || report.new !== report.newItems.length
      || new Set(report.newItems).size !== report.new || report.verified !== report.baseline + report.new
      || report.total !== allItems.size || report.unverified !== report.total - report.verified) {
    issueList.push({ batch, kind: 'inconsistent-report-counts', path, expectedBaseline });
  }
  sessions.push({ batch, file: path, sha256: fileDigest(path), candidate: isCandidate,
    new: report.new, codeCommit: report.codeCommit, evidenceCommit: report.evidenceCommit });
  const groupClaims = new Set();
  for (const [index, group] of report.groups.entries()) {
    const key = String(batch).padStart(2, '0') + '-' + String(index + 1).padStart(2, '0');
    recordGroup(report, group, key, isCandidate ? 'candidate' : 'verified');
    for (const item of group.items) {
      groupClaims.add(item);
      if (!allItems.has(item)) issueList.push({ group: key, kind: 'unknown-checklist-item', item });
      const selected = claims.get(item) ?? [];
      if (selected.some(value => value.batch !== batch)) issueList.push({ group: key, kind: 'duplicate-item-attribution', item });
      selected.push({ batch, group: key, candidate: isCandidate });
      claims.set(item, selected);
    }
  }
  if (JSON.stringify(sortUnique(groupClaims)) !== JSON.stringify(sortUnique(report.newItems))) {
    issueList.push({ batch, kind: 'report-items-do-not-match-groups', path });
  }
}

const authoritativeItems = new Set([...claims].filter(([, records]) => records.some(record => !record.candidate)).map(([id]) => id));
for (const item of sortUnique(new Set([...checked, ...authoritativeItems]))) {
  if (checked.has(item) !== authoritativeItems.has(item)) issueList.push({ item, kind: 'checklist-report-status-mismatch' });
}

for (const [index, group] of partial.entries()) {
  const key = 'partial-' + String(index + 1).padStart(2, '0');
  recordGroup({}, group, key, 'partial');
  for (const item of group.items) {
    if (!allItems.has(item) || metadataIds.includes(item) || claims.has(item)) {
      issueList.push({ group: key, item, kind: 'invalid-partial-witness-identifier' });
    }
    const related = partialClaims.get(item) ?? [];
    related.push(key);
    partialClaims.set(item, related);
  }
}

const controls = [
  '__echoink_document_fixtures__/pptx/pptx-37-strict-channel-survey.pptx',
  '__echoink_document_fixtures__/pptx/pptx-61-native-blank-presentation.pptx',
];
const metadataReady = [];
const outstandingNonMetadata = sortUnique([...allItems].filter(item => !metadataIds.includes(item)
  && !claims.has(item) && !partialClaims.has(item)));
if (values['metadata-build'] && metadataIds.some(item => !claims.has(item))
    && !outstandingNonMetadata.length && !issueList.length) {
  const identity = buildVersion({}, { buildIdentity: values['metadata-build'] });
  const liveTree = fileDigest(absolute('dist/tree/tree-lock.json'));
  const controlGroups = Object.entries(groups).filter(([, report]) => report.sources.some(sample =>
    controls.includes(sample.path) && ['exact', 'current-sample-reverified'].includes(sample.status)));
  const controlReceipts = controls.map(path => ({ path, sha256: fileDigest(absolute(path, test1)) }));
  if (identity.problems.length || liveTree !== identity.treeLockSha256
      || controlReceipts.some(sample => !sample.sha256 ||
        !controlGroups.some(([, group]) => group.sources.some(source => source.path === sample.path)))) {
    issueList.push({ kind: 'metadata-control-or-execution-build-not-confirmed', problems: identity.problems });
  } else {
    const auditScript = local(metadataInput);
    const commandLine = 'node ' + auditScript + ' ' + JSON.stringify(process.argv.slice(2));
    const base = {
      coverage: 'direct-metadata', sources: controlReceipts.map(sample => ({ ...sample, status: 'exact' })),
      version: identity, commands: [commandLine], entries: [{ path: auditScript, sha256: fileDigest(metadataInput),
        status: 'current-exact' }],
      controlWitnesses: controlGroups.map(([id]) => id),
      groupCountChecked: Object.keys(groups).length,
      nonMetadataItemsChecked: allItems.size - metadataIds.length,
      partialIds: sortUnique(partialClaims.keys()),
    };
    groups['metadata-samples'] = { ...base, items: ['PPTX-V501'],
      metadataProof: 'Validated test1-relative source path and sample receipt for all non-metadata identifiers and two direct controls.' };
    groups['metadata-runs'] = { ...base, items: ['PPTX-V502'],
      metadataProof: 'Validated original execution versions, entry locations and identified checksums for all cataloged acceptance groups.' };
    metadataReady.push(...metadataIds);
  }
}

const uncovered = sortUnique([...allItems].filter(item => !claims.has(item)));
const receipts = Object.fromEntries(checklist.map(([, , item]) => {
  const records = claims.get(item) ?? [];
  const incomplete = partialClaims.get(item) ?? [];
  const controls = metadataReady.includes(item) ? [item === 'PPTX-V501' ? 'metadata-samples' : 'metadata-runs'] : [];
  const witnesses = records.map(record => record.group).concat(incomplete, controls);
  const sources = sortUnique(witnesses.flatMap(group => groups[group].sources.map(sample => sample.path)));
  const status = checked.has(item) ? 'verified' : records.length ? 'candidate'
    : controls.length ? 'metadata-ready' : incomplete.length ? 'unverified-with-partial-witness' : 'unverified';
  return [item, { status, test1: sources, witnesses }];
}));

mkdirSync(output, { recursive: true });
const index = ['编号\t状态\t样本路径（相对 test1）\t验收记录', ...Object.entries(receipts).map(([item, receipt]) =>
  [item, receipt.status, receipt.test1.join(';'), receipt.witnesses.join(';')].join('\t'))].join('\n') + '\n';
const witnessFile = join(output, 'pptx-verification-witnesses.json');
const indexFile = join(output, 'pptx-verification-index.tsv');
writeFileSync(indexFile, index);
writeFileSync(witnessFile, JSON.stringify({ checklistSha256: fileDigest(checklistFile), sessions, items: receipts, groups }, null, 2) + '\n');

const integrity = {
  totalItems: allItems.size, publishedClaims: authoritativeItems.size, claimsIncludingCandidates: claims.size,
  groups: Object.keys(groups).length, metadataReady, uncoveredWithoutWitness: Object.entries(receipts)
    .filter(([, receipt]) => !receipt.test1.length).map(([item]) => item),
  auditEntry: local(metadataInput), auditEntrySha256: fileDigest(metadataInput), itemIndexSha256: fileDigest(indexFile), witnessesSha256: fileDigest(witnessFile),
  uncovered, issues: issueList, sampleDrift, recordedHistoricalFallbacks: historicalGaps,
  runnerStatus: Object.fromEntries(Map.groupBy(Object.values(groups).flatMap(group => group.entries), entry => entry.status)
    .entries().map(([status, records]) => [status, records.length])),
};
const integrityFile = join(output, 'index-integrity.json');
writeFileSync(integrityFile, JSON.stringify(integrity, null, 2) + '\n');
if (metadataReady.length) {
  const head = git(['rev-parse', 'HEAD'])?.toString().trim();
  const publishedRunner = resolveCommit(head) && blob(head, local(metadataInput))?.sha256 === fileDigest(metadataInput)
    ? head : undefined;
  const evidence = [indexFile, witnessFile, integrityFile, absolute(values['metadata-build'])];
  const records = ['metadata-samples', 'metadata-runs'].map(key => {
    const verified = groups[key];
    return {
      label: key === 'metadata-samples' ? 'PPTX 清单逐编号样本路径索引' : 'PPTX 验收版本、入口和证据索引',
      items: verified.items, test1: verified.sources.map(source => source.path),
      sampleSha256: Object.fromEntries(verified.sources.map(source => [source.path, source.sha256])),
      entry: verified.entries.map(entry => entry.path),
      entrySha256: Object.fromEntries(verified.entries.map(entry => [entry.path, entry.sha256])),
      buildIdentity: values['metadata-build'], treeLockSha256: verified.version.treeLockSha256,
      runnerCommit: publishedRunner,
      observed: verified.metadataProof,
      metadataProof: { reason: verified.metadataProof, featureVerification: 'unchanged',
        catalogIds: allItems.size, partialIds: verified.partialIds, controls: verified.controlWitnesses },
      evidence: evidence.map(local),
      evidenceSha256: Object.fromEntries(evidence.map(path => [local(path), fileDigest(path)])),
    };
  });
  writeFileSync(join(output, 'metadata-candidate-groups.json'), JSON.stringify(records, null, 2) + '\n');
}
console.log(JSON.stringify({ ...integrity, sampleDrift: integrity.sampleDrift.length,
  recordedHistoricalFallbacks: integrity.recordedHistoricalFallbacks.length }, null, 2));
if (issueList.length || values['require-complete'] && uncovered.length
    || values['require-all-witnesses'] && integrity.uncoveredWithoutWitness.length) process.exitCode = 1;
