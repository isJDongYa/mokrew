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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { buildId, treeLock } from '../../document-check.mjs';
import { engine, out, parse, sample, sha } from './runtime.mjs';
import { arlingtonRevision, arlingtonSchemaSha256, checkedKeys, readGrammar } from './arlington-grammar.mjs';
import { inspectTree } from './arlington-visit.mjs';

const { createPdfDocumentAst } = await engine('document/pdfDocumentAst');
const { loadCertificateProtectedPdf, loadProtectedPdfForReading } = await engine('document/pdfDocumentAccess');

function grantedFiles(entries, folder) {
  assert.ok(Array.isArray(entries) && entries.length, 'An explicit xref file manifest is required');
  const files = new Map();
  for (const { name, path, sha256 } of entries) {
    assert.equal(name, basename(path));
    assert.ok(!files.has(name), 'Duplicate xref file name');
    const bytes = readFileSync(resolve(folder, path));
    assert.equal(sha(bytes), sha256, 'Xref sidecar digest mismatch');
    files.set(name, bytes);
  }
  return files;
}

async function readTree(bytes, credential, folder) {
  // Inspect exactly the objects on disk, including malformed parent trees.
  const options = { repairPageTree: false };
  if (typeof credential === 'string') return createPdfDocumentAst(loadProtectedPdfForReading(bytes, credential), options);
  if (credential?.certificate) {
    assert.equal(typeof credential.password, 'string');
    const bundle = readFileSync(resolve(folder, credential.certificate));
    try {
      const model = await loadCertificateProtectedPdf(bytes, { bundle, password: credential.password });
      return createPdfDocumentAst(model, options);
    } finally { bundle.fill(0) }
  }
  if (credential?.externalXrefFiles) options.externalXrefFiles = grantedFiles(credential.externalXrefFiles, folder);
  return parse(bytes, options);
}

function writeReport(label, state) {
  const { definitions, samples, unmatched, requiredAbsences, standardsCorrections, standardsApplicability } = state;
  const tables = [...definitions.values()];
  const rows = tables.flatMap(table => table.rows.map(row => ({
    ...row, schema: table.name, witnesses: [...row.witnesses.values()], ruleResults: [...row.ruleResults.values()],
  })));
  const cases = tables.map(table => ({ schema: table.name, kind: table.array ? 'array' : 'dictionary-or-stream',
    witnesses: [...table.witnesses.values()] }));
  const dictionaries = cases.filter(item => item.kind === 'dictionary-or-stream');
  const named = rows.filter(row => row.key !== '*' && !/^\d/u.test(row.key));
  const seen = list => list.filter(row => row.witnesses.length).length;
  const deferred = list => list.filter(row => row.ruleResults.some(item => item.result === 'unresolved')).length;
  const bundleLockSha256 = sha(readFileSync(treeLock));
  assert.equal(bundleLockSha256, buildId(), 'The tested tree and its recorded lock differ');
  const summary = {
    arlingtonRevision, arlingtonSchemaSha256, bundleLockSha256, standardsCorrections,
    inputs: samples.length, parsedInputs: samples.filter(item => item.parsed).length,
    astInputs: samples.filter(item => item.parsed && item.ast).length,
    totalDefinitions: tables.length, dictionaryOrStreamDefinitions: dictionaries.length,
    definitionsWithSample: seen(cases), dictionaryOrStreamDefinitionsWithSample: seen(dictionaries),
    dictionaryOrStreamDefinitionsWithoutSample: dictionaries.length - seen(dictionaries),
    rows: rows.length, rowsWithSample: seen(rows), rowsWithUndischargedRules: deferred(rows),
    namedKeyRows: named.length, namedKeyRowsWithSample: seen(named), namedKeyRowsWithoutSample: named.length - seen(named),
    namedKeyRowsWithUndischargedRules: deferred(named),
    requiredKeysMissingInSomeSample: new Set([...requiredAbsences.values()].map(item => item.schema + '/' + item.key)).size,
    requiredKeyAbsenceOccurrences: requiredAbsences.size, unresolvedClassChoices: unmatched.size,
  };
  const folder = join(out, label);
  mkdirSync(folder, { recursive: true });
  const save = (name, value) => writeFileSync(join(folder, name + '.json'), JSON.stringify(value, null, 2) + '\n');
  save('summary', summary);
  save('samples', samples);
  save('dictionary-samples', cases);
  save('unmatched-classes', [...unmatched].map(([choices, item]) => ({ choices, ...item })));
  save('required-key-absences', [...requiredAbsences.values()]);
  save('standards-applicability', standardsApplicability);
  save('key-witnesses', rows.map(({ schema, key, witnesses, ruleResults }) => ({ schema, key, witnesses, ruleResults })));
  const cells = [['schema', 'key', ...checkedKeys, 'results', 'reference', 'witness']];
  for (const row of rows) {
    const first = row.witnesses[0], totals = new Map();
    for (const { result, count } of row.witnesses) totals.set(result, (totals.get(result) ?? 0) + count);
    cells.push([row.schema, row.key, ...checkedKeys.map(key => row[key]),
      [...totals].map(([result, count]) => result + ':' + count).join(';') || 'no-sample',
      first?.object, first ? first.sample + ' ' + first.path : '']);
  }
  writeFileSync(join(folder, 'dictionary-keys.tsv'),
    cells.map(row => row.map(v => String(v ?? '').replace(/[\r\n\t]+/gu, ' ')).join('\t')).join('\n') + '\n');
  return summary;
}

// Each input is a path under test1, or an explicit path to a separately generated file.
export async function auditFiles(label, sources, trials) {
  const credentialFile = process.env.MOKREW_ARLINGTON_CREDENTIALS;
  const credentials = credentialFile ? JSON.parse(readFileSync(credentialFile, 'utf8')) : {};
  const state = { ...readGrammar(), samples: [], requiredAbsences: new Map(), unmatched: new Map() };
  const observer = await trials?.start((ast, entry, observe) =>
    inspectTree(state, ast, { ...entry }, ast.model, { observe, containers: trials.containers, verifying: true }));
  const names = new Set();
  for (const { name, file, path, sha256 } of sources) {
    assert.ok(name && !names.has(name), 'Ambiguous witness name ' + name);
    names.add(name);
    const bytes = file ? sample(file) : readFileSync(path);
    const entry = { path: name, sha256: sha(bytes), parsed: false };
    if (sha256) assert.equal(entry.sha256, sha256, name);
    state.samples.push(entry);
    try {
      const credential = credentials[entry.sha256];
      const tree = await readTree(bytes, credential, credentialFile && dirname(resolve(credentialFile)));
      assert.equal(tree.source.digest, entry.sha256);
      assert.equal(tree.objectNodes.size, tree.model.objects.size);
      for (const [key, object] of tree.model.objects) {
        assert.strictEqual(tree.objectNodes.get(key)?.value, object.value, 'Missing AST object ' + key);
      }
      entry.ast = { documentId: tree.documentId, revision: tree.revision, objects: tree.objectNodes.size, pages: tree.pages.length };
      if (tree.model.security.decryption.status === 'authenticated') entry.authenticated = true;
      const original = entry.authenticated ? parse(bytes, { repairPageTree: false }).model : tree.model;
      const trial = observer?.open(tree, entry, bytes);
      inspectTree(state, tree, entry, original, { observe: trial?.observe, containers: trials?.containers });
      entry.parsed = true;
      trial?.exercise();
    } catch (error) {
      if (entry.parsed) throw error;
      entry.failure = error instanceof Error ? error.message : String(error);
    }
  }
  assert.ok(names.size, 'No PDFs provided');
  const summary = writeReport(label, state);
  const failures = state.samples.filter(item => !item.parsed);
  assert.deepEqual(failures, [], 'Native AST audit failed for ' + failures.map(item => item.path + ' ' + item.failure).join(', '));
  assert.equal(summary.astInputs, names.size);
  if (observer) summary.trials = observer.finish();
  return summary;
}
