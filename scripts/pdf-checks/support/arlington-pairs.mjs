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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { buildId } from '../../document-check.mjs';
import { fixtures, out, save, sha } from './runtime.mjs';

const passed = 'basic-checks-pass', deferred = 'basic-checks-pass-with-unevaluated-rules';
const named = key => key !== '*' && !/^\d/u.test(key);
const field = row => row.schema + '.' + row.key;
const scope = (schema, { sample, version, path }) => [schema, sample, version, path].join('\0');
const lookup = (rows, key) => new Map(rows.map(row => [key(row), row]));
const excluded = new Set(['outside-page-pdf-corpus', 'unreachable-in-conforming-pdf', 'unpublished-extension', 'no-defined-behavior']);

export function readAudit(folder) {
  const load = name => JSON.parse(readFileSync(join(out, folder, name + '.json'), 'utf8'));
  const rows = load('key-witnesses'), valid = new Map();
  // A class needs at least one witnessed field, all local fields passing,
  // and no required absence on this particular object in this document.
  for (const { schema, key, witnesses } of rows) {
    const suffix = named(key) ? /\/[^/]+$/u : /(?:\[[^\]]*\]|\/[^/]+)$/u;
    for (const item of witnesses) {
      const parent = scope(schema, { ...item, path: item.path.replace(suffix, '') });
      valid.set(parent, valid.get(parent) !== false && item.result === passed);
    }
  }
  for (const missing of load('required-key-absences')) valid.set(scope(missing.schema, missing), false);
  return {
    summary: load('summary'), applicability: load('standards-applicability'),
    samples: lookup(load('samples').filter(row => row.parsed), row => row.path),
    rows: lookup(rows.filter(row => named(row.key)), field),
    classes: lookup(load('dictionary-samples').filter(row => row.kind === 'dictionary-or-stream'), row => row.schema),
    valid: (schema, item) => valid.get(scope(schema, item)) === true,
  };
}

export function pairAudits({ baseline, original, reopened }, sources, { treeLock, results }) {
  assert.equal(treeLock, buildId(), 'Stale copy report');
  for (const audit of [baseline, original, reopened]) {
    assert.equal(audit.summary.bundleLockSha256, treeLock, 'Mismatched installation');
    assert.equal(audit.summary.arlingtonRevision, baseline.summary.arlingtonRevision);
    assert.equal(audit.summary.arlingtonSchemaSha256, baseline.summary.arlingtonSchemaSha256);
    assert.equal(audit.summary.inputs, audit.summary.astInputs);
  }
  const inputs = lookup(sources, source => source.name);
  const files = new Map(), verified = new Set(), failures = [];
  for (const record of results) {
    const { name, copy, sourceSha256, reopenedSha256, pages } = record;
    if (record.status !== 'verified') { failures.push(record); continue; }
    const source = inputs.get(name), before = original.samples.get(name);
    const after = reopened.samples.get(reopenedSha256);
    assert.ok(before && after && pages > 0);
    assert.equal(pages, before.ast.pages);
    assert.equal(pages, after.ast.pages);
    assert.equal(sourceSha256, before.sha256);
    assert.equal(reopenedSha256, after.sha256);
    const input = readFileSync(source.path ?? join(fixtures, source.file)), saved = readFileSync(join(out, copy));
    assert.equal(sha(input), sourceSha256, 'Original changed after rendering');
    assert.equal(sha(saved), reopenedSha256, 'Saved bytes changed after rendering');
    assert.deepEqual(saved.subarray(0, input.length), input);
    assert.deepEqual(record.sourceRender, record.reopenedRender);
    assert.equal(record.sourceRender.length, pages);
    if (record.behavior === 'read-only') assert.deepEqual(saved, input);
    if (!files.has(sourceSha256)) files.set(sourceSha256, new Map());
    files.get(sourceSha256).set(reopenedSha256, record);
    verified.add(sourceSha256);
  }
  function matches(item, next, id) {
    const before = original.samples.get(item.sample);
    const copies = files.get(before?.sha256);
    if (!copies) return {};
    let accepted;
    for (const record of copies.values()) {
      const { reopenedSha256, retired, hybrid, pages } = record;
      const after = reopened.samples.get(reopenedSha256);
      if (item.version !== after.version) continue;
      const proof = { source: item, sourceSha256: before.sha256, reopenedSha256, pages };
      if (id === 'LinearizationParameterDict.P' && record.initialView &&
          before.linearizationStatus === 'valid' && after.linearizationStatus === undefined) {
        return { retirement: { ...proof, initialView: record.initialView } };
      }
      if (retired.some(ref => ref === item.object || ref === item.container)) continue;
      accepted ??= proof;
      if (id === 'FileTrailer.XRefStm') {
        const trailer = hybrid.find(entry => entry.path === item.path);
        if (trailer) return { accepted, pair: { ...proof, reopened: {
          sample: after.path, version: item.version, result: 'reachable-historical-hybrid-trailer',
          path: 'file/xref-history[' + trailer.offset + ']/trailer/XRefStm', streamOffset: trailer.streamOffset,
        } } };
      }
      const witness = next.find(row => row.sample === after.path && row.version === item.version &&
        (row.path === item.path || row.object && row.object === item.object || row.container && row.container === item.container));
      if (witness) return { accepted, pair: { ...proof, reopened: witness } };
    }
    return { accepted };
  }

  const classes = [], keys = [], retirements = [];
  for (const [schema, row] of original.classes) {
    const next = reopened.classes.get(schema).witnesses.filter(item => reopened.valid(schema, item));
    const observed = row.witnesses.length > 0;
    const pairs = row.witnesses.filter(item => original.valid(schema, item)).map(item => matches(item, next, schema));
    classes.push({ schema, observed, initiallyMissing: !baseline.classes.get(schema).witnesses.length,
      accepted: pairs.find(item => item.accepted)?.accepted, pair: pairs.find(item => item.pair)?.pair,
      applicability: original.applicability.filter(rule => rule.schema === schema && !rule.keys) });
  }
  for (const [id, row] of original.rows) {
    const prior = baseline.rows.get(id), originallyDeferred = prior.witnesses.some(item => item.result === deferred);
    const next = reopened.rows.get(id).witnesses.filter(item => item.result === passed);
    const pairs = row.witnesses.filter(item => item.result === passed).map(item => matches(item, next, id));
    for (const item of pairs) if (item.retirement) retirements.push(item.retirement);
    const accepted = pairs.filter(item => item.accepted).map(item => item.accepted);
    const positive = new Set(accepted.map(item => scope(row.schema, item.source)));
    const ruleProof = originallyDeferred && row.ruleResults.find(item => item.result === 'pass' &&
      (['date-format','values'].includes(item.column) || item.expression.includes('fn:') ||
        item.column === 'link' && item.expression === '[ArrayOfActions]') && positive.has(scope(row.schema, item)));
    const rules = row.ruleResults.filter(item => item.result === 'unresolved');
    keys.push({ id, observed: !!row.witnesses.length, initiallyMissing: !prior.witnesses.length,
      originallyDeferred, ruleProof: ruleProof || undefined, structurePass: row.witnesses.some(item => item.result === passed),
      accepted: accepted[0], acceptedOccurrences: accepted.length, pair: pairs.find(item => item.pair)?.pair,
      deferredOccurrences: row.witnesses.filter(item => item.result === deferred).length,
      unresolvedRules: [...new Set(rules.map(item => item.column + '\0' + item.expression))].map(value => value.split('\0')),
      statuses: [...new Set(row.witnesses.map(item => item.result))],
      applicability: original.applicability.filter(rule =>
        rule.schema === row.schema && (!rule.keys || rule.keys.includes(row.key)) || rule.parentRows?.includes(id)) });
  }
  function totals(rows) {
    const missing = rows.filter(row => row.initiallyMissing);
    const withNoWitness = missing.filter(row => !row.accepted && row.applicability.some(rule => excluded.has(rule.scope)));
    const pending = missing.filter(row => !row.accepted && !withNoWitness.includes(row));
    return { total: rows.length, observed: rows.filter(row => row.observed).length,
      accepted: rows.filter(row => row.accepted).length, paired: rows.filter(row => row.pair).length,
      observedOnly: rows.filter(row => row.observed && !row.accepted).length,
      initiallyMissing: missing.length, newlyObserved: missing.filter(row => row.observed).length,
      newlyAccepted: missing.filter(row => row.accepted).length, remainingApplicable: pending.length,
      noConformingPageWitness: withNoWitness.length,
      gaps: rows.filter(row => row.accepted && !row.pair).map(row => row.id ?? row.schema).sort() };
  }
  const unresolved = failures.filter(item => !verified.has(item.sourceSha256));
  const summary = { treeLock, arlingtonRevision: original.summary.arlingtonRevision, verifiedSources: verified.size,
    unverified: unresolved.length, classes: totals(classes), keys: totals(keys),
    originallyDeferred: keys.filter(row => row.originallyDeferred).length,
    ruleProofs: keys.filter(row => row.ruleProof).length,
    fullyResolved: keys.filter(row => row.ruleProof && !row.unresolvedRules.length).length,
    stillDeferred: keys.filter(row => row.unresolvedRules.length).length };
  save('unverified-files', unresolved);
  save('class-acceptance', classes);
  save('key-acceptance', keys);
  save('retired-views', retirements);
  save('pair-summary', summary);
  return { summary, classes, keys, retirements };
}
