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
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { setImmediate as pause } from 'node:timers/promises';
import { pathToFileURL } from 'node:url';
import { gzipSync } from 'node:zlib';
import { zipSync } from 'fflate';
import { documentSamples, installed, tree } from '../document-check.mjs';
import { sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { derive } from '../pptx-derive-performance.mjs';

const { fixtures, sample, output } = documentSamples('pptx','archive-steps');
const reader = 'document/dist/opc/opc/package.js';
const current = await installed(reader);
const reference = process.env.MOKREW_OPC_SYNC_BASELINE;
const baseline = reference
  ? await import(pathToFileURL(resolve(reference,'node_modules/@mokrew',reader)))
  : current;
const manifest = '[Content_Types].xml';
const types = Buffer.from('<Types/>');
const archive = entries => Buffer.from(zipSync({ [manifest]: types, ...entries }));
const directory = zip => zip.readUInt32LE(zip.length - 6);
function finish(iterator) {
  let step;
  do { step = iterator.next() } while (!step.done);
  return step.value;
}
function read(api, steps, zip, limits, request) {
  const events = [];
  const physical = entry => events.push(['entry', entry]);
  const compressed = (part, record) => events.push(['compressed', part, record]);
  try {
    const entries = api.withOoxmlReadBudget(request, () => steps
      ? finish(api.readOoxmlArchiveSteps(zip, limits, physical, compressed))
      : api.readOoxmlArchive(zip, limits, physical, compressed));
    return { events, parts: [...entries] };
  } catch (error) {
    return { events, error: { name: error.name, code: error.code, message: error.message, offset: error.offset } };
  }
}
function compare(zip, expected, limits = {}, request = {}) {
  const oracle = read(baseline, false, zip, limits, request);
  if (expected) assert.match(oracle.error?.message ?? '', expected);
  else assert.equal(oracle.error, undefined);
  if (current !== baseline) assert.deepEqual(read(current, false, zip, limits, request), oracle);
  assert.deepEqual(read(current, true, zip, limits, request), oracle);
  return oracle;
}
for (const name of ['pptx-07-tables-and-charts.pptx', 'pptx-48-timing-contexts-and-transition-gallery.pptx', 'pptx-55-audio-video-captions.pptx']) {
  test('E-07 ordered entries, compressed payloads and all decoded bytes · ' + name, () => {
    const { events, parts } = compare(sample(name), null, { packIri: true });
    assert.ok(parts.some(([name]) => name === 'ppt/presentation.xml'));
    assert.ok(events.some(([kind]) => kind === 'compressed'));
  });
}

test('E-07 stored/deflated, empty entries, directories, UTF-8 and interleaved package parts', () => {
  const zip = archive({
    'ppt/': new Uint8Array(), 'ppt/文字.xml': [types, { level: 0 }],
    'empty1': new Uint8Array(), 'empty2': [new Uint8Array(), { level: 0 }],
    'joined/[1].last.piece': Buffer.from('b'), 'joined/[0].piece': [Buffer.from('a'), { level: 0 }],
  });
  for (const input of [zip, Uint8Array.from(zip)]) {
    const { events, parts } = compare(input);
    assert.equal(events.filter(([kind]) => kind === 'entry').length, 6);
    assert.equal(events.filter(([kind]) => kind === 'compressed').length, 4);
    assert.equal(Buffer.from(new Map(parts).get('joined')).toString(), 'ab');
    const detached = finish(current.readOoxmlArchiveSteps(input));
    input.fill(0);
    assert.deepEqual(Buffer.from(detached.get('ppt/文字.xml')), types);
  }
});

// Small ZIP64 with a real locator and 64-bit sizes/offset, plus the variant
// where only the end record is ZIP64 and the entry still uses 32-bit fields.
function zip64(largeEntry) {
  const zip = archive({}), start = directory(zip);
  const record = zip.subarray(start, -22), tail = zip.subarray(-22);
  const extra = Buffer.alloc(largeEntry ? 28 : 0);
  if (largeEntry) {
    extra.writeUInt16LE(1, 0); extra.writeUInt16LE(24, 2);
    for (const [index, offset] of [24, 20, 42].entries()) {
      extra.writeBigUInt64LE(BigInt(record.readUInt32LE(offset)), 4 + 8 * index);
      record.writeUInt32LE(0xffffffff, offset);
    }
    zip.writeUInt16LE(45, 4);
    record.writeUInt16LE(45, 6);
    record.writeUInt16LE(extra.length, 30);
  }
  const end = Buffer.alloc(56), locator = Buffer.alloc(20);
  end.writeUInt32LE(0x06064b50, 0); end.writeBigUInt64LE(44n, 4);
  end.writeUInt16LE(45, 12); end.writeUInt16LE(45, 14);
  end.writeBigUInt64LE(1n, 24); end.writeBigUInt64LE(1n, 32);
  end.writeBigUInt64LE(BigInt(record.length + extra.length), 40);
  end.writeBigUInt64LE(BigInt(start), 48);
  locator.writeUInt32LE(0x07064b50, 0);
  locator.writeBigUInt64LE(BigInt(start + record.length + extra.length), 8);
  locator.writeUInt32LE(1, 16);
  tail.fill(0xff, 8, 20);
  return Buffer.concat([zip.subarray(0, start), record, extra, end, locator, tail]);
}
test('E-07 ZIP64 and fallback local headers retain fflate and compressed-part semantics', () => {
  for (const large of [false, true]) {
    const { events, parts } = compare(zip64(large));
    assert.deepEqual(Buffer.from(parts[0][1]), types);
    assert.equal(events.length, large ? 1 : 2);
  }
  const zip = archive({});
  zip[6] ^= 2;
  assert.equal(compare(zip).events.length, 1);
  // A non-reusable local header in the middle must not double-charge or
  // replace a preceding entry. The record after it is still checked.
  const mixed = archive({ 'a.xml': types, 'b.xml': types });
  const second = directory(mixed) + 46 + manifest.length;
  mixed[mixed.readUInt32LE(second + 42) + 6] ^= 2;
  const result = compare(mixed, null, {}, { limits: { maxExpandedBytes: types.length * 3 } });
  assert.deepEqual(result.parts.map(([part]) => part), [manifest, 'a.xml', 'b.xml']);
  mixed[second + 46 + 'a.xml'.length + 16] ^= 1;
  compare(mixed, /checksum/);
});
test('E-07 original diagnostics and callback order on invalid archives and piece sequences', () => {
  const zip = archive({ 'a.xml': types });
  compare(zip.subarray(0, -2), /central directory/);
  compare(Buffer.from('d0cf11e0a1b11ae1','hex'), /Encrypted Office/);
  compare(zipSync({ 'a.xml': types }), /missing/);
  compare(archive({ 'a.xml': types, 'A.xml': types }), /Duplicate/);
  compare(archive({ '../a.xml': types }), /Unsafe/);
  compare(archive({ a: types, 'a/b': types }), /Derivable/, { packIri: true });
  compare(archive({ 'a/[1].last.piece': types }), /incomplete/);
  compare(archive({ a: types, 'a/[0].last.piece': types }), /mixes/);
  compare(archive({ 'a/[0].piece': types, 'a/[1].last.piece': types }), /interleaved part size/, { maxPartUncompressedBytes: types.length });
  const second = directory(zip) + 46 + manifest.length;
  for (const [field, mask, expected] of [[8, 1, /Encrypted ZIP/], [10, 1, /compression type/], [16, 1, /checksum/], [24, 1, /length/]]) {
    const modified = Buffer.from(zip);
    modified[second + field] ^= mask;
    compare(modified, expected);
  }
});
test('E-07 an earlier invalid DEFLATE record precedes later name, method or limit errors', () => {
  const zip = archive({ 'a.xml': types, 'A.xml': types });
  zip[30 + manifest.length] |= 7;
  compare(zip, /block type/);
  compare(zip, /block type/, {}, { limits: { maxExpandedBytes: types.length } });
  compare(zip, /block type/, { maxTotalUncompressedBytes: types.length });
  zip[directory(zip) + 46 + manifest.length + 10] ^= 1;
  compare(zip, /block type/);
});
test('E-07 limits and cumulative child budgets remain in force', () => {
  const zip = archive({ large: Buffer.alloc(8192) });
  for (const [field, expected] of [
    ['maxCompressedBytes', /compressed package/], ['maxEntries', /entry count/],
    ['maxPartUncompressedBytes', /part size/], ['maxTotalUncompressedBytes', /total size/],
    ['maxCompressionRatio', /compression ratio/],
  ]) compare(zip, expected, { [field]: 1 });
  compare(zip, /maxExpandedBytes/, {}, { limits: { maxExpandedBytes: 8192 } });
  current.withOoxmlReadBudget({ limits: { maxExpandedBytes: 8192 + types.length } }, () => {
    assert.equal(finish(current.readOoxmlArchiveSteps(zip)).size, 2);
  });
  assert.throws(() => current.withOoxmlReadBudget({ limits: { maxChildArchives: 0 } }, () => {
    finish(current.readOoxmlArchiveSteps(zip));
    current.readOoxmlArchive(zip);
  }), /maxChildArchives/);
});
test('E-07 return before a late malformed deflate block prevents extraction and callbacks', () => {
  const zip = archive({ 'a.xml': types, 'last.xml': types });
  const header = zip.lastIndexOf(Buffer.from('504b0304','hex'));
  zip[header + 30 + 'last.xml'.length] |= 7;
  assert.equal(compare(zip, /block type/).events.length, 0);
  const it = current.readOoxmlArchiveSteps(zip, {}, () => assert.fail('partial archive escaped'));
  for (let i = 0; i < 3; i++) assert.equal(it.next().done, false);
  assert.equal(it.return().done, true);
  assert.equal(it.next().done, true);
});
test('E-07 async abort is observed between physical entries and isolated from parallel readers', async () => {
  const zip = archive(Object.fromEntries(Array.from({ length: 128 }, (_, i) => ['part' + i, types])));
  const controller = new AbortController(), reason = new Error('cancel this package');
  let entries = 0;
  await Promise.all([
    assert.rejects(current.withOoxmlReadBudgetAsync({ signal: controller.signal }, async () => {
      const it = current.readOoxmlArchiveSteps(zip, {}, () => { entries++ });
      while (!it.next().done) {
        if (entries === 1) {
          setImmediate(() => controller.abort(reason));
          await pause();
        }
      }
    }), error => error === reason),
    current.withOoxmlReadBudgetAsync({}, async () => {
      const it = current.readOoxmlArchiveSteps(zip);
      assert.equal(it.next().done, false);
      await pause();
      assert.equal(finish(it).size, 129);
    }),
  ]);
  assert.equal(entries, 1);
});

test('E-07 B300 interrupted before publication and independently reopened', async t => {
  const zip = process.env.PPTX_CANCEL_INPUT ? readFileSync(process.env.PPTX_CANCEL_INPUT)
    : Buffer.from(derive(300,sample('pptx-55-audio-video-captions.pptx'),new Date(2026,11,16,10,23,14)));
  const hash = sha256(zip);
  const controller = new AbortController(), reason = new Error('switch document');
  let entries = 0, interrupted = false;
  await assert.rejects(current.withOoxmlReadBudgetAsync({ signal: controller.signal }, async () => {
    const it = current.readOoxmlArchiveSteps(zip, { packIri: true }, () => { entries++ });
    for (let i = 0; i < 100; i++) assert.equal(it.next().done, false);
    setImmediate(() => controller.abort(reason));
    await pause();
    try {
      it.next();
    } catch (error) {
      interrupted = error === reason;
      throw error;
    } finally {
      it.return();
    }
  }), error => error === reason);
  assert.ok(interrupted);
  assert.equal(entries, 0);
  const { parts } = compare(zip, null, { packIri: true });
  assert.equal(parts.filter(([name]) => /^ppt\/slides\/slide\d+\.xml$/u.test(name)).length, 300);
  t.diagnostic(JSON.stringify({ hash, interrupted, publishedAtAbort: entries, reopenedParts: parts.length }));
});

if (process.env.PPTX_OPC_CORPUS === '1') {
  test('E-07 whole fixture tree matches the synchronous baseline in both URI modes', t => {
    const names = readdirSync(fixtures, { recursive: true }).filter(n => n.endsWith('.pptx')).sort();
    assert.ok(names.length);
    const records = [];
    for (const limits of [{}, { packIri: true }]) {
      const rejected = [];
      let count = 0;
      for (const name of names) {
        const input = sample(name);
        const oracle = read(baseline, false, input, limits, {});
        if (current !== baseline) assert.deepEqual(read(current, false, input, limits, {}), oracle, name);
        assert.deepEqual(read(current, true, input, limits, {}), oracle, name);
        records.push({
          name, limits, sha256: sha256(input), inputBytes: input.byteLength,
          physical: oracle.events.filter(([event]) => event === 'entry').length,
          compressed: oracle.events.filter(([event]) => event === 'compressed').length,
          parts: oracle.parts?.length, expandedBytes: oracle.parts?.reduce((n, [, data]) => n + data.byteLength, 0),
          error: oracle.error,
        });
        if (oracle.error) rejected.push(name);
        else count += oracle.parts.length;
      }
      t.diagnostic(JSON.stringify({ limits, files: names.length, count, rejected }));
    }
    assert.equal(records.length,names.length*2);
    const fingerprint = folder => readFileSync(join(folder, 'tree-lock.sha256'), 'utf8').trim();
    const report = { node: process.version, baseline: fingerprint(reference ?? tree), current: fingerprint(tree), records };
    writeFileSync(join(output,'archive-steps.json.gz'),gzipSync(JSON.stringify(report)));
  });
}
