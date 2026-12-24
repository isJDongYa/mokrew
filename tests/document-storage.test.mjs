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
import { randomUUID } from 'node:crypto';
import * as fs from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { versionOf } from '../dist/tree/node_modules/@mokrew/contracts/dist/file-text.js';
import { createStorage } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/storage/index.js';
import { atomicWrite, atomicWriteNew } from '../dist/tree/node_modules/@mokrew/storage/dist/index.js';

function fixture(t, overrides = {}) {
  const dir = fs.mkdtempSync(join(tmpdir(), 'document-storage-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const storage = createStorage({ ...fs, atomicWrite, atomicWriteNew, ...overrides });
  const target = join(dir, 'example.docx');
  const bytes = Buffer.from('edited');
  const hash = versionOf(bytes);
  const id = randomUUID();
  const name = '.' + id + '.tmp';
  const temp = join(dir, name);
  fs.writeFileSync(temp, bytes);
  const { dev, ino } = fs.statSync(temp);
  const staging = storage.verifyStaging(temp, { dev, ino }, target, hash, 'docx');
  assert.deepEqual(staging, { dev, ino, id });
  return { dir, storage, target, bytes, temp, pending: { path: target, hash, staging } };
}

test('publication recovery uses the recorded identity even when another editor writes the same bytes', t => {
  const { storage, target, bytes, temp, pending } = fixture(t);
  fs.writeFileSync(target, bytes);
  assert.equal(storage.reconcile(pending), false);
  assert.equal(fs.existsSync(temp), false);
  assert.deepEqual(fs.readFileSync(target), bytes);
  assert.ok(storage.reconcile({ path: target, hash: pending.hash }));
});

test('the staged file identity confirms our own publication on restart', t => {
  const { storage, target, bytes, temp, pending } = fixture(t);
  fs.renameSync(temp, target);
  assert.equal(storage.reconcile(pending), true);
  fs.writeFileSync(target, 'unrelated');
  assert.equal(storage.reconcile(pending), false);
  assert.notDeepEqual(fs.readFileSync(target), bytes);
});

test('changed, relocated or substituted temporary files are not accepted or deleted during recovery', t => {
  const { storage, dir, bytes, temp, pending, target } = fixture(t);
  const verify = path => storage.verifyStaging(path, pending.staging, target, pending.hash, 'xlsx');
  fs.writeFileSync(temp, 'unrelated');
  assert.throws(() => verify(temp), { code: 'DOCUMENT_SAVE_VERIFICATION' });
  assert.equal(storage.reconcile(pending), false);
  assert.equal(fs.readFileSync(temp, 'utf8'), 'unrelated');
  const saved = join(dir, 'untouched');
  fs.renameSync(temp, saved);
  fs.writeFileSync(temp, bytes);
  assert.throws(() => verify(temp), { code: 'DOCUMENT_SAVE_VERIFICATION' });
  assert.equal(storage.reconcile(pending), false);
  assert.deepEqual(fs.readFileSync(temp), bytes);
  assert.equal(fs.readFileSync(saved, 'utf8'), 'unrelated');
  const elsewhere = join(dir, 'another');
  fs.mkdirSync(elsewhere);
  const otherPath = join(elsewhere, '.' + randomUUID() + '.tmp');
  fs.linkSync(temp, otherPath);
  assert.throws(() => storage.verifyStaging(otherPath, fs.statSync(temp), target, pending.hash, 'pptx'),
    { code: 'DOCUMENT_SAVE_VERIFICATION' });
});

test('only confirmed saves can replace a backup, and another service cannot redirect its folder', t => {
  const { storage, dir, target, bytes } = fixture(t);
  storage.initializeBackups(join(dir, 'backups'));
  assert.throws(() => storage.initializeBackups(dir));
  const first = storage.stageBackup(bytes);
  storage.settleBackup(target, first, true);
  const second = storage.stageBackup(Buffer.from('failed'));
  storage.settleBackup(target, second, false);
  storage.stageBackup(Buffer.from('abandoned'));
  storage.cleanBackups();
  assert.deepEqual(storage.readBackup(target).bytes, bytes);
  assert.equal(fs.readdirSync(join(dir, 'backups')).length, 1);
});

test('a document cannot replace a read-only file even under a writable parent', t => {
  const { storage, target, dir, bytes } = fixture(t);
  fs.writeFileSync(target, 'original');
  fs.chmodSync(target, 0o444);
  const contents = fs.readdirSync(dir);
  let staged = false;
  assert.throws(() => storage.atomicWrite(target, bytes, 0o444, () => { staged = true }), { code: 'DOCUMENT_READ_ONLY' });
  assert.equal(staged, false);
  assert.equal(fs.readFileSync(target, 'utf8'), 'original');
  assert.deepEqual(fs.readdirSync(dir), contents);
  const copy = join(dir, '副本 1.docx');
  storage.atomicWriteNew(copy, bytes);
  assert.deepEqual(fs.readFileSync(copy), bytes);
});

test('denial of write access wins over writable mode bits', t => {
  let checked;
  const { storage, target, bytes } = fixture(t, {
    accessSync(path, mask) {
      checked = [path, mask];
      throw Object.assign(new Error('denied'), { code: 'EACCES' });
    },
  });
  fs.writeFileSync(target, 'original');
  assert.throws(() => storage.atomicWrite(target, bytes), { code: 'DOCUMENT_READ_ONLY' });
  assert.deepEqual(checked, [target, fs.constants.W_OK]);
  assert.equal(fs.readFileSync(target, 'utf8'), 'original');
});

test('a late permission change cancels publication and releases only its own temporary file', t => {
  const { storage, target, bytes, dir } = fixture(t);
  fs.writeFileSync(target, 'before');
  fs.chmodSync(target, 0o644);
  const contents = fs.readdirSync(dir);
  const revoke = () => fs.chmodSync(target, 0o444);
  assert.throws(() => storage.atomicWrite(target, bytes, 0o644, revoke), { code: 'DOCUMENT_READ_ONLY' });
  assert.deepEqual(fs.readdirSync(dir), contents);
  assert.equal(fs.readFileSync(target, 'utf8'), 'before');
  fs.chmodSync(target, 0o644);
  storage.atomicWrite(target, 'private copy', 0o600);
  if (process.platform !== 'win32') {
    assert.equal(fs.statSync(target).mode & 0o777, 0o600);
    assert.throws(() => storage.atomicWrite(target, bytes, 0o644), /权限已变化/);
    assert.equal(fs.readFileSync(target, 'utf8'), 'private copy');
  }
  storage.atomicWrite(target, bytes, fs.statSync(target).mode & 0o777);
  assert.deepEqual(fs.readFileSync(target), bytes);
});
