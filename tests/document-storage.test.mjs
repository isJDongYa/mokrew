import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import * as fs from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { versionOf } from '../dist/tree/node_modules/@mokrew/contracts/dist/file-text.js';
import { createStorage } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/storage/index.js';
import { atomicWrite, atomicWriteNew } from '../dist/tree/node_modules/@mokrew/storage/dist/index.js';

function fixture(t) {
  const dir = fs.mkdtempSync(join(tmpdir(), 'document-storage-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const storage = createStorage({ ...fs, atomicWrite, atomicWriteNew });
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
  return { dir, storage, target, bytes, temp, pending: { path: target, hash, staging },
    legacy: { path: target, hash, docxStage: { name, dev, ino } } };
}

test('publication recovery uses the recorded identity even when another editor writes the same bytes', t => {
  const { storage, target, bytes, temp, pending, legacy } = fixture(t);
  fs.writeFileSync(target, bytes);
  assert.equal(storage.reconcile(pending), false);
  assert.equal(fs.existsSync(temp), false);
  assert.equal(storage.reconcile(legacy), false);
  assert.deepEqual(fs.readFileSync(target), bytes);
  assert.ok(storage.reconcile({ path: target, hash: pending.hash }));
});

test('both the stored legacy DOCX name and current record confirm our own publication on restart', t => {
  const { storage, target, bytes, temp, pending, legacy } = fixture(t);
  fs.renameSync(temp, target);
  assert.equal(storage.reconcile(legacy), true);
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
