import { parseJson } from '@mokrew/contracts/json-values';
import { finite, shape, text } from '@mokrew/contracts/response-checks';
import { createHash, randomUUID } from 'node:crypto';
import {
  closeSync, constants, copyFileSync, fstatSync, fsyncSync, lstatSync, mkdirSync, openSync,
  readFileSync, readSync, readdirSync, realpathSync, renameSync, unlinkSync,
} from 'node:fs';
import { join } from 'node:path';
import type { storagePaths } from './paths.js';

type Paths = ReturnType<typeof storagePaths>;
type Publish = (path: string, data: string) => void;
type Pending = { id: string; original: string; backup: string; digest: string; target: number };
// Bump only for a change in the durable data contract, never for a new install or UI.
const format = 1;
const identity = (path: string): string | undefined => {
  const stat = lstatSync(path, { bigint: true, throwIfNoEntry: false });
  if (!stat) return;
  if (!stat.isDirectory() || realpathSync.native(path) !== path) throw new Error('无效的迁移目录 ' + path);
  return stat.dev + ':' + stat.ino;
};
function syncDirectory(path: string) {
  if (process.platform === 'win32') return;
  const fd = openSync(path, 'r');
  try { fsyncSync(fd) } finally { closeSync(fd) }
}
function json(path: string) {
  const file = lstatSync(path);
  if (!file.isFile() || file.size > 4096) throw new Error('无效的迁移记录 ' + path);
  return parseJson(readFileSync(path, 'utf8'));
}

// Copy closed databases, WAL files, document bases, attachments and the matching vault together.
// Never follow a link into a workspace, or copy the runtime lock or a browser profile.
function inventory(source: string, destination?: string): string {
  const hash = createHash('sha256');
  const buffer = Buffer.allocUnsafe(256 * 1024);
  function visit(parent: string, output?: string) {
    if (output) mkdirSync(output, { mode: 0o700 });
    for (const name of readdirSync(parent).sort()) {
      const from = join(parent, name);
      const to = output && join(output, name);
      const file = lstatSync(from, { bigint: true });
      if (file.isDirectory()) {
        hash.update(JSON.stringify(['directory', name]));
        visit(from, to);
        hash.update('end');
        continue;
      }
      if (!file.isFile()) throw new Error('升级前备份不支持特殊文件或链接 ' + from);
      const input = openSync(from, constants.O_RDONLY | (constants.O_NOFOLLOW ?? 0));
      try {
        const current = fstatSync(input, { bigint: true });
        if (current.ino !== file.ino || current.dev !== file.dev || !current.isFile()) throw new Error('备份来源已更换');
        hash.update(JSON.stringify(['file', name, file.size.toString()]));
        for (;;) {
          const count = readSync(input, buffer, 0, buffer.length, null);
          if (!count) break;
          hash.update(buffer.subarray(0, count));
        }
        if (to) {
          copyFileSync(from, to, constants.COPYFILE_EXCL | constants.COPYFILE_FICLONE);
          const fd = openSync(to, 'r');
          try { fsyncSync(fd) } finally { closeSync(fd) }
        }
        const after = lstatSync(from, { bigint: true });
        if (after.dev !== file.dev || after.ino !== file.ino || after.ctimeNs !== file.ctimeNs) throw new Error('备份期间文件变化');
      } finally { closeSync(input) }
    }
    if (output) syncDirectory(output);
  }
  visit(source, destination);
  return hash.digest('hex');
}

function rollback(paths: Paths, journal: string, record: Pending): void {
  if (record?.target !== format || !/^[a-f0-9-]{36}$/u.test(record.id) || !/^[a-f0-9]{64}$/u.test(record.digest)
    || !/^\d+:\d+$/u.test(record.original) || !/^\d+:\d+$/u.test(record.backup) || record.original === record.backup) {
    throw new Error('无法识别未完成的升级，请保留原数据和恢复目录');
  }
  const directory = join(paths.recovery, record.id);
  if (!identity(directory)) throw new Error('缺少升级恢复目录');
  const backup = join(directory, 'data');
  const failed = join(directory, 'incomplete');
  const active = identity(paths.data);
  // A crash can occur before, between or after either rename. Never replace a different profile.
  if (active !== record.backup) {
    if (identity(backup) !== record.backup || inventory(backup) !== record.digest) throw new Error('升级前副本校验失败，已保留现场');
    if (active === record.original && !identity(failed)) {
      renameSync(paths.data, failed);
      syncDirectory(directory);
      syncDirectory(paths.root);
    } else if (active !== undefined || identity(failed) !== record.original) throw new Error('原数据目录已被更换，停止回退');
    renameSync(backup, paths.data);
    syncDirectory(paths.root);
    syncDirectory(directory);
  } else if (identity(failed) !== record.original || inventory(paths.data) !== record.digest) {
    throw new Error('回退后的数据与升级前副本不一致');
  }
  unlinkSync(journal);
  syncDirectory(paths.recovery);
}

export interface ProfileUpgrade { commit(): void; abort(): void }

// Called with the exclusive runtime lock held, before SQLite, the vault or Seed have been opened.
export function prepareProfile(paths: Paths, runtime: boolean, publish: Publish): ProfileUpgrade | undefined {
  const journal = join(paths.recovery, 'pending.json');
  if (identity(paths.recovery) && lstatSync(journal, { throwIfNoEntry: false })) {
    const pending = json(journal);
    const isPending = shape<Pending>({ id: text, original: text, backup: text, digest: text, target: finite });
    if (!isPending(pending)) throw new Error('无法识别未完成的升级，请保留原数据和恢复目录');
    rollback(paths, journal, pending);
  }
  const original = identity(paths.data);
  const version = join(paths.data, 'profile-format.json');
  if (original && lstatSync(version, { throwIfNoEntry: false })) {
    if (json(version) !== format) throw new Error('本机数据版本不受支持，已保留原数据');
    return;
  }
  if (!runtime) return;
  let pending: Pending | undefined;
  if (original && lstatSync(paths.app, { throwIfNoEntry: false })) {
    if (!identity(paths.recovery)) mkdirSync(paths.recovery, { mode: 0o700 });
    const id = randomUUID();
    const directory = join(paths.recovery, id);
    const backup = join(directory, 'data');
    mkdirSync(directory, { mode: 0o700 });
    const digest = inventory(paths.data, backup);
    if (inventory(backup) !== digest || identity(paths.data) !== original) throw new Error('备份复核未通过，未启动迁移');
    const backupId = identity(backup);
    if (!backupId) throw new Error('升级前副本丢失');
    pending = { id, target: format, original, backup: backupId, digest };
    publish(join(directory, 'snapshot.json'), JSON.stringify(pending));
    syncDirectory(directory);
    syncDirectory(paths.root);
    publish(journal, JSON.stringify(pending));
    syncDirectory(paths.recovery);
  }
  return {
    commit() {
      if (pending && identity(paths.data) !== pending.original) throw new Error('升级期间原数据目录已被更换');
      publish(version, format + '\n');
      syncDirectory(paths.data);
      if (pending) {
        unlinkSync(journal);
        pending = undefined;
        syncDirectory(paths.recovery);
      }
    },
    abort() {
      if (pending) rollback(paths, journal, pending);
      pending = undefined;
    },
  };
}
