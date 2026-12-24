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
import { basename, dirname, join } from 'node:path';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { trait, type Wiring } from '@mokrew/growth';
import { FileBackups, readFileVersion, type StorageFiles } from './versions.js';

type Identity = Readonly<{ dev: number; ino: number }>;
type Stage = Identity & { id: string };
interface Publication {
  path: string;
  hash: string;
  staging?: Stage;
}

const stageName = /^\.([a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12})\.tmp$/u;
const storageFiles = trait<StorageFiles>('sand.file', 'call', 'accessSync', 'statSync', 'lstatSync', 'existsSync', 'readFileSync',
  'readdirSync', 'renameSync', 'mkdirSync', 'unlinkSync', 'atomicWrite', 'atomicWriteNew');

export function createStorage(files: StorageFiles) {
  let backups: FileBackups | undefined;
  const history = () => {
    if (!backups) throw new Error('备份目录尚未就绪');
    return backups;
  };
  const readVersion = (path: string) => readFileVersion(path, files);
  const matches = (path: string, identity: Identity) => {
    try {
      const stat = files.lstatSync(path);
      return stat.isFile() && stat.dev === identity.dev && stat.ino === identity.ino;
    } catch { return false }
  };
  return {
    readVersion,
    initializeBackups(folder: string) {
      if (backups) throw new Error('不能更换活动文档的备份目录');
      backups = new FileBackups(folder, files);
    },
    cleanBackups: () => history().clean(),
    stageBackup: (bytes: Buffer) => history().stage(bytes),
    settleBackup: (source: string, id: string, accepted: boolean) => history().settle(source, id, accepted),
    readBackup: (source: string) => history().read(source),
    atomicWrite(...[path, bytes, mode, guard]: Parameters<FileEnvironment['atomicWrite']>) {
      // A writable parent directory can allow rename over a read-only document.
      // Recheck the target after staging too, including any change to its mode.
      const writable = () => {
        const current = files.lstatSync(path);
        if (!current.isFile()) throw new Error('保存目标已变更，请重新检查文件。');
        try {
          if (!(current.mode & 0o222)) throw new Error('read-only');
          files.accessSync(path, 2); // W_OK also consults OS permissions.
        } catch (cause) {
          throw Object.assign(new Error('目标文件只读或没有写入权限，请另存到可写位置。', { cause }),
            { code: 'DOCUMENT_READ_ONLY' });
        }
        // A caller may narrow the mode, but must not restore permissions just revoked.
        if (mode !== undefined && (mode & ~current.mode & 0o777))
          throw new Error('保存目标的权限已变化，请重新确认后再保存。');
      };
      writable();
      files.atomicWrite(path, bytes, mode, (staging, identity) => {
        guard?.(staging, identity);
        writable();
      });
    },
    atomicWriteNew: (...args: Parameters<FileEnvironment['atomicWriteNew']>) => files.atomicWriteNew(...args),
    verifyStaging(staging: string, identity: Identity, target: string, hash: string, format: string): Stage {
      const id = stageName.exec(basename(staging))?.[1];
      const staged = readVersion(staging);
      if (!id || !identity || dirname(target) !== dirname(staging) || staging === target || !matches(staging, identity)
        || staged.state !== 'available' || staged.file.version !== hash) {
        throw Object.assign(new Error('临时文件校验失败，未写入目标文件。'), {
          code: format === 'docx' ? 'docx-save-verification' : 'DOCUMENT_SAVE_VERIFICATION',
        });
      }
      return { id, dev: identity.dev, ino: identity.ino };
    },
    reconcile(pending: Publication): boolean {
      const { path, hash, staging: stage } = pending;
      const target = readVersion(path);
      // Two writers may produce identical bytes. Only our staged file may advance our history.
      const saved = target.state === 'available' && target.file.version === hash && (!stage || matches(path, stage));
      if (stage && stageName.test('.' + stage.id + '.tmp')) {
        const temporary = join(dirname(path), '.' + stage.id + '.tmp');
        if (temporary !== path && matches(temporary, stage)) {
          const leftover = readVersion(temporary);
          if (leftover.state === 'available' && leftover.file.version === hash && matches(temporary, stage)) files.unlinkSync(temporary);
        }
      }
      return saved;
    },
  };
}
export type DocumentStorage = ReturnType<typeof createStorage>;
export type DocumentFiles = DocumentStorage & Pick<FileEnvironment, 'mkdirSync' | 'readdirSync' | 'existsSync' | 'statSync'
  | 'lstatSync' | 'realpathSync' | 'readFileSync' | 'unlinkSync' | 'rmdirSync'>;

export function start(wiring: Wiring): DocumentStorage {
  return createStorage(wiring.use(storageFiles));
}
