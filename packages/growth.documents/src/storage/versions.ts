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
import type { FileEnvironment } from '@mokrew/contracts/environment';
import type { WordFileVersion } from '@mokrew/contracts/document-version';
import { versionOf } from '@mokrew/contracts/file-text';
import { randomUUID } from 'node:crypto';
import { join } from 'node:path';

export type FileSnapshot = { state: 'available'; file: WordFileVersion; bytes: Buffer; mode: number }
  | { state: 'missing' | 'unreadable' };

export type StorageFiles = Pick<FileEnvironment, 'accessSync' | 'statSync' | 'lstatSync' | 'existsSync' | 'readFileSync' | 'readdirSync'
  | 'renameSync' | 'mkdirSync' | 'unlinkSync' | 'atomicWrite' | 'atomicWriteNew'>;

export function readFileVersion(path: string, files: StorageFiles): FileSnapshot {
  try {
    const stat = files.statSync(path);
    if (!stat.isFile()) return { state: 'unreadable' };
    const bytes = files.readFileSync(path);
    const current = files.statSync(path);
    if (current.dev !== stat.dev || current.ino !== stat.ino || current.ctimeMs !== stat.ctimeMs
      || current.mtimeMs !== stat.mtimeMs || current.size !== bytes.length) return { state: 'unreadable' };
    return {
      state: 'available', bytes, mode: current.mode & 0o777,
      file: { version: versionOf(bytes), size: bytes.length, modifiedAt: current.mtime.toISOString() },
    };
  } catch (error) {
    const code = error instanceof Error && 'code' in error ? error.code : undefined;
    return { state: code === 'ENOENT' || code === 'ENOTDIR' ? 'missing' : 'unreadable' };
  }
}

export class FileBackups {
  constructor(private readonly folder: string, private readonly files: StorageFiles) {
    files.mkdirSync(folder, { mode: 0o700, recursive: true });
  }

  stage(bytes: Buffer): string {
    const id = randomUUID();
    this.files.atomicWriteNew(this.staged(id), bytes);
    return id;
  }

  settle(source: string, id: string, accepted: boolean): void {
    const staged = this.staged(id);
    if (!this.files.existsSync(staged)) return;
    if (accepted) this.files.renameSync(staged, this.checkpoint(source));
    else this.files.unlinkSync(staged);
  }

  clean(): void {
    for (const file of this.files.readdirSync(this.folder)) {
      if (/^pending-[a-f0-9-]{36}$/u.test(file)) this.files.unlinkSync(join(this.folder, file));
    }
  }

  read(source: string): FileSnapshot { return readFileVersion(this.checkpoint(source), this.files) }

  private checkpoint(source: string): string {
    return join(this.folder, versionOf(Buffer.from(process.platform === 'win32' ? source.toLowerCase() : source)));
  }

  private staged(id: string): string {
    if (!/^[a-f0-9-]{36}$/u.test(id)) throw new Error('备份状态无效');
    return join(this.folder, 'pending-' + id);
  }
}
