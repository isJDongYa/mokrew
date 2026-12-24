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
import { isBondRecord, isSeedState } from './validation.js';
import { closeSync, existsSync, fstatSync, fsyncSync, ftruncateSync, mkdirSync, openSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { atomicWrite } from '@mokrew/storage';
import type { BondRecord, SeedState, SeedStorage } from './index.js';

export class SeedJournal implements SeedStorage {
  private readonly facts: string;
  private readonly changes: string;

  constructor(directory: string) {
    mkdirSync(directory, { recursive: true, mode: 0o700 });
    this.facts = join(directory, 'seed.json');
    this.changes = join(directory, 'seed-journal.jsonl');
  }
  load(): SeedState | undefined {
    if (!existsSync(this.facts)) return undefined;
    const original: unknown = JSON.parse(readFileSync(this.facts, 'utf8'));
    if (!isSeedState(original)) throw new Error('Seed 快照无效');
    if (!existsSync(this.changes)) return original;
    const log = readFileSync(this.changes, 'utf8');
    const lines = log.split('\n');
    lines.pop(); // An interrupted append can leave the final record incomplete.
    const entries = new Map(original.records.map(record => [record.transaction, record]));
    let generation = original.generation;
    for (const line of lines) {
      const record: unknown = JSON.parse(line);
      if (!isBondRecord(record)) throw new Error('Seed 日志记录无效');
      if (record.tree !== original.tree || record.boot !== original.boot) continue;
      entries.set(record.transaction, record);
      generation = Math.max(generation, record.generation);
    }
    return { ...original, generation, records: [...entries.values()] };
  }
  save(state: Pick<SeedState, 'tree' | 'boot'>, change: BondRecord | undefined, snapshot: () => SeedState): void {
    if (!change) {
      atomicWrite(this.facts, JSON.stringify(snapshot()));
      atomicWrite(this.changes, '');
      return;
    }
    if (change.boot !== state.boot || change.tree !== state.tree) throw new Error('Seed 记录不属于当前启动实例');
    const handle = openSync(this.changes, 'a', 0o600);
    try {
      const end = fstatSync(handle).size;
      try {
        writeFileSync(handle, JSON.stringify(change) + '\n');
        fsyncSync(handle);
      } catch (error) {
        try { ftruncateSync(handle, end); fsyncSync(handle) }
        catch (rollback) { throw new AggregateError([error, rollback], '无法确认 Seed 日志写入结果') }
        throw error;
      }
    } finally { closeSync(handle) }
  }
}
