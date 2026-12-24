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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import { allocatePptxTableTrackId } from '../presentation/tableTracks.js';

export function tableTrackJournal(replay?: readonly number[]) {
  if (replay !== undefined && !isList(replay)) throw new TypeError('Invalid PPTX track identity list');
  const recorded: readonly number[] | undefined = replay;
  const values: number[] = [];
  return {
    allocate(existing: readonly (number | undefined)[]) {
      const id = replay === undefined ? allocatePptxTableTrackId(existing) : recorded?.[values.length];
      if (id === undefined || !Number.isInteger(id) || id < 0 || id > 0xffffffff || existing.includes(id)) {
        throw new Error('Invalid or conflicting PPTX track identity');
      }
      values.push(id);
      return id;
    },
    finish() {
      if (replay && values.length !== replay.length) throw new Error('Unexpected PPTX track identity count');
      return values;
    },
  };
}

// Numeric row/column coordinates remain valid within a snapshot. A portable
// cell selector binds the owning slide, table and both native track identities.
type Track = { readonly id?: string; readonly nativeId?: number; readonly nativeIdIssue?: string };
class TrackIdentityError extends Error {}
type Table = { readonly id: string; readonly rows?: readonly Track[]; readonly columns?: readonly Track[] };
export function trackKeys(tracks: readonly Track[]) {
  const occupied = new Set<number>();
  for (const [index, track] of tracks.entries()) {
    if (track.nativeIdIssue) throw new TrackIdentityError('PPTX 表格行列身份无效，无法定位轨道 ' + (track.id ?? index));
    if (track.nativeId === undefined) continue;
    if (occupied.has(track.nativeId)) throw new TrackIdentityError('PPTX 表格行列身份重复，无法定位轨道 ' + (track.id ?? index));
    occupied.add(track.nativeId);
  }
  // Legacy tables have no a16 markers. Assign a deterministic key without
  // touching the source. Persist it only when the axis is structurally edited.
  let next = 0xffffffff;
  return tracks.map(track => {
    if (track.nativeId !== undefined) return track.nativeId;
    while (occupied.has(next)) next--;
    return next--;
  });
}

export function identifyTracks<T extends Track>(tracks: readonly T[]) {
  const keys = trackKeys(tracks);
  return tracks.map((track, index) => track.nativeId === undefined ? { ...track, nativeId: itemAt(keys, index) } : track);
}

export const isCellKey = (value: unknown): value is string => typeof value === 'string' && value.startsWith('pptx:cell:');

export function tableIdentity(slideId: string, table: Table) {
  const prefix = 'pptx:cell:' + slideId + ':' + table.id + ':';
  let rows: number[], columns: number[];
  try {
    rows = trackKeys(table.rows ?? []);
    columns = trackKeys(table.columns ?? []);
  } catch (error) {
    if (!(error instanceof TrackIdentityError)) throw error;
    // A coordinate is still readable in this snapshot, but cannot be
    // exported as a portable address or used to resolve an earlier one.
    return { issue: error.message, key: () => undefined, resolve: (): never => { throw error; } };
  }
  function key(row: number, column: number) {
    if (rows[row] === undefined || columns[column] === undefined) throw new Error('PPTX 表格网格越界 ' + row + ',' + column);
    return prefix + rows[row] + ':' + columns[column];
  }
  function resolve(value: string) {
    if (!value.startsWith(prefix)) throw new Error('PPTX 单元格身份与目标表格不符。');
    const [r, c] = value.slice(prefix.length).split(':');
    const row = rows.indexOf(Number(r)), column = columns.indexOf(Number(c));
    if (row < 0 || column < 0 || key(row, column) !== value) throw new Error('PPTX 行列已删除或单元格身份已失效。');
    return table.id + ':cell:' + row + ':' + column;
  }
  return { key, resolve, issue: undefined };
}
