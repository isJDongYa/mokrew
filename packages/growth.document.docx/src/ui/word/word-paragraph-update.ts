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
import { isList, isObject, itemAt } from '@mokrew/contracts/field-values';
type Fields = Record<string, unknown>;
type PaperChange = { baseRevision?:number; revision?:number; documentId?:string; paragraphUpdate?:unknown };

// A transport optimization for an already-committed version. Never infer text
// from the user's input. Any mismatch falls back to the full AST projection.
export function patchWordProjection(snapshot: Fields, id: string, base: number, revision: number,
  paragraphId: string, change?: PaperChange): Fields | undefined {
  if (change?.documentId !== id || change.baseRevision !== base || change.revision !== revision
    || revision !== base + 1 || !isObject(change.paragraphUpdate) || !isObject(snapshot.word)) return;
  const { path, paragraph, schemaFamilies } = change.paragraphUpdate;
  if (!isList(path) || !path.length || path.length % 6 !== 1 || path.length > 601
    || !isObject(schemaFamilies) || !isObject(paragraph) || paragraph.type !== 'paragraph' || paragraph.id !== paragraphId) return;
  const keys = ['rows', 'cells', 'blocks'];
  const replace = (array:unknown, at:number): unknown[] | undefined => {
    const index = path[at];
    if (!isList(array) || typeof index !== 'number' || !Number.isSafeInteger(index) || index < 0 || index >= array.length) return;
    const old = array[index];
    if (!isObject(old)) return;
    const next = array.slice();
    if (at === path.length - 1) {
      if (old.id !== paragraphId || old.type !== 'paragraph') return;
      next[index] = paragraph;
    } else {
      const key = itemAt(keys, (at / 2) % 3);
      if (path[at+1] !== key) return;
      const children = replace(old[key], at+2);
      if (!children) return;
      next[index] = { ...old, [key]: children };
    }
    return next;
  };
  const blocks = replace(snapshot.word.blocks,0);
  if (blocks) return { ...snapshot, word: { ...snapshot.word, blocks, schemaFamilies } };
  return undefined;
}
