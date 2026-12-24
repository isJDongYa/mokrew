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
import { isList } from './field-values.js';
import { createHash } from 'node:crypto';

type Fields = Record<string,unknown>;

// A stale-address guard, independent of access control. The caller must
// authorize the document before resolving a reference. Do not put a source
// path or a user's document text in a returned reference.
export function docxNodeReference(key: string, scope: string, id: string, story?: string, review = 'markup'): string {
  return createHash('sha256').update(JSON.stringify(['docx.ref.1',key,scope,id,story,review])).digest('hex');
}

export function checkDocxReference(ref: unknown, key: string | undefined, scope: string,
  id: unknown, story?: unknown, review?: unknown): void {
  if (ref === undefined) return;
  if (!key || typeof ref !== 'string' || typeof id !== 'string' || !id ||
      (story !== undefined && typeof story !== 'string') || (review !== undefined && typeof review !== 'string') ||
      ref !== docxNodeReference(key,scope,id,story,review)) {
    throw Object.assign(new Error('Word nodeRef 与当前文档、版本或节点不匹配，请重新读取。'),
      {code:'docx-reference-mismatch',action:'refresh'});
  }
}

type WithoutNodeRef<T> = T extends Fields ? 'nodeRef' extends keyof T ? Omit<T, 'nodeRef'> : T : T;
type ResolvedEdit<T> = T extends { kind: 'word.replaceFoundRanges'; ranges: infer R extends readonly unknown[] }
  ? Omit<T, 'nodeRef' | 'ranges'> & { ranges: { [I in keyof R]: WithoutNodeRef<R[I]> } }
  : T extends { kind: 'document.batch' } ? T : WithoutNodeRef<T>;
type ResolvedCommand<T> = T extends { kind: 'document.batch'; commands: infer C extends readonly unknown[] }
  ? Omit<T, 'nodeRef' | 'commands'> & { commands: { [I in keyof C]: ResolvedEdit<C[I]> } }
  : ResolvedEdit<T>;

function fields(value: unknown): value is Fields {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

// A persisted command must be usable by recovery in a new session. Resolve
// the original caller's references before storing any operation, including
// references on individual ranges and the children of a batch.
export function resolveDocxReferences<T extends Fields>(command: T, key: string): ResolvedCommand<T>;
export function resolveDocxReferences(command:Fields, key:string):Fields {
  const resolve = (item:Fields):Fields => {
    if (!item || typeof item !== 'object' || item.nodeRef === undefined) return item;
    const {nodeRef,...operation} = item;
    checkDocxReference(nodeRef,key,'paragraph',item.paragraphId);
    return operation;
  };
  const op = resolve(command);
  if (op.kind === 'document.batch' && isList(op.commands)) return {
    ...op, commands:op.commands.map((part: unknown) => fields(part) && part.kind !== 'document.batch'
      ? resolveDocxReferences(part,key) : part),
  };
  if (op.kind === 'word.replaceFoundRanges' && isList(op.ranges))
    return {...op, ranges:op.ranges.map((range: unknown) => fields(range) ? resolve(range) : range)};
  return op;
}
