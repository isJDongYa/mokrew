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
import { isList } from '@mokrew/contracts/field-values';
import { pdfReadSelectorSchema } from '@mokrew/contracts/document-tools';
import { createHmac, randomBytes } from 'node:crypto';
import { record } from '@mokrew/contracts/schema';

type Fields = Record<string, unknown>;
type Source = { id:string; version:string; path?:string; revision?:number; dirty?:boolean };

const secret = randomBytes(32);
function token(parts: unknown[]) {
  return createHmac('sha256', secret).update(JSON.stringify(parts)).digest('base64url');
}

export function pdfSnapshotIdentity(source: Source, actor:string) {
  const saved = source.revision === undefined;
  const origin = saved ? { kind:'saved', version:source.version }
    : { kind:'session', id:source.id, revision:source.revision, version:source.version, dirty:source.dirty };
  return {origin,snapshot:token([actor,origin,saved ? source.path : source.id])};
}

// Saved reads open a fresh isolated engine on every call. Bind them to the
// file version, not the temporary reader ID. An active undo still advances
// the service revision even if it restores an earlier AST object.
export async function readPdfSnapshot(source:Source, actor:string, input:Fields,
  project:(request:Fields)=>Promise<unknown>) {
  const saved = source.revision === undefined;
  const {origin,snapshot} = pdfSnapshotIdentity(source,actor);
  const raw = input.pdf === undefined ? {scope:'text'} : record(input.pdf,'PDF 读取范围');
  const { cursor, snapshot:expected, offset, ...selector } = raw;
  if (!pdfReadSelectorSchema.properties.scope.enum.includes(String(selector.scope))
    || Object.keys(raw).some(key=>!Object.hasOwn(pdfReadSelectorSchema.properties,key))) throw new Error('PDF 读取范围无效');
  if (input.page !== undefined) {
    if (selector.page !== undefined && selector.page !== input.page) throw new Error('PDF 查询页码不一致');
    selector.page = input.page;
  }
  if (expected !== undefined && expected !== snapshot) throw new Error('PDF 查询快照已失效，请重新读取');
  // A tool may request a point hit, never the full page snapshot the local
  // reference resolver uses to bind a text range across pages.
  if (selector.scope==='selection' && (
      !Number.isSafeInteger(selector.page) || !isList(selector.point) || selector.point.length!==2
      || !selector.point.every(Number.isFinite) || !['read','text','annotate','fill','design'].includes(String(selector.intent))
      || Object.keys(selector).some(key=>!['scope','page','point','intent','space','maxBytes','timeoutMs'].includes(key))))
    throw new Error('PDF 点选查询需要单个页码、有效的点坐标和点选意图。');
  const candidates=selector.scope==='ocr-candidates';
  if(candidates && typeof cursor==='string') selector.candidateId ??= cursor.split('.')[1];
  const continuation = (from:number) => {
    const entries=Object.entries(selector).sort(([a],[b])=>a.localeCompare(b));
    return String(from)+'.'+(candidates?String(selector.candidateId)+'.':'')+token([snapshot,entries,from]);
  };
  let from = 0;
  if (cursor !== undefined) {
    from = typeof cursor === 'string' ? Number(cursor.split('.')[0]) : NaN;
    if (!Number.isSafeInteger(from) || from < 1 || continuation(from)!==cursor) throw new Error('PDF 游标与查询或版本不符');
  }
  if (offset !== undefined && offset !== from) throw new Error('请使用当前 PDF 查询返回的游标');
  const result = record(await project({view:'pdf-agent-ast',selector:{...selector,offset:from},readOnly:saved}));
  if(candidates) selector.candidateId=result.candidateId;
  const next = result.nextOffset;
  return { ...result, origin, snapshot, ...(typeof next === 'number' ? {nextCursor:continuation(next)} : {}) };
}
