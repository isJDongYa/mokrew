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
import { isList, isObject } from '@mokrew/contracts/field-values';
import { record } from '@mokrew/contracts/schema';

type Data = Record<string, unknown>;
type Signal = Pick<AbortSignal, 'throwIfAborted'>;

function limitedSection(section:Data, items:unknown[] | string) {
  const part = {...section, items, truncated:true};
  const source = section.source;
  if (section.kind !== 'bytes' || !isObject(source) || source.space !== 'encoded-stream') return part;
  const file = source.fileSpan;
  return {...part, source:{...source, end:Number(source.start)+items.length,
    ...(isObject(file) ? {fileSpan:{...file,end:Number(file.start)+items.length}} : {})}};
}

function bound(value:unknown, fallback:number, min:number, max:number, name:string):number {
  if (value === undefined) return fallback;
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < min || value > max)
    throw new RangeError('PDF 查询' + name + '超出范围');
  return value;
}

// Query results are detached values owned by the caller. Retain counters only,
// keyed by the exact AST revision, never a JSON body or a navigation target.
type Counts={completed:number;lastBytes:number;peakBytes:number;truncated:number};
const counts=new WeakMap<object,Counts>();
export function pdfQueryUsage(snapshot?:object) {
  return {completed:0,lastBytes:0,peakBytes:0,truncated:0,...(snapshot?counts.get(snapshot):undefined),retainedBytes:0};
}

// The byte ceiling applies to the UTF-8 AST payload, before the service adds
// its signed cursor and actor-specific provenance. Never split an edit target.
export function pdfQueryBudget(request:Data, parent?:Signal, snapshot?:object) {
  const maxBytes = bound(request.maxBytes, 16 * 1024 * 1024, 1024, 32 * 1024 * 1024, '字节数');
  const deadline = performance.now() + bound(request.timeoutMs, 30000, 1, 120000, '时限');
  const signal = {
    throwIfAborted() {
      parent?.throwIfAborted();
      if (performance.now() >= deadline)
        throw Object.assign(new Error('PDF 查询超时，请缩小页码范围后重试'), {name:'TimeoutError',code:'PDF_QUERY_TIMEOUT'});
    },
  };

  function finish(result:Data, readOnly:boolean) {
    signal.throwIfAborted();
    const hide = (key:string, value:unknown) => readOnly &&
      (key === 'editTarget' || key === 'editTargets' || key === 'blockTarget' || key === 'replacementTarget') ? undefined : value;
    const section = result.section === undefined ? undefined : record(result.section);
    const source = section ?? result;
    const key = section || isList(source.items) ? 'items'
      : result.scope === 'content-stream' && isList(source.nodes) ? 'nodes'
      : result.scope === 'compilation' ? 'objects' : result.scope === 'overview' ? 'pages' : undefined;
    const list = key ? source[key] : undefined;
    const offset = Number(request.offset ?? 0);
    const length = typeof list === 'string' || isList(list) ? list.length : 0;
    const full = {...result, complete: result.complete ?? (result.nextOffset === undefined),
      ...(key ? {returned:{offset, count:length}} : {})};
    let json = JSON.stringify(full, hide);
    signal.throwIfAborted();
    if (Buffer.byteLength(json) > maxBytes) {
      let start = 1, end = length - 1;
      json = '';
      if (key && (isList(list) || typeof list === 'string')) {
        while (start <= end) {
          signal.throwIfAborted();
          const count = Math.floor((start + end) / 2);
          const part = list.slice(0, count);
          const page = {...full, ...(section ? {section:limitedSection(section,part)} : {[key]:part}),
            returned:{offset,count}, complete:false, reason:'byte-limit', nextOffset:offset + count};
          const encoded = JSON.stringify(page, hide);
          if (Buffer.byteLength(encoded) <= maxBytes) {
            json = encoded;
            start = count + 1;
          } else end = count - 1;
        }
      }
      if (!json) throw Object.assign(new RangeError('PDF 查询字节上限不足，请提高上限或缩小范围'),
        {code:'PDF_QUERY_BYTES'});
    }
    const parsed: unknown = JSON.parse(json);
  const detached = record(parsed, 'PDF 查询结果');
    signal.throwIfAborted();
    if(snapshot) {
      const prior=pdfQueryUsage(snapshot);
      const lastBytes=Buffer.byteLength(json);
      counts.set(snapshot,{completed:prior.completed+1,lastBytes,peakBytes:Math.max(prior.peakBytes,lastBytes),
        truncated:prior.truncated+Number(detached.reason==='byte-limit')});
    }
    return detached;
  }
  return {signal, finish};
}
