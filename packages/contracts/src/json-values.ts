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
import type { ToolResult } from './schema.js';
import { finite, isList, isObject, strings } from './field-values.js';

// JSON.parse accepts every JSON shape. Its result belongs to a protocol
// only once that protocol has decoded or rejected it.
export function decodeJson<T>(text: string, decode: (value: unknown) => T): T {
  const raw: unknown = JSON.parse(text);
  return decode(raw);
}

export type JsonValue = null | boolean | number | string | JsonValue[] | { [key: string]: JsonValue };

// Growth invocation accepts arbitrary JSON, including lists and primitives.
export function isJsonValue(value: unknown): value is JsonValue {
  const pending=[value];
  while(pending.length) {
    const next=pending.pop();
    if(next===null||typeof next==='string'||typeof next==='boolean'||typeof next==='number'&&Number.isFinite(next))continue;
    if(!next||typeof next!=='object')return false;
    if(isObject(next))for(const item of Object.values(next))pending.push(item);
    else if(isList(next))for(const item of next)pending.push(item);
    else return false;
  }
  return true;
}

export function parseJson(text:string): JsonValue {
  const value:unknown=JSON.parse(text);
  if(!isJsonValue(value))throw new TypeError('Invalid JSON value');
  return value;
}

export type Obj = Record<string, unknown>;
export function obj(value: unknown): Obj {
  return isObject(value) ? value : {};
}
export function array(value: unknown): unknown[] { return isList(value) ? value : [] }
export function str(value: unknown): string | undefined { return typeof value === 'string' ? value : undefined }
export function integer(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 ? value : undefined;
}

export function isToolResult(value: unknown): value is ToolResult {
  if (!isObject(value) || typeof value.ok !== 'boolean' || typeof value.text !== 'string') return false;
  const { summary, failure, resources, views, transientPdf, detailResource, outputFiles, page } = value;
  if (summary !== undefined && !isObject(summary) || resources !== undefined && !strings(resources)
      || failure !== undefined && failure !== 'failed' && failure !== 'cancelled' && failure !== 'timed-out'
      || transientPdf !== undefined && transientPdf !== true
      || detailResource !== undefined && typeof detailResource !== 'string') return false;
  if (views !== undefined) {
    if (!isList(views)) return false;
    for (const view of views) {
      if (!isObject(view) || view.type !== 'file' && view.type !== 'document' && view.type !== 'webpage'
          || typeof view.resource !== 'string' || typeof view.name !== 'string'
          || view.path !== undefined && typeof view.path !== 'string') return false;
    }
  }
  if (outputFiles !== undefined) {
    if (!isList(outputFiles)) return false;
    for (const file of outputFiles) {
      if (!isObject(file) || typeof file.name !== 'string' || typeof file.resource !== 'string'
          || !finite(file.bytes) || typeof file.preview !== 'string') return false;
    }
  }
  return page === undefined || isObject(page) && finite(page.fromLine) && finite(page.bytes)
    && (page.nextCursor===null || typeof page.nextCursor==='string');
}
