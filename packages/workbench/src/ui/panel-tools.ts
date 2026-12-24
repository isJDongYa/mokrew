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
import type { FileKind } from '@mokrew/contracts/file-format';
import { textEncodings } from '@mokrew/contracts/file-encodings';
import { optionalField, finite, hasKey, isList, isObject, strings } from '@mokrew/contracts/field-values';
import { readToolResult } from '@mokrew/contracts/action-results';
import type { FileReplaceReport, FileSearchHit, FileSearchReport, ToolResult } from '@mokrew/contracts/schema';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export async function invoke(app: Workbench, name: string, params: Record<string, unknown>, workspace?: string,
  signal?: AbortSignal): Promise<ToolResult> {
  const report = readToolResult(await app.api('tool.invoke', { name, input: params, workspace }, signal));
  if (!report.ok) throw new Error(report.text);
  return report.detailResource ? app.resultDetails(report.detailResource, workspace, signal) : report;
}
export type InspectedFile = (FileKind | { kind: 'directory' } | { kind: 'audio' | 'video'; mime: string }) & {
  path: string; name: string; mime?: string; readOnly?: boolean; sha256?: string;
  size?: number; modifiedAt?: string; base64?: string;
};
export interface FileEntry { path: string; name: string; kind: 'file' | 'directory' | 'link' }

function invalid(): never {
  throw new TypeError('文件工具返回的数据无效');
}

function isInspection(value: unknown): value is InspectedFile {
  if (!isObject(value) || typeof value.path !== 'string' || typeof value.name !== 'string'
      || value.size !== undefined && !finite(value.size)
      || value.readOnly !== undefined && typeof value.readOnly !== 'boolean'
      || value.modifiedAt !== undefined && typeof value.modifiedAt !== 'string'
      || value.sha256 !== undefined && typeof value.sha256 !== 'string'
      || value.base64 !== undefined && typeof value.base64 !== 'string'
      || value.mime !== undefined && typeof value.mime !== 'string') return false;
  switch (value.kind) {
    case 'directory': case 'unsupported': case 'text': return true;
    case 'image': case 'video': case 'audio': return typeof value.mime === 'string';
    case 'document': return value.format === 'docx' || value.format === 'xlsx' || value.format === 'pptx' || value.format === 'pdf';
    default: return false;
  }
}

export function fileInspection({ value }: ToolResult): InspectedFile {
  return isInspection(value) ? value : invalid();
}
export function filePath({ value }: ToolResult) {
  return isObject(value) && typeof value.path === 'string' ? value.path : invalid();
}
export function fileVersion({ value }: ToolResult) {
  return isObject(value) && typeof value.version === 'string' ? value.version : invalid();
}
export function fileRead(report: ToolResult) {
  const { value } = report;
  const version = fileVersion(report);
  if (!isObject(value) || !hasKey(textEncodings, value.encoding)
    || value.bom !== undefined && typeof value.bom !== 'boolean') invalid();
  return { version, encoding: value.encoding, ...optionalField('bom', value.bom) };
}
export function fileEntries({ value }: ToolResult): FileEntry[] {
  if (!isList(value) || !value.every((item): item is FileEntry => isObject(item) &&
      typeof item.name === 'string' && typeof item.path === 'string' &&
      (item.kind === 'file' || item.kind === 'directory' || item.kind === 'link'))) invalid();
  return value;
}
export function searchReport({ value }: ToolResult): FileSearchReport {
  if (!isObject(value) || !strings(value.paths) || !finite(value.count) || !finite(value.rows)
    || typeof value.version !== 'string' || !isList(value.hits)
    || !value.hits.every((hit): hit is FileSearchHit => isObject(hit) && typeof hit.path === 'string' &&
      typeof hit.text === 'string' && finite(hit.line) && finite(hit.column) && finite(hit.length))) invalid();
  const { hits, paths, count, rows, version } = value;
  return { hits, paths, count, rows, version };
}
export function replaceReport({ value }: ToolResult): FileReplaceReport {
  if (!isObject(value) || !strings(value.paths) || !finite(value.count)) invalid();
  return { paths: value.paths, count: value.count };
}

export async function createDocumentFile(app: Workbench, options: { path: string; pptxInitialSlides?: number }, workspace?: string) {
  const result = await invoke(app, 'document_create', options, workspace);
  return filePath(result);
}
