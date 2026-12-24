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
import { optionalField, isList } from './field-values.js';
import { record, string, strings } from './schema.js';
import type { Input } from './schema.js';

export type TextPoint = { line: number; column: number };
export type WordPoint = { paragraphId: string; offset: number };
type PdfTarget = { type: string; address: Record<string, unknown> };

export type OfficeAnchor =
  | { format: 'docx'; start?: WordPoint; end?: WordPoint; nodes?: string[]; tableId?: string; reviewMode?: 'final' | 'original' }
  | { format: 'xlsx'; sheet: string; ranges: string[] }
  | { format: 'pptx'; slideId: string; shapes: string[]; cell?: string; range?: { shapeId: string; start: number; end: number } }
  | { format: 'pdf'; page: number; targets?: PdfTarget[]; text?: { start: number; end: number };
      rect?: { x: number; y: number; width: number; height: number } };

export type ConversationReference =
  | { kind: 'file' | 'directory'; path: string; workspaceId?: string; name?: string }
  | { kind: 'text'; path: string; workspaceId?: string; version: string; encoding?: string; draftVersion?: string;
      start: TextPoint; end: TextPoint; excerpt?: string }
  | { kind: 'document'; documentId: string; revision: number; version?: string; selectionVersion?: string; anchor: OfficeAnchor; name?: string;
      path?: string; workspaceId?: string; resourceId?: string; excerpt?: string; savedSelection?: true; transientPdf?:true }
  | { kind: 'resource'; id: string; name?: string }
  | { kind: 'skill'; id: string; name?: string; content?: string; path?: string; version?: string; readOnly?: boolean };

const optional = (value: unknown) => typeof value === 'string' && value.trim() ? value : undefined;
const short = (value: unknown, label: string, maximum = 8192) => {
  const text = string(value, label);
  if (text.length > maximum) throw new Error(`${label}过长`);
  return text;
};
const integer = (value: unknown, minimum = 0): number => {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < minimum) throw new Error('引用坐标或版本无效');
  return value;
};
const textPoint = (value: unknown): TextPoint => {
  const item = record(value);
  return { line: integer(item.line, 1), column: integer(item.column, 1) };
};
const wordPoint = (value: unknown): WordPoint => {
  const item = record(value);
  return { paragraphId: short(item.paragraphId, '段落 ID'), offset: integer(item.offset) };
};
const range = (value: unknown) => {
  const item = record(value);
  const start = integer(item.start), end = integer(item.end);
  if (end < start) throw new Error('引用范围无效');
  return { start, end };
};
const pdfAddressFields = ['id', 'key', 'objectRef', 'ref', 'name', 'resourceId', 'streamObjectNumber', 'streamGenerationNumber', 'operatorIndex',
  'paintOrder', 'formName', 'nodeId', 'documentId', 'revision', 'occurrenceId', 'streamIndex', 'textOperandIndex', 'offset',
  'start', 'end', 'pageNumber'];
const pdfTargetTypes = new Set(['page', 'text', 'text-anchor', 'text-focus', 'annotation', 'field', 'image', 'path', 'form']);

function pdfReferenceAddress(value: unknown): Record<string, unknown> {
  const address = record(value, 'PDF 对象定位');
  return Object.fromEntries(pdfAddressFields.flatMap<[string, unknown]>(key => {
    const field = address[key];
    if (typeof field === 'string' && field.length <= 8192 || typeof field === 'number' && Number.isSafeInteger(field)) return [[key, field]];
    if (key === 'objectRef' && isList(field) && field.length === 2 && field.every(Number.isSafeInteger)) return [[key, field]];
    return [];
  }));
}

export function officeAnchor(value: unknown): OfficeAnchor {
  const item = record(value, '文档选区');
  switch (item.format) {
    case 'docx': {
      const nodes = strings(item.nodes, '文档节点');
      if (item.start === undefined && item.end === undefined && !nodes.length) throw new Error('需要 Word 选区');
      const bounds = item.start === undefined && item.end === undefined ? {} : { start: wordPoint(item.start), end: wordPoint(item.end) };
      const reviewMode = item.reviewMode === 'final' || item.reviewMode === 'original' ? item.reviewMode : undefined;
      return { format: 'docx', ...bounds, ...(nodes.length && { nodes }), ...optionalField('tableId', optional(item.tableId)), ...(reviewMode !== undefined && { reviewMode }) };
    }
    case 'xlsx': {
      const ranges = strings(item.ranges, '工作表范围');
      if (!ranges.length || ranges.some(entry => !/^\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$/iu.test(entry))) {
        throw new Error('需要有效的工作表范围');
      }
      return { format: 'xlsx', sheet: short(item.sheet, '工作表 ID'), ranges };
    }
    case 'pptx': {
      const shapes = strings(item.shapes, '幻灯片对象');
      const textRange = item.range === undefined ? undefined : { ...range(item.range), shapeId: short(record(item.range).shapeId, '对象 ID') };
      if (textRange && !shapes.includes(textRange.shapeId)) throw new Error('文字选区不属于所选对象');
      return { format: 'pptx', slideId: short(item.slideId, '幻灯片 ID'), shapes, ...optionalField('cell', optional(item.cell)), ...optionalField('range', textRange) };
    }
    case 'pdf': {
      if (item.targets !== undefined && !isList(item.targets)) throw new Error('PDF 对象定位无效');
      const targets = item.targets?.map(target => {
        const source = record(target);
        if (typeof source.type !== 'string' || !pdfTargetTypes.has(source.type)) throw new Error('PDF 对象类型无效');
        return { type: source.type, address: pdfReferenceAddress(source.address) };
      });
      const box = item.rect === undefined ? undefined : record(item.rect);
      const coordinates = box ? [box.x, box.y, box.width, box.height] : [];
      if (coordinates.some(point => typeof point !== 'number' || !Number.isFinite(point))) throw new Error('PDF 区域坐标无效');
      return { format: 'pdf', page: integer(item.page, 1), ...(targets !== undefined && { targets }), ...(!(item.text === undefined) && { text: range(item.text) }),
        ...(box && { rect: { x: Number(box.x), y: Number(box.y), width: Number(box.width), height: Number(box.height) } }) };
    }
    default: throw new Error('文档选区格式无效');
  }
}

export function parseReferences(value: unknown): ConversationReference[] {
  if (value === undefined) return [];
  if (!isList(value)) throw new Error('引用必须是列表');
  if (value.length > 100) throw new Error('单条消息最多引用 100 项');
  return value.map(entry => {
    const item = record(entry, '引用');
    const name = optional(item.name), workspaceId = optional(item.workspaceId);
    switch (item.kind) {
      case 'resource': case 'skill': return { kind: item.kind, id: short(item.id, '引用 ID'), ...optionalField('name', name) };
      case 'file': case 'directory': return { kind: item.kind, path: short(item.path, '路径'), ...optionalField('workspaceId', workspaceId), ...optionalField('name', name) };
      case 'text': return { kind: 'text', path: short(item.path, '路径'), ...optionalField('workspaceId', workspaceId), version: short(item.version, '编辑版本', 128),
        ...(item.encoding !== undefined && { encoding: short(item.encoding, '文件编码', 64) }),
        ...(item.draftVersion !== undefined && { draftVersion: short(item.draftVersion, '草稿版本', 128) }),
        start: textPoint(item.start), end: textPoint(item.end) };
      case 'document': {
        if (JSON.stringify(item.anchor)?.length > 64_000) throw new Error('文档选区定位过长');
        return { kind: 'document', documentId: short(item.documentId, '文档 ID'), revision: integer(item.revision), anchor: officeAnchor(item.anchor),
          ...optionalField('name', name), ...(item.version !== undefined && { version: short(item.version, '文档版本', 128) }),
          ...(item.selectionVersion !== undefined && { selectionVersion: short(item.selectionVersion, '选区版本', 128) }) };
      }
      default: throw new Error('引用类型无效');
    }
  });
}

export function referenceKey(item: ConversationReference): string {
  switch (item.kind) {
    case 'resource': case 'skill': return JSON.stringify([item.kind, item.id]);
    case 'document': return JSON.stringify([item.kind, item.documentId, item.selectionVersion ?? item.revision, item.anchor]);
    case 'text': return JSON.stringify([item.kind, item.workspaceId, item.path, item.version, item.draftVersion, item.start, item.end]);
    default: return JSON.stringify([item.kind, item.workspaceId, item.path]);
  }
}

export function mergeReferences(current: readonly ConversationReference[], added: readonly ConversationReference[]): ConversationReference[] {
  const references = [...new Map([...current, ...added].map(item => [referenceKey(item), item])).values()];
  if (references.length > 100) throw new Error('单条消息最多引用 100 项');
  return references;
}

export function resourceReferenceIds(items: readonly ConversationReference[]): string[] {
  return items.flatMap(item => item.kind === 'resource' ? [item.id] : item.kind === 'document' && item.resourceId ? [item.resourceId] : []);
}

export function userPrompt({ text, references, referenceText = [], source }: Pick<Input, 'text' | 'references' | 'referenceText' | 'source'>): string {
  const skills = references.filter(item => item.kind === 'skill');
  const sources = references.filter(item => item.kind !== 'skill');
  const sourceId = source.kind === 'session' ? source.sessionId : undefined;
  if (!references.length && !sourceId) return text;
  return [
    sourceId ? `会话 ${sourceId} 的来信` : '',
    sources.length ? `[REFERENCES]\n${sources.map(item => JSON.stringify({ ...item, label: referenceLabel(item) }))
      .concat(referenceText.map(item => JSON.stringify(item))).join('\n')}\n[/REFERENCES]` : '',
    skills.length ? `[SKILL MUST USE]\n${skills.map(({ id, name, content }) => JSON.stringify({ id, name, content })).join('\n')}\n[/SKILL MUST USE]` : '',
    text ? `[USER REQUEST]\n${text}\n[/USER REQUEST]` : '',
  ].filter(Boolean).join('\n\n');
}

export function referenceLabel(item: ConversationReference): string {
  if (item.kind === 'resource' || item.kind === 'skill') return item.name ?? item.id;
  const pathLabel = item.path?.split(/[\\/]/u).filter(Boolean).at(-1);
  if (item.kind === 'text') return `${pathLabel} · ${item.start.line}:${item.start.column}–${item.end.line}:${item.end.column}`;
  if (item.kind !== 'document') return item.name ?? pathLabel ?? item.path;
  const label = item.name ?? pathLabel ?? item.anchor.format.toUpperCase();
  switch (item.anchor.format) {
    case 'xlsx': return `${label} · ${item.anchor.ranges.join(', ')}`;
    case 'pdf': return `${label} · p.${item.anchor.page}`;
    default: return label;
  }
}
