import { record, string, strings } from './schema.js';

export type TextPoint = { line: number; column: number };
export type WordPoint = { paragraphId: string; offset: number };
type PdfTarget = { type: string; address: Record<string, unknown> };

export type OfficeAnchor =
  | { format: 'docx'; start?: WordPoint; end?: WordPoint; nodes?: string[]; tableId?: string }
  | { format: 'xlsx'; sheet: string; ranges: string[] }
  | { format: 'pptx'; slideId: string; shapes: string[]; cell?: string; range?: { shapeId: string; start: number; end: number } }
  | { format: 'pdf'; page: number; targets?: PdfTarget[]; text?: { start: number; end: number };
      rect?: { x: number; y: number; width: number; height: number } };

export type ConversationReference =
  | { kind: 'file' | 'directory'; path: string; workspaceId?: string; name?: string }
  | { kind: 'text'; path: string; workspaceId?: string; version: string; start: TextPoint; end: TextPoint; excerpt: string }
  | { kind: 'document'; documentId: string; revision: number; version?: string; anchor: OfficeAnchor; name?: string;
      path?: string; workspaceId?: string; resourceId?: string; excerpt?: string }
  | { kind: 'resource'; id: string; name?: string }
  | { kind: 'skill'; id: string; name?: string; content?: string };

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

export function officeAnchor(value: unknown): OfficeAnchor {
  const item = record(value, '文档选区');
  switch (item.format) {
    case 'docx': {
      const nodes = strings(item.nodes, '文档节点');
      if (item.start === undefined && item.end === undefined && !nodes.length) throw new Error('需要 Word 选区');
      const bounds = item.start === undefined && item.end === undefined ? {} : { start: wordPoint(item.start), end: wordPoint(item.end) };
      return { format: 'docx', ...bounds, nodes: nodes.length ? nodes : undefined, tableId: optional(item.tableId) };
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
      return { format: 'pptx', slideId: short(item.slideId, '幻灯片 ID'), shapes, cell: optional(item.cell), range: textRange };
    }
    case 'pdf': {
      const targets = item.targets === undefined ? undefined : (Array.isArray(item.targets) ? item.targets.map(target => {
        const source = record(target);
        return { type: short(source.type, '对象类型', 64), address: record(source.address, 'PDF 对象定位') };
      }) : undefined);
      const box = item.rect === undefined ? undefined : record(item.rect);
      const coordinates = box ? [box.x, box.y, box.width, box.height] : [];
      if (coordinates.some(point => typeof point !== 'number' || !Number.isFinite(point))) throw new Error('PDF 区域坐标无效');
      return { format: 'pdf', page: integer(item.page, 1), targets, text: item.text === undefined ? undefined : range(item.text),
        rect: box ? { x: Number(box.x), y: Number(box.y), width: Number(box.width), height: Number(box.height) } : undefined };
    }
    default: throw new Error('文档选区格式无效');
  }
}

export function parseReferences(value: unknown): ConversationReference[] {
  if (value === undefined) return [];
  if (!Array.isArray(value)) throw new Error('引用必须是列表');
  if (value.length > 100) throw new Error('单条消息最多引用 100 项');
  return value.map(entry => {
    const item = record(entry, '引用');
    const name = optional(item.name), workspaceId = optional(item.workspaceId);
    switch (item.kind) {
      case 'resource': case 'skill': return { kind: item.kind, id: short(item.id, '引用 ID'), name };
      case 'file': case 'directory': return { kind: item.kind, path: short(item.path, '路径'), workspaceId, name };
      case 'text': return { kind: 'text', path: short(item.path, '路径'), workspaceId, version: short(item.version, '编辑版本'),
        start: textPoint(item.start), end: textPoint(item.end), excerpt: short(item.excerpt, '选中文本', 100_000) };
      case 'document': {
        if (JSON.stringify(item.anchor)?.length > 64_000) throw new Error('文档选区定位过长');
        return { kind: 'document', documentId: short(item.documentId, '文档 ID'), revision: integer(item.revision), anchor: officeAnchor(item.anchor),
          name, workspaceId, path: optional(item.path), version: optional(item.version), resourceId: optional(item.resourceId),
          excerpt: item.excerpt === undefined ? undefined : short(item.excerpt, '选区内容', 100_000) };
      }
      default: throw new Error('引用类型无效');
    }
  });
}

export function referenceKey(item: ConversationReference): string {
  switch (item.kind) {
    case 'resource': case 'skill': return JSON.stringify([item.kind, item.id]);
    case 'document': return JSON.stringify([item.kind, item.documentId, item.revision, item.anchor]);
    case 'text': return JSON.stringify([item.kind, item.workspaceId, item.path, item.version, item.start, item.end]);
    default: return JSON.stringify([item.kind, item.workspaceId, item.path]);
  }
}

export function resourceReferenceIds(items: readonly ConversationReference[]): string[] {
  return items.flatMap(item => item.kind === 'resource' ? [item.id] : item.kind === 'document' && item.resourceId ? [item.resourceId] : []);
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
