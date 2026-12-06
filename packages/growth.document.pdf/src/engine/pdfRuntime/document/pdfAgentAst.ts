import { record } from '@mokrew/contracts/schema';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '../syntax/pdfValues.js';
import { effectivePdfVersion } from './pdfDocumentHeader.js';
import { readPdfAstContentStream, readPdfAstOperation } from './pdfDocumentAst.js';
import type { createPdfDocumentAst } from './pdfDocumentAst.js';

type PdfAst = ReturnType<typeof createPdfDocumentAst>;
type PdfRef = { kind: 'ref'; objectNumber: number; generationNumber: number };
type Operation = NonNullable<NonNullable<ReturnType<typeof readPdfAstOperation>>['operation']>;

function integer(value: unknown, label: string, minimum: number, maximum = Number.MAX_SAFE_INTEGER): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < minimum || value > maximum) {
    throw new RangeError(label + '无效');
  }
  return value;
}

function previewValue(value: unknown, depth = 0): unknown {
  if (typeof value === 'string') return value.length > 200 ? { value: value.slice(0, 200), length: value.length } : value;
  if (!value || typeof value !== 'object') return value;
  if (Buffer.isBuffer(value)) return { bytes: value.length };
  if (isPdfRef(value)) return value;
  if (depth === 3) return { truncated: true };
  if (Array.isArray(value)) {
    const items = value.slice(0, 16).map(item => previewValue(item, depth + 1));
    return value.length > items.length ? { items, length: value.length } : items;
  }
  if (isPdfStream(value)) {
    const stream = value as { dict: unknown; data: Uint8Array };
    return { kind: 'stream', dictionary: previewValue(stream.dict, depth + 1), bytes: stream.data.length };
  }
  if (isPdfDict(value)) {
    const entries = Object.entries((value as { entries: Record<string, unknown> }).entries);
    return {
      kind: 'dict',
      entries: Object.fromEntries(entries.slice(0, 12).map(([key, item]) => [key, previewValue(item, depth + 1)])),
      ...(entries.length > 12 ? { entryCount: entries.length } : {}),
    };
  }
  const named = value as { kind?: unknown; value?: unknown };
  return { kind: named.kind, value: typeof named.value === 'string' ? previewValue(named.value) : undefined };
}

function inspectOperation(operation: Operation, index: number, ast: PdfAst) {
  const { operator, operands, meta, sourceSpan } = operation;
  const base = { documentId: ast.documentId, revision: ast.revision, nodeId: meta.nodeId };
  const last = operands.at(-1);
  const textCount = operator === 'TJ' && Array.isArray(last)
    ? last.filter(item => typeof item === 'string').length
    : (operator === 'Tj' || operator === "'" || operator === '"') && typeof last === 'string' ? 1 : 0;
  return {
    index,
    nodeId: meta.nodeId,
    operator,
    operands: previewValue(operands),
    sourceSpan,
    ...(!textCount ? {} : {
      textOperands: textCount,
      editTarget: { ...base, textOperandIndex: 0 },
    }),
  };
}

function inspectPage(ast: PdfAst, page: number) {
  const entry = ast.pages[page - 1]!;
  const raw = entry.dict.entries.Contents;
  const contents = ast.model.resolve(raw);
  return {
    page, nodeId: entry.meta.nodeId, ref: entry.pageRef,
    streams: (Array.isArray(contents) ? contents : [raw]).filter(isPdfRef),
    resources: previewValue(entry.dict.entries.Resources ?? entry.resources),
  };
}

function inspectObject(ast: PdfAst, ref: PdfRef) {
  const object = ast.objectNodes.get(objectKey(ref.objectNumber, ref.generationNumber));
  if (!object) throw new RangeError('PDF 对象不存在或已失效');
  return { ref, nodeId: object.meta.nodeId, source: object.meta.sourceAnchor, value: previewValue(object.value) };
}

export function readPdfAgentAst(ast: PdfAst, value: unknown) {
  const request = record(value, 'PDF AST 读取范围');
  const { model, documentId, revision } = ast;
  const identity = { documentId, revision };
  const scope = request.scope;
  if (scope === 'overview') {
    return {
      ...identity, scope, format: 'pdf',
      version: effectivePdfVersion(model),
      pageCount: ast.pages.length,
      objectCount: ast.objectNodes.size,
      root: model.trailer.entries.Root,
      diagnostics: ast.diagnostics.slice(0, 20),
      diagnosticCount: ast.diagnostics.length,
    };
  }
  if (scope === 'page') {
    const page = integer(request.page, 'PDF 页码', 1, ast.pages.length);
    return { ...identity, scope, ...inspectPage(ast, page) };
  }
  if (scope === 'node') {
    if (typeof request.nodeId !== 'string' || request.nodeId.length > 512) throw new TypeError('PDF 节点 ID 无效');
    const object = /^pdf:object:(\d+):(\d+)$/u.exec(request.nodeId);
    if (object) return { ...identity, scope, node: inspectObject(ast, { kind: 'ref',
      objectNumber: Number(object[1]), generationNumber: Number(object[2]) }) };
    const pageIndex = ast.pages.findIndex((page: { meta: { nodeId: string } }) => page.meta.nodeId === request.nodeId);
    if (pageIndex >= 0) return { ...identity, scope, node: inspectPage(ast, pageIndex + 1) };
    const result = readPdfAstOperation(ast, request.nodeId);
    if (!result?.operation) throw new RangeError('PDF 内容流节点不存在或已失效');
    return { ...identity, scope, ref: result.ref, node: inspectOperation(result.operation, result.operatorIndex, ast) };
  }
  if (scope !== 'content-stream' && scope !== 'object') throw new RangeError('未知的 PDF AST 读取范围');
  const ref: PdfRef = {
    kind: 'ref',
    objectNumber: integer(request.objectNumber, 'PDF 对象号', 1),
    generationNumber: integer(request.generationNumber ?? 0, 'PDF 对象代号', 0, 65535),
  };
  if (scope === 'object') return { ...identity, scope, ...inspectObject(ast, ref) };
  const offset = integer(request.offset ?? 0, '操作起点', 0);
  const limit = integer(request.limit ?? 40, '操作数量', 1, 100);
  const stream = readPdfAstContentStream(ast, ref);
  if (!stream) throw new RangeError('PDF 内容流不存在或不能解析');
  const nodes = stream.nodes;
  return {
    ...identity, scope, ref, total: nodes.length, opaque: stream.opaque, diagnostics: stream.diagnostics.slice(0, 20),
    nodes: nodes.slice(offset, offset + limit).map((operation, index) => inspectOperation(operation, offset + index, ast)),
    ...(offset + limit < nodes.length ? { nextOffset: offset + limit } : {}),
  };
}
