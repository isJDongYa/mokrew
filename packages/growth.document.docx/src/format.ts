import { NativeFormat, resourceUrl } from '@mokrew/document/native';
import type { NativeSession } from '@mokrew/document/native';
import type { WordConformance, WordConversion, WordSourceAttributes } from '@mokrew/contracts/word-conformance';
import { officePasswordRequiredCode } from '@mokrew/contracts/document-engine';
import { compareWordDocuments } from './engine/docxRuntime/wordComparison.js';
import { inspectWordDocument } from './engine/docxRuntime/wordInspection.js';
import { readDocxAgentView } from './engine/docxRuntime/ast/agentView.js';
import type { DocxReadAst } from './engine/docxRuntime/ast/agentView.js';

type Word = Parameters<typeof compareWordDocuments>[0];
type WordSession = Omit<NativeSession, 'ast'> & {
  ast(): DocxReadAst;
  validateSchema(signal?: AbortSignal, partPath?: string): Promise<unknown>;
  inspectSourceAttributes(request: Record<string, unknown>, signal?: AbortSignal): WordSourceAttributes;
  convertConformance(target: WordConformance, publish: ((bytes: Uint8Array) => void) | undefined,
    password?: string, signal?: AbortSignal): Promise<WordConversion>;
  previewMailMerge(request: Record<string, unknown>, resources: typeof resourceUrl): unknown;
  exportMailMerge(request: Record<string, unknown>, resources: typeof resourceUrl, signal?: AbortSignal): unknown;
  previewReferencedWord(request: Record<string, unknown>): unknown;
  previewWordFieldLayout(command: unknown, resources: typeof resourceUrl): unknown;
};

export function create() {
  return new NativeFormat('docx', {
    originalIfUnchanged: true,
    async projection({ native, source }, request, signal) {
      if (request.view === 'word-agent-ast') {
        if (!native) throw new Error('Word 文档没有可读取的原生 AST');
        return readDocxAgentView((native as WordSession).ast(), request.selector);
      }
      if (request.view === 'word-conformance-conversion') {
        const target = request.target;
        if (!native || (target !== 'strict' && target !== 'transitional')) throw new Error('请选择 Word 的目标一致性类别');
        const publish = typeof request.publish === 'function' ? request.publish as (bytes: Uint8Array) => void : undefined;
        return (native as WordSession).convertConformance(target, publish, publish ? source.password : undefined, signal);
      }
      if (request.view === 'word-schema-validation') {
        if (!native) throw new Error('Word 文档没有可验证的原生封装');
        return (native as WordSession).validateSchema(signal, typeof request.part === 'string' ? request.part : undefined);
      }
      if (request.view === 'word-source-attributes') {
        if (!native) throw new Error('Word 文档没有可检查的原生封装');
        return (native as WordSession).inspectSourceAttributes(request, signal);
      }
      if (request.view === 'word-mail-merge-export') {
        if (!native) throw new Error('Word 文档没有可合并的原生封装');
        return (native as WordSession).exportMailMerge(request, resourceUrl, signal);
      }
      if (request.view === 'word-mail-merge-preview') {
        if (!native) throw new Error('Word 文档没有可合并的原生封装');
        return (native as WordSession).previewMailMerge(request, resourceUrl);
      }
      if (request.view === 'word-field-layout') {
        if (!native) throw new Error('Word 文档没有可分页更新的原生域');
        return (native as WordSession).previewWordFieldLayout(request.command, resourceUrl);
      }
      if (request.view === 'word-referenced-document') {
        if (!native) throw new Error('Word 文档没有可读取的引用域');
        return (native as WordSession).previewReferencedWord(request);
      }
      if (request.view === 'word-document-inspection') return inspectWordDocument(native?.preview?.());
      const reviewMode = request.reviewMode;
      const compared = () => (native?.preview?.({ resourceUrlBuilder: resourceUrl, reviewMode: 'final' }) as { word?: Word } | undefined)?.word;
      if (request.view === 'compare-docx-source') return compared();
      if (request.view === 'compare-docx' || request.view === 'merge-docx-comparison') {
        if (typeof request.reference !== 'function') throw new Error('请选择对照 DOCX 文档');
        const original = compared();
        const revised = await request.reference() as Word | undefined;
        const markup = (native?.preview?.({ resourceUrlBuilder: resourceUrl }) as { word?: Word } | undefined)?.word;
        if (!original || !revised || !markup) throw new Error('无法读取两份 DOCX 文档');
        const { edits, ...comparison } = compareWordDocuments(original, revised, markup, request.granularity === 'character' ? 'character' : 'word');
        if (request.view === 'compare-docx') return comparison;
        const ids = request.ids;
        if (!Array.isArray(ids) || !ids.length || ids.length > 10_000 || new Set(ids).size !== ids.length
          || ids.some(id => typeof id !== 'string' || !edits.has(id))) throw new Error('请选择可以合并的 DOCX 差异');
        const selected = new Set(ids);
        return { kind: 'word.applyComparisonEdits', edits: [...edits].filter(([id]) => selected.has(id)).map(([, edit]) => edit),
          revisionAuthor: request.revisionAuthor };
      }
      return native?.preview?.({ resourceUrlBuilder: resourceUrl,
        ...((reviewMode === 'final' || reviewMode === 'original') ? { reviewMode } : {}) });
    },
    async open({ name, bytes, password }) {
      const engine = await import('./engine/docxRuntime/session.js');
      const container = engine.inspectDocxContainer(bytes);
      if (container.kind === 'legacy-word') throw new Error('此文件是旧版二进制 Word 文档（.doc），请在 Word 中转换成 OOXML 后打开。');
      if (container.kind === 'other-compound') throw new Error('文件是 OLE 复合文档，未发现 Word 正文或 Office 加密数据。');
      if (container.kind !== 'encrypted') return engine.createDocxDocumentSession(name, bytes) as unknown as NativeSession;
      if (container.method === 'unknown') throw new Error('不支持此 Office 加密版本 ' + container.version);
      const prompt = () => Object.assign(new Error('此 Word 文档需要打开密码。'), { code: officePasswordRequiredCode });
      if (!password) throw prompt();
      try { return await engine.createDocxDocumentSessionWithPassword(name, bytes, { password }) as unknown as NativeSession }
      catch (error) {
        if (error instanceof Error && 'code' in error && error.code === 'INVALID_OFFICE_PASSWORD') throw prompt();
        throw error;
      }
    },
  });
}
