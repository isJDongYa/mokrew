import { recognitionPng, type imageRecognition } from '@mokrew/document/canvas/image-recognition';
import { docxLayoutTarget, docxLayoutProfiles } from '@mokrew/document/docx/reflow';
import { NativeFormat, resourceUrl } from '@mokrew/document/native';
import type { DocumentDevice, NativeSession } from '@mokrew/document/native';
import type { WordConformance, WordConversion, WordSourceAttributes } from '@mokrew/contracts/word-conformance';
import { officePasswordRequiredCode } from '@mokrew/contracts/document-engine';
import { compareWordDocuments } from './engine/docxRuntime/wordComparison.js';
import { inspectWordDocument } from './engine/docxRuntime/wordInspection.js';
import { docxReadAccess,denyDocxRead } from './engine/docxRuntime/ast/access.js';
import { docxCompatibility } from './engine/docxRuntime/compatibility.js';
import { docxRead } from './engine/docxRuntime/diagnostics.js';
import { docxClipboardFragment } from './engine/docxRuntime/ast/clipboardFragment.js';
import { readDocxReference } from './engine/docxRuntime/ast/selectionReference.js';
import { rememberDocxLayout } from './engine/docxRuntime/ast/layout.js';
import { readDocxAgentOverview, readDocxAgentView } from './engine/docxRuntime/ast/agentView.js';
import type { DocxReadAst } from './engine/docxRuntime/ast/agentView.js';

type Word = Parameters<typeof compareWordDocuments>[0];
type WordSession = Omit<NativeSession, 'ast'> & {
  ast(): DocxReadAst;
  inspectionScope():object;
  publishInspectionCopy(mode:unknown,publish:unknown,signal?:AbortSignal):void;
  reviewAst(mode: unknown): DocxReadAst;
  validateSchema(signal?: AbortSignal, partPath?: string): Promise<unknown>;
  inspectSourceAttributes(request: Record<string, unknown>, signal?: AbortSignal): WordSourceAttributes;
  convertConformance(target: WordConformance, publish: ((bytes: Uint8Array) => void) | undefined,
    password?: string, signal?: AbortSignal): Promise<WordConversion>;
  compressCopy(request:Record<string,unknown>,signal?:AbortSignal):{sourceSize:number;size:number};
  publishWordContainer(target:'.docx'|'.dotx',publish:(bytes:Uint8Array)=>void,signal?:AbortSignal):void;
  composePages(request: Record<string, unknown>, signal?: AbortSignal): void;
  previewMailMerge(request: Record<string, unknown>, resources: typeof resourceUrl): unknown;
  exportMailMerge(request: Record<string, unknown>, resources: typeof resourceUrl, signal?: AbortSignal): unknown;
  previewReferencedWord(request: Record<string, unknown>): unknown;
  readPreviewResource(resourceId:string): {bytes:Uint8Array};
  closeLayoutView(viewId?:string):void;
  scheduleWordFieldLayout(command: unknown, resources: typeof resourceUrl, signal?: AbortSignal, viewId?: unknown): Promise<unknown>;
};

export function create(device?: DocumentDevice, {maxUndoEntries=100, maxUndoResourceBytes=64*1024*1024}={},
  recognition?:ReturnType<typeof imageRecognition>) {
  return new NativeFormat('docx', {
    device,
    compatibility:docxCompatibility,
    scopedReads:true,
    policy: target => [
      {rule:'pagination',behavior:'section-and-paragraph-constraints',basis:'document'},
      {rule:'keep-lines',behavior:'relax-only-if-taller-than-empty-page',basis:'standard'},
      {rule:'word-wrap',behavior:'explicit-paragraph-before-legacy-default',basis:'document'},
      docxLayoutTarget(target)===docxLayoutProfiles.desktop
        ? {rule:'implicit-digits',behavior:'whole-word-then-emergency-split',basis:'observed',evidence:'DOCX-07-ST-05/06'}
        : {rule:'implicit-digits',behavior:'language-line-break',basis:'standard'},
    ],
    originalIfUnchanged: true,
    async projection({ native, source }, request, signal) {
      const access=docxReadAccess(request.access);
      if(access && request.view!=='word-agent-ast')denyDocxRead();
      if (request.view === 'ocr-languages')
        return recognition?.languages(signal) ?? {available:false,languages:[]};
      if (request.view === 'screenshot-ocr') {
        if (!recognition || !native) throw new Error('Local text recognition is unavailable');
        const image=recognitionPng(request.pngBase64);
        const lines=await recognition.recognize(image,request.languages??[],[0,0,1,1],signal);
        return {lines};
      }
      if (request.view === 'word-save-extension') {
        if (!native) return undefined;
        const ast = (native as WordSession).ast() as DocxReadAst & {preview:{wordPackage:{expectedExtension:string}}};
        return ast.preview.wordPackage.expectedExtension;
      }
      if (request.view === 'word-recovery-parts' && native) {
        return (native as WordSession).ast().word.blocks.flatMap(block => {
          if (block.type !== 'alt-chunk' || !('recovery' in block) || !block.recovery) return [];
          const report = block.recovery as { state?:string; detail?:string };
          if (report.state !== 'source-retained') return [];
          return [{ part: 'partPath' in block ? block.partPath : undefined, detail:report.detail, retained:true }];
        });
      }
      if (request.view==='word-clipboard-fragment' && native) {
        const doc=native as WordSession;
        return {fragment:docxClipboardFragment(doc.ast(),request.range as Record<string,unknown>,name=>doc.readPreviewResource(name).bytes)};
      }
      if (request.view === 'word-paper-positions') {
        if (!native || typeof request.snapshotKey !== 'string') throw new Error('Word 文稿未打开');
        const ast = (native as WordSession).reviewAst(request.reviewMode);
        const recorded=rememberDocxLayout(ast,request.snapshotKey,request);
        if (recorded && request.close===true) (native as WordSession).closeLayoutView(request.viewId as string|undefined);
        return { recorded };
      }
      if (request.view === 'word-reference-selection') {
        if (!native) throw new Error('Word 文档没有可读取的原生 AST');
        const anchor = request.anchor as Parameters<typeof readDocxReference>[1];
        if (anchor?.format !== 'docx') throw new Error('Word 选区已失效');
        return docxRead('reference', () => readDocxReference((native as WordSession).reviewAst(anchor.reviewMode),
          anchor, request.materialize === true, signal));
      }
      if (request.view === 'word-agent-ast') {
        if (!native) throw new Error('Word 文档没有可读取的原生 AST');
        signal?.throwIfAborted();
        const key = typeof request.snapshotKey === 'string' ? request.snapshotKey : undefined;
        if (request.selector === undefined) return readDocxAgentOverview((native as WordSession).ast(),key,signal,access);
        const selector = request.selector as Record<string, unknown>;
        const ast = docxRead('review', () => (native as WordSession).reviewAst(selector?.reviewMode));
        // A scoped cursor belongs to the grant. The paper still belongs
        // to the host's active document and revision.
        const layoutKey=access && typeof request.layoutKey==='string'?request.layoutKey:key;
        return readDocxAgentView(ast,selector,key,signal,access,layoutKey);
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
      if (request.view === 'word-compression') {
        if(!native||source.password!==undefined)throw new Error('请选择未加密的本地 DOCX 文稿。');
        return (native as WordSession).compressCopy(request,signal);
      }
      if (request.view === 'word-container') {
        const {target,publish}=request;
        if(!native||source.password!==undefined||typeof publish!=='function'||(target!=='.docx'&&target!=='.dotx'))
          throw new Error('请选择未加密的 DOCX 文稿或 DOTX 模板。');
        return (native as WordSession).publishWordContainer(target,publish as (bytes:Uint8Array)=>void,signal);
      }
      if (request.view === 'word-compose-pages') {
        if (!native || typeof request.publish!=='function') throw new Error('请选择可编辑的本地 DOCX 文件。');
        return (native as WordSession).composePages(request,signal);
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
        return (native as WordSession).scheduleWordFieldLayout(request.command, resourceUrl, signal, request.viewId);
      }
      if (request.view === 'word-referenced-document') {
        if (!native) throw new Error('Word 文档没有可读取的引用域');
        return (native as WordSession).previewReferencedWord(request);
      }
      if (request.view === 'word-document-inspection') return {
        ...inspectWordDocument(native?.preview?.()), scope:(native as WordSession|undefined)?.inspectionScope(),
      };
      if (request.view === 'word-inspection-copy') {
        if (!native || source.password!==undefined || typeof request.publish!=='function')
          throw new Error('请先选择未加密的本地 DOCX 文档和独立的副本路径。');
        return (native as WordSession).publishInspectionCopy(request.mode,request.publish,signal);
      }
      const reviewMode = request.reviewMode;
      const compared = () => (native?.preview?.({ resourceUrlBuilder: resourceUrl, reviewMode: 'final' }) as { word?: Word } | undefined)?.word;
      if (request.view === 'compare-docx-source') {
        const source = compared();
        return source && { ...source, hasRevisions:Boolean((native as WordSession).ast().word.revisions?.length) };
      }
      if (request.view === 'compare-docx' || request.view === 'merge-docx-comparison') {
        if (typeof request.reference !== 'function') throw new Error('请选择对照 DOCX 文档');
        const original = compared();
        const revised = await request.reference() as (Word & { hasRevisions?: boolean }) | undefined;
        const markup = (native?.preview?.({ resourceUrlBuilder: resourceUrl }) as { word?: Word } | undefined)?.word;
        if (!original || !revised || !markup) throw new Error('无法读取两份 DOCX 文档');
        const { edits, ...comparison } = compareWordDocuments(original, revised, markup, request.granularity === 'character' ? 'character' : 'word');
        if (request.view === 'compare-docx') {
          const hasRevisions=Boolean(revised.hasRevisions || (native as WordSession).ast().word.revisions?.length);
          return { ...comparison, hasRevisions };
        }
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
    async open({ name, bytes, password, signal, cleanCursor }) {
      const settings = { signal, recoveryBaseIsDirty:cleanCursor === -1, maxUndoEntries, maxUndoResourceBytes };
      signal?.throwIfAborted();
      const engine = await import('./engine/docxRuntime/session.js');
      const container = engine.inspectDocxContainer(bytes);
      if (container.kind === 'legacy-word') throw new Error('此文件是旧版二进制 Word 文档（.doc），请在 Word 中转换成 OOXML 后打开。');
      if (container.kind === 'other-compound') throw new Error('文件是 OLE 复合文档，未发现 Word 正文或 Office 加密数据。');
      if (container.kind !== 'encrypted') return engine.createDocxDocumentSession(name, bytes, settings) as unknown as NativeSession;
      if (container.method === 'unknown') throw new Error('不支持此 Office 加密版本 ' + container.version);
      const prompt = () => Object.assign(new Error('此 Word 文档需要打开密码。'), { code: officePasswordRequiredCode });
      if (!password) throw prompt();
      try { return await engine.createDocxDocumentSessionWithPassword(name, bytes, { ...settings, password }) as unknown as NativeSession }
      catch (error) {
        if (error instanceof Error && 'code' in error && error.code === 'INVALID_OFFICE_PASSWORD') throw prompt();
        throw error;
      }
    },
  });
}
