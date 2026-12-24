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
import { optionalField, strings, isList } from '@mokrew/contracts/field-values';
import { recognitionPng, type imageRecognition } from '@mokrew/document/canvas/image-recognition';
import { docxPolicy } from './engine/docxRuntime/compatibility/profile.js';
import { NativeFormat, resourceUrl } from '@mokrew/document/native';
import type { DocumentDevice } from '@mokrew/document/native';
import { officeAnchor } from '@mokrew/contracts/references';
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
import { isRecord, isPublisher, isCompression, isComposition, mergeExport, mergeOptions, referenceSource, layoutEdit } from './formatInputs.js';

type WordSession = ReturnType<typeof import('./engine/docxRuntime/session.js').createDocxDocumentSession>;

function isReference(value: unknown): value is () => unknown {
  return typeof value === 'function';
}

export function create(device?: DocumentDevice, {maxUndoEntries=100, maxUndoResourceBytes=64*1024*1024}={},
  recognition?:ReturnType<typeof imageRecognition>) {
  return new NativeFormat<WordSession>('docx', {
    ...optionalField('device', device),
    compatibility:docxCompatibility,
    scopedReads:true,
    policy:docxPolicy,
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
        const ast = native.ast();
        return ast.preview.wordPackage.expectedExtension;
      }
      if (request.view === 'word-recovery-parts' && native) {
        return native.ast().word.blocks.flatMap(block => {
          if (block.type !== 'alt-chunk' || !('recovery' in block) || !block.recovery) return [];
          const report = block.recovery;
          if (report.state !== 'source-retained') return [];
          return [{ part: 'partPath' in block ? block.partPath : undefined, detail:report.detail, retained:true }];
        });
      }
      if (request.view==='word-clipboard-fragment' && native) {
        return {fragment:docxClipboardFragment(native.ast(),request.range,name=>native.readPreviewResource(name).bytes)};
      }
      if (request.view === 'word-paper-positions') {
        if (!native || typeof request.snapshotKey !== 'string') throw new Error('Word 文稿未打开');
        const ast = native.reviewAst(request.reviewMode);
        const recorded=rememberDocxLayout(ast,request.snapshotKey,request);
        if (recorded && request.close===true) native.closeLayoutView(typeof request.viewId === 'string' ? request.viewId : undefined);
        return { recorded };
      }
      if (request.view === 'word-reference-selection') {
        if (!native) throw new Error('Word 文档没有可读取的原生 AST');
        const anchor = officeAnchor(request.anchor);
        if (anchor?.format !== 'docx') throw new Error('Word 选区已失效');
        return docxRead('reference', () => readDocxReference(native.reviewAst(anchor.reviewMode),
          anchor, request.materialize === true, signal));
      }
      if (request.view === 'word-agent-ast') {
        if (!native) throw new Error('Word 文档没有可读取的原生 AST');
        signal?.throwIfAborted();
        const key = typeof request.snapshotKey === 'string' ? request.snapshotKey : undefined;
        if (request.selector === undefined) return readDocxAgentOverview(native.ast(),key,signal,access);
        const selector = request.selector;
        const ast = docxRead('review', () => native.reviewAst(isRecord(selector) ? selector.reviewMode : undefined));
        // A scoped cursor belongs to the grant. The paper still belongs
        // to the host's active document and revision.
        const layoutKey=access && typeof request.layoutKey==='string'?request.layoutKey:key;
        return readDocxAgentView(ast,selector,key,signal,access,layoutKey);
      }
      if (request.view === 'word-conformance-conversion') {
        const target = request.target;
        if (!native || (target !== 'strict' && target !== 'transitional')) throw new Error('请选择 Word 的目标一致性类别');
        const publish = isPublisher(request.publish) ? request.publish : undefined;
        return native.convertConformance(target, publish, publish ? source.password : undefined, signal);
      }
      if (request.view === 'word-schema-validation') {
        if (!native) throw new Error('Word 文档没有可验证的原生封装');
        return native.validateSchema(signal, typeof request.part === 'string' ? request.part : undefined);
      }
      if (request.view === 'word-source-attributes') {
        if (!native) throw new Error('Word 文档没有可检查的原生封装');
        return native.inspectSourceAttributes(request, signal);
      }
      if (request.view === 'word-compression') {
        if(!native||source.password!==undefined)throw new Error('请选择未加密的本地 DOCX 文稿。');
        if (!isCompression(request)) throw new Error('请选择压缩方式和图片。');
        return native.compressCopy(request,signal);
      }
      if (request.view === 'word-container') {
        const {target,publish}=request;
        if(!native||source.password!==undefined||!isPublisher(publish)||(target!=='.docx'&&target!=='.dotx'))
          throw new Error('请选择未加密的 DOCX 文稿或 DOTX 模板。');
        return native.publishWordContainer(target,publish,signal);
      }
      if (request.view === 'word-compose-pages') {
        if (!native || !isComposition(request)) throw new Error('请选择可编辑的本地 DOCX 文件。');
        return native.composePages(request,signal);
      }
      if (request.view === 'word-mail-merge-export') {
        if (!native) throw new Error('Word 文档没有可合并的原生封装');
        if (!mergeExport(request)) throw new Error('Invalid DOCX mail merge export request');
        return native.exportMailMerge(request, resourceUrl, signal);
      }
      if (request.view === 'word-mail-merge-preview') {
        if (!native) throw new Error('Word 文档没有可合并的原生封装');
        if (!mergeOptions(request)) throw new Error('Invalid DOCX mail merge preview request');
        return native.previewMailMerge(request, resourceUrl);
      }
      if (request.view === 'word-field-layout') {
        if (!native) throw new Error('Word 文档没有可分页更新的原生域');
        if (!layoutEdit(request.command) || (request.viewId !== undefined && typeof request.viewId !== 'string'))
          throw new Error('Select a DOCX pagination field or contents edit');
        return native.scheduleWordFieldLayout(request.command, resourceUrl, signal, request.viewId);
      }
      if (request.view === 'word-referenced-document') {
        if (!native) throw new Error('Word 文档没有可读取的引用域');
        if (!referenceSource(request)) throw new Error('请选择引用域的来源文档');
        return native.previewReferencedWord(request);
      }
      if (request.view === 'word-document-inspection') return {
        ...inspectWordDocument(native?.preview?.()), scope:native?.inspectionScope(),
      };
      if (request.view === 'word-inspection-copy') {
        if (!native || source.password!==undefined || !isPublisher(request.publish))
          throw new Error('请先选择未加密的本地 DOCX 文档和独立的副本路径。');
        if (request.mode !== 'clean' && request.mode !== 'reviewers') throw new Error('请选择另存的检查范围。');
        return native.publishInspectionCopy(request.mode,request.publish,signal);
      }
      const reviewMode = request.reviewMode;
      const compared = () => native?.preview({ resourceUrlBuilder: resourceUrl, reviewMode: 'final' }).word;
      if (request.view === 'compare-docx-source') {
        const source = compared();
        return source && { ...source, hasRevisions:Boolean(native?.ast().word.revisions?.length) };
      }
      if (request.view === 'compare-docx' || request.view === 'merge-docx-comparison') {
        if (!isReference(request.reference)) throw new Error('请选择对照 DOCX 文档');
        const original = compared();
        const revised = await request.reference();
        const markup = native?.preview({ resourceUrlBuilder: resourceUrl }).word;
        if (!original || !isRecord(revised) || !isList(revised.blocks) || !markup) throw new Error('无法读取两份 DOCX 文档');
        const { edits, ...comparison } = compareWordDocuments(original, revised, markup, request.granularity === 'character' ? 'character' : 'word');
        if (request.view === 'compare-docx') {
          const hasRevisions=Boolean(revised.hasRevisions || native?.ast().word.revisions?.length);
          return { ...comparison, hasRevisions };
        }
        const ids = request.ids;
        if (!strings(ids) || !ids.length || ids.length > 10_000 || new Set(ids).size !== ids.length
          || ids.some(id => !edits.has(id))) throw new Error('请选择可以合并的 DOCX 差异');
        const selected = new Set(ids);
        return { kind: 'word.applyComparisonEdits', edits: [...edits].filter(([id]) => selected.has(id)).map(([, edit]) => edit),
          revisionAuthor: request.revisionAuthor };
      }
      return native?.preview?.({ resourceUrlBuilder: resourceUrl,
        ...((reviewMode === 'final' || reviewMode === 'original') ? { reviewMode } : {}) });
    },
    async open({ name, bytes, password, signal, cleanCursor }) {
      const settings = { ...optionalField('signal', signal), recoveryBaseIsDirty:cleanCursor === -1, maxUndoEntries, maxUndoResourceBytes };
      signal?.throwIfAborted();
      const engine = await import('./engine/docxRuntime/session.js');
      const container = engine.inspectDocxContainer(bytes);
      if (container.kind === 'legacy-word') throw new Error('此文件是旧版二进制 Word 文档（.doc），请在 Word 中转换成 OOXML 后打开。');
      if (container.kind === 'other-compound') throw new Error('文件是 OLE 复合文档，未发现 Word 正文或 Office 加密数据。');
      if (container.kind !== 'encrypted') return engine.createDocxDocumentSession(name, bytes, settings);
      if (container.method === 'unknown') throw new Error('不支持此 Office 加密版本 ' + container.version);
      const prompt = () => Object.assign(new Error('此 Word 文档需要打开密码。'), { code: officePasswordRequiredCode });
      if (!password) throw prompt();
      try { return await engine.createDocxDocumentSessionWithPassword(name, bytes, { ...settings, password }) }
      catch (error) {
        if (error instanceof Error && 'code' in error && error.code === 'INVALID_OFFICE_PASSWORD') throw prompt();
        throw error;
      }
    },
  });
}
