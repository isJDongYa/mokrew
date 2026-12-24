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
import { omitUndefined, optionalField, isObject, itemAt } from '@mokrew/contracts/field-values';
import { hasOoxmlZipSignature } from './opc/opc/package.js';
import { verifyOfficeCompilation } from './opc/ooxml/publication.js';
import { documentTarget } from '@mokrew/contracts/document-review';
import { CompatibilitySession, type CompatibilityAdapter } from './compatibility.js';
import type { TargetDecision } from '@mokrew/contracts/document-engine';
import { compatibilityProtocol, scopedReadProtocol, isDocumentReadAccess, isDocumentAsset } from '@mokrew/contracts/document-engine';
export type { TargetDecision } from '@mokrew/contracts/document-engine';
export { resolveDecisions, type CompatibilityAdapter, type ReviewContext, type ReviewResult } from './compatibility.js';
import { createHash } from 'node:crypto';
import { documentFormat } from '@mokrew/contracts/file-format';
import type { DocumentTarget, DocumentCompileOptions, DocumentAsset, DocumentEngine, DocumentFields, Format, OpenDocument } from '@mokrew/contracts/document-engine';

import type { DocumentDevice } from './canvas/documentDevice.js';
export { DocumentDevice } from './canvas/documentDevice.js';

export type NativeSession<Ast extends object = object> = {
  assertEditable?(modifyPassword?: string): boolean | void;
  compare?(selector: DocumentFields, saved: boolean, other: NativeSession, signal: AbortSignal): unknown;
  preflight?(command: DocumentFields, options?: { signal?: AbortSignal; checkQuality?: boolean }): unknown;
  apply(command: DocumentFields, context?: { signal?: AbortSignal; typingGroup?: string; mergeTyping?: boolean; wordParagraphUpdate?: boolean; typingCount?: number }): unknown;
  applyDerived?(command: DocumentFields): unknown;
  replay?(command: DocumentFields): unknown;
  historyInfo?(): { undo: number; redo: number; discarded: number };
  undo(): boolean;
  redo(): boolean;
  serialize(): Uint8Array;
  serializeForSave?(password?: string, signal?: AbortSignal): Uint8Array | Promise<Uint8Array>;
  encrypted?(): boolean;
  serializeEncrypted?(options: DocumentFields): Promise<Uint8Array> | Uint8Array;
  readWorkbookPage?(request: DocumentFields): unknown;
  readWorkbookView?(request: DocumentFields): unknown;
  readWorkbookWindow?(request: DocumentFields, signal?: AbortSignal): Promise<unknown>;
  readPreviewResource?(id: string): DocumentAsset | undefined;
  preview?(options?: DocumentFields): unknown;
  projectionGuard?(request: DocumentFields): ((result: unknown) => void) | undefined;
  ast?(): Ast | undefined;
  // Recovery marks the history position reached by replay. Publication
  // consumes the format's receipt for a particular ordinary compilation.
  restoreCleanCursor(): void;
  outputReceipt(bytes: Uint8Array): unknown;
  acceptSaved(receipt: unknown): void;
  close(): void;
};
interface LiveDocument<Session extends NativeSession> { source: OpenDocument; native?: Session; deferredRedo?: number }
export type FormatDriver<Session extends NativeSession = NativeSession> = {
  compatibility?: CompatibilityAdapter;
  /** Opt in only after both the AST projection and diagnostic views enforce access. */
  scopedReads?: true;
  device?: DocumentDevice;
  policy?(target: Readonly<DocumentTarget>): readonly TargetDecision[];
  open(source: OpenDocument, signal?: AbortSignal): Promise<Session | undefined>;
  projection?(value: LiveDocument<Session>, request: DocumentFields, signal?: AbortSignal): Promise<unknown> | unknown;
  asset?(value: LiveDocument<Session>, resource: string, serialized: () => Promise<Uint8Array>): Promise<DocumentAsset | undefined>;
  render?(page: number, projection: () => Promise<unknown>, asset: (id: string) => Promise<DocumentAsset | undefined>, signal: AbortSignal): Promise<DocumentAsset>;
  originalIfUnchanged?: boolean;
};
export const resourceUrl = (_path: string, id: string): string => 'echo-resource:' + id;

// Check the native output before issuing a save receipt. Application-level
// checks (including the scope of edits) belong to the format compiler.
function checkOfficeOutput(source: Uint8Array, output: Uint8Array, encrypted: boolean, packIri: boolean) {
  if (!(output instanceof Uint8Array) || !output.byteLength) {
    throw Object.assign(new Error('文档编译没有生成有效内容，原文件未替换。'), {code:'DOCUMENT_INCOMPLETE_OUTPUT'});
  }
  if (encrypted || !hasOoxmlZipSignature(source)) return;
  try {
    verifyOfficeCompilation(source, output, packIri);
  } catch (cause) {
    throw Object.assign(new Error('编译结果的主文档或文件结构异常，原文件未替换。', {cause}), {code:'DOCUMENT_INCOMPLETE_OUTPUT'});
  }
}

export class NativeFormat<Session extends NativeSession = NativeSession> implements DocumentEngine {
  private readonly reviews = new WeakMap<LiveDocument<Session>,CompatibilitySession>();
  private readonly opened = new Map<string, Promise<LiveDocument<Session>>>();

  constructor(readonly format: Format, private readonly driver: FormatDriver<Session>) {}
  probe(name: string, signature?: Uint8Array): boolean { return documentFormat(name, signature) === this.format }
  private async load({ modifyPassword, signal: sourceSignal, ...source }: OpenDocument, signal = sourceSignal): Promise<LiveDocument<Session>> {
    // Cancellation belongs to this load, not the persisted document or its history.
    signal?.throwIfAborted();
    const native = await this.driver.open(signal && this.format === 'docx' ? { ...source, signal } : source, signal);
    if (native) {
      try {
        signal?.throwIfAborted();
        if (this.format === 'pptx' && modifyPassword !== undefined) {
          if (!native.assertEditable) throw new Error('此演示文稿引擎不支持修改密码');
          native.assertEditable(modifyPassword);
        }
        if (source.history.length) native.assertEditable?.();
        for (let i = 0; i < source.history.length; i++) {
          signal?.throwIfAborted();
          if (i === source.cleanCursor) native.restoreCleanCursor();
          const command = itemAt(source.history, i);
          if (native.replay) native.replay(command);
          else native.apply(command);
        }
        if (source.history.length === source.cleanCursor) native.restoreCleanCursor();
        // A recovered journal can contain a redo tail larger than the current
        // undo budget. Never silently reopen at a later position. Restore
        // the prefix, then replay one journal record per explicit redo.
        if (native.historyInfo && native.replay && source.cursor>=0 &&
            native.historyInfo().undo < source.history.length - source.cursor) {
          native.close();
          const prefix = await this.load({...source, history:source.history.slice(0,source.cursor)}, signal);
          return {source, ...optionalField('native', prefix.native), deferredRedo:source.cursor};
        }
        for (let i = source.history.length; i > source.cursor; i--) {
          if (!native.undo() && native.historyInfo && native.replay)
            throw new Error(this.format.toUpperCase()+' journal cannot restore the requested position');
        }
      } catch (error) { native.close(); throw error }
    }
    return { source, ...(native !== undefined && { native }) };
  }
  async open(source: OpenDocument, signal?: AbortSignal): Promise<void> {
    let pending = this.opened.get(source.id);
    if (!pending) { pending = this.load(source, signal); this.opened.set(source.id, pending) }
    try {
      const value = await pending;
      if (this.opened.get(source.id) !== pending) { value.native?.close(); throw new Error('文档已关闭') }
      this.live.set(source.id, value);
    } catch (error) {
      if (this.opened.get(source.id) === pending) this.opened.delete(source.id);
      throw error;
    }
  }
  private readonly live = new Map<string, LiveDocument<Session>>();
  protected get(id: string): LiveDocument<Session> {
    const value = this.live.get(id);
    if (!value) throw new Error('格式引擎中文档未打开');
    return value;
  }
  private requireNative(id: string): Session {
    const native = this.get(id).native;
    if (!native) throw new Error('当前文档仅可预览，原生编辑不可用');
    return native;
  }
  editable(id: string, modifyPassword?: string): boolean | void {
    const native = this.requireNative(id);
    if (modifyPassword !== undefined && this.format === 'pptx' && !native.assertEditable) {
      throw new Error('此演示文稿引擎不支持修改密码');
    }
    return native.assertEditable?.(modifyPassword);
  }
  preflight(id: string, command: DocumentFields, signal?: AbortSignal, checkQuality?: boolean): unknown {
    const native = this.requireNative(id);
    if (!native.preflight) throw new Error('当前格式不支持命令预检。');
    native.assertEditable?.();
    return native.preflight(command, omitUndefined({ signal, checkQuality }));
  }
  apply(id: string, command: DocumentFields, context?: { signal?: AbortSignal; typingGroup?: string; mergeTyping?: boolean; wordParagraphUpdate?: boolean; typingCount?: number }): unknown {
    const native = this.requireNative(id);
    native.assertEditable?.();
    this.reviews.get(this.get(id))?.invalidate();
    const result = this.format === 'docx' ? native.apply(command, context) : this.format==='pdf' && native.applyDerived ? native.applyDerived(command) : native.apply(command);
    if (native.replay && result && typeof result==='object' && 'changed' in result && result.changed)
      delete this.get(id).deferredRedo;
    return result;
  }
  historyInfo(id:string) {
    const current=this.live.get(id);
    const info=current?.native?.historyInfo?.();
    if(!info || !current)return;
    const deferred=current.deferredRedo===undefined?0:current.source.history.length-current.deferredRedo;
    return {undo:info.undo,redo:info.redo+deferred,discarded:info.discarded};
  }
  undo(id: string): boolean {
    const native = this.requireNative(id);
    native.assertEditable?.();
    this.reviews.get(this.get(id))?.invalidate();
    return native.undo();
  }
  redo(id: string): boolean {
    const native = this.requireNative(id);
    native.assertEditable?.();
    this.reviews.get(this.get(id))?.invalidate();
    if (native.redo()) return true;
    const current=this.get(id);
    const index=current.deferredRedo;
    if(index===undefined || !native.replay || index>=current.source.history.length)return false;
    native.replay(itemAt(current.source.history, index));
    current.deferredRedo=index+1;
    return true;
  }
  async compare(id: string, otherId: string, selector: DocumentFields, savedSource: boolean, signal: AbortSignal) {
    signal.throwIfAborted();
    const native = this.requireNative(id);
    if (!native.compare) throw new Error('当前格式不支持稿件比较。');
    const verify = native.projectionGuard?.({ view: 'pptx-agent-ast', selector, savedSource });
    const result = native.compare(selector, savedSource, this.requireNative(otherId), signal);
    signal.throwIfAborted();
    verify?.(result);
    return result;
  }
  async project(id: string, request: DocumentFields, signal?: AbortSignal): Promise<unknown> {
    signal?.throwIfAborted();
    if (request.view === 'document-scoped-read') {
      const grant=request.access;
      const query=request.query;
      if (!this.driver.scopedReads || request.protocol!==scopedReadProtocol || !isDocumentReadAccess(grant) ||
          typeof request.nonce!=='string' || !request.nonce || !isObject(query) ||
          !(query.view==='document-compatibility' || query.view===(this.format==='docx'?'word':this.format)+'-agent-ast') ||
          query.destination!==undefined)
        throw Object.assign(new Error('当前引擎无法按授权范围读取文档'),{code:'DOCUMENT_SCOPE_DENIED'});
      const access=Object.freeze({id:grant.id,scopes:Object.freeze([...grant.scopes])});
      const live=this.get(id);
      const content=await this.projectValue(id,{...query,access},signal);
      signal?.throwIfAborted();
      if (this.get(id)!==live) throw new Error('读取期间文档已重新打开');
      return {protocol:scopedReadProtocol,nonce:request.nonce,content};
    }
    return this.projectValue(id,request,signal);
  }
  private async projectValue(id:string, request:DocumentFields, signal?:AbortSignal): Promise<unknown> {
    const value = this.get(id);
    const verify = value.native?.projectionGuard?.(request);
    if (request.view === 'document-compatibility') {
      if (request.protocol !== compatibilityProtocol || !value.native || this.format === 'pdf')
        throw Object.assign(new Error('当前文档不支持此版本的兼容检查'),{code:'DOCUMENT_REVIEW_UNAVAILABLE'});
      let session = this.reviews.get(value);
      if (!session) this.reviews.set(value, session = new CompatibilitySession());
      const result = await session.review(this.format, value.native, this.driver.compatibility,
        this.driver.policy, request, signal);
      signal?.throwIfAborted();
      if (this.get(id)!==value) throw new Error('文档已重新打开，请重新检查');
      verify?.(result);
      return result;
    }
    if (request.view === 'document-policy') {
      const target = documentTarget(request.target);
      const decisions = this.driver.policy?.(target) ?? [];
      if (decisions.some(rule => rule.basis === 'observed' && !rule.evidence?.trim()))
        throw new Error('目标差异需要实测依据');
      return { target, decisions, key: JSON.stringify([this.format, target, decisions]) };
    }
    const { device } = this.driver;
    if (request.view === 'document-device') {
      return { capability: device?.capability, available: device ? await device.available() : false };
    }
    const project = async () => this.driver.projection
      ? this.driver.projection(value, request, signal)
      : value.native?.preview?.({ resourceUrlBuilder: resourceUrl });
    const result = device?.required(request) ? await device.run(project, signal) : await project();
    signal?.throwIfAborted();
    verify?.(result);
    return result;
  }
  // Only one ordinary save may be in flight per binding. Other compilations
  // cannot acquire or replace its receipt, even if they produce equal bytes.
  private readonly publications = new WeakMap<LiveDocument<Session>, { saveId: string; digest?: string; receipt?: unknown }>();
  async serialize(id: string, unchanged: boolean, options?: DocumentCompileOptions): Promise<Uint8Array> {
    const live = this.get(id);
    options?.signal?.throwIfAborted();
    if (options && Object.keys(options).some(k=>!['password','saveId','newFile','signal'].includes(k)))
      throw new TypeError('不支持的文档写入选项');
    const { native, source } = live;
    const { saveId, password: outputPassword, signal } = options ?? {};
    // Only a protected Office session can reuse its opening credential.
    // An unchanged source can be published verbatim unless a new password was requested.
    const password = outputPassword ?? (saveId !== undefined && native?.encrypted?.() ? source.password : undefined);
    if (password !== undefined && !native?.serializeEncrypted) throw new Error('此文档不支持加密保存');
    if (saveId !== undefined && (typeof saveId !== 'string' || !saveId.trim())) throw new Error('无效的保存标识');
    const useOriginal = outputPassword === undefined && unchanged && this.driver.originalIfUnchanged;
    const attempt = saveId === undefined ? undefined : { saveId };
    if (attempt) {
      if (native) this.driver.compatibility?.checkSave?.(native,
        useOriginal && options?.newFile === true ? 'original-copy' : 'save');
      this.publications.set(live, attempt);
    }
    try {
      const serialized = !native || useOriginal
        ? source.bytes
        : attempt && native.serializeForSave ? native.serializeForSave(password, signal)
        : password !== undefined && native.serializeEncrypted ? native.serializeEncrypted({ password }) : native.serialize();
      const output = serialized instanceof Uint8Array ? serialized : await serialized;
      signal?.throwIfAborted();
      if (this.live.get(id) !== live) throw new Error('文档会话已关闭或已重新打开，请重新编译');
      if (attempt) {
        if (this.publications.get(live) !== attempt)
          throw Object.assign(new Error('当前文档已变更，请重新保存'), { code: 'DOCUMENT_STALE_SAVE' });
        if (this.format !== 'pdf' && !useOriginal) {
          if (!native) throw Object.assign(new Error('只能读取原文件，无法安全保存修改。'), {code:'DOCUMENT_INCOMPLETE_OUTPUT'});
          checkOfficeOutput(source.bytes, output, password !== undefined, this.format === 'pptx');
        }
        // Capture the format's revision alongside this compilation. Nothing
        // about an export or a caller's choice of byte buffer can select it.
        const receipt = native?.outputReceipt(output);
        const digest = createHash('sha256').update(output).digest('hex');
        this.publications.set(live, { ...attempt, receipt, digest });
      }
      return output;
    } catch (error) {
      if (attempt && this.publications.get(live) === attempt) this.publications.delete(live);
      throw error;
    }
  }
  asset(id: string, resource: string): Promise<DocumentAsset | undefined> {
    const value = this.get(id);
    return this.driver.asset
      ? this.driver.asset(value, resource, () => this.serialize(id, false))
      : Promise.resolve(value.native?.readPreviewResource?.(resource));
  }
  render(id: string, page: number, signal: AbortSignal): Promise<DocumentAsset> {
    if (this.format === 'pptx') return this.project(id, { view: 'pptx-agent-page', selector: { page } }, signal).then(asset => {
      if (!isDocumentAsset(asset)) throw new TypeError('无效的幻灯片图像');
      return asset;
    });
    const { render, device } = this.driver;
    if (!render) throw new Error('请指定此文档中的图像资源 ID');
    const draw = () => render(page, () => this.project(id, { page }, signal), resource => this.asset(id, resource), signal);
    return device ? device.run(draw, signal) : draw();
  }
  discardSave(id: string, saveId: string): void {
    const live = this.live.get(id);
    if (live && this.publications.get(live)?.saveId === saveId) this.publications.delete(live);
  }
  saved(id: string, bytes: Uint8Array, saveId: string): void {
    const live = this.get(id);
    const pending = this.publications.get(live);
    if (!pending?.digest || pending.saveId !== saveId || !(bytes instanceof Uint8Array)
      || createHash('sha256').update(bytes).digest('hex') !== pending.digest) {
      throw Object.assign(new Error('保存回执已过期或不属于此文档'), { code: 'DOCUMENT_STALE_SAVE' });
    }
    this.publications.delete(live);
    live.native?.acceptSaved(pending.receipt);
    this.reviews.get(live)?.invalidate();
  }
  close(id: string): void {
    const value = this.live.get(id);
    if (value) this.reviews.get(value)?.invalidate();
    this.live.delete(id);
    this.opened.delete(id);
    value?.native?.close();
  }
  async release(): Promise<void> {
    await Promise.allSettled(this.opened.values());
    for (const id of this.live.keys()) this.close(id);
  }
}
