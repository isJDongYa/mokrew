import { documentTarget } from '@mokrew/contracts/document-review';
import { CompatibilitySession, type CompatibilityAdapter } from './compatibility.js';
import type { TargetDecision } from '@mokrew/contracts/document-engine';
import { compatibilityProtocol, scopedReadProtocol, type DocumentReadAccess } from '@mokrew/contracts/document-engine';
export type { TargetDecision } from '@mokrew/contracts/document-engine';
export { resolveDecisions, type CompatibilityAdapter, type ReviewContext, type ReviewResult } from './compatibility.js';
import { createHash } from 'node:crypto';
import { documentFormat } from '@mokrew/contracts/file-format';
import type { DocumentTarget, DocumentCompileOptions, DocumentAsset, DocumentEngine, DocumentFields, Format, OpenDocument } from '@mokrew/contracts/document-engine';

import type { DocumentDevice } from './canvas/documentDevice.js';
export { DocumentDevice } from './canvas/documentDevice.js';

export type NativeSession = {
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
  serializeEncrypted?(options: DocumentFields): Promise<Uint8Array> | Uint8Array;
  readWorkbookPage?(request: DocumentFields): unknown;
  readWorkbookView?(request: DocumentFields): unknown;
  readWorkbookWindow?(request: DocumentFields, signal?: AbortSignal): Promise<unknown>;
  readPreviewResource?(id: string): DocumentAsset;
  preview?(options?: DocumentFields): unknown;
  projectionGuard?(request: DocumentFields): ((result: unknown) => void) | undefined;
  ast?(): { model?: unknown };
  acceptSaved(expected?:unknown): void;
  restoreCleanCursor?():void;
  outputReceipt?(bytes: Uint8Array):unknown;
  close(): void;
};
interface LiveDocument { source: OpenDocument; native?: NativeSession; deferredRedo?: number }
export type FormatDriver = {
  compatibility?: CompatibilityAdapter;
  /** Opt in only after both the AST projection and diagnostic views enforce access. */
  scopedReads?: true;
  device?: DocumentDevice;
  policy?(target: Readonly<DocumentTarget>): readonly TargetDecision[];
  open(source: OpenDocument, signal?: AbortSignal): Promise<NativeSession | undefined>;
  projection?(value: LiveDocument, request: DocumentFields, signal?: AbortSignal): Promise<unknown> | unknown;
  asset?(value: LiveDocument, resource: string, serialized: () => Promise<Uint8Array>): Promise<DocumentAsset | undefined>;
  render?(page: number, projection: () => Promise<unknown>, asset: (id: string) => Promise<DocumentAsset | undefined>, signal: AbortSignal): Promise<DocumentAsset>;
  originalIfUnchanged?: boolean;
};
export const resourceUrl = (_path: string, id: string): string => 'echo-resource:' + id;

export class NativeFormat implements DocumentEngine {
  // A concurrent export must never acknowledge a different output.
  private readonly receipts = new WeakMap<Uint8Array, {id:string, revision:unknown}>();
  private readonly reviews = new WeakMap<LiveDocument,CompatibilitySession>();
  private readonly opened = new Map<string, Promise<LiveDocument>>();

  constructor(readonly format: Format, private readonly driver: FormatDriver) {}
  probe(name: string, signature?: Uint8Array): boolean { return documentFormat(name, signature) === this.format }
  private async load({ modifyPassword, signal: sourceSignal, ...source }: OpenDocument, signal = sourceSignal): Promise<LiveDocument> {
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
          if (i === source.cleanCursor) (native.restoreCleanCursor ?? native.acceptSaved).call(native);
          const command = source.history[i]!;
          if (native.replay) native.replay(command);
          else native.apply(command);
        }
        if (source.history.length === source.cleanCursor) (native.restoreCleanCursor ?? native.acceptSaved).call(native);
        // Older journals can contain a redo tail larger than the live XLSX
        // undo budget. Never silently reopen at a later position. Restore
        // the prefix, then replay one journal record per explicit redo.
        if (this.format==='xlsx' && native.historyInfo && native.replay && source.cursor>=0 &&
            native.historyInfo().undo < source.history.length - source.cursor) {
          native.close();
          const prefix = await this.load({...source, history:source.history.slice(0,source.cursor)}, signal);
          return {source, native:prefix.native, deferredRedo:source.cursor};
        }
        for (let i = source.history.length; i > source.cursor; i--) {
          if (!native.undo() && this.format==='xlsx')
            throw new Error('XLSX journal cannot restore the requested position');
        }
      } catch (error) { native.close(); throw error }
    }
    return { source, native };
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
  private readonly live = new Map<string, LiveDocument>();
  protected get(id: string): LiveDocument {
    const value = this.live.get(id);
    if (!value) throw new Error('格式引擎中文档未打开');
    return value;
  }
  private requireNative(id: string): NativeSession {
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
    return native.preflight(command, { signal, checkQuality });
  }
  apply(id: string, command: DocumentFields, context?: { signal?: AbortSignal; typingGroup?: string; mergeTyping?: boolean; wordParagraphUpdate?: boolean; typingCount?: number }): unknown {
    const native = this.requireNative(id);
    native.assertEditable?.();
    this.reviews.get(this.get(id))?.invalidate();
    const result = this.format === 'docx' ? native.apply(command, context) : this.format==='pdf' && native.applyDerived ? native.applyDerived(command) : native.apply(command);
    if (this.format==='xlsx' && result && typeof result==='object' && 'changed' in result && result.changed)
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
    native.replay(current.source.history[index]!);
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
      const grant=request.access as DocumentReadAccess | undefined;
      const query=request.query as DocumentFields | undefined;
      if (!this.driver.scopedReads || request.protocol!==scopedReadProtocol || !grant ||
          typeof grant.id!=='string' || !grant.id.trim() || !Array.isArray(grant.scopes) ||
          !grant.scopes.length || grant.scopes.some(s=>typeof s!=='string' || !s.trim()) ||
          typeof request.nonce!=='string' || !request.nonce || !query ||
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
  private readonly publishing = new WeakMap<LiveDocument,object>();
  private readonly publications = new WeakMap<LiveDocument, { saveId: string; digest: string; receipt?: unknown }>();
  async serialize(id: string, unchanged: boolean, options?: DocumentCompileOptions): Promise<Uint8Array> {
    const live = this.get(id);
    options?.signal?.throwIfAborted();
    if (options?.copy) {
      const session=this.reviews.get(live);
      if (!session || options.saveId!==undefined || options.password!==undefined || live.source.isolatedRead)
        throw Object.assign(new Error('副本确认无效，请重新检查'),{code:'DOCUMENT_STALE_REVIEW'});
      return session.compile(options.copy,this.driver.compatibility,options.signal);
    }
    const attempt=options?.saveId ? {} : undefined;
    if (attempt) {
      if (live.native) this.driver.compatibility?.checkSave?.(live.native);
      this.publishing.set(live,attempt);
      this.publications.delete(live);
    }
    const output = await this.compile(id, unchanged, options);
    options?.signal?.throwIfAborted();
    if (this.live.get(id) !== live) throw new Error('文档会话已关闭或已重新打开，请重新编译');
    if (options?.saveId) {
      if (this.publishing.get(live)!==attempt)
        throw Object.assign(new Error('当前文档已变更，请重新保存'),{code:'DOCUMENT_STALE_SAVE'});
      const digest = createHash('sha256').update(output).digest('hex');
      this.publications.set(live, { saveId: options.saveId, digest, receipt: this.receipts.get(output)?.revision });
    }
    return output;
  }
  private async compile(id: string, unchanged: boolean, options?: DocumentCompileOptions): Promise<Uint8Array> {
    const { source, native } = this.get(id);
    if (options?.password !== undefined && !native?.serializeEncrypted) throw new Error('此文档不支持加密保存');
    if (!native) return source.bytes;
    if (options?.password === undefined && unchanged && this.driver.originalIfUnchanged) {
      if (options?.saveId) {
        const revision=native.outputReceipt?.(source.bytes);
        if (revision!==undefined) this.receipts.set(source.bytes,{id,revision});
      }
      return source.bytes;
    }
    const password = options?.password ?? source.password;
    const serialized = options?.saveId && native.serializeForSave ? native.serializeForSave(password,options.signal)
      : password !== undefined && native.serializeEncrypted ? native.serializeEncrypted({ password }) : native.serialize();
    const bytes = serialized instanceof Uint8Array ? serialized : await serialized;
    const revision = native.outputReceipt?.(bytes);
    if (revision!==undefined) this.receipts.set(bytes, {id, revision});
    return bytes;
  }
  asset(id: string, resource: string): Promise<DocumentAsset | undefined> {
    const value = this.get(id);
    return this.driver.asset
      ? this.driver.asset(value, resource, () => this.serialize(id, false))
      : Promise.resolve(value.native?.readPreviewResource?.(resource));
  }
  render(id: string, page: number, signal: AbortSignal): Promise<DocumentAsset> {
    if (this.format === 'pptx') return this.project(id, { view: 'pptx-agent-page', selector: { page } }, signal) as Promise<DocumentAsset>;
    const { render, device } = this.driver;
    if (!render) throw new Error('请指定此文档中的图像资源 ID');
    const draw = () => render(page, () => this.project(id, { page }, signal), resource => this.asset(id, resource), signal);
    return device ? device.run(draw, signal) : draw();
  }
  saved(id: string, legacy?: Uint8Array | number, saveId?: string): void {
    const live = this.get(id);
    const publication = this.publications.get(live);
    // The bridge may clone the bytes. Validate them before consuming the pending
    // publication so that a mismatched callback cannot block a subsequent valid one.
    const supplied = legacy instanceof Uint8Array ? legacy : undefined;
    // A binding that has negotiated tagged saves cannot later be marked
    // clean by an untagged preview, even during compilation or after a retry.
    if ((this.publishing.has(live) && !publication) || publication?.saveId !== saveId ||
        (publication && supplied && createHash('sha256').update(supplied).digest('hex') !== publication.digest)) {
      throw Object.assign(new Error('保存回执已过期或不属于此文档'), { code: 'DOCUMENT_STALE_SAVE' });
    }
    const prior = supplied && this.receipts.get(supplied);
    live.native?.acceptSaved(this.format === 'pdf' && typeof legacy === 'number' ? legacy : saveId !== undefined ? publication?.receipt : prior?.id === id ? prior.revision : undefined);
    this.reviews.get(live)?.invalidate();
    this.publications.delete(live);
    if (supplied) this.receipts.delete(supplied);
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
