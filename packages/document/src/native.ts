import { documentFormat } from '@mokrew/contracts/file-format';
import type { DocumentAsset, DocumentEngine, DocumentFields, Format, OpenDocument } from '@mokrew/contracts/document-engine';

export type NativeSession = {
  assertEditable?(modifyPassword?: string): boolean | void;
  apply(command: DocumentFields): unknown;
  replay?(command: DocumentFields): unknown;
  historyInfo?(): { undo: number; redo: number; discarded: number };
  undo(): boolean;
  redo(): boolean;
  serialize(): Uint8Array;
  serializeEncrypted?(options: DocumentFields): Promise<Uint8Array> | Uint8Array;
  readWorkbookPage?(request: DocumentFields): unknown;
  readWorkbookView?(request: DocumentFields): unknown;
  readWorkbookWindow?(request: DocumentFields, signal?: AbortSignal): Promise<unknown>;
  readPreviewResource?(id: string): DocumentAsset;
  preview?(options?: DocumentFields): unknown;
  ast?(): { model?: unknown };
  acceptSaved(expected?:unknown): void;
  restoreCleanCursor?():void;
  outputReceipt?():unknown;
  close(): void;
};
interface LiveDocument { source: OpenDocument; native?: NativeSession; deferredRedo?: number }
export type FormatDriver = {
  open(source: OpenDocument): Promise<NativeSession | undefined>;
  projection?(value: LiveDocument, request: DocumentFields, signal?: AbortSignal): Promise<unknown> | unknown;
  asset?(value: LiveDocument, resource: string, serialized: () => Promise<Uint8Array>): Promise<DocumentAsset | undefined>;
  render?(page: number, projection: () => Promise<unknown>, asset: (id: string) => Promise<DocumentAsset | undefined>, signal: AbortSignal): Promise<DocumentAsset>;
  originalIfUnchanged?: boolean;
};
export const resourceUrl = (_path: string, id: string): string => 'echo-resource:' + id;

export class NativeFormat implements DocumentEngine {
  // A concurrent export must never acknowledge a different output.
  private readonly receipts = new WeakMap<Uint8Array, {id:string, revision:unknown}>();
  private readonly opened = new Map<string, Promise<LiveDocument>>();

  constructor(readonly format: Format, private readonly driver: FormatDriver) {}
  probe(name: string, signature?: Uint8Array): boolean { return documentFormat(name, signature) === this.format }
  private async load({ modifyPassword, ...source }: OpenDocument): Promise<LiveDocument> {
    const native = await this.driver.open(source);
    if (native) {
      try {
        if (this.format === 'pptx' && modifyPassword !== undefined) {
          if (!native.assertEditable) throw new Error('此演示文稿引擎不支持修改密码');
          native.assertEditable(modifyPassword);
        }
        if (source.history.length) native.assertEditable?.();
        for (let i = 0; i < source.history.length; i++) {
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
          const prefix = await this.load({...source, history:source.history.slice(0,source.cursor)});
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
  async open(source: OpenDocument): Promise<void> {
    let pending = this.opened.get(source.id);
    if (!pending) { pending = this.load(source); this.opened.set(source.id, pending) }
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
  private get(id: string): LiveDocument {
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
  apply(id: string, command: DocumentFields): unknown {
    const native = this.requireNative(id);
    native.assertEditable?.();
    const result = native.apply(command);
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
    return native.undo();
  }
  redo(id: string): boolean {
    const native = this.requireNative(id);
    native.assertEditable?.();
    if (native.redo()) return true;
    const current=this.get(id);
    const index=current.deferredRedo;
    if(index===undefined || !native.replay || index>=current.source.history.length)return false;
    native.replay(current.source.history[index]!);
    current.deferredRedo=index+1;
    return true;
  }
  async project(id: string, request: DocumentFields, signal?: AbortSignal): Promise<unknown> {
    signal?.throwIfAborted();
    const value = this.get(id);
    const result = this.driver.projection ? await this.driver.projection(value, request, signal)
      : value.native?.preview?.({ resourceUrlBuilder: resourceUrl });
    signal?.throwIfAborted();
    return result;
  }
  async serialize(id: string, unchanged: boolean, options?: { password?: string }): Promise<Uint8Array> {
    const { source, native } = this.get(id);
    if (options?.password !== undefined && !native?.serializeEncrypted) throw new Error('此文档不支持加密保存');
    if (!native || options?.password === undefined && unchanged && this.driver.originalIfUnchanged) return source.bytes;
    const password = options?.password ?? source.password;
    const serialized = password !== undefined && native.serializeEncrypted
      ? native.serializeEncrypted({ password }) : native.serialize();
    const bytes = serialized instanceof Uint8Array ? serialized : await serialized;
    const revision = native.outputReceipt?.();
    if (revision) this.receipts.set(bytes, {id, revision});
    return bytes;
  }
  asset(id: string, resource: string): Promise<DocumentAsset | undefined> {
    const value = this.get(id);
    return this.driver.asset
      ? this.driver.asset(value, resource, () => this.serialize(id, false))
      : Promise.resolve(value.native?.readPreviewResource?.(resource));
  }
  render(id: string, page: number, signal: AbortSignal): Promise<DocumentAsset> {
    if (!this.driver.render) throw new Error('请指定此文档中的图像资源 ID');
    return this.driver.render(page, () => this.project(id, { page }, signal), resource => this.asset(id, resource), signal);
  }
  saved(id: string, output?: Uint8Array): void {
    const native = this.get(id).native;
    const receipt = output && this.receipts.get(output);
    if (output) this.receipts.delete(output);
    native?.acceptSaved(receipt?.id === id ? receipt.revision : undefined);
  }
  close(id: string): void {
    const value = this.live.get(id);
    this.live.delete(id);
    this.opened.delete(id);
    value?.native?.close();
  }
  async release(): Promise<void> {
    await Promise.allSettled(this.opened.values());
    for (const id of this.live.keys()) this.close(id);
  }
}
