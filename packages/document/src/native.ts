import { documentFormat } from '@mokrew/contracts/file-format';
import type { DocumentAsset, DocumentEngine, DocumentFields, Format, OpenDocument } from '@mokrew/contracts/document-engine';

export type NativeSession = {
  assertEditable?(modifyPassword?: string): boolean | void;
  compare?(selector: DocumentFields, saved: boolean, other: NativeSession, signal: AbortSignal): unknown;
  preflight?(command: DocumentFields, options?: { signal?: AbortSignal; checkQuality?: boolean }): unknown;
  apply(command: DocumentFields): unknown;
  replay?(command: DocumentFields): unknown;
  undo(): boolean;
  redo(): boolean;
  serialize(): Uint8Array;
  serializeEncrypted?(options: DocumentFields): Promise<Uint8Array> | Uint8Array;
  readWorkbookPage?(request: DocumentFields): unknown;
  readWorkbookView?(request: DocumentFields): unknown;
  readPreviewResource?(id: string): DocumentAsset;
  preview?(options?: DocumentFields): unknown;
  projectionGuard?(request: DocumentFields): ((result: unknown) => void) | undefined;
  ast?(): { model?: unknown };
  acceptSaved(): void;
  close(): void;
};
interface LiveDocument { source: OpenDocument; native?: NativeSession }
export type FormatDriver = {
  open(source: OpenDocument, signal?: AbortSignal): Promise<NativeSession | undefined>;
  projection?(value: LiveDocument, request: DocumentFields, signal?: AbortSignal): Promise<unknown> | unknown;
  asset?(value: LiveDocument, resource: string, serialized: () => Promise<Uint8Array>): Promise<DocumentAsset | undefined>;
  render?(page: number, projection: () => Promise<unknown>, asset: (id: string) => Promise<DocumentAsset | undefined>, signal: AbortSignal): Promise<DocumentAsset>;
  originalIfUnchanged?: boolean;
};
export const resourceUrl = (_path: string, id: string): string => 'echo-resource:' + id;

export class NativeFormat implements DocumentEngine {
  private readonly opened = new Map<string, Promise<LiveDocument>>();

  constructor(readonly format: Format, private readonly driver: FormatDriver) {}
  probe(name: string, signature?: Uint8Array): boolean { return documentFormat(name, signature) === this.format }
  private async load({ modifyPassword, ...source }: OpenDocument, signal?: AbortSignal): Promise<LiveDocument> {
    // Cancellation belongs to this load, not the persisted document or its history.
    signal?.throwIfAborted();
    const native = await this.driver.open(source, signal);
    if (native) {
      try {
        signal?.throwIfAborted();
        if (this.format === 'pptx' && modifyPassword !== undefined) {
          if (!native.assertEditable) throw new Error('此演示文稿引擎不支持修改密码');
          native.assertEditable(modifyPassword);
        }
        if (source.history.length) native.assertEditable?.();
        for (let i = 0; i < source.history.length; i++) {
          if (i === source.cleanCursor) native.acceptSaved();
          const command = source.history[i]!;
          if (native.replay) native.replay(command);
          else native.apply(command);
        }
        if (source.history.length === source.cleanCursor) native.acceptSaved();
        for (let i = source.history.length; i > source.cursor; i--) native.undo();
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
  preflight(id: string, command: DocumentFields, signal?: AbortSignal, checkQuality?: boolean): unknown {
    const native = this.requireNative(id);
    if (!native.preflight) throw new Error('当前格式不支持命令预检。');
    native.assertEditable?.();
    return native.preflight(command, { signal, checkQuality });
  }
  apply(id: string, command: DocumentFields): unknown {
    const native = this.requireNative(id);
    native.assertEditable?.();
    return native.apply(command);
  }
  undo(id: string): boolean {
    const native = this.requireNative(id);
    native.assertEditable?.();
    return native.undo();
  }
  redo(id: string): boolean {
    const native = this.requireNative(id);
    native.assertEditable?.();
    return native.redo();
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
    const value = this.get(id);
    const verify = value.native?.projectionGuard?.(request);
    const result = this.driver.projection ? await this.driver.projection(value, request, signal)
      : value.native?.preview?.({ resourceUrlBuilder: resourceUrl });
    signal?.throwIfAborted();
    verify?.(result);
    return result;
  }
  async serialize(id: string, unchanged: boolean, options?: { password?: string }): Promise<Uint8Array> {
    const { source, native } = this.get(id);
    if (options?.password !== undefined) {
      if (!native?.serializeEncrypted) throw new Error('此文档不支持加密保存');
      return native.serializeEncrypted({ password: options.password });
    }
    if (unchanged && this.driver.originalIfUnchanged || !native) return source.bytes;
    if (source.password && native.serializeEncrypted) return native.serializeEncrypted({ password: source.password });
    return native.serialize();
  }
  asset(id: string, resource: string): Promise<DocumentAsset | undefined> {
    const value = this.get(id);
    return this.driver.asset
      ? this.driver.asset(value, resource, () => this.serialize(id, false))
      : Promise.resolve(value.native?.readPreviewResource?.(resource));
  }
  render(id: string, page: number, signal: AbortSignal): Promise<DocumentAsset> {
    if (this.format === 'pptx') return this.project(id, { view: 'pptx-agent-page', selector: { page } }, signal) as Promise<DocumentAsset>;
    if (!this.driver.render) throw new Error('请指定此文档中的图像资源 ID');
    return this.driver.render(page, () => this.project(id, { page }, signal), resource => this.asset(id, resource), signal);
  }
  saved(id: string): void { this.get(id).native?.acceptSaved() }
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
