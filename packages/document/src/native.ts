import { createHash } from 'node:crypto';
import { documentFormat } from '@mokrew/contracts/file-format';
import type { DocumentTarget, DocumentCompileOptions, DocumentAsset, DocumentEngine, DocumentFields, Format, OpenDocument } from '@mokrew/contracts/document-engine';

import type { DocumentDevice } from './canvas/documentDevice.js';
export { DocumentDevice } from './canvas/documentDevice.js';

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
export type TargetDecision = Readonly<{
  rule: string; behavior: string; basis: 'standard' | 'document' | 'observed' | 'local'; evidence?: string;
}>;

export function documentTarget(input: unknown): Readonly<DocumentTarget> {
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw new TypeError('缺少文档目标');
  const fields = input as DocumentFields;
  const text = (key: string) => {
    const value = fields[key];
    if (typeof value !== 'string' || !value.trim() || value.length > 512) throw new TypeError('文档目标参数无效 ' + key);
    return value.trim();
  };
  const purpose = fields.purpose;
  if (purpose !== 'print' && purpose !== 'display' && purpose !== 'compatible-copy') throw new TypeError('文档目标用途无效');
  return Object.freeze({ product: text('product'), version: text('version'), platform: text('platform'),
    language: text('language'), fonts: text('fonts'), purpose });
}

export type FormatDriver = {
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
  private readonly publications = new WeakMap<LiveDocument, { saveId: string; digest: string; receipt?: unknown }>();
  async serialize(id: string, unchanged: boolean, options?: DocumentCompileOptions): Promise<Uint8Array> {
    const live = this.get(id);
    const output = await this.compile(id, unchanged, options);
    if (this.get(id) !== live) throw new Error('文档已重新打开，请重新编译');
    if (options?.saveId) {
      const digest = createHash('sha256').update(output).digest('hex');
      this.publications.set(live, { saveId: options.saveId, digest });
    }
    return output;
  }
  private async compile(id: string, unchanged: boolean, options?: DocumentCompileOptions): Promise<Uint8Array> {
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
    if (publication?.saveId !== saveId ||
        (publication && supplied && createHash('sha256').update(supplied).digest('hex') !== publication.digest)) {
      throw Object.assign(new Error('保存回执已过期或不属于此文档'), { code: 'DOCUMENT_STALE_SAVE' });
    }
    this.publications.delete(live);
    live.native?.acceptSaved();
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
