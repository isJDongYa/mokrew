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
import { setOptionalField, omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import type { Workspaces } from '@mokrew/contracts/catalog';
import type { Operations } from '@mokrew/contracts/operations';
import { Readable } from 'node:stream';
import { createHash, randomUUID } from 'node:crypto';
import { basename, dirname, isAbsolute, join } from 'node:path';
import { readTextPage, TextFileReader, utf8Prefix } from '@mokrew/contracts/file-text';
import type { Store } from '@mokrew/storage';
import type { Resource, State } from '@mokrew/contracts/schema';
import type { ResourceAccessCheck, PreparedTool, ToolContext } from '@mokrew/contracts/tool';
import { inside } from '@mokrew/contracts/tool';
import { inlineToolResultBytes, optionalString, string, toolResultMime, toolResultPreviewBytes } from '@mokrew/contracts/schema';

import { documentFormat } from '@mokrew/contracts/file-format';
import { mimeOf } from '@mokrew/contracts/mime';

export interface ResourceScope { workspaceId?: string; sessionId?: string; resourceLifetime?:AbortSignal; accessCheck?:ResourceAccessCheck }
export interface CapturedText { text: string; bytes: number; resource?: Resource }
export interface TextCapture {
  write(chunk: Buffer): void;
  finish(): CapturedText;
  discard(): void;
}
const capturedTextMime = 'text/plain; charset=utf-8';

export class Resources {
  private readonly textFiles: TextFileReader;
  private readonly transientResources=new Map<string,{asset:Resource;bytes:Buffer;clear:()=>void;detail?:ResourceAccessCheck}>();
  private transientBytes=0;
  constructor(readonly store: Store, private readonly files: FileEnvironment,
    private readonly workspaces: Pick<Workspaces, 'workspace' | 'matchesRestored'>,
    private readonly explicitlyShared: (id: string, sessionId: string) => boolean) {
    this.textFiles = new TextFileReader(files,(_path,bytes)=>{
      if(documentFormat('',bytes)==='pdf') throw new Error('请通过 document_open 和 document_read 读取 PDF 附件。');
    });
  }

  snapshot() { return { resources: this.store.read().resources, fileMoves: this.store.read().fileMoves ?? [] } }
  upload(args: Record<string, unknown>) {
    const name = string(args.name, '文件名');
    if (typeof args.base64 !== 'string') throw new Error('附件需要字节内容');
    const workspace = optionalString(args.workspace, '工作区');
    const asset = this.create(name, Buffer.from(args.base64, 'base64'), { ...(workspace && { workspaceId: this.workspaces.workspace(workspace).id }) },
      mimeOf(name), undefined, { mediaOrigin: 'reference' });
    return this.describe(asset.id);
  }
  importFile(args: Record<string, unknown>) {
    const choice = string(args.path, '文件路径');
    if (!isAbsolute(choice)) throw new Error('附件需要绝对文件路径');
    const path = this.files.realpathSync(choice);
    if (inside(this.store.directory, path)) throw new Error('运行端数据目录使用专用的访问动作');
    const workspace = optionalString(args.workspace, '工作区');
    const scope = { ...(workspace ? { workspaceId: this.workspaces.workspace(workspace).id } : {}) };
    return this.describe(this.addPath(path, scope).id);
  }
  stream(id: string, signal: AbortSignal, range?: string) {
    const asset = this.get(id);
    const transient=this.transientResources.get(id);
    if(transient) {
      signal.throwIfAborted();
      return {asset,size:transient.bytes.length,body:Readable.from([Buffer.from(transient.bytes)],{signal})};
    }
    const path = this.store.resourceFile(asset.file);
    const size = this.files.statSync(path).size;
    if (!range) return { asset, size, body: this.files.createReadStream(path, { signal }) };
    const match = /^bytes=(\d*)-(\d*)$/iu.exec(range);
    const start = match?.[1] ? Number(match[1]) : Math.max(0, size - Number(match?.[2]));
    const end = match?.[1] && match[2] ? Math.min(size - 1, Number(match[2])) : size - 1;
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start > end || start >= size) return { asset, size };
    return { asset, size, start, end, body: this.files.createReadStream(path, { start, end, signal }) };
  }

  create(name: string, bytes: Uint8Array, scope: ResourceScope = {}, mime = mimeOf(name), sourcePath?: string,
    options?: Pick<Resource, 'mediaOrigin' | 'duration'> | 'pptx-ast-detail' | { pptxImage: string }): Resource {
    const reuse = typeof options === 'string' || options && 'pptxImage' in options ? options : undefined;
    const media = typeof options === 'object' && !('pptxImage' in options) ? options : undefined;
    const id = randomUUID();
    if (documentFormat(name,bytes)==='pdf') mime='application/pdf';
    const lifetime=scope.resourceLifetime ?? (scope.accessCheck ? AbortSignal.timeout(30*60_000) : undefined);
    if(lifetime) {
      lifetime.throwIfAborted();
      const budget=64*1024*1024;
      if(bytes.byteLength>budget) throw new Error('内容超出临时资源上限。');
      while(this.transientResources.size>=32 || this.transientBytes+bytes.byteLength>budget) {
        const oldest=this.transientResources.values().next();
        if (oldest.done) throw new Error('临时资源用量不一致。');
        oldest.value.clear();
      }
      const {workspaceId,sessionId}=scope;
      const asset:Resource=omitUndefined({id,name:basename(name),mime,file:'memory-'+id,workspaceId,sessionId});
      const buffer=Buffer.from(bytes);
      const clear=()=>{
        if(!this.transientResources.delete(id)) return;
        this.transientBytes-=buffer.length;
        buffer.fill(0);
        lifetime.removeEventListener('abort',clear);
      };
      this.transientResources.set(id,{asset,bytes:buffer,clear,...optionalField('detail', scope.accessCheck)});
      this.transientBytes+=buffer.length;
      lifetime.addEventListener('abort',clear,{once:true});
      return asset;
    }
    const key = createHash('sha256').update(bytes).digest('hex');
    const asset: Resource = { id, name: basename(name), mime, file: key, ...(sourcePath !== undefined && { sourcePath }), ...optionalField('workspaceId', scope.workspaceId), ...optionalField('sessionId', scope.sessionId), ...media,
      ...(media ? { size: bytes.byteLength } : {}) };
    const file = this.store.resourceFile(key);
    if (!this.files.existsSync(file)) {
      this.files.mkdirSync(dirname(file), { recursive: true, mode: 0o700 });
      this.files.atomicWrite(file, bytes);
    } else if (!sourcePath && scope.workspaceId && scope.sessionId &&
        (reuse === 'pptx-ast-detail' && mime === toolResultMime ||
          typeof reuse === 'object' && typeof reuse?.pptxImage === 'string' && mime.startsWith('image/'))) {
      // Details contain the full authorized AST reply. Live images must
      // match the resource ID issued for this document and snapshot too.
      // Never accept merely restored or explicitly shared access.
      const stat = this.files.statSync(file);
      if (!stat.isFile() || stat.size !== bytes.byteLength ||
          this.files.realpathSync(file) !== join(this.files.realpathSync(dirname(file)), key) ||
          !this.files.readFileSync(file).equals(bytes)) {
        throw new Error('PPTX 工具结果资源校验失败。');
      }
      const existing = this.store.read().resources.find(item => item.file === key && item.name === asset.name &&
        item.mime === mime && !item.sourcePath && item.sessionId === scope.sessionId && item.workspaceId === scope.workspaceId &&
        (reuse === 'pptx-ast-detail' || (reuse.pptxImage !== '' && item.id === reuse.pptxImage)));
      if (existing) return existing;
    }
    return this.register(asset);
  }
  private register(asset: Resource): Resource {
    try {
      return this.store.write(next => { next.resources.push(asset); return asset });
    } catch (error) {
      if (!this.store.read().resources.some(item => item.file === asset.file)) this.files.unlinkSync(this.store.resourceFile(asset.file));
      throw error;
    }
  }
  capture(name: string, scope: ResourceScope): TextCapture {
    const id = randomUUID();
    const partial = this.store.resourceFile(id) + '.part';
    const hash = createHash('sha256');
    const chunks: Buffer[] = [];
    const preview: Buffer[] = [];
    let previewBytes = 0;
    let bytes = 0;
    let spilled = false;
    const discard = () => { if (this.files.existsSync(partial)) this.files.unlinkSync(partial) };
    return {
      write: chunk => {
        hash.update(chunk);
        const total = bytes + chunk.length;
        if (!spilled && total < inlineToolResultBytes) chunks.push(chunk);
        else {
          if (!spilled) {
            this.files.mkdirSync(dirname(partial), { recursive: true, mode: 0o700 });
            for (const saved of chunks) this.files.appendFileSync(partial, saved, { mode: 0o600 });
            chunks.length = 0;
            spilled = true;
          }
          this.files.appendFileSync(partial, chunk, { mode: 0o600 });
        }
        bytes = total;
        const head = chunk.subarray(0, toolResultPreviewBytes - previewBytes);
        if (head.length) { preview.push(head); previewBytes += head.length }
      },
      finish: () => {
        if (!spilled) return { text: Buffer.concat(chunks).toString('utf8'), bytes };
        this.files.appendFileSync(partial, '', { flush: true });
        const key = hash.digest('hex');
        const file = this.store.resourceFile(key);
        if (this.files.existsSync(file)) discard();
        else {
          this.files.mkdirSync(dirname(file), { recursive: true, mode: 0o700 });
          this.files.renameSync(partial, file);
        }
        const resource = this.register({ id, file: key, name: basename(name), mime: capturedTextMime, ...scope });
        return { text: utf8Prefix(Buffer.concat(preview)), bytes, resource };
      },
      discard,
    };
  }
  private addPath(path: string, scope: ResourceScope): Resource {
    if (!this.files.statSync(path).isFile()) throw new Error('附件必须为文件');
    return this.create(basename(path), this.files.readFileSync(path), scope, mimeOf(path), path, { mediaOrigin: 'reference' });
  }
  movedIn(state: State, from: string, to: string, project: (path?: string) => string | undefined): void {
    for (const asset of state.resources) setOptionalField(asset, 'sourcePath', project(asset.sourcePath));
    (state.fileMoves ??= []).push({ revision: state.revision + 1, from, to });
  }
  get(id: string, scope?: ResourceScope, context?: ToolContext): Resource {
    const transient=this.transientResources.get(id);
    const asset = transient?.asset ?? this.store.read().resources.find(item => item.id === id);
    if (!asset) throw new Error('找不到资源 ' + id);
    const otherWorkspace = scope && asset.workspaceId && asset.workspaceId !== scope.workspaceId
      && !this.workspaces.matchesRestored(scope.workspaceId, asset.workspaceId);
    const otherSession = scope && asset.sessionId && asset.sessionId !== scope.sessionId;
    if ((otherWorkspace || otherSession) && (transient || !(scope?.sessionId && this.explicitlyShared(id, scope.sessionId)))) {
      throw new Error('资源不在此会话的访问范围');
    }
    transient?.detail?.(context);
    return asset;
  }
  prepareRead(args: Record<string, unknown>, context: ToolContext): PreparedTool {
    const id = string(args.resource, '资源 ID');
    const scope = { ...optionalField('workspaceId', context.session.workspaceId), sessionId: context.session.id };
    const source=this.get(id, scope, context);
    if(source.mime==='application/pdf' || documentFormat(source.name)==='pdf') {
      throw new Error('请通过 document_open 和 document_read 读取 PDF 附件。');
    }
    const transient=this.transientResources.get(id);
    if(transient?.detail) return {
      canRetry:true,
      execute:async()=>{
        context.signal.throwIfAborted();
        this.get(id,scope,context);
        const result=await readTextPage(transient.bytes,transient.bytes.length,id,args,context.signal);
        context.signal.throwIfAborted();
        this.get(id,scope,context);
        return {ok:true,...result,resources:[id]};
      },
    };
    if(transient) throw new Error('临时资源没有可读取的本地路径。');
    return {
      canRetry: true,
      execute: async () => {
        context.signal.throwIfAborted();
        const asset = this.get(id, scope);
        // Attachments go through the same AST policy as path-based file_read.
        if (documentFormat(asset.name)==='docx') throw new Error('请用 document_open 打开 Word 附件，再用 document_read 读取当前 AST。');
        const path = this.store.resourceFile(asset.file);
        const encoding = optionalString(args.encoding, '编码');
        const utf8 = encoding === undefined && (asset.mime === capturedTextMime || asset.mime === toolResultMime);
        const { signal } = context;
        const { text, page } = utf8
          ? await readTextPage(start => this.files.createReadStream(path, { start, signal }), this.files.statSync(path).size, id, args, signal)
          : await this.textFiles.read(path, args, encoding, signal);
        return { ok: true, text, page, resources: [id] };
      },
    };
  }
  bytes(id: string, scope?: ResourceScope): Buffer {
    const asset = this.get(id, scope);
    const transient=this.transientResources.get(id);
    if(transient) return Buffer.from(transient.bytes);
    return this.files.readFileSync(this.store.resourceFile(asset.file));
  }
  describe(id: string): Resource & { path: string } {
    const asset = this.get(id);
    if(this.transientResources.has(id)) throw new Error('临时资源没有本地路径。');
    return { ...asset, path: this.store.resourceFile(asset.file) };
  }
}

export const resourceOperations = {
  'resource.upload': (owner, args) => owner.upload(args),
  'resource.import': (owner, args) => owner.importFile(args),
  'resource.describe': (owner, args) => owner.describe(string(args.id, '资源 ID')),
} satisfies Operations<Resources>;
