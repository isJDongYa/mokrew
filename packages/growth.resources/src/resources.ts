import type { FileEnvironment } from '@mokrew/contracts/environment';
import type { Workspaces } from '@mokrew/contracts/catalog';
import type { Operations } from '@mokrew/contracts/operations';
import { randomUUID } from 'node:crypto';
import { basename, dirname, isAbsolute } from 'node:path';
import { decoded, positive } from '@mokrew/contracts/file-text';
import type { Store } from '@mokrew/storage';
import type { Resource, State } from '@mokrew/contracts/schema';
import type { PreparedTool, ToolContext } from '@mokrew/contracts/tool';
import { inside } from '@mokrew/contracts/tool';
import { optionalString, string } from '@mokrew/contracts/schema';

import { mimeOf } from '@mokrew/contracts/mime';

export interface ResourceScope { workspaceId?: string; sessionId?: string }

export class Resources {
  constructor(readonly store: Store, private readonly files: FileEnvironment,
    private readonly workspaces: Pick<Workspaces, 'workspace' | 'matchesRestored'>,
    private readonly explicitlyShared: (id: string, sessionId: string) => boolean) {}

  snapshot() { return { resources: this.store.read().resources, fileMoves: this.store.read().fileMoves ?? [] } }
  upload(args: Record<string, unknown>) {
    const name = string(args.name, '文件名');
    if (typeof args.base64 !== 'string') throw new Error('附件需要字节内容');
    const workspace = optionalString(args.workspace, '工作区');
    const asset = this.create(name, Buffer.from(args.base64, 'base64'), { workspaceId: workspace ? this.workspaces.workspace(workspace).id : undefined });
    return this.describe(asset.id);
  }
  importFile(args: Record<string, unknown>) {
    const choice = string(args.path, '文件路径');
    if (!isAbsolute(choice)) throw new Error('附件需要绝对文件路径');
    const path = this.files.realpathSync(choice);
    if (inside(this.store.directory, path)) throw new Error('运行端数据目录使用专用的访问动作');
    const workspace = optionalString(args.workspace, '工作区');
    const scope = { workspaceId: workspace ? this.workspaces.workspace(workspace).id : undefined };
    return this.describe(this.addPath(path, scope).id);
  }
  stream(id: string, signal: AbortSignal) {
    const asset = this.get(id);
    const path = this.store.resourceFile(asset.file);
    return { asset, size: this.files.statSync(path).size, body: this.files.createReadStream(path, { signal }) };
  }

  create(name: string, bytes: Uint8Array, scope: ResourceScope = {}, mime = mimeOf(name), sourcePath?: string): Resource {
    const id = randomUUID();
    const asset: Resource = { id, name: basename(name), mime, file: id, sourcePath, ...scope };
    const file = this.store.resourceFile(id);
    this.files.mkdirSync(dirname(file), { recursive: true, mode: 0o700 });
    this.files.atomicWrite(file, bytes);
    try {
      return this.store.write(next => { next.resources.push(asset); return asset });
    } catch (error) {
      this.files.unlinkSync(file);
      throw error;
    }
  }
  addPath(path: string, scope: ResourceScope = {}): Resource {
    if (!this.files.statSync(path).isFile()) throw new Error('附件必须为文件');
    return this.create(basename(path), this.files.readFileSync(path), scope, mimeOf(path), path);
  }
  movedIn(state: State, from: string, to: string, project: (path?: string) => string | undefined): void {
    for (const asset of state.resources) asset.sourcePath = project(asset.sourcePath);
    (state.fileMoves ??= []).push({ revision: state.revision + 1, from, to });
  }
  get(id: string, scope?: ResourceScope): Resource {
    const asset = this.store.read().resources.find(item => item.id === id);
    if (!asset) throw new Error('找不到资源 ' + id);
    const otherWorkspace = scope && asset.workspaceId && asset.workspaceId !== scope.workspaceId
      && !this.workspaces.matchesRestored(scope.workspaceId, asset.workspaceId);
    const otherSession = scope && asset.sessionId && asset.sessionId !== scope.sessionId;
    if ((otherWorkspace || otherSession) && !(scope?.sessionId && this.explicitlyShared(id, scope.sessionId))) {
      throw new Error('资源不在此会话的访问范围');
    }
    return asset;
  }
  prepareRead(args: Record<string, unknown>, context: ToolContext): PreparedTool {
    const id = string(args.id, '资源 ID');
    const scope = { workspaceId: context.session.workspaceId, sessionId: context.session.id };
    this.get(id, scope);
    const from = positive(args.from, 1, '起始行');
    const count = positive(args.lines, 250, '行数');
    return {
      canRetry: true,
      execute: () => {
        context.signal.throwIfAborted();
        const body = decoded(this.bytes(id, scope)).text;
        return { ok: true, text: body.split(/\r\n|\r|\n/).slice(from - 1, from + count - 1).join('\n'), resources: [id] };
      },
    };
  }
  bytes(id: string, scope?: ResourceScope): Buffer {
    const asset = this.get(id, scope);
    return this.files.readFileSync(this.store.resourceFile(asset.file));
  }
  describe(id: string): Resource & { path: string } {
    const asset = this.get(id);
    return { ...asset, path: this.store.resourceFile(asset.file) };
  }
}

export const resourceOperations = {
  'resource.upload': (owner, args) => owner.upload(args),
  'resource.import': (owner, args) => owner.importFile(args),
  'resource.describe': (owner, args) => owner.describe(string(args.id, '资源 ID')),
} satisfies Operations<Resources>;
