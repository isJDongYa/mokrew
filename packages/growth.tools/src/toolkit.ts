import type { FileEnvironment } from '@mokrew/contracts/environment';
import { basename, dirname, isAbsolute, join, resolve } from 'node:path';
import type { Catalog } from '@mokrew/contracts/catalog';
import type { Operations } from '@mokrew/contracts/operations';
import { utf8Prefix } from '@mokrew/contracts/file-text';
import type { Resources } from '@mokrew/growth.resources/resources';
import type { ApprovalTarget, PermissionMode, Session, ToolDescription, ToolResult, Workspace } from '@mokrew/contracts/schema';
import { inlineToolResultBytes, now, record, sessionPermissionMode, string, toolResultMime, toolResultPreviewBytes } from '@mokrew/contracts/schema';
import type { Store } from '@mokrew/storage';
import { digest } from '@mokrew/trait';

import type { PreparedTool, Tool, ToolAvailability, ToolContext } from '@mokrew/contracts/tool';
import type { EntryName } from '@mokrew/contracts/entries';
import { inside, validateToolInput } from '@mokrew/contracts/tool';

type Args = Record<string, unknown>;
type EditorAccess = { mode: 'read' | 'write'; source?: string; workspaceOnly?: boolean; recursive?: boolean };

export const toolOperations = {
  'tool.invoke': (owner, args, signal) => owner.invoke(args, signal),
  'tool.catalog': (owner, args, signal) => owner.catalogEntries(args, signal),
} satisfies Operations<ToolKit>;
function canonical(path: string, files: Pick<FileEnvironment, 'realpathSync'>): string {
  try {
    return files.realpathSync(path);
  } catch (error) {
    if (!error || typeof error !== 'object' || !('code' in error) || error.code !== 'ENOENT') throw error;
    const parent = dirname(path);
    if (parent === path) throw error;
    return join(canonical(parent, files), basename(path));
  }
}

export class ToolKit {
  private readonly tools = new Map<string, Tool>();
  onOutput?: (context: ToolContext, channel: 'stdout' | 'stderr', chunk: Buffer) => void;

  constructor(private readonly store: Store, readonly catalog: Pick<Catalog, 'workspace'>,
    readonly resources: Pick<Resources, 'create' | 'capture'>,
    private readonly files: FileEnvironment,
    private readonly buildContext: (args: Args, signal: AbortSignal) => ToolContext,
    private readonly libraryEditorRoot?: (path: string, recursive?: boolean) => { root: string; readOnly: boolean } | undefined) {}

  private workspace(context: ToolContext): Workspace | undefined {
    return context.session.workspaceId ? this.catalog.workspace(context.session.workspaceId) : undefined;
  }
  get directory(): string { return this.store.directory }
  async invoke(args: Args, signal: AbortSignal) {
    const name = string(args.name, '工具名称');
    if (args.decision === 'deny') return { ok: false, text: '操作已取消' };
    const context = this.buildContext(args, signal);
    const planned = await this.prepare(name, record(args.input ?? {}), context);
    return planned.execute();
  }
  scope(context: ToolContext): { workspaceId?: string; sessionId: string } {
    return { workspaceId: context.session.workspaceId, sessionId: context.session.id };
  }
  path(context: ToolContext, input: unknown, access?: EditorAccess): string {
    const value = string(input, '路径');
    const root = this.workspace(context)?.path;
    if (!root && !isAbsolute(value)) throw new Error('当前会话需要可用的工作区目录或绝对路径');
    const path = canonical(isAbsolute(value) ? resolve(value) : resolve(root!, value), this.files);
    const library = access && this.libraryEditorRoot?.(path, access.recursive);
    if (library?.readOnly && access?.mode === 'write') throw new Error('内置技能和提示词以只读方式打开。');
    if (access && context.callId === undefined && this.libraryEditorRoot) {
      const source = access.source && this.libraryEditorRoot(access.source);
      if (source && source.root !== library?.root) throw new Error('相对资源须位于同一个包中。');
      if (library && (!access.workspaceOnly || source)) return path;
    }
    if (inside(this.directory, path)) throw new Error('运行端数据目录使用专用的访问动作');
    if (access?.workspaceOnly && (!root || !inside(this.files.realpathSync(root), path))) {
      throw new Error('自动预览只能读取工作区内的文件');
    }
    return path;
  }
  plan(context: ToolContext, readOnly: boolean, execute: PreparedTool['execute'], approvalTargets?: ApprovalTarget[]): PreparedTool {
    return {
      canRetry: readOnly,
      readOnly,
      approvalTargets,
      execute: () => { context.signal.throwIfAborted(); return execute() },
    };
  }
  setOutput(handler: ToolKit['onOutput']): void { this.onOutput = handler }
  output(context: ToolContext, channel: 'stdout' | 'stderr', chunk: Buffer): void { this.onOutput?.(context, channel, chunk) }
  capture(context: ToolContext, name: string) { return this.resources.capture(name, this.scope(context)) }
  register(value: Tool): void {
    if (this.tools.has(value.name)) throw new Error('重复的工具 ' + value.name);
    this.tools.set(value.name, value);
  }
  available(mode: PermissionMode = 'full', session?: Pick<Session, 'id' | 'parentId'>, entry?: EntryName): ToolDescription[] {
    return this.visibleTools(mode, { session, entry })
      .map(({ name, description, parameters }) => ({ name, description, parameters }));
  }
  private visibleTools(mode: PermissionMode, context: ToolAvailability): Tool[] {
    return [...this.tools.values()].filter(item => (mode !== 'read-only' || item.readOnly === true || item.readOnly === 'per-call') &&
      !(context.session?.parentId && item.rootSessionOnly) && item.enabled?.(context) !== false);
  }
  catalogEntries(args: Args, signal: AbortSignal) {
    const context = this.buildContext(args, signal);
    const { session } = context;
    const mode = args.session ? sessionPermissionMode(session) : 'full';
    return this.visibleTools(mode, context).map(({ name, description, parameters, readOnly }) =>
      ({ name, description, parameters, readOnly: readOnly === true }));
  }
  async prepare(name: string, args: Args, context: ToolContext): Promise<PreparedTool & { readOnly: boolean }> {
    const value = this.tools.get(name);
    if (!value || value.enabled?.(context) === false || (value.rootSessionOnly && context.session.parentId)) {
      throw new Error('当前会话的工具不可用 ' + name);
    }
    // The session runner supplies a call ID. Direct tool invocations are explicit user actions.
    const mode = context.callId === undefined ? 'full' : sessionPermissionMode(context.session);
    const readOnlyError = () => new Error('当前会话处于只读模式，不能执行工具 ' + name);
    if (mode === 'read-only' && value.readOnly !== true && value.readOnly !== 'per-call') throw readOnlyError();
    if (context.callId !== undefined) validateToolInput(args, value.parameters);
    const plan = await value.prepare(args, context);
    context.signal.throwIfAborted();
    const readOnly = value.readOnly === true || (value.readOnly === 'per-call' && plan.readOnly === true);
    if (mode === 'read-only' && !readOnly) throw readOnlyError();
    const prepared = { ...plan, readOnly, execute: async () => this.compactResult(await plan.execute(), context) };
    if (prepared.confirmOnce && !context.callId) throw new Error('请使用会话的停止操作');
    if (mode === 'approval' && !readOnly && !prepared.approvalTargets?.length) {
      return { ...prepared, approvalTargets: [{ kind: 'operation', value: digest([this.workspace(context)?.path, name, args]) }] };
    }
    return prepared;
  }
  compactResult(result: ToolResult, context: ToolContext): ToolResult {
    if (result.page) return result;
    const output = JSON.stringify(result);
    if (Buffer.byteLength(output) < inlineToolResultBytes) return result;
    const asset = this.resources.create('工具结果-' + now().slice(0, 10) + '.json', Buffer.from(output), this.scope(context), toolResultMime);
    const preview = utf8Prefix(Buffer.from(result.text.slice(0, toolResultPreviewBytes)).subarray(0, toolResultPreviewBytes));
    return {
      ok: result.ok, failure: result.failure,
      summary: result.summary,
      text: preview + '\n完整结果资源 ' + asset.id + '，可用 file_read 的 resource 参数分页读取。',
      resources: [asset.id, ...(result.resources ?? [])],
      views: result.views,
      detailResource: asset.id,
      outputFiles: result.outputFiles,
    };
  }

}
