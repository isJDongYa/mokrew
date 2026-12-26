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
import { omitUndefined, optionalField, isObject } from '@mokrew/contracts/field-values';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { basename, dirname, isAbsolute, join, resolve } from 'node:path';
import type { Catalog } from '@mokrew/contracts/catalog';
import type { Operations } from '@mokrew/contracts/operations';
import { utf8Prefix } from '@mokrew/contracts/file-text';
import type { Resources } from '@mokrew/growth.resources/resources';
import type { ApprovalTarget, PermissionMode, ToolDescription, ToolResult, Workspace } from '@mokrew/contracts/schema';
import { inlineToolResultBytes, now, record, sessionPermissionMode, string, toolResultMime, toolResultPreviewBytes } from '@mokrew/contracts/schema';
import type { Store } from '@mokrew/storage';
import { digest } from '@mokrew/trait';

import type { PreparedTool, Tool, ToolAvailability, ToolContext, ToolSource } from '@mokrew/contracts/tool';
import type { ExecutionEntry } from '@mokrew/contracts/entries';
import { inside, toolResultAccess, StaleToolError, takePptxSelectionReply, validateToolInput } from '@mokrew/contracts/tool';

type Args = Record<string, unknown>;
const goalTools = new Set(['goal_read_parent_turns', 'goal_check_result', 'file_list', 'file_inspect', 'file_read', 'file_search',
  'image_view', 'media_inspect', 'document_read', 'document_render', 'terminal_run']);
type EditorAccess = { mode: 'read' | 'write'; source?: string; workspaceOnly?: boolean; recursive?: boolean; followTargetSymlink?: boolean };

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
  private readonly sources = new Set<ToolSource>();
  onOutput: ((context: ToolContext, channel: 'stdout' | 'stderr', chunk: Buffer) => void) | undefined;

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
    return { ...optionalField('workspaceId', context.session.workspaceId), sessionId: context.session.id };
  }
  path(context: ToolContext, input: unknown, access?: EditorAccess): string {
    const value = string(input, '路径');
    const root = this.workspace(context)?.path;
    if (!root && !isAbsolute(value)) throw new Error('当前会话需要可用的工作区目录或绝对路径');
    const absolute = root ? resolve(root, value) : resolve(value);
    const parent = dirname(absolute);
    const path = access?.followTargetSymlink === false && parent !== absolute
      ? join(canonical(parent, this.files), basename(absolute))
      : canonical(absolute, this.files);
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
      ...optionalField('approvalTargets', approvalTargets),
      execute: () => { context.signal.throwIfAborted(); return execute() },
    };
  }
  setOutput(handler: ToolKit['onOutput']): void { this.onOutput = handler }
  output(context: ToolContext, channel: 'stdout' | 'stderr', chunk: Buffer): void { this.onOutput?.(context, channel, chunk) }
  capture(context: ToolContext, name: string) { return this.resources.capture(name, this.scope(context)) }
  register(value: Tool): void {
    this.publish([value]);
  }
  publish(values: readonly Tool[]): () => void {
    const batch = new Map<string, Tool>();
    for (const value of values) {
      if (this.tools.has(value.name) || batch.has(value.name)) throw new Error('重复的工具 ' + value.name);
      batch.set(value.name, value);
    }
    for (const [name, tool] of batch) this.tools.set(name, tool);
    return () => {
      for (const [name, tool] of batch) if (this.tools.get(name) === tool) this.tools.delete(name);
    };
  }
  registerSource(source: ToolSource): () => void {
    this.sources.add(source);
    return () => this.sources.delete(source);
  }
  async requestCatalogue(context: ToolAvailability, signal: AbortSignal) {
    if (!context.session?.goalChecker) await Promise.all([...this.sources].map(source => source.warm(context, signal)));
    signal.throwIfAborted();
    const visible = await this.checkedTools(context, signal);
    return {
      tools: visible.map(({ name, description, parameters }) => ({ name, description, parameters })),
      bindings: new Map(visible.map(tool => [tool.name, tool.binding])),
    };
  }
  available(mode: PermissionMode = 'full', session?: ToolAvailability['session'], entry?: ExecutionEntry): ToolDescription[] {
    return this.visibleTools(omitUndefined({ session, entry, mode }))
      .map(({ name, description, parameters }) => ({ name, description, parameters }));
  }
  private visibleTools(context: ToolAvailability): Tool[] {
    const combined = new Map(this.tools);
    if (!context.session?.goalChecker) {
      for (const source of this.sources) {
        for (const tool of source.entries(context)) if (!combined.has(tool.name)) combined.set(tool.name, tool);
      }
    }
    return [...combined.values()].filter(item => (context.mode !== 'read-only' || item.readOnly === true || item.readOnly === 'per-call') &&
      (!context.session?.goalChecker || goalTools.has(item.name)) && !(context.session?.parentId && item.rootSessionOnly) && item.enabled?.(context) !== false);
  }
  private async checkedTools(context: ToolAvailability, signal: AbortSignal) {
    // Scope shared checks to this snapshot. A later request can recover after an installation or disconnect.
    const results = new Map<NonNullable<Tool['probe']>, Promise<boolean>>();
    const candidates = this.visibleTools(context);
    const ready = await Promise.all(candidates.map(({ probe }) => {
      if (!probe) return true;
      const result = results.get(probe) ?? probe(context, signal).catch(() => false);
      results.set(probe, result);
      return result;
    }));
    signal.throwIfAborted();
    return candidates.filter((item, i) => ready[i] && item.enabled?.(context) !== false)
      .map(item => ({ name: item.name, description: item.description, parameters: item.parametersFor?.(context) ?? item.parameters,
        binding: item.binding, readOnly: item.readOnly }));
  }
  async catalogEntries(args: Args, signal: AbortSignal) {
    const context = this.buildContext(args, signal);
    const { session } = context;
    const mode = args.session ? sessionPermissionMode(session) : 'full';
    return (await this.checkedTools({ ...context, mode }, signal)).map(({ name, description, parameters, readOnly }) =>
      ({ name, description, parameters, readOnly: readOnly === true }));
  }
  async prepare(name: string, args: Args, context: ToolContext): Promise<PreparedTool & { readOnly: boolean }> {
    const mode = context.callId === undefined ? 'full' : sessionPermissionMode(context.session);
    const availability = { ...context, mode };
    if (context.session.goalChecker && !goalTools.has(name)) throw new Error('目标检查工具不可用 ' + name);
    let value = this.tools.get(name);
    if (!value && !context.session.goalChecker) {
      for (const source of this.sources) {
        value = source.resolve(name, availability);
        if (value) break;
      }
    }
    if (value?.probe && !await value.probe(availability, context.signal).catch(() => false)) {
      context.signal.throwIfAborted();
      throw new StaleToolError('当前运行端已无法使用工具 ' + name + '，请重新查看可用工具');
    }
    if (context.callId && value?.binding !== context.binding) {
      throw new StaleToolError('工具定义或服务连接已变化，请使用最新的工具目录重新调用');
    }
    if (!value || value.enabled?.(context) === false || (value.rootSessionOnly && context.session.parentId)) {
      throw new Error('当前会话的工具不可用 ' + name);
    }
    // The session runner supplies a call ID. Direct tool invocations are explicit user actions.
    const readOnlyError = () => new Error('当前会话处于只读模式，不能执行工具 ' + name);
    if (mode === 'read-only' && value.readOnly !== true && value.readOnly !== 'per-call') throw readOnlyError();
    if (context.callId !== undefined) validateToolInput(args, value.parametersFor?.(availability) ?? value.parameters);
    const plan = await value.prepare(args, context);
    context.signal.throwIfAborted();
    const readOnly = value.readOnly === true || (value.readOnly === 'per-call' && plan.readOnly === true);
    if (mode === 'read-only' && !readOnly) throw readOnlyError();
    // A direct file preview renders bytes for the user without retaining a tool result.
    const preview = context.callId === undefined && name === 'file_inspect' && args.preview === true;
    const prepared = { ...plan, readOnly, execute: preview ? plan.execute : async () => this.compactResult(await plan.execute(), context, name) };
    if (prepared.confirmOnce && !context.callId) throw new Error('请使用会话的停止操作');
    if (mode === 'approval' && !readOnly && !prepared.approvalTargets?.length) {
      return { ...prepared, approvalTargets: [{ kind: 'operation', value: digest([this.workspace(context)?.path, name, args]) }] };
    }
    return prepared;
  }
  compactResult(result: ToolResult, context: ToolContext, toolName?: string): ToolResult {
    if (result.page || result.transientPdf) return result;
    // Only a fresh, authorized projection of a specific live PPTX revision
    // can reuse its immutable detail file. Each tool call still runs in full.
    const value = result.value;
    const doc = isObject(value) && isObject(value.document) ? value.document : undefined;
    const ast = isObject(value) && isObject(value.content) ? value.content : undefined;
    const repeatable = toolName === 'document_read' && result.ok && doc?.format === 'pptx' &&
      doc.readSource === 'live' && typeof doc.id === 'string' && doc.id && Number.isSafeInteger(doc.revision) &&
      ast?.kind === 'pptx.ast-selection' && typeof ast.snapshot === 'string' && ast.snapshot &&
      Number.isSafeInteger(ast.revision) && doc.astRevision === ast.revision;
    let output:string;
    const builtIn = repeatable && takePptxSelectionReply(result);
    if (builtIn) {
      // The internal getter stringifies this authorized projection now.
      // Use that string once as JSON text and once as its value. Preserve
      // field order and the byte threshold of JSON.stringify(ToolResult).
      const { text, views } = result;
      result = { ok:true, text, value, ...(views !== undefined && { views }) };
      // A UTF-16 unit takes at most 3 UTF-8 bytes in the raw value and
      // 6 in the quoted text (including \uXXXX escapes). The envelope,
      // including the text quotes, adds 39 ASCII bytes. If that upper
      // bound fits we need no second serialization to measure the reply.
      const textBound = typeof text === 'string' ? 39 + 9 * text.length : Infinity;
      const quoted = textBound >= inlineToolResultBytes ? JSON.stringify(text) : undefined;
      const encodedViews = JSON.stringify(views);
      if (typeof encodedViews === 'string' && textBound + 3 * encodedViews.length < inlineToolResultBytes) return result;
      output = '{"ok":true,"text":'+(quoted ?? JSON.stringify(text))+',"value":'+text+',"views":'+encodedViews+'}';
    } else output = JSON.stringify(result);
    // An encoded UTF-16 unit cannot cost less than one UTF-8 byte.
    // For a known large selection, Buffer.from below computes the exact size.
    if ((!builtIn || output.length < inlineToolResultBytes) && Buffer.byteLength(output) < inlineToolResultBytes) return result;
    const accessCheck=toolResultAccess(result);
    accessCheck?.(context);
    const scope=accessCheck ? {...this.scope(context),accessCheck} : this.scope(context);
    const asset = this.resources.create('工具结果-' + now().slice(0, 10) + '.json', Buffer.from(output), scope,
      toolResultMime, undefined, repeatable ? 'pptx-ast-detail' : undefined);
    const preview = utf8Prefix(Buffer.from(result.text.slice(0, toolResultPreviewBytes)).subarray(0, toolResultPreviewBytes));
    return {
      ok: result.ok, ...optionalField('failure', result.failure),
      ...optionalField('summary', result.summary),
      text: preview + '\n完整结果资源 ' + asset.id + '，可用 file_read 的 resource 参数分页读取。',
      resources: [asset.id, ...(result.resources ?? [])],
      ...optionalField('views', result.views),
      detailResource: asset.id,
      ...optionalField('outputFiles', result.outputFiles),
    };
  }

}
