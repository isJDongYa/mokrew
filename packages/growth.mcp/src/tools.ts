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
import { evictOldest } from '@mokrew/contracts/field-values';
import { setTimeout as delay } from 'node:timers/promises';
import type { Obj } from '@mokrew/contracts/json-values';
import { sessionPermissionMode, string, type ToolResult } from '@mokrew/contracts/schema';
import { tool, type Tool, type ToolAvailability, type ToolContext, type ToolSource } from '@mokrew/contracts/tool';
import { digest } from '@mokrew/trait';
import { verify } from './catalogue.js';
import type { Mcp, KnownTool } from './mcp.js';

const text = { type: 'string' };
const flag = { type: 'boolean' };
const names = { type: 'array', items: text };
const configFields = { id: text, title: text, url: text,
  transport: { type: 'string', enum: ['stdio', 'http', 'sse'] }, command: text, args: names, cwd: text,
  version: text, enabled: flag, timeout: { type: 'integer' }, includeTools: names, excludeTools: names, clearCredential: flag };
const report = (value: unknown): ToolResult => ({ ok: true, value, text: JSON.stringify(value) });

function edit(owner: Mcp, intent: 'create' | 'edit' | 'delete', args: Obj) {
  const saved = owner.configure({ ...args, confirmStart: false,
    remove: intent === 'delete', createOnly: intent === 'create', editOnly: intent === 'edit' });
  if (intent === 'delete') return report({ id: args.id, removed: true });
  return report(saved.find(row => row.id === args.id));
}

export function installTools(owner: Mcp) {
  const tools = owner.services.tools;
  tools.register(tool('mcp_server_list', '列出 MCP 服务配置和连接状态。', {}, [], () => ({
    canRetry: true, execute: () => report(owner.list()),
  }), true));
  tools.register(tool('mcp_server_read', '读取 MCP 服务配置和连接状态。', { id: text }, ['id'], args => ({
    canRetry: true, execute: () => report(owner.view(owner.server(args.id))),
  }), true));
  for (const intent of ['create', 'edit', 'delete'] as const) {
    const descriptions = { create: '新增供所有会话使用的 MCP 服务。', edit: '编辑 MCP 服务配置、启用状态和工具范围。',
      delete: '删除 MCP 服务配置。' };
    tools.register(tool('mcp_server_' + intent, descriptions[intent], intent === 'delete' ? { id: text } : configFields, ['id'],
      args => ({ canRetry: false, execute: () => edit(owner, intent, args) })));
  }
  tools.register(tool('mcp_server_test', '连接 MCP 服务并刷新工具和能力目录。', { id: text }, ['id'], (args, context) => ({
    canRetry: true, execute: async () => report(await owner.test(args, context.signal)),
  }), true));
  const enabled = (kind: 'resources' | 'prompts') => () =>
    owner.list().some(server => server.status === 'ready' && Boolean(server.capabilities?.[kind]));
  tools.register({ ...tool('mcp_resource_list', '列出 MCP 服务中的资源或资源模板。', { server: text, cursor: text, templates: flag }, ['server'],
    (args, context) => ({ canRetry: true, execute: () => owner.resource(args, context) }), true), enabled: enabled('resources') });
  tools.register({ ...tool('mcp_resource_read', '读取 MCP 服务中的资源 URI。', { server: text, uri: text }, ['server', 'uri'],
    (args, context) => ({ canRetry: true, execute: () => owner.resource(args, context, true) }), true), enabled: enabled('resources') });
  tools.register({ ...tool('mcp_prompts_list', '列出 MCP 服务提供的提示词和参数。', { server: text, cursor: text }, ['server'],
    (args, context) => ({ canRetry: true, execute: () => owner.prompt(args, context) }), true), enabled: enabled('prompts') });
  tools.register({ ...tool('mcp_prompt_render', '按用户选择渲染 MCP 提示词，返回会话材料。',
    { server: text, name: text, arguments: { type: 'object' } }, ['server', 'name'],
    (args, context) => ({ canRetry: true, execute: () => owner.prompt(args, context, true) }), true), enabled: enabled('prompts') });
}

interface Selection { turn: string; budget: number; names: string[] }

export class McpToolSource implements ToolSource {
  private readonly selections = new Map<string, Selection>();
  constructor(private readonly owner: Mcp) {}

  async warm(_context: ToolAvailability, signal: AbortSignal): Promise<void> {
    // A slow service should not delay the model request indefinitely.
    const deadline = new AbortController();
    try {
      await Promise.race([this.owner.warm(),
        delay(1650, undefined, { signal: AbortSignal.any([signal, deadline.signal]), ref: false })]);
    } finally { deadline.abort() }
  }

  private candidates(context: ToolAvailability): KnownTool[] {
    return this.owner.known().filter(value => context.mode !== 'read-only' || value.readOnly);
  }

  private definition(value: KnownTool): Tool {
    const { definition, instance, readOnly } = value;
    const binding = digest([instance.registration.revision, instance.connection?.client.getServerVersion(),
      definition.remote, readOnly]);
    return {
      name: definition.name, description: definition.description, parameters: definition.parameters, binding, readOnly,
      prepare: (input, context) => {
        verify(definition.validate, input);
        return { canRetry: false, approvalTargets: [{ kind: 'operation', value: digest([binding, input]),
          label: (instance.registration.title || instance.registration.id) + ' · ' + (definition.remote.title || definition.remote.name) }],
          execute: () => this.owner.call(value, input, context) };
      },
    };
  }

  private budget(context: ToolAvailability): number {
    return Math.max(256, Math.min(4200, Math.floor((context.inputBudget ?? 42_000) * 0.10)));
  }

  entries(context: ToolAvailability): Tool[] {
    const candidates = this.candidates(context);
    if (context.inputBudget === undefined) return candidates.map(item => this.definition(item));
    const budget = this.budget(context);
    if (candidates.reduce((sum, value) => sum + value.definition.cost, 0) <= budget) {
      return candidates.map(item => this.definition(item));
    }
    const session = context.session;
    const selected = session && this.selections.get(session.id);
    const active = selected?.turn === session?.activeTurnId ? selected?.names ?? [] : [];
    const byName = new Map(candidates.map(value => [value.definition.name, value]));
    const names: string[] = [];
    const tools: Tool[] = [];
    let remaining = budget;
    for (const name of active) {
      const value = byName.get(name);
      if (!value || value.definition.cost > remaining) continue;
      remaining -= value.definition.cost;
      names.push(name);
      tools.push(this.definition(value));
    }
    if (session?.activeTurnId) this.save(session.id, { turn: session.activeTurnId, budget, names });
    return [...tools, this.searchTool()];
  }

  resolve(name: string, context: ToolAvailability): Tool | undefined {
    if (name === 'mcp_tool_search') return this.searchTool();
    if (!name.startsWith('mcp__')) return;
    const value = this.candidates(context).find(candidate => candidate.definition.name === name);
    return value && this.definition(value);
  }

  private save(session: string, selected: Selection) {
    this.selections.delete(session);
    this.selections.set(session, selected);
    if (this.selections.size > 256) evictOldest(this.selections);
  }

  private searchTool(): Tool {
    return { ...tool('mcp_tool_search', '查找当前会话可用的 MCP 工具。结果中的工具会在下一次请求提供完整参数，可直接调用。',
      { query: text, server: text, limit: { type: 'integer', minimum: 1, maximum: 12 } }, ['query'],
      (args, context) => ({ canRetry: true, execute: () => this.search(args, context) }), true), binding: 'mcp:search' };
  }

  private search(args: Obj, context: ToolContext): ToolResult {
    const query = string(args.query, '搜索词').toLowerCase().split(/[\s,，]+/u).filter(Boolean);
    const limit = typeof args.limit === 'number' ? Math.max(1, Math.min(12, args.limit)) : 6;
    const candidates = this.candidates({ session: context.session, mode: sessionPermissionMode(context.session) });
    const matches = candidates.flatMap(value => {
      if (args.server !== undefined && args.server !== value.instance.registration.id) return [];
      const name = value.definition.name.toLowerCase();
      const text = value.definition.description.toLowerCase();
      const score = query.reduce((sum, word) => sum + (name.includes(word) ? 3 : text.includes(word) ? 1 : 0), 0)
        || (args.server && !query.length ? 1 : 0);
      return score ? [{ value, score }] : [];
    }).sort((a, b) => b.score - a.score || a.value.definition.name.localeCompare(b.value.definition.name));
    const selected = this.selections.get(context.session.id);
    const previous = selected?.turn === context.turnId ? selected : undefined;
    const budget = previous?.budget ?? 4200;
    let remaining = budget;
    const activated: { name: string; description: string }[] = [];
    for (const { value } of matches) {
      const { name, description, cost } = value.definition;
      if (cost > remaining) continue;
      activated.push({ name, description });
      remaining -= cost;
      if (activated.length >= limit) break;
    }
    const names = new Set(activated.map(item => item.name));
    const costs = new Map(candidates.map(value => [value.definition.name, value.definition.cost]));
    for (const name of previous?.names ?? []) {
      const cost = costs.get(name);
      if (cost === undefined || cost > remaining || names.has(name)) continue;
      names.add(name);
      remaining -= cost;
    }
    this.save(context.session.id, { turn: context.turnId, budget, names: [...names] });
    return report({ tools: activated, matching: matches.length });
  }
}
