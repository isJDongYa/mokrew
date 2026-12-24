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
import { isObject, isList } from '@mokrew/contracts/field-values';
import { appearancePatch } from '@mokrew/contracts/appearance';
import type { CredentialEnvironment } from '@mokrew/contracts/environment';
import { browserSearchEngine } from '@mokrew/contracts/browser-search';
import { contextWindowLimit } from '@mokrew/contracts/context-window';
import type { Workspaces } from '@mokrew/contracts/catalog';
import type { Mcp } from '@mokrew/growth.mcp/mcp';
import type { Store } from '@mokrew/storage';
import { optionalString, record, string } from '@mokrew/contracts/schema';
import type { Operations } from '@mokrew/contracts/operations';

export function publicSettings(value: unknown): unknown {
  if (isList(value)) return value.map(publicSettings);
  if (!value || typeof value !== 'object') return value;
  const fields = record(value);
  if ('credentialRef' in fields) return { hasCredential: true };
  return Object.fromEntries(Object.entries(fields).map(([key, entry]) => [key, publicSettings(entry)]));
}

export class Settings {
  constructor(private readonly store: Store, private readonly workspaces: Pick<Workspaces, 'workspace'>,
    private readonly mcp: Pick<Mcp, 'list' | 'configurations' | 'writeConfigurations' | 'validateConnections'>,
    private readonly credentials: CredentialEnvironment) {}

  private scope(id: string): string { return id === 'runtime' ? id : this.workspaces.workspace(id).id }
  snapshot() { return { settings: publicSettings(this.store.read().settings) } }

  get(scope: string, key?: string): unknown {
    const id = this.scope(scope);
    const current = this.store.read().settings[id];
    const values = isObject(current) ? current : {};
    const effective = id === 'runtime'
      ? { ...values, contextWindowLimit: contextWindowLimit(values.contextWindowLimit),
        browserSearchEngine: browserSearchEngine(values.browserSearchEngine), mcp: this.mcp.list() }
      : values;
    return publicSettings(key === undefined ? effective : effective[key]) ?? null;
  }

  private protectNested(value: unknown): void {
    if (isList(value)) {
      for (const item of value) this.protectNested(item);
    } else if (isObject(value)) {
      this.protect(value);
    }
  }

  protect(values: Record<string, unknown>): Record<string, unknown> {
    for (const [key, value] of Object.entries(values)) {
      if (/(password|secret|token|credential|api.?key)$/i.test(key) && typeof value === 'string') {
        values[key] = { credentialRef: this.credentials.put(value) };
      } else {
        this.protectNested(value);
      }
    }
    return values;
  }

  apply(values: Record<string, unknown>, scope: string, requestId?: string): unknown {
    const accepted = requestId ? this.store.read().configReceipts?.find(receipt => receipt.id === requestId) : undefined;
    if (accepted) return accepted.value;
    const scopeId = this.scope(scope);
    const { mcp, appearance, ...remaining } = values;
    if (appearance !== undefined && scopeId !== 'runtime') throw new Error('界面设置在运行端范围配置');
    const appearanceValues = appearance === undefined ? undefined : appearancePatch(appearance);
    if (mcp !== undefined && scopeId !== 'runtime') throw new Error('MCP 服务在运行端范围配置');
    if ('browserSearchEngine' in remaining) {
      if (scopeId !== 'runtime') throw new Error('默认搜索引擎在运行端范围配置');
      if (browserSearchEngine(remaining.browserSearchEngine) !== remaining.browserSearchEngine) throw new Error('默认搜索引擎无效');
    }
    if ('contextWindowLimit' in remaining) {
      if (scopeId !== 'runtime') throw new Error('上下文窗口上限在运行端范围配置');
      if (contextWindowLimit(remaining.contextWindowLimit) !== remaining.contextWindowLimit) throw new Error('上下文窗口上限无效');
    }
    const configurations = mcp === undefined ? undefined : this.mcp.configurations(mcp);
    const masked = this.protect(remaining);
    const result = this.store.write(next => {
      const prior = record(next.settings[scopeId] ?? {});
      const partial = { ...prior, ...masked };
      if (appearanceValues) {
        const previous = appearancePatch(prior.appearance ?? {});
        partial.appearance = { ...previous, ...appearanceValues,
          ...(appearanceValues.editorModes ? { editorModes: { ...previous.editorModes, ...appearanceValues.editorModes } } : {}) };
      }
      next.settings[scopeId] = partial;
      const normalized = this.mcp.writeConfigurations(next, configurations);
      const value = publicSettings(scopeId === 'runtime' ? { ...partial, mcp: normalized } : partial);
      if (requestId) (next.configReceipts ??= []).push({ id: requestId, value });
      return value;
    });
    if (configurations) this.mcp.validateConnections();
    return result;
  }
}
export const settingsOperations = {
  'settings.get': (owner, args) => owner.get(optionalString(args.scope, '范围') ?? 'runtime',
    args.key === undefined ? undefined : string(args.key, '设置键')),
  'settings.set': (owner, args) => owner.apply(record(args.values, '设置'), optionalString(args.scope, '范围') ?? 'runtime'),
} satisfies Operations<Settings>;
