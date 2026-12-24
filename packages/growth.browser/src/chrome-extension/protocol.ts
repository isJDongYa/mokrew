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
/// <reference types="chrome" />
// Both ends validate incoming messages. The installed extension may outlive the host that installed it.
export type Scope = 'tab' | 'group' | 'window';
export type Selection = { kind: Scope; id: number };
export type Prompt = { kind: Scope; title: string; options: { id: number; label: string }[] };
export type Decision = { request: string; action: 'list' | 'deny' } | { request: string; action: 'allow'; id: number };

export interface ExtensionTab {
  id: number;
  target: string;
  windowId: number;
  groupId: number;
  index: number;
  active: boolean;
}
interface ExtensionWindow { id: number; focused: boolean }
interface ExtensionGroup { id: number; windowId: number; title?: string; color: string; collapsed: boolean }
export interface ExtensionInventory { tabs: ExtensionTab[]; windows: ExtensionWindow[]; groups: ExtensionGroup[] }

type TabIds = [number, ...number[]];
type GroupProperties = chrome.tabGroups.UpdateProperties;
export type Command =
  | { method: 'inventory'; params: Record<string, never> }
  | { method: 'share'; params: { kind: Scope; title: string } }
  | { method: 'window.focus' | 'window.close'; params: { windowId: number } }
  | { method: 'tab.create'; params: { windowId: number; url: string } }
  | { method: 'tab.focus' | 'tab.close'; params: { tabId: number } }
  | { method: 'tab.move'; params: { tabId: number; windowId: number; index: number } }
  | { method: 'group.create'; params: { windowId: number; tabIds: TabIds; properties: GroupProperties } }
  | { method: 'group.update'; params: { groupId: number; properties: GroupProperties } }
  | { method: 'group.add'; params: { groupId: number; tabIds: TabIds } }
  | { method: 'group.move'; params: { groupId: number; index: number } }
  | { method: 'group.ungroup'; params: { tabIds: TabIds } };
export type Request = { id: string } & Command;

function list(value: unknown): value is readonly unknown[] { return Array.isArray(value) }

function record(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}
function scope(value: unknown): value is Scope { return value === 'window' || value === 'tab' || value === 'group'; }
function id(value: unknown): value is number { return typeof value === 'number' && Number.isSafeInteger(value); }
export function tabIds(value: unknown): value is TabIds {
  return list(value) && value.length > 0 && value.every(id);
}
export function groupProperties(value: unknown): value is GroupProperties {
  if (!record(value)) return false;
  const { title, color, collapsed } = value;
  return (title === undefined || typeof title === 'string') && (collapsed === undefined || typeof collapsed === 'boolean')
    && (color === undefined || color === 'grey' || color === 'blue' || color === 'red' || color === 'yellow'
      || color === 'green' || color === 'pink' || color === 'purple' || color === 'cyan' || color === 'orange');
}
export function isPrompt(value: unknown): value is Prompt {
  return record(value) && scope(value.kind) && typeof value.title === 'string' && list(value.options)
    && value.options.every((row: unknown) => record(row) && id(row.id) && typeof row.label === 'string');
}
export function isDecision(value: unknown): value is Decision {
  return record(value) && typeof value.request === 'string'
    && (value.action === 'list' || value.action === 'deny' || (value.action === 'allow' && id(value.id)));
}
export function isEnvelope(value: unknown): value is { id: string } {
  return record(value) && typeof value.id === 'string';
}
export function isRequest(value: unknown): value is Request {
  if (!record(value) || typeof value.id !== 'string' || !record(value.params)) return false;
  const p = value.params;
  switch (value.method) {
    case 'inventory': return Object.keys(p).length === 0;
    case 'share': return scope(p.kind) && typeof p.title === 'string';
    case 'window.focus': case 'window.close': return id(p.windowId);
    case 'tab.create': return id(p.windowId) && typeof p.url === 'string';
    case 'tab.focus': case 'tab.close': return id(p.tabId);
    case 'tab.move': return id(p.tabId) && id(p.windowId) && id(p.index) && p.index >= -1;
    case 'group.create': return id(p.windowId) && tabIds(p.tabIds) && groupProperties(p.properties);
    case 'group.update': return id(p.groupId) && groupProperties(p.properties);
    case 'group.add': return id(p.groupId) && tabIds(p.tabIds);
    case 'group.move': return id(p.groupId) && id(p.index) && p.index >= -1;
    case 'group.ungroup': return tabIds(p.tabIds);
    default: return false;
  }
}

function isTab(value: unknown): value is ExtensionTab {
  return record(value) && id(value.id) && id(value.windowId) && id(value.groupId) && id(value.index)
    && typeof value.target === 'string' && typeof value.active === 'boolean';
}
function isWindow(value: unknown): value is ExtensionWindow {
  return record(value) && id(value.id) && typeof value.focused === 'boolean';
}
function isGroup(value: unknown): value is ExtensionGroup {
  return record(value) && id(value.id) && id(value.windowId) && (value.title === undefined || typeof value.title === 'string')
    && typeof value.color === 'string' && typeof value.collapsed === 'boolean';
}
function isInventory(value: unknown): value is ExtensionInventory {
  return record(value) && list(value.tabs) && value.tabs.every(isTab) && list(value.windows)
    && value.windows.every(isWindow) && list(value.groups) && value.groups.every(isGroup);
}

export function readResult(command: Command, value: unknown) {
  switch (command.method) {
    case 'inventory': if (isInventory(value)) return value; break;
    case 'share':
      if (record(value) && value.kind === command.params.kind && id(value.id)) return { kind: command.params.kind, id: value.id };
      break;
    case 'tab.create': if (record(value) && id(value.id)) return { id: value.id }; break;
    case 'group.add': if (id(value)) return value; break;
    case 'group.create': case 'group.update': case 'group.move':
      if (value === undefined || isGroup(value)) return value;
      break;
    case 'window.focus': case 'window.close': case 'tab.close': case 'tab.focus': case 'tab.move': case 'group.ungroup':
      // These commands only acknowledge completion. Never pass a raw browser response to the caller.
      return null;
  }
  throw new Error('Chrome 扩展响应无效 ' + command.method);
}
