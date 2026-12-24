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
import { optionalField, finite, isObject, strings } from '@mokrew/contracts/field-values';
import { createHash, randomUUID } from 'node:crypto';
import { existsSync, mkdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import type { PermissionMode, Receipt, Thinking, Workspace } from '@mokrew/contracts/schema';
import { storagePaths } from '@mokrew/tree/transport';
import { terminalContext } from './terminal-context.js';

interface Focus {
  version: string;
  workspace: Workspace;
  session?: { id: string; name: string };
}

export interface Choice {
  providerId: string;
  modelId?: string;
  thinking?: Thinking | null;
}

interface Submission {
  requestId: string;
  draftVersion: number;
  focusVersion?: string;
}

interface ProfileState {
  tree?: string;
  focus?: Focus;
  homeSlot?: string;
  choices: Record<string, Choice>;
  permissions: Record<string, PermissionMode>;
  numbers: Record<string, string[]>;
  submissions: Record<string, Submission>;
}

const optionalText=(value:unknown)=>value===undefined||typeof value==='string';
function isChoice(value:unknown):value is Choice {
  if(!isObject(value)||typeof value.providerId!=='string'||!optionalText(value.modelId))return false;
  const {thinking}=value;
  return thinking===undefined || thinking===null || isObject(thinking)&&optionalText(thinking.level)
    && (thinking.mode===undefined||thinking.mode==='on'||thinking.mode==='off'||thinking.mode==='auto')
    && (thinking.budget===undefined||finite(thinking.budget));
}

function isFocus(value:unknown):value is Focus {
  if(!isObject(value)||typeof value.version!=='string'||!isObject(value.workspace))return false;
  const {workspace,session}=value;
  return typeof workspace.id==='string'&&typeof workspace.name==='string'&&optionalText(workspace.path)
    &&optionalText(workspace.restoredFrom) && (session===undefined||isObject(session)&&typeof session.id==='string'&&typeof session.name==='string');
}

function profileState(value:unknown):value is ProfileState {
  return isObject(value)&&optionalText(value.tree)&&optionalText(value.homeSlot)&&(value.focus===undefined||isFocus(value.focus))
    && isObject(value.choices)&&Object.values(value.choices).every(isChoice)
    && isObject(value.permissions)&&Object.values(value.permissions).every(mode=>mode==='read-only'||mode==='approval'||mode==='full')
    && isObject(value.numbers)&&Object.values(value.numbers).every(strings)
    && isObject(value.submissions)&&Object.values(value.submissions).every(item=>isObject(item)&&typeof item.requestId==='string'
      &&finite(item.draftVersion)&&optionalText(item.focusVersion));
}

const digest = (...parts: unknown[]) => createHash('sha256').update(JSON.stringify(parts)).digest('hex');
const empty = (tree?: string): ProfileState => ({ ...(tree !== undefined && { tree }), choices: {}, permissions: {}, numbers: {}, submissions: {} });
export const pageKey = (workspaceId: string, sessionId?: string) => sessionId ? 'session:' + sessionId : 'home:' + workspaceId;

export class Profile {
  private readonly file: string;
  private readonly key: string;

  constructor(endpoint?: string) {
    this.file = join(storagePaths().profiles, 'cli', 'state.sqlite3');
    this.key = digest(endpoint, terminalContext());
  }

  private readFrom(db: DatabaseSync) {
    const schema = db.prepare("SELECT 1 FROM sqlite_schema WHERE name = 'profiles'").get();
    if (!schema) return empty();
    const row = db.prepare('SELECT state FROM profiles WHERE endpoint = ?').get(this.key);
    if(!row)return empty();
    const saved:unknown=JSON.parse(String(row.state));
    if(!profileState(saved))throw new Error('命令行配置格式无效');
    return saved;
  }

  read(tree?: string) {
    if (!existsSync(this.file)) return empty(tree);
    const db = new DatabaseSync(this.file, { readOnly: true, timeout: 5000 });
    try {
      const saved = this.readFrom(db);
      return tree && saved.tree !== tree ? empty(tree) : saved;
    } finally { db.close() }
  }

  update<T>(tree: string, change: (next: ProfileState) => T): T {
    mkdirSync(dirname(this.file), { recursive: true, mode: 0o700 });
    const db = new DatabaseSync(this.file, { timeout: 5000 });
    try {
      db.exec('BEGIN IMMEDIATE');
      db.exec('CREATE TABLE IF NOT EXISTS profiles (endpoint TEXT PRIMARY KEY, state TEXT NOT NULL) STRICT');
      const saved = this.readFrom(db);
      const next = saved.tree === tree ? saved : empty(tree);
      const result = change(next);
      db.prepare('INSERT OR REPLACE INTO profiles (endpoint, state) VALUES (?, ?)').run(this.key, JSON.stringify(next));
      db.exec('COMMIT');
      return result;
    } finally { db.close() }
  }

  allocateHomeSlot(tree: string) {
    return this.update(tree, next => next.homeSlot ??= randomUUID());
  }

  focus(tree: string, expected: Focus | undefined, workspace: Workspace, session?: Focus['session']) {
    this.update(tree, next => {
      if (next.focus?.version !== expected?.version) throw new Error('当前工作区或会话已切换，请重试');
      next.focus = { version: randomUUID(), workspace, ...optionalField('session', session && { id: session.id, name: session.name }) };
    });
  }

  clearSession(tree: string, sessionId: string) {
    this.update(tree, next => {
      const focus = next.focus;
      if (focus?.session?.id === sessionId) next.focus = { version: randomUUID(), workspace: focus.workspace };
    });
  }

  begin(tree: string, page: string, version: number, requestId: string | undefined, focus: Focus | undefined) {
    return this.update(tree, next => {
      if (next.focus?.version !== focus?.version) throw new Error('当前工作区或会话已切换，请重试');
      const previous = next.submissions[page];
      const id = requestId ?? (previous?.draftVersion === version ? previous.requestId : randomUUID());
      next.submissions[page] = { requestId: id, draftVersion: version, ...optionalField('focusVersion', focus?.version) };
      return id;
    });
  }

  accept(tree: string, workspace: Workspace, page: string, submission: Receipt, wasHome: boolean, name?: string) {
    this.update(tree, next => {
      const pending = next.submissions[page];
      if (pending?.requestId !== submission.requestId) return;
      if (wasHome && next.focus?.version === pending.focusVersion) {
        const session = { id: submission.sessionId, name: name ?? submission.sessionId };
        next.focus = { version: randomUUID(), workspace, session };
        const choice = next.choices[page];
        if (choice && !next.choices[pageKey(workspace.id, session.id)]) {
          next.choices[pageKey(workspace.id, session.id)] = choice;
        }
      }
      delete next.submissions[page];
    });
  }
}

export function selectNumber(input: string, numbers: readonly string[] | undefined, listCommand: string): string {
  if (input.startsWith('id:')) return input.slice(3);
  if (!/^\d+$/u.test(input)) return input;
  const index = Number(input) - 1;
  const id = numbers?.[index];
  if (id === undefined) throw new Error('请先运行 mokrew ' + listCommand + '，再使用列表中显示的序号');
  return id;
}
