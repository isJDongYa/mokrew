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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import { basename } from 'node:path';
import { documentFormat } from '@mokrew/contracts/file-format';
import { decoded, versionOf } from '@mokrew/contracts/file-text';
import type { ConversationReference, TextPoint } from '@mokrew/contracts/references';
import { parseReferences, referenceKey } from '@mokrew/contracts/references';
import type { Input, Session, State } from '@mokrew/contracts/schema';
import { named, record } from '@mokrew/contracts/schema';
import type { ToolContext } from '@mokrew/contracts/tool';
import type { Sessions } from './sessions.js';

type TextReference = Extract<ConversationReference, { kind: 'text' }>;
const selectionLimit = 100_000;

function fileStat(owner: Sessions, path: string) {
  try { return owner.files.statSync(path) }
  catch (error) {
    const code = error instanceof Error && 'code' in error ? error.code : undefined;
    if (code !== 'ENOENT' && code !== 'ENOTDIR') throw error;
    throw new Error('引用路径不存在：' + path);
  }
}

function textSelection(owner: Sessions, state: State, item: TextReference): string {
  const changed = () => new Error('文件内容已变化，请重新选择：' + item.path);
  let text: string;
  if (item.draftVersion) {
    const slot = JSON.stringify(['local-file', item.path]);
    const saved = state.workbench?.find(entry => entry.kind === 'editor' && entry.slot === slot && !entry.workspaceId && !entry.sessionId);
    const value = saved ? record(saved.value) : undefined;
    if (!value || value.version !== item.version || !value.draft) throw changed();
    const { base, start, end, replacement } = record(value.draft);
    if (typeof base !== 'string' || typeof start !== 'number' || typeof end !== 'number' || typeof replacement !== 'string') throw changed();
    if(documentFormat(item.path,Buffer.from(base.slice(0,8)))==='pdf') throw new Error('请从 PDF 的文档选区引用文字。');
    text = base.slice(0, start) + replacement + base.slice(end);
    if (versionOf(Buffer.from(text)) !== item.draftVersion) throw changed();
  } else {
    const bytes = owner.files.readFileSync(item.path);
    if (versionOf(bytes) !== item.version) throw changed();
    if(documentFormat(item.path,bytes)==='pdf') throw new Error('请从 PDF 的文档选区引用文字。');
    text = decoded(bytes, item.encoding).text;
  }
  const lines = text.replace(/\r\n?/gu, '\n').split('\n');
  const offset = ({ line, column }: TextPoint) => {
    const row = lines[line - 1];
    if (row === undefined || column > row.length + 1) throw changed();
    return lines.slice(0, line - 1).reduce((sum, line) => sum + line.length + 1, column - 1);
  };
  const start = offset(item.start), end = offset(item.end);
  if (start >= end) throw new Error('请选择有效的文本范围：' + item.path);
  return lines.join('\n').slice(start, Math.min(end, start + selectionLimit));
}

export async function resolveInputReferences(owner: Sessions, next: State, target: Session, sender: Session | undefined,
  value: unknown, signal: AbortSignal, materialize: boolean, home?: Pick<ToolContext, 'session' | 'homeWorkspaceId'>): Promise<{ references: ConversationReference[]; contents: NonNullable<Input['referenceText']> }> {
  const input = parseReferences(value);
  const references = new Map<string, ConversationReference>();
  const contents: NonNullable<Input['referenceText']> = [];
  for (const item of input) {
    signal.throwIfAborted();
    let resolved: ConversationReference;
    if (item.kind === 'skill') {
      if (materialize) {
        const skill = owner.catalog.readSkill(item.id);
        resolved = { kind: 'skill', id: skill.id, name: skill.name, content: skill.body,
          path: skill.path, version: skill.version, readOnly: skill.scope === 'bundled' };
      } else {
        const skill = named(owner.catalog.skills(), item.id, '技能');
        resolved = { kind: 'skill', id: skill.id, name: skill.name };
      }
    } else if (item.kind === 'resource') {
      const scope = sender && { sessionId: sender.id, ...optionalField('workspaceId', sender.workspaceId) };
      const resource = owner.resources.get(item.id, scope);
      const workspace = next.workspaces.find(entry => entry.id === target.workspaceId);
      if (!sender && resource.workspaceId && resource.workspaceId !== workspace?.id && resource.workspaceId !== workspace?.restoredFrom) {
        throw new Error('资源引用属于其他工作区：' + resource.name);
      }
      if (!fileStat(owner, owner.store.resourceFile(resource.file)).isFile()) throw new Error('引用资源不可用：' + resource.name);
      resolved = { kind: 'resource', id: resource.id, name: resource.name };
      if (materialize && !references.has(referenceKey(resolved))
        && (resource.mime.startsWith('text/') || ['application/json', 'application/xml'].includes(resource.mime))) {
        const bytes=owner.resources.bytes(resource.id, scope);
        if(documentFormat(resource.name,bytes)!=='pdf') contents.push({resourceId:resource.id,text:bytes.subarray(0,9000).toString('utf8')});
      }
    } else if (item.kind === 'document') {
      const documents = owner.documentSelection();
      if (!documents) throw new Error('当前运行端不支持文档选区引用');
      resolved = await documents.readReferenceSelection(item, {
        session: sender ?? home?.session ?? target, ...optionalField('homeWorkspaceId', sender ? undefined : home?.homeWorkspaceId),
        turnId: 'reference', signal,
      }, materialize, Boolean(sender));
    } else {
      const workspaceId = item.workspaceId ? owner.catalog.workspace(item.workspaceId).id : sender?.workspaceId ?? target.workspaceId;
      if (sender && workspaceId !== sender.workspaceId) throw new Error('路径引用不在发送会话的访问范围');
      const scoped = omitUndefined({ ...target, workspaceId });
      const path = owner.toolkit.path({ session: scoped, turnId: 'reference', signal }, item.path,
        { mode: 'read', workspaceOnly: Boolean(sender) });
      const status = fileStat(owner, path);
      if (item.kind === 'directory' ? !status.isDirectory() : !status.isFile()) {
        throw new Error((item.kind === 'directory' ? '请选择目录：' : '请选择文件：') + path);
      }
      if (item.kind === 'text') {
        const selection = omitUndefined({ ...item, path, workspaceId });
        const excerpt = textSelection(owner, next, selection);
        resolved = materialize ? { ...selection, excerpt } : selection;
      } else {
        resolved = omitUndefined({ ...item, path, workspaceId, name: basename(path) || path });
      }
    }
    references.set(referenceKey(resolved), resolved);
  }
  return { references: [...references.values()], contents };
}
