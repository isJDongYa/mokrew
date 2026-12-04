import type { ConversationReference } from '@mokrew/contracts/references';
import { parseReferences, referenceKey, referenceLabel } from '@mokrew/contracts/references';
import type { Session, State } from '@mokrew/contracts/schema';
import type { Sessions } from './sessions.js';

export function resolveInputReferences(owner: Sessions, next: State, target: Session, sender: Session | undefined,
  value: unknown): { references: ConversationReference[]; contents: string[] } {
  const input = parseReferences(value);
  const references: ConversationReference[] = [];
  const contents: string[] = [];
  const seen = new Set<string>();
  for (const item of input) {
    const key = referenceKey(item);
    if (seen.has(key)) continue;
    seen.add(key);
    if (item.kind === 'skill') {
      const skill = owner.catalog.readSkill(item.id);
      references.push({ kind: 'skill', id: skill.id, name: skill.name, content: skill.body });
    } else if (item.kind === 'resource') {
      const scope = sender && { sessionId: sender.id, workspaceId: sender.workspaceId };
      const resource = owner.resources.get(item.id, scope);
      const workspace = next.workspaces.find(entry => entry.id === target.workspaceId);
      if (!sender && resource.workspaceId && resource.workspaceId !== workspace?.id && resource.workspaceId !== workspace?.restoredFrom) {
        throw new Error('资源引用属于其他工作区');
      }
      references.push({ kind: 'resource', id: resource.id, name: resource.name });
      if (resource.mime.startsWith('text/') || ['application/json', 'application/xml'].includes(resource.mime)) {
        contents.push(JSON.stringify({ resourceId: resource.id, text: owner.resources.bytes(resource.id, scope).subarray(0, 9000).toString('utf8') }));
      }
    } else if (item.kind === 'document') {
      const doc = next.documents?.find(entry => entry.id === item.documentId);
      if (!doc || doc.format !== item.anchor.format || item.revision > doc.revision) throw new Error('文档选区已失效，请重新选择');
      if (sender && (doc.sessionId && doc.sessionId !== sender.id || doc.workspaceId && doc.workspaceId !== sender.workspaceId)) {
        throw new Error('文档引用不在发送会话的访问范围');
      }
      references.push({ ...item, name: doc.name, path: doc.path, workspaceId: doc.workspaceId, resourceId: doc.resourceId,
        version: item.version ?? doc.version });
    } else {
      const workspaceId = item.workspaceId ?? sender?.workspaceId ?? target.workspaceId;
      if (workspaceId) owner.catalog.workspace(workspaceId);
      if (sender && workspaceId !== sender.workspaceId) throw new Error('路径引用不在发送会话的访问范围');
      const scoped = { ...target, workspaceId };
      const path = owner.toolkit.path({ session: scoped, turnId: 'reference', signal: new AbortController().signal }, item.path,
        { mode: 'read', workspaceOnly: Boolean(sender) });
      references.push({ ...item, path, workspaceId });
    }
  }
  return { references, contents };
}

export function userPrompt(text: string, references: ConversationReference[], contents: string[], sourceId?: string): string {
  const skills = references.filter(item => item.kind === 'skill');
  const sources = references.filter(item => item.kind !== 'skill');
  if (!references.length && !sourceId) return text;
  return [
    sourceId ? `会话 ${sourceId} 的来信` : '',
    sources.length ? `[REFERENCES]\n${sources.map(item => JSON.stringify({ ...item, label: referenceLabel(item) })).concat(contents).join('\n')}\n[/REFERENCES]` : '',
    skills.length ? `[SKILL MUST USE]\n${skills.map(({ id, name, content }) => JSON.stringify({ id, name, content })).join('\n')}\n[/SKILL MUST USE]` : '',
    text ? `[USER REQUEST]\n${text}\n[/USER REQUEST]` : '',
  ].filter(Boolean).join('\n\n');
}
