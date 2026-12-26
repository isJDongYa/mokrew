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
import { positive } from '@mokrew/contracts/file-text';
import type { Session, State } from '@mokrew/contracts/schema';
import { optionalString, string, workspaceByReference } from '@mokrew/contracts/schema';

const normalize = (name: string) => name.normalize('NFKC').trim().toLowerCase().replace(/\s+/gu, ' ');

// Compare Unicode characters, including supplementary characters, without a quadratic edit matrix.
function oneEdit(a: string[], b: string[]): boolean {
  if (Math.min(a.length, b.length) < 3 || Math.abs(a.length - b.length) > 1) return false;
  let i = 0, j = 0;
  while (i < a.length && a[i] === b[j]) { i++; j++ }
  if (a.length >= b.length) i++;
  if (a.length <= b.length) j++;
  while (i < a.length && a[i] === b[j]) { i++; j++ }
  return i === a.length && j === b.length;
}

function matcher(query: string) {
  const normalized = normalize(query);
  const terms = normalized.split(/[\s,、，]+/u).filter(Boolean);
  const chars = [...normalized];
  return (name: string) => {
    const title = normalize(name);
    if (title === normalized) return { match: 'exact', rank: name === query ? 0 : 1 };
    if (title.includes(normalized)) return { match: 'partial', rank: 2 };
    if (terms.length > 1 && terms.every(term => title.includes(term))) return { match: 'keywords', rank: 3 };
    if (chars.length < 3) return;
    let position = 0;
    for (const char of chars) {
      const found = title.indexOf(char, position);
      if (found < 0) return oneEdit(chars, [...title]) ? { match: 'similar', rank: 5 } : undefined;
      position = found + char.length;
    }
    return { match: 'similar', rank: 4 };
  };
}

function preview(session: Session) {
  const latest = session.turns.findLast(turn => turn.input.source.kind === 'user' && turn.input.text.trim());
  const text = (session.goal?.objective || latest?.input.text || '').trim().replace(/\s+/gu, ' ');
  const chars = [...text.slice(0, 242)];
  return chars.length > 120 ? chars.slice(0, 119).join('') + '…' : text;
}

export function searchSessions(state: State, current: Session, args: Record<string, unknown>) {
  const query = string(args.query, '会话名称或关键词').trim();
  const match = matcher(query);
  const workspace = optionalString(args.workspace, '工作区');
  const workspaceId = workspace && workspaceByReference(state, workspace).id;
  const start = positive(args.start, 1, '起始位置') - 1;
  const limit = Math.min(positive(args.limit, 6, '会话数量'), 12);
  const workspaces = new Map(state.workspaces.map(item => [item.id, item.name]));
  const candidates = state.sessions.flatMap(session => {
    if (session.archive || session.goalChecker || session.id === current.id || (workspaceId && workspaceId !== session.workspaceId)) return [];
    const hit = match(session.name);
    return hit ? [{ session, ...hit, local: session.workspaceId === current.workspaceId }] : [];
  });
  candidates.sort((a, b) => a.rank - b.rank || Number(b.local) - Number(a.local)
    || b.session.updatedAt.localeCompare(a.session.updatedAt) || a.session.id.localeCompare(b.session.id));
  const sessions = candidates.slice(start, start + limit).map(({ session, match }) => ({
    id: session.id, name: session.name, parentId: session.parentId, match,
    workspaceId: session.workspaceId, workspaceName: session.workspaceId && workspaces.get(session.workspaceId),
    workspaceAlias: session.workspaceId && state.workspaceAliases?.[session.workspaceId],
    updatedAt: session.updatedAt, summary: preview(session),
  }));
  return { total: candidates.length, sessions, nextStart: start + limit < candidates.length ? start + limit + 1 : undefined };
}
