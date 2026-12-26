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
import { omitUndefined } from '@mokrew/contracts/field-values';
import type { Session, Workspace } from '@mokrew/contracts/schema';

export { followEvents } from './follow-events.js';

export const extent = 10_000;
export type Direction = 'left' | 'right' | 'up' | 'down';
export interface Rect { x: number; y: number; width: number; height: number }
export interface ToolOwner { sessionId?: string; homeWorkspaceId?: string }
export function toolOwnerKey(owner: ToolOwner): string | undefined {
  return owner.sessionId ?? (owner.homeWorkspaceId ? 'home:' + owner.homeWorkspaceId : undefined);
}
export function toolOwnerArgs(owner: ToolOwner): { session?: string; homeWorkspace?: string } {
  return omitUndefined({ session: owner.sessionId, homeWorkspace: owner.homeWorkspaceId });
}
export interface Tab extends ToolOwner {
  type: string;
  resource?: string;
  workspaceId?: string;
  path?: string;
  localFile?: string;
  mime?: string;
  readOnly?: boolean;
  name: string;
}
export interface SessionHome { workspace?: string }
export function sessionDraftKey(home: SessionHome): string {
  return home.workspace ? 'new:workspace:' + home.workspace : 'new';
}
export const canvas = { x: 0, y: 0, width: extent, height: extent };
interface SizedDock { rect: Rect }
const xs = (rect: Rect) => rect.x + rect.width;
const ys = (rect: Rect) => rect.y + rect.height;
export function tabKey(tab: Tab): string {
  if (tab.localFile && tab.type==='document' && /\.pdf$/iu.test(tab.localFile)) {
    return JSON.stringify(['local-file', tab.localFile, toolOwnerKey(tab)]);
  }
  if (tab.localFile) return JSON.stringify(['local-file', tab.localFile]);
  const key = [tab.type, tab.resource ?? '', tab.workspaceId ?? ''];
  if (tab.type === 'growth-editor') key.push(tab.path ?? '', tab.readOnly ? 'read' : 'write');
  const owner = toolOwnerKey(tab);
  if (owner) key.push(owner);
  return JSON.stringify(key);
}

function boundaryDocks<T extends SizedDock>(visible: T[], active: T, direction: Direction) {
  const horizontal = direction === 'left' || direction === 'right';
  const before = direction === 'left' || direction === 'up';
  const start = (rect: Rect) => horizontal ? rect.x : rect.y;
  const end = (rect: Rect) => horizontal ? xs(rect) : ys(rect);
  const low = (rect: Rect) => horizontal ? rect.y : rect.x;
  const high = (rect: Rect) => horizontal ? ys(rect) : xs(rect);
  const boundary = before ? start(active.rect) : end(active.rect);
  const possible = visible.filter(item => start(item.rect) === boundary || end(item.rect) === boundary);
  let first = low(active.rect);
  let last = high(active.rect);
  const matched = new Set<T>();
  for (;;) {
    const next = possible.filter(item => !matched.has(item) && low(item.rect) < last && high(item.rect) > first);
    if (!next.length) break;
    for (const item of next) {
      matched.add(item);
      first = Math.min(first, low(item.rect));
      last = Math.max(last, high(item.rect));
    }
  }
  return {
    leading: [...matched].filter(item => end(item.rect) === boundary),
    trailing: [...matched].filter(item => start(item.rect) === boundary),
    horizontal,
  };
}
export function resize(visible: SizedDock[], active: SizedDock, direction: Direction, delta: number, minimum: number): void {
  const { leading: a, trailing: b, horizontal } = boundaryDocks(visible, active, direction);
  if (!a.length || !b.length) return;
  const span = (item: SizedDock) => horizontal ? item.rect.width : item.rect.height;
  const min = Math.max(...a.map(item => Math.min(minimum, span(item)) - span(item)));
  const max = Math.min(...b.map(item => span(item) - Math.min(minimum, span(item))));
  const amount = Math.round(Math.max(min, Math.min(max, delta)));
  for (const item of a) if (horizontal) item.rect.width += amount; else item.rect.height += amount;
  for (const item of b) {
    if (horizontal) { item.rect.x += amount; item.rect.width -= amount }
    else { item.rect.y += amount; item.rect.height -= amount }
  }
}

export function shrinkingDocks<T extends SizedDock>(visible: T[], active: T, direction: Direction, delta: number, threshold: number): T[] {
  const { leading, trailing, horizontal } = boundaryDocks(visible, active, direction);
  if (!leading.length || !trailing.length || !delta) return [];
  const shrinking = delta < 0 ? leading : trailing;
  return shrinking.filter(dock => (horizontal ? dock.rect.width : dock.rect.height) - Math.abs(delta) < threshold);
}

export type SessionTreeRow =
  | { kind: 'workspace'; key: string; depth: 0; workspace?: Workspace; expandable: true }
  | { kind: 'session'; key: string; depth: number; session: Session; expandable: boolean };

export function sessionTreeRows(workspaces: readonly Workspace[], sessions: readonly Session[], folds: ReadonlySet<string>,
  defaultWorkspaceId?: string): SessionTreeRow[] {
  return groupedSessionRows(workspaces, sessions.filter(session => !session.archive), folds,
    session => session.workspaceId, !defaultWorkspaceId);
}

export function archivedSessionTreeRows(workspaces: readonly Workspace[], sessions: readonly Session[], folds: ReadonlySet<string>): SessionTreeRow[] {
  const archived = sessions.filter(session => session.archive);
  const used = new Set(archived.map(session => session.archive?.workspaceId));
  const groups = new Map(workspaces.filter(workspace => used.has(workspace.id)).map(workspace => [workspace.id, workspace]));
  for (const { archive } of archived) {
    const id = archive?.workspaceId;
    if (id && !groups.has(id)) groups.set(id, { id, name: archive.workspaceName || id });
  }
  return groupedSessionRows([...groups.values()], archived, folds, session => session.archive?.workspaceId);
}

function groupedSessionRows(workspaces: readonly Workspace[], sessions: readonly Session[], folds: ReadonlySet<string>,
  workspaceFor: (session: Session) => string | undefined, showEmptyUnassigned = false): SessionTreeRow[] {
  const groups = new Map<string | undefined, Session[]>(workspaces.map(workspace => [workspace.id, []]));
  const unassigned: Session[] = [];
  const visible = new Map(sessions.map(session => [session.id, session]));
  const children = new Map<string, Session[]>();
  for (const session of visible.values()) {
    const workspace = workspaceFor(session);
    const parent = session.parentId ? visible.get(session.parentId) : undefined;
    if (parent && workspaceFor(parent) === workspace) {
      const branch = children.get(parent.id) ?? [];
      branch.push(session);
      children.set(parent.id, branch);
    } else {
      (groups.get(workspace) ?? unassigned).push(session);
    }
  }

  const rows: SessionTreeRow[] = [];
  const append = (session: Session, depth: number): void => {
    const branch = children.get(session.id);
    rows.push({ kind: 'session', key: session.id, depth, session, expandable: Boolean(branch) });
    if (branch && !folds.has(session.id)) for (const child of branch) append(child, depth + 1);
  };
  for (const workspace of showEmptyUnassigned || unassigned.length ? [...workspaces, undefined] : workspaces) {
    const key = 'workspace:' + (workspace?.id ?? '');
    rows.push({ kind: 'workspace', key, depth: 0, ...(workspace !== undefined && { workspace }), expandable: true });
    if (!folds.has(key)) for (const session of groups.get(workspace?.id) ?? unassigned) append(session, 1);
  }
  return rows;
}

export function menuRect(anchor: Rect, size: { width: number; height: number }, viewport: Rect,
  options: { point?: boolean; side?: 'top' | 'bottom' | 'right'; gap?: number; padding?: number } = {}): Rect {
  const padding = options.padding ?? 1;
  const gap = options.gap ?? 0;
  const left = viewport.x + padding;
  const top = viewport.y + padding;
  const right = xs(viewport) - padding;
  const bottom = ys(viewport) - padding;
  const horizontal = options.side === 'right';
  const next = (horizontal ? xs(anchor) : ys(anchor)) + gap;
  const back = (horizontal ? anchor.x : anchor.y) - gap;
  const forwardSpace = (horizontal ? right : bottom) - next;
  const backwardSpace = back - (horizontal ? left : top);
  const desired = horizontal ? size.width : size.height;
  const reverse = options.side === 'top'
    ? backwardSpace >= desired || backwardSpace >= forwardSpace
    : forwardSpace < desired && backwardSpace > forwardSpace;
  const capacity = Math.max(0, reverse ? backwardSpace : forwardSpace);
  const width = Math.max(0, Math.min(size.width, right - left, horizontal && capacity > 0 ? capacity : size.width));
  const height = Math.max(0, Math.min(size.height, bottom - top, !horizontal && capacity > 0 ? capacity : size.height));
  const clamp = (n: number, min: number, max: number) => Math.max(min, Math.min(n, Math.max(min, max)));
  const x = horizontal ? (reverse ? back - width : next)
    : options.point && right - anchor.x < width && anchor.x - left > right - anchor.x ? anchor.x - width : anchor.x;
  const y = horizontal ? anchor.y : reverse ? back - height : next;
  return { x: clamp(x, left, right - width), y: clamp(y, top, bottom - height), width, height };
}
