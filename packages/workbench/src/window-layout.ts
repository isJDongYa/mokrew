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
import { setOptionalField, isObject, hasKey, tableKeys, itemAt, isList } from '@mokrew/contracts/field-values';
import { canvas, extent, resize } from './workbench.js';
import { contains, defaultPartition, minimumSpan, projectPartition, resizedPartition, splitPartition, validPartition } from './dock-partition.js';
import type { Partition } from './dock-partition.js';
import type { Direction, Rect, Tab } from './workbench.js';

export const dockNumbers = [1, 2, 3, 4, 5, 6, 7, 8] as const;
export type DockNumber = typeof dockNumbers[number];
const defaultAssignments = {
  sessions: 1, session: 2, files: 1, search: 1, approvals: 1, skills: 1, templates: 1, editor: 3, terminal: 4, browser: 3, archived: 2, growth: 2,
} as const satisfies Record<string, DockNumber>;
export type GrowthWindow = `growth:${string}/${string}`;
export type WindowKind = keyof typeof defaultAssignments | GrowthWindow;

export function growthWindow(value: unknown): value is GrowthWindow {
  return typeof value === 'string' && /^growth:[a-z][a-z0-9.-]+\/[a-zA-Z][a-zA-Z0-9_.-]{0,63}$/u.test(value);
}
export interface WindowDock {
  id: DockNumber;
  window?: WindowKind;
}
export interface OccupiedDock extends WindowDock {
  rect: Rect;
  window: WindowKind;
}
export interface WindowLayout {
  partition: Partition;
  docks: WindowDock[];
  assignments: Record<keyof typeof defaultAssignments, DockNumber> & Partial<Record<GrowthWindow, DockNumber>>;
  focus?: DockNumber;
  maximized?: DockNumber;
}

export interface WindowLayoutPreset {
  name: string;
  layout: WindowLayout;
}

export type WindowAction =
  | { type: 'show'; window: WindowKind; dock?: DockNumber }
  | { type: 'hide'; docks: DockNumber[] }
  | { type: 'focus' | 'maximize'; dock: DockNumber }
  | { type: 'resize'; dock: DockNumber; direction: Direction; delta: number; minimum: number }
  | { type: 'split'; dock: DockNumber; direction: Direction; window: WindowKind }
  | { type: 'reset'; sideWidth: number };

export function windowKind(type: string): WindowKind | undefined {
  if (type === 'growth-editor' || type === 'document' || type === 'image' || type === 'editor-empty') return 'editor';
  if (type === 'webpage') return 'browser';
  return hasKey(defaultAssignments, type) ? type : undefined;
}

export function initialWindowLayout(sideWidth = 2500): WindowLayout {
  sideWidth = Math.max(minimumSpan, Math.min(extent - minimumSpan, Math.round(sideWidth)));
  const docks: WindowDock[] = dockNumbers.map(id => ({ id }));
  itemAt(docks, 0).window = 'sessions';
  itemAt(docks, 1).window = 'session';
  return { partition: defaultPartition(sideWidth), docks, assignments: { ...defaultAssignments }, focus: 2 };
}

export function occupiedDocks(layout: WindowLayout): OccupiedDock[] {
  return projectPartition(layout.partition, layout.docks);
}

export function displayedDocks(layout: WindowLayout, compact: boolean): OccupiedDock[] {
  const visible = occupiedDocks(layout);
  const focused = visible.find(dock => dock.id === (layout.maximized ?? (compact ? layout.focus : undefined)));
  return focused ? [{ ...focused, rect: { ...canvas } }] : visible;
}

export function validWindowLayout(value: unknown): value is WindowLayout {
  if (!isObject(value)) return false;
  const { docks, assignments, partition, focus, maximized } = value;
  if (!isList(docks) || docks.length !== dockNumbers.length || !isObject(assignments)) return false;
  for (const window of tableKeys(defaultAssignments)) {
    if (!dockNumbers.some(id => id === assignments[window])) return false;
  }
  for (const [key, id] of Object.entries(assignments)) {
    if (!hasKey(defaultAssignments, key) && (!growthWindow(key) || !dockNumbers.some(n => n === id))) return false;
  }
  if (!docks.every((dock, index): dock is WindowDock => isObject(dock) && dock.id === dockNumbers[index]
    && (dock.window === undefined || (hasKey(defaultAssignments, dock.window) || growthWindow(dock.window)) && assignments[dock.window] === dock.id))) return false;
  if (!validPartition(partition, docks)) return false;
  return (docks.some(dock => dock.window) ? docks.some(dock => dock.id === focus && dock.window) : focus === undefined)
    && (maximized === undefined || maximized === focus);
}

// Store only the normal split tree. Full-window and compact views are transient.
export function captureWindowLayout({ partition, docks, assignments, focus }: WindowLayout): WindowLayout {
  return { partition, docks, assignments, ...(focus !== undefined && { focus }) };
}

export function restoreWindowLayout(value: unknown, sideWidth: number): WindowLayout {
  return validWindowLayout(value) ? captureWindowLayout(value) : initialWindowLayout(sideWidth);
}

export function readWindowLayoutPresets(value: unknown): WindowLayoutPreset[] {
  if (!isList(value)) return [];
  const presets = new Map<string, WindowLayoutPreset>();
  for (const item of value) {
    if (!isObject(item) || typeof item.name !== 'string') continue;
    const name = item.name.trim();
    if (!name || presets.has(name)) continue;
    if (validWindowLayout(item.layout)) presets.set(name, { name, layout: captureWindowLayout(item.layout) });
  }
  return [...presets.values()];
}

function addSlot(root: Partition, layout: WindowLayout, id: DockNumber): Partition {
  if (contains(root, id)) return root;
  const visible = occupiedDocks(layout);
  const primary = visible.find(item => item.id === 2) ?? visible.find(item => item.id === layout.focus);
  const anchor = primary && Math.max(primary.rect.width, primary.rect.height) >= 2 * minimumSpan ? primary
    : visible.sort((a, b) => b.rect.width * b.rect.height - a.rect.width * a.rect.height)[0];
  if (!anchor) return { axis: 'x', share: .5, first: root, second: id };
  return splitPartition(root, anchor.id, id, anchor.rect.width >= anchor.rect.height ? 'right' : 'down');
}

export function changeWindowLayout(layout: WindowLayout, action: WindowAction): WindowLayout {
  if (action.type === 'reset') return initialWindowLayout(action.sideWidth);
  const next = structuredClone(layout);
  const slot = (id: DockNumber) => itemAt(next.docks, id - 1);
  switch (action.type) {
    case 'show': {
      const id = action.dock ?? next.assignments[action.window] ?? next.docks.find(dock => !dock.window)?.id;
      if (!id) throw new Error('八个 Dock 都已显示窗口');
      const target = slot(id);
      const source = next.docks.find(dock => dock.window === action.window);
      next.partition = addSlot(next.partition, next, target.id);
      target.window = action.window;
      if (source && source !== target) delete source.window;
      next.assignments[action.window] = target.id;
      next.focus = target.id;
      break;
    }
    case 'hide':
      for (const id of action.docks) delete slot(id).window;
      break;
    case 'focus':
      if (slot(action.dock).window) next.focus = action.dock;
      break;
    case 'maximize':
      if (slot(action.dock).window) {
        setOptionalField(next, 'maximized', next.maximized === action.dock ? undefined : action.dock);
        next.focus = action.dock;
      }
      break;
    case 'resize': {
      const visible = occupiedDocks(next);
      const target = visible.find(dock => dock.id === action.dock);
      if (target && !next.maximized) {
        resize(visible, target, action.direction, action.delta, action.minimum);
        next.partition = resizedPartition(next.partition, visible);
      }
      break;
    }
    case 'split': {
      const anchor = occupiedDocks(next).find(item => item.id === action.dock);
      if (!anchor || anchor.window === action.window) return layout;
      const preferredId = next.assignments[action.window];
      const preferred = preferredId && slot(preferredId);
      const target = preferred && (!preferred.window || preferred.window === action.window) ? preferred
        : next.docks.find(dock => !dock.window && dock.id > 4 && growthWindow(action.window))
          ?? next.docks.find(dock => !dock.window);
      if (!target) throw new Error('八个 Dock 都已显示窗口');
      if (!target.window && ((action.direction === 'left' || action.direction === 'right') ? anchor.rect.width : anchor.rect.height) < 2 * minimumSpan) {
        throw new Error('Dock 太小，无法拆分');
      }
      next.partition = splitPartition(next.partition, anchor.id, target.id, action.direction);
      target.window = action.window;
      next.assignments[action.window] = target.id;
      next.focus = target.id;
      delete next.maximized;
      break;
    }
  }
  if (next.focus === undefined || !slot(next.focus).window) setOptionalField(next, 'focus', next.docks.find(dock => dock.window)?.id);
  if (next.maximized !== undefined && !slot(next.maximized).window) delete next.maximized;
  else if (next.maximized !== undefined && next.focus !== layout.focus) setOptionalField(next, 'maximized', next.focus);
  if (!validWindowLayout(next)) throw new Error('Dock 布局无效，保留原布局');
  return next;
}

// Each view has its own stable dock identity. Honour an explicit move on reopen,
// but do not displace an unrelated window which has since taken that slot.
export function showGrowthWindow(layout: WindowLayout, window: GrowthWindow, surface: 'panel' | 'sidebar' | 'bottom') {
  const saved = layout.assignments[window];
  const assigned = saved && layout.docks[saved - 1]?.window;
  if (saved && (!assigned || assigned === window)) return changeWindowLayout(layout, { type: 'show', window, dock: saved });
  const docks = occupiedDocks(layout);
  const side = surface === 'sidebar';
  const direction = side ? 'left' : surface === 'bottom' ? 'down' : 'right';
  if (side && (!layout.docks[0]?.window || layout.docks[0]?.window === 'sessions')) {
    return changeWindowLayout(layout, { type: 'show', window, dock: 1 });
  }
  const space = (dock: OccupiedDock) => direction === 'down' ? dock.rect.height : dock.rect.width;
  const candidates = docks.filter(dock => space(dock) >= 2 * minimumSpan);
  const anchor = candidates.find(dock => dock.window === 'session')
    ?? candidates.sort((a, b) => b.rect.width * b.rect.height - a.rect.width * a.rect.height)[0];
  if (!anchor) return changeWindowLayout(layout, { type: 'show', window, dock: side ? 1 : 3 });
  return changeWindowLayout(layout, { type: 'split', window, dock: anchor.id, direction });
}

export function editorTab(tab: Tab): boolean {
  return tab.type !== 'editor-empty' && windowKind(tab.type) === 'editor' && Boolean(tab.resource);
}
