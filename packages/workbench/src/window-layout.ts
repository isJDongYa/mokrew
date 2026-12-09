import { canvas, extent, fillGap, placeDock, resize, split, tabKey, withDefaultDocks } from './workbench.js';
import type { Direction, Layout, Rect, Tab } from './workbench.js';

export const dockNumbers = [1, 2, 3, 4, 5, 6, 7, 8] as const;
export type DockNumber = typeof dockNumbers[number];
const minimumSpan = 600;
const defaultAssignments = {
  sessions: 1, session: 2, files: 1, search: 1, approvals: 1, skills: 1, templates: 1, editor: 3, terminal: 4, browser: 3, archived: 2, growth: 2,
} as const satisfies Record<string, DockNumber>;
export type WindowKind = keyof typeof defaultAssignments;
export interface WindowDock {
  id: DockNumber;
  rect?: Rect;
  window?: WindowKind;
}
export interface OccupiedDock extends WindowDock {
  rect: Rect;
  window: WindowKind;
}
export interface WindowLayout {
  version?: 2;
  docks: WindowDock[];
  assignments: Record<WindowKind, DockNumber>;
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
  if (type === 'document' || type === 'image' || type === 'editor-empty') return 'editor';
  if (type === 'webpage') return 'browser';
  return Object.hasOwn(defaultAssignments, type) ? type as WindowKind : undefined;
}

export function initialWindowLayout(sideWidth = 2500): WindowLayout {
  const docks: WindowDock[] = dockNumbers.map(id => ({ id }));
  Object.assign(docks[0]!, { window: 'sessions', rect: { ...canvas, width: sideWidth } });
  Object.assign(docks[1]!, { window: 'session', rect: { ...canvas, x: sideWidth, width: extent - sideWidth } });
  return { version: 2, docks, assignments: { ...defaultAssignments }, focus: 2 };
}

export function occupiedDocks(layout: WindowLayout): OccupiedDock[] {
  return layout.docks.filter((dock): dock is OccupiedDock => dock.window !== undefined && dock.rect !== undefined);
}

export function displayedDocks(layout: WindowLayout, compact: boolean): OccupiedDock[] {
  const visible = occupiedDocks(layout);
  const focused = visible.find(dock => dock.id === (layout.maximized ?? (compact ? layout.focus : undefined)));
  return focused ? [{ ...focused, rect: { ...canvas } }] : visible;
}

function validRect(rect: Rect): boolean {
  return [rect.x, rect.y, rect.width, rect.height].every(Number.isInteger)
    && rect.x >= 0 && rect.y >= 0 && rect.width > 0 && rect.height > 0
    && rect.x + rect.width <= extent && rect.y + rect.height <= extent;
}

export function validWindowLayout(value: unknown): value is WindowLayout {
  if (!value || typeof value !== 'object') return false;
  const layout = value as WindowLayout;
  if (!Array.isArray(layout.docks) || layout.docks.length !== dockNumbers.length
    || !layout.assignments || typeof layout.assignments !== 'object') return false;
  for (const window of Object.keys(defaultAssignments) as WindowKind[]) {
    if (!dockNumbers.includes(layout.assignments[window])) return false;
  }
  if (layout.docks.some((dock, index) => !dock || dock.id !== dockNumbers[index]
    || dock.rect !== undefined && (!dock.rect || !validRect(dock.rect))
    || dock.window !== undefined && (!dock.rect || typeof dock.window !== 'string'
      || windowKind(dock.window) !== dock.window || layout.assignments[dock.window] !== dock.id))) return false;
  const visible = occupiedDocks(layout);
  if (visible.length ? !visible.some(dock => dock.id === layout.focus) : layout.focus !== undefined) return false;
  if (layout.maximized !== undefined && !visible.some(dock => dock.id === layout.maximized)) return false;
  if (visible.length && visible.reduce((total, { rect }) => total + rect.width * rect.height, 0) !== extent * extent) return false;
  return visible.every(({ rect: a }, index) => visible.slice(index + 1).every(({ rect: b }) =>
    a.x + a.width <= b.x || b.x + b.width <= a.x || a.y + a.height <= b.y || b.y + b.height <= a.y));
}

export function captureWindowLayout(layout: WindowLayout): WindowLayout {
  const captured = structuredClone(layout);
  delete captured.maximized;
  return captured;
}

export function readWindowLayoutPresets(value: unknown): WindowLayoutPreset[] {
  if (!Array.isArray(value)) return [];
  const presets = new Map<string, WindowLayoutPreset>();
  for (const item of value as Partial<WindowLayoutPreset>[]) {
    if (typeof item?.name !== 'string' || !validWindowLayout(item.layout)) continue;
    const name = item.name.trim();
    if (name && !presets.has(name)) presets.set(name, { name, layout: captureWindowLayout(item.layout) });
  }
  return [...presets.values()];
}

function hide(layout: WindowLayout, dock: WindowDock): void {
  if (dock.window === undefined) return;
  delete dock.window;
  fillGap(occupiedDocks(layout), dock.rect!);
}

function fits(rect: Rect): boolean {
  return rect.width >= minimumSpan && rect.height >= minimumSpan;
}

function widthwise(direction: Direction): boolean {
  return direction === 'left' || direction === 'right';
}

const rightEdge = (rect: Rect) => rect.x + rect.width;
const bottomEdge = (rect: Rect) => rect.y + rect.height;
const splitRatio = (span: number, expected: number) => Math.min(Math.max(expected, minimumSpan), span - minimumSpan) / span;

function expose(layout: WindowLayout, dock: WindowDock): void {
  if (dock.window !== undefined) return;
  const visible = occupiedDocks(layout);
  const center = visible.find(item => item.id === 2);
  const defaultCenter = center ?? visible.find(item => item.id === layout.focus) ?? visible[0];
  if (!defaultCenter) { dock.rect = { ...canvas }; return }
  const largest = visible.reduce((a, b) => a.rect.width * a.rect.height >= b.rect.width * b.rect.height ? a : b);
  const anchor = fits(defaultCenter.rect) ? defaultCenter : largest;
  if ((dock.id === 3 || dock.id === 4) && (!dock.rect || rightEdge(dock.rect) === extent)) {
    const neighbor = visible.find(item => item.id === (dock.id === 3 ? 4 : 3) && rightEdge(item.rect) === extent
      && (!center || item.rect.x >= rightEdge(center.rect)));
    if (neighbor && neighbor.rect.height >= 2 * minimumSpan) {
      const { height, y } = neighbor.rect;
      const upper = dock.id === 3;
      const cached = dock.rect;
      const anchored = cached && (upper ? cached.y === y : bottomEdge(cached) === bottomEdge(neighbor.rect));
      const wanted = anchored && cached.height < height ? cached.height : height * (upper ? .68 : .32);
      dock.rect = split(neighbor, upper ? 'up' : 'down', splitRatio(height, wanted));
      return;
    }
    if (!neighbor && rightEdge(anchor.rect) === extent && anchor.rect.width >= 2 * minimumSpan) {
      const { width } = anchor.rect;
      const savedWidth = dock.rect?.width;
      dock.rect = split(anchor, 'right', splitRatio(width, savedWidth && savedWidth <= width - minimumSpan ? savedWidth : width * .45));
      return;
    }
  }
  if (dock.rect && fits(dock.rect)) {
    const proposal = visible.map(item => ({ rect: { ...item.rect } }));
    const region = { rect: { ...dock.rect } };
    placeDock(proposal, region, undefined, undefined, proposal[visible.indexOf(anchor)]);
    if (fits(region.rect) && proposal.every(item => fits(item.rect))) {
      visible.forEach((item, index) => { item.rect = proposal[index]!.rect });
      dock.rect = region.rect;
      return;
    }
  }
  const [direction, ratio]: [Direction, number] = dock.id === 1 ? ['left', .25] : dock.id === 3 || dock.id === 4 ? ['right', .45]
    : [anchor.rect.width >= anchor.rect.height ? 'right' : 'down', .5];
  const span = widthwise(direction) ? anchor.rect.width : anchor.rect.height;
  if (span < 2 * minimumSpan) {
    dock.rect = split(largest, largest.rect.width >= largest.rect.height ? 'right' : 'down', .5);
    return;
  }
  dock.rect = split(anchor, direction, splitRatio(span, span * ratio));
}

export function upgradeWindowLayout(saved: WindowLayout): WindowLayout {
  if (!saved.assignments || typeof saved.assignments !== 'object' || Array.isArray(saved.assignments)) return saved;
  const missing = (['approvals', 'skills', 'templates'] as const).filter(window => !Object.hasOwn(saved.assignments, window));
  const layout = missing.length ? { ...saved, assignments: {
    ...saved.assignments, ...Object.fromEntries(missing.map(window => [window, defaultAssignments[window]])),
  } } : saved;
  if (layout.version === 2 || !validWindowLayout(layout)) return layout;
  const center = layout.docks[1];
  const terminal = layout.docks[3];
  if (layout.assignments.terminal !== 4 || !center?.rect || !terminal?.rect
    || terminal.window && terminal.window !== 'terminal') return { ...layout, version: 2 };
  const top = center.rect;
  const old = terminal.rect;
  if (old.x !== top.x || old.width !== top.width || old.y <= top.y
    || (terminal.window ? old.y !== bottomEdge(top) : bottomEdge(old) !== bottomEdge(top))) return { ...layout, version: 2 };
  const next = structuredClone(layout);
  next.version = 2;
  const lower = next.docks[3]!;
  if (lower.window) {
    hide(next, lower);
    delete lower.rect;
    expose(next, lower);
    lower.window = 'terminal';
  } else delete lower.rect;
  return validWindowLayout(next) ? next : { ...layout, version: 2 };
}

export function changeWindowLayout(layout: WindowLayout, action: WindowAction): WindowLayout {
  if (action.type === 'reset') return initialWindowLayout(action.sideWidth);
  const next = structuredClone(layout);
  const slot = (id: DockNumber) => next.docks[id - 1]!;
  switch (action.type) {
    case 'show': {
      const target = slot(action.dock ?? next.assignments[action.window]);
      const source = next.docks.find(dock => dock.window === action.window);
      expose(next, target);
      target.window = action.window;
      if (source && source !== target) hide(next, source);
      next.assignments[action.window] = target.id;
      next.focus = target.id;
      break;
    }
    case 'hide':
      for (const id of action.docks) hide(next, slot(id));
      break;
    case 'focus':
      if (slot(action.dock).window) next.focus = action.dock;
      break;
    case 'maximize':
      if (slot(action.dock).window) {
        next.maximized = next.maximized === action.dock ? undefined : action.dock;
        next.focus = action.dock;
      }
      break;
    case 'resize': {
      const visible = occupiedDocks(next);
      const target = visible.find(dock => dock.id === action.dock);
      if (target) resize(visible, target, action.direction, action.delta, action.minimum);
      break;
    }
    case 'split': {
      const anchor = occupiedDocks(next).find(item => item.id === action.dock);
      if (!anchor || anchor.window === action.window) return layout;
      const source = next.docks.find(dock => dock.window === action.window);
      if (source) hide(next, source);
      const preferred = source ?? slot(next.assignments[action.window]);
      const target = !preferred.window ? preferred : next.docks.find(dock => !dock.window);
      if (!target) throw new Error('八个 Dock 都已显示窗口');
      if ((widthwise(action.direction) ? anchor.rect.width : anchor.rect.height) < 2 * minimumSpan) {
        throw new Error('Dock 太小，无法拆分');
      }
      target.rect = split(anchor, action.direction, .5);
      target.window = action.window;
      next.assignments[action.window] = target.id;
      next.focus = target.id;
      next.maximized = undefined;
      break;
    }
  }
  if (next.focus === undefined || !slot(next.focus).window) next.focus = occupiedDocks(next)[0]?.id;
  if (next.maximized !== undefined && !slot(next.maximized).window) next.maximized = undefined;
  else if (next.maximized !== undefined && next.focus !== layout.focus) next.maximized = next.focus;
  if (!validWindowLayout(next)) throw new Error('Dock 布局无效，保留原布局');
  return next;
}

export function importWindowLayout(legacy: Layout): WindowLayout {
  const old = withDefaultDocks(legacy);
  const layout = initialWindowLayout();
  layout.docks = dockNumbers.map(id => ({ id }));
  const ordered = [...old.visible, ...old.folded];
  const mapped = new Map<string, DockNumber>();
  for (const [position, id] of [['left', 1], ['center', 2], ['right', 3], ['bottom', 4]] as const) {
    const prior = old.defaultDocks?.[position];
    if (prior && !mapped.has(prior)) mapped.set(prior, id);
  }
  for (const dock of ordered) {
    if (mapped.has(dock.id)) continue;
    const next = dockNumbers.find(id => ![...mapped.values()].includes(id));
    if (next !== undefined) mapped.set(dock.id, next);
  }

  // Every old visible rectangle participates in filling gaps, even if its active view has merged into another window.
  const visible = old.visible.map(dock => ({ old: dock, rect: { ...dock.rect } }));
  const claimed = new Set<WindowKind>();
  const slots = [...ordered].sort((a, b) => Number(b.id === old.focus) - Number(a.id === old.focus));
  const windows = new Map<string, WindowKind>();
  for (const dock of slots) {
    if (!old.visible.includes(dock)) continue;
    const id = mapped.get(dock.id);
    const top = dock.tabs.find(tab => tabKey(tab) === dock.active);
    const kind = top && windowKind(top.type);
    if (id === undefined || !kind || claimed.has(kind)) continue;
    claimed.add(kind);
    layout.assignments[kind] = id;
    windows.set(dock.id, kind);
  }
  for (const dock of slots) {
    const id = mapped.get(dock.id);
    if (id === undefined) continue;
    const top = dock.tabs.find(tab => tabKey(tab) === dock.active);
    const orderedTabs = top ? [top, ...dock.tabs.filter(tab => tab !== top)] : dock.tabs;
    for (const tab of orderedTabs) {
      const kind = windowKind(tab.type);
      if (!kind || claimed.has(kind)) continue;
      claimed.add(kind);
      layout.assignments[kind] = id;
    }
    if (!old.visible.includes(dock)) layout.docks[id - 1]!.rect = { ...dock.rect };
  }
  for (const entry of [...visible]) {
    const id = mapped.get(entry.old.id);
    const window = windows.get(entry.old.id);
    if (id !== undefined && window) continue;
    visible.splice(visible.indexOf(entry), 1);
    fillGap(visible, entry.rect);
  }
  for (const { old: dock, rect } of visible) {
    const id = mapped.get(dock.id)!;
    Object.assign(layout.docks[id - 1]!, { rect, window: windows.get(dock.id) });
  }
  layout.focus = occupiedDocks(layout).find(dock => dock.id === mapped.get(old.focus ?? ''))?.id ?? occupiedDocks(layout)[0]?.id;
  const maximized = mapped.get(old.maximized ?? '');
  if (occupiedDocks(layout).some(dock => dock.id === maximized)) layout.maximized = maximized;
  delete layout.version;
  return upgradeWindowLayout(layout);
}

export function editorTab(tab: Tab): boolean {
  return tab.type !== 'editor-empty' && windowKind(tab.type) === 'editor' && Boolean(tab.resource);
}
