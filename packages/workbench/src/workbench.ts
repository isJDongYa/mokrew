import type { Session, Workspace } from '@mokrew/contracts/schema';

export { followEvents } from './follow-events.js';

export const extent = 10_000;
export type Direction = 'left' | 'right' | 'up' | 'down';
const dockPositions = ['left', 'center', 'right', 'bottom'] as const;
type DockPosition = typeof dockPositions[number];
const viewPositions = new Map<string, DockPosition>([
  ['sessions', 'left'], ['files', 'left'], ['search', 'left'], ['skills', 'left'], ['templates', 'left'],
  ['session', 'center'], ['archived', 'center'], ['settings', 'center'],
  ['editor', 'right'], ['editor-empty', 'right'], ['document', 'right'], ['image', 'right'], ['browser', 'right'], ['webpage', 'right'],
  ['terminal', 'bottom'],
]);
export interface Rect { x: number; y: number; width: number; height: number }
export interface ToolOwner { sessionId?: string; homeWorkspaceId?: string }
export function toolOwnerKey(owner: ToolOwner): string | undefined {
  return owner.sessionId ?? (owner.homeWorkspaceId ? 'home:' + owner.homeWorkspaceId : undefined);
}
export function toolOwnerArgs(owner: ToolOwner): { session?: string; homeWorkspace?: string } {
  return { session: owner.sessionId, homeWorkspace: owner.homeWorkspaceId };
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
export function sessionDraftKey(home: SessionHome, defaultWorkspace?: string): string {
  return home.workspace && home.workspace !== defaultWorkspace ? 'new:workspace:' + home.workspace : 'new';
}
export interface Dock {
  id: string;
  rect: Rect;
  tabs: Tab[];
  active: string;
}
export interface Layout {
  visible: Dock[];
  folded: Dock[];
  focus?: string;
  maximized?: string;
  defaultDocks?: Partial<Record<DockPosition, string>>;
}
export type DockAction =
  | { type: 'open'; tab: Tab; dock?: string; placement?: 'default' }
  | { type: 'focus'; dock: string; tab?: string }
  | { type: 'close'; dock: string; tab: string }
  | { type: 'move'; source: string; tab: string; target: string; index?: number }
  | { type: 'split'; target: string; direction: Direction; tab: Tab; ratio?: number }
  | { type: 'resize'; dock: string; direction: Direction; delta: number; minimum: number }
  | { type: 'fold'; dock: string; also?: string[] }
  | { type: 'restore'; dock: string; target?: string; direction?: Direction }
  | { type: 'maximize'; dock: string }
  | { type: 'preset'; count: 1 | 2 | 4 | 8 };

export const canvas = { x: 0, y: 0, width: extent, height: extent };
interface SizedDock { rect: Rect }
const area = (rect: Rect) => rect.width * rect.height;
const xs = (rect: Rect) => rect.x + rect.width;
const ys = (rect: Rect) => rect.y + rect.height;
export function tabKey(tab: Tab): string {
  if (tab.localFile && tab.type==='document' && /\.pdf$/iu.test(tab.localFile)) {
    return JSON.stringify(['local-file', tab.localFile, toolOwnerKey(tab)]);
  }
  if (tab.localFile) return JSON.stringify(['local-file', tab.localFile]);
  const key = [tab.type, tab.resource ?? '', tab.workspaceId ?? ''];
  const owner = toolOwnerKey(tab);
  if (owner) key.push(owner);
  return JSON.stringify(key);
}
function dock(rect: Rect, tabs: Tab[]): Dock { return { id: crypto.randomUUID(), rect, tabs, active: tabKey(tabs[0]!) } }
function overlap(a: Rect, b: Rect): boolean { return a.x < xs(b) && b.x < xs(a) && a.y < ys(b) && b.y < ys(a) }
export function initialLayout(sideWidth = 2500): Layout {
  const left = dock({ x: 0, y: 0, width: sideWidth, height: extent }, [{ type: 'sessions', name: '会话树' }]);
  const center = dock({ x: sideWidth, y: 0, width: extent - sideWidth, height: extent }, [{ type: 'session', name: '会话' }]);
  return { visible: [left, center], folded: [], focus: center.id, defaultDocks: { left: left.id, center: center.id } };
}

export function validLayout(layout: Layout): boolean {
  const known = [...layout.visible, ...layout.folded];
  if (layout.visible.length ? !layout.visible.some(dock => dock.id === layout.focus) : layout.focus !== undefined) return false;
  if (layout.maximized && !layout.visible.some(dock => dock.id === layout.maximized)) return false;
  if (new Set(known.map(entry => entry.id)).size !== known.length) return false;
  const defaults = layout.defaultDocks;
  if (defaults !== undefined && (!defaults || typeof defaults !== 'object' || Array.isArray(defaults)
    || Object.entries(defaults).some(([position, id]) => !dockPositions.some(value => value === position)
      || !known.some(item => item.id === id)))) return false;
  const keys = known.flatMap(entry => entry.tabs.map(tabKey));
  if (new Set(keys).size !== keys.length || known.some(entry => typeof entry.id !== 'string' || !entry.tabs.some(tab => tabKey(tab) === entry.active))) return false;
  if (layout.visible.length > 8 || layout.visible.length > 0 && layout.visible.reduce((sum, entry) => sum + area(entry.rect), 0) !== area(canvas)) return false;
  return layout.visible.every((entry, i) => {
    const rect = entry.rect;
    return rect.x >= 0 && rect.y >= 0 && rect.width > 0 && rect.height > 0
      && xs(rect) <= extent && ys(rect) <= extent
      && !layout.visible.slice(i + 1).some(other => overlap(other.rect, rect));
  });
}

export function withDefaultDocks(layout: Layout): Layout {
  if (layout.defaultDocks) return layout;
  const known = [...layout.visible, ...layout.folded];
  const hasViewIn = (dock: Dock, position: DockPosition) => dock.tabs.some(tab => viewPositions.get(tab.type) === position);
  const left = known.find(dock => dock.rect.x === 0 && dock.tabs.some(tab => tab.type === 'sessions'))
    ?? known.find(dock => dock.rect.x === 0 && hasViewIn(dock, 'left'));
  const center = known.filter(dock => (!left || dock.rect.x >= xs(left.rect)) && hasViewIn(dock, 'center'))
    .sort((a, b) => a.rect.x - b.rect.x || a.rect.y - b.rect.y)[0]
    ?? (left?.rect.width === extent && hasViewIn(left, 'center') ? left : undefined);
  const right = known.find(dock => dock !== center && dock !== left && hasViewIn(dock, 'right')
    && (!center || dock.rect.x >= xs(center.rect)));
  const bottom = known.find(dock => dock !== center && dock !== left && dock !== right && hasViewIn(dock, 'bottom')
    && (!center || dock.rect.y >= ys(center.rect) && dock.rect.x < xs(center.rect) && xs(dock.rect) > center.rect.x));
  const defaultDocks: Layout['defaultDocks'] = {};
  if (left) defaultDocks.left = left.id;
  if (center) defaultDocks.center = center.id;
  if (right) defaultDocks.right = right.id;
  if (bottom) defaultDocks.bottom = bottom.id;
  return { ...layout, defaultDocks };
}

function bounds(rects: Rect[]): Rect {
  const x = Math.min(...rects.map(rect => rect.x));
  const y = Math.min(...rects.map(rect => rect.y));
  return { x, y, width: Math.max(...rects.map(xs)) - x, height: Math.max(...rects.map(ys)) - y };
}
export function partitions(rect: Rect, count: number, columns: number): Rect[] {
  const rows = Math.ceil(count / columns);
  return Array.from({ length: count }, (_, index) => {
    const row = Math.floor(index / columns);
    const col = index % columns;
    const onRow = Math.min(columns, count - row * columns);
    const x = rect.x + Math.floor(rect.width * col / onRow);
    const y = rect.y + Math.floor(rect.height * row / rows);
    return { x, y, width: rect.x + Math.floor(rect.width * (col + 1) / onRow) - x,
      height: rect.y + Math.floor(rect.height * (row + 1) / rows) - y };
  });
}
function cover(segments: [number, number][], from: number, to: number): boolean {
  segments.sort(([a], [b]) => a - b);
  let position = from;
  for (const [start, end] of segments) {
    if (start !== position || end > to) return false;
    position = end;
  }
  return position === to;
}
export function fillGap(visible: SizedDock[], gap: Rect): void {
  if (!visible.length) return;
  const neighbors: { docks: SizedDock[]; span: (rect: Rect) => [number, number]; from: number; to: number; extend: (rect: Rect) => void }[] = [
    { docks: visible.filter(item => xs(item.rect) === gap.x && item.rect.y >= gap.y && ys(item.rect) <= ys(gap)),
      span: rect => [rect.y, ys(rect)], from: gap.y, to: ys(gap), extend: rect => { rect.width += gap.width } },
    { docks: visible.filter(item => item.rect.x === xs(gap) && item.rect.y >= gap.y && ys(item.rect) <= ys(gap)),
      span: rect => [rect.y, ys(rect)], from: gap.y, to: ys(gap), extend: rect => { rect.x = gap.x; rect.width += gap.width } },
    { docks: visible.filter(item => ys(item.rect) === gap.y && item.rect.x >= gap.x && xs(item.rect) <= xs(gap)),
      span: rect => [rect.x, xs(rect)], from: gap.x, to: xs(gap), extend: rect => { rect.height += gap.height } },
    { docks: visible.filter(item => item.rect.y === ys(gap) && item.rect.x >= gap.x && xs(item.rect) <= xs(gap)),
      span: rect => [rect.x, xs(rect)], from: gap.x, to: xs(gap), extend: rect => { rect.y = gap.y; rect.height += gap.height } },
  ];
  const adjacent = neighbors.filter(group => cover(group.docks.map(item => group.span(item.rect)), group.from, group.to))
    .sort((a, b) => a.docks.length - b.docks.length)[0];
  if (adjacent) { for (const item of adjacent.docks) adjacent.extend(item.rect); return }

  let best: { group: SizedDock[]; rect: Rect } | undefined;
  for (let mask = 1; mask < 2 ** visible.length; mask += 1) {
    const group = visible.filter((_, i) => Boolean(mask & (1 << i)));
    if (best && group.length >= best.group.length) continue;
    const rects = [gap, ...group.map(item => item.rect)];
    const rect = bounds(rects);
    if (rects.reduce((sum, part) => sum + area(part), 0) === area(rect)) best = { group, rect };
  }
  if (!best) throw new Error('无法补齐释放的 Dock 区域');
  const rects = partitions(best.rect, best.group.length, best.rect.width >= best.rect.height ? best.group.length : 1);
  best.group.forEach((item, index) => { item.rect = rects[index]! });
}
function takeTab(layout: Layout, target: Dock, tab: string): Tab {
  const index = target.tabs.findIndex(entry => tabKey(entry) === tab);
  if (index < 0) throw new Error('标签已关闭');
  const [value] = target.tabs.splice(index, 1);
  if (!target.tabs.length) {
    const visible = layout.visible.includes(target);
    layout.visible = layout.visible.filter(entry => entry !== target);
    layout.folded = layout.folded.filter(entry => entry !== target);
    if (visible) fillGap(layout.visible, target.rect);
  } else if (target.active === tab) target.active = tabKey(target.tabs[Math.min(index, target.tabs.length - 1)]!);
  return value!;
}
export function split(target: SizedDock, direction: Direction, fraction: number): Rect {
  const piece = { ...target.rect };
  const horizontal = direction === 'left' || direction === 'right';
  const before = direction === 'up' || direction === 'left';
  const span = horizontal ? piece.width : piece.height;
  const amount = Math.max(1, Math.min(span - 1, Math.round(span * fraction)));
  if (span < 2) throw new Error('Dock 太小，无法拆分');
  if (horizontal) {
    piece.width = amount;
    target.rect.width -= amount;
    if (before) target.rect.x += amount;
    else piece.x = xs(target.rect);
  } else {
    piece.height = amount;
    target.rect.height -= amount;
    if (before) target.rect.y += amount;
    else piece.y = ys(target.rect);
  }
  return piece;
}

function difference(rect: Rect, cut: Rect): Rect | undefined {
  const x = Math.max(rect.x, cut.x);
  const y = Math.max(rect.y, cut.y);
  const untilX = Math.min(xs(rect), xs(cut));
  const untilY = Math.min(ys(rect), ys(cut));
  if (x >= untilX || y >= untilY) return { ...rect };
  if (x === rect.x && untilX === xs(rect)) {
    if (y === rect.y && untilY < ys(rect)) return { ...rect, y: untilY, height: ys(rect) - untilY };
    if (untilY === ys(rect) && y > rect.y) return { ...rect, height: y - rect.y };
  }
  if (y === rect.y && untilY === ys(rect)) {
    if (x === rect.x && untilX < xs(rect)) return { ...rect, x: untilX, width: xs(rect) - untilX };
    if (untilX === xs(rect) && x > rect.x) return { ...rect, width: x - rect.x };
  }
  return undefined;
}

function focusedDock(layout: Layout): Dock | undefined {
  return layout.visible.find(dock => dock.id === layout.focus) ?? layout.visible[0];
}

function restoreDock(layout: Layout, item: Dock, target?: Dock, direction?: Direction): void {
  if (layout.visible.length >= 8) throw new Error('最多八个可见 Dock');
  placeDock(layout.visible, item, target, direction, focusedDock(layout));
  layout.folded = layout.folded.filter(entry => entry !== item);
  layout.visible.push(item);
  layout.focus = item.id;
}

export function placeDock(visible: SizedDock[], item: SizedDock, target?: SizedDock, direction?: Direction, focus?: SizedDock): void {
  if (!visible.length) item.rect = { ...canvas };
  else {
    const clipped = visible.map(entry => difference(entry.rect, item.rect));
    if (!target && clipped.every(Boolean)) visible.forEach((entry, i) => { entry.rect = clipped[i]! });
    else {
      const anchor = target ?? focus ?? visible[0]!;
      const dx = item.rect.x + item.rect.width / 2 - anchor.rect.x - anchor.rect.width / 2;
      const dy = item.rect.y + item.rect.height / 2 - anchor.rect.y - anchor.rect.height / 2;
      const original: Direction = Math.abs(dy) > Math.abs(dx) ? dy < 0 ? 'up' : 'down' : dx <= 0 ? 'left' : 'right';
      const side = direction ?? original;
      const fraction = side === 'left' || side === 'right'
        ? item.rect.width / (item.rect.width + anchor.rect.width)
        : item.rect.height / (item.rect.height + anchor.rect.height);
      item.rect = split(anchor, side, fraction);
    }
  }
}

function addTab(layout: Layout, tab: Tab, target?: Dock): Dock {
  if (target) {
    target.tabs.push(tab);
    target.active = tabKey(tab);
  } else {
    target = dock({ ...canvas }, [tab]);
    layout.visible.push(target);
  }
  layout.focus = target.id;
  return target;
}

function defaultSplit(layout: Layout, position: DockPosition): { target?: Dock; direction: Direction; ratio: number } {
  const at = (role: DockPosition) => layout.visible.find(dock => dock.id === layout.defaultDocks?.[role]);
  const center = at('center');
  const left = at('left');
  const right = at('right');
  const bottom = at('bottom');
  const focus = focusedDock(layout);
  switch (position) {
    case 'left': return { target: center ?? right ?? bottom ?? focus, direction: 'left', ratio: 0.25 };
    case 'right': return { target: center ?? left ?? bottom ?? focus, direction: 'right', ratio: 0.45 };
    case 'bottom': return { target: center ?? right ?? left ?? focus, direction: 'down', ratio: 0.30 };
    case 'center':
      if (bottom) return { target: bottom, direction: 'up', ratio: 0.70 };
      if (right) return { target: right, direction: 'left', ratio: 0.55 };
      return { target: left ?? focus, direction: 'right', ratio: 0.75 };
  }
}

function addDefaultTab(layout: Layout, tab: Tab, position: DockPosition): void {
  const defaults = layout.defaultDocks!;
  const id = defaults[position];
  const existing = layout.visible.find(dock => dock.id === id);
  if (existing) { addTab(layout, tab, existing); return }
  const folded = layout.folded.find(dock => dock.id === id);
  if (folded && layout.visible.length < 8) {
    restoreDock(layout, folded);
    addTab(layout, tab, folded);
    return;
  }

  const { target, direction, ratio } = defaultSplit(layout, position);
  if (!target) { defaults[position] = addTab(layout, tab).id; return }
  const horizontal = direction === 'left' || direction === 'right';
  if (layout.visible.length >= 8 || (horizontal ? target.rect.width : target.rect.height) < 2) {
    addTab(layout, tab, target);
    return;
  }

  // Split the entire outer edge when the terminal is already aligned under the center.
  const below = horizontal && target.id === defaults.center && layout.visible.find(dock => dock.id === defaults.bottom
    && dock.rect.x === target.rect.x && dock.rect.width === target.rect.width && dock.rect.y === ys(target.rect));
  const rect = split(target, direction, ratio);
  if (below) {
    below.rect.x = target.rect.x;
    below.rect.width = target.rect.width;
    rect.height += below.rect.height;
  }
  const item = dock(rect, [tab]);
  layout.visible.push(item);
  layout.focus = defaults[position] = item.id;
  layout.maximized = undefined;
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

export function changeLayout(state: Layout, action: DockAction): Layout {
  const position = action.type === 'open' && !action.dock && action.placement === 'default' ? viewPositions.get(action.tab.type) : undefined;
  const next = structuredClone(position ? withDefaultDocks(state) : state);
  const get = (id: string, folded = false) => {
    const item = (folded ? next.folded : next.visible).find(entry => entry.id === id);
    if (!item) throw new Error('Dock 已关闭');
    return item;
  };
  const present = () => [...next.visible, ...next.folded];
  switch (action.type) {
    case 'open': {
      const key = tabKey(action.tab);
      const prior = present().find(item => item.tabs.some(tab => tabKey(tab) === key));
      if (prior && (next.visible.includes(prior) || position && next.visible.length < 8)) {
        if (next.folded.includes(prior)) restoreDock(next, prior);
        prior.active = key; next.focus = prior.id; break;
      }
      const tab = prior ? takeTab(next, prior, key) : action.tab;
      if (position) addDefaultTab(next, tab, position);
      else addTab(next, tab, action.dock ? get(action.dock) : focusedDock(next));
      break;
    }
    case 'focus': {
      const target = get(action.dock);
      if (action.tab && target.tabs.some(tab => tabKey(tab) === action.tab)) target.active = action.tab;
      next.focus = target.id;
      break;
    }
    case 'close': takeTab(next, get(action.dock, next.folded.some(item => item.id === action.dock)), action.tab); break;
    case 'move': {
      const source = get(action.source);
      const target = get(action.target);
      if (source === target && source.tabs.length === 1) break;
      const value = takeTab(next, source, action.tab);
      target.tabs.splice(action.index ?? target.tabs.length, 0, value);
      target.active = tabKey(value);
      next.focus = target.id;
      break;
    }
    case 'split': {
      const key = tabKey(action.tab);
      const target = get(action.target);
      const prior = present().find(item => item.tabs.some(tab => tabKey(tab) === key));
      if (prior === target && target.tabs.length === 1) throw new Error('拆分后原 Dock 需要保留内容');
      const tab = prior ? takeTab(next, prior, key) : action.tab;
      if (next.visible.length >= 8) throw new Error('最多八个可见 Dock');
      const item = dock(split(target, action.direction, action.ratio ?? 0.5), [tab]);
      next.visible.push(item);
      next.focus = item.id;
      next.maximized = undefined;
      break;
    }
    case 'resize': resize(next.visible, get(action.dock), action.direction, action.delta, action.minimum); break;
    case 'fold': {
      const items = [...new Set([action.dock, ...(action.also ?? [])])].map(id => get(id));
      const positions = items.map(dock => ({ ...dock.rect }));
      for (const item of items) {
        next.visible = next.visible.filter(entry => entry !== item);
        fillGap(next.visible, item.rect);
      }
      next.folded.push(...items.map((dock, index) => ({ ...dock, rect: positions[index]! })));
      break;
    }
    case 'restore': {
      restoreDock(next, get(action.dock, true), action.target ? get(action.target) : undefined, action.direction);
      break;
    }
    case 'maximize':
      next.maximized = next.maximized === action.dock ? undefined : get(action.dock).id;
      if (next.maximized) next.focus = next.maximized;
      break;
    case 'preset': {
      const ordered = [...next.visible].sort((a, b) => a.rect.y - b.rect.y || a.rect.x - b.rect.x);
      const tabs = ordered.flatMap(item => item.tabs);
      if (!tabs.length) break;
      const selected = focusedDock(next);
      const count = Math.min(tabs.length, action.count);
      const rects = partitions(canvas, count, Math.min(action.count === 8 ? 4 : 2, count));
      next.visible = rects.map((rect, index) => dock(rect, tabs.filter((_, position) => position % count === index)));
      const defaults = next.defaultDocks;
      if (defaults) for (const position of dockPositions) {
        const from = ordered.find(dock => dock.id === defaults[position]);
        if (!from) continue;
        const representative = from.tabs.find(tab => viewPositions.get(tab.type) === position);
        const key = representative ? tabKey(representative) : from.active;
        defaults[position] = next.visible.find(dock => dock.tabs.some(tab => tabKey(tab) === key))!.id;
      }
      const previous = next.visible.find(item => item.tabs.some(tab => tabKey(tab) === selected?.active)) ?? next.visible[0]!;
      if (selected) previous.active = selected.active;
      next.focus = previous.id;
      next.maximized = undefined;
      break;
    }
  }
  if (!next.visible.some(item => item.id === next.focus)) next.focus = next.visible[0]?.id;
  if (!next.visible.some(item => item.id === next.maximized)) next.maximized = undefined;
  else if (next.focus && next.focus !== state.focus) next.maximized = next.focus;
  const defaults = next.defaultDocks;
  if (defaults) for (const position of dockPositions) {
    if (defaults[position] && !present().some(item => item.id === defaults[position])) delete defaults[position];
  }
  if (!validLayout(next)) throw new Error('Dock 布局无效，保留原布局');
  return next;
}

export function visibleDocks(layout: Layout, compact: boolean): Dock[] {
  const selected = layout.maximized ?? (compact ? layout.focus : undefined);
  const dock = layout.visible.find(item => item.id === selected);
  return dock ? [{ ...dock, rect: canvas }] : layout.visible;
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
    rows.push({ kind: 'workspace', key, depth: 0, workspace, expandable: true });
    if (!folds.has(key)) for (const session of groups.get(workspace?.id) ?? unassigned) append(session, 1);
  }
  return rows;
}

export function showSession(layout: Layout, session: Session, placement?: 'default'): Layout {
  const preferred = placement ? undefined
    : layout.visible.find(dock => dock.tabs.some(tab => tab.type === 'session' && tab.resource === session.id))
      ?? layout.visible.find(dock => dock.tabs.some(tab => tab.type === 'session'));
  const tab = { type: 'session', resource: session.id, name: session.name, workspaceId: session.workspaceId };
  const opened = changeLayout(layout, { type: 'open', tab, dock: preferred?.id, placement });
  const target = opened.visible.find(dock => dock.id === opened.focus)!;
  const empty = target.tabs.find(tab => tab.type === 'session' && !tab.resource);
  return empty ? changeLayout(opened, { type: 'close', dock: target.id, tab: tabKey(empty) }) : opened;
}

export function syncSessionTabs(layout: Layout, sessions: readonly Session[]): Layout {
  const source = new Map(sessions.filter(session => !session.archive).map(session => [session.id, session]));
  let changed = false;
  const synchronize = (dock: Dock): Dock => {
    let active = dock.active;
    const tabs = dock.tabs.map(tab => {
      const session = tab.type === 'session' && tab.resource ? source.get(tab.resource) : undefined;
      if (!session || session.name === tab.name && session.workspaceId === tab.workspaceId) return tab;
      const next = { ...tab, name: session.name, workspaceId: session.workspaceId };
      if (active === tabKey(tab)) active = tabKey(next);
      changed = true;
      return next;
    });
    return { ...dock, tabs, active };
  };
  const next = { ...layout, visible: layout.visible.map(synchronize), folded: layout.folded.map(synchronize) };
  return changed && validLayout(next) ? next : layout;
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
