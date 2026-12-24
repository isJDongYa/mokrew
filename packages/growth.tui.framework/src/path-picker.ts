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
import { measureTextWidth } from './width.js';

export type PathPickerMode = 'directory' | 'file';
export type PathPickerLayout = 'wide' | 'compact';
export type PathPickerEntryType = 'directory' | 'file' | 'other';

export interface PathPickerEntry {
  id: string;
  name: string;
  path: string;
  type: PathPickerEntryType;
  selectable: boolean;
}

export interface PathPickerPlace {
  id: string;
  label: string;
  path: string;
  disabled?: boolean;
  detail?: string;
}

export type PathPickerPlaceRow =
  | (PathPickerPlace & { kind: 'shortcut'; focusId: `place:${string}` })
  | (PathPickerPlace & { kind: 'recent'; focusId: `recent:${string}` })
  | { kind: 'separator' };

export interface PathPickerSnapshot {
  server: {
    label: string;
    platform: string;
    cwd: string;
  };
  currentPath: string;
  parentPath: string | null;
  entries: PathPickerEntry[];
  shortcutPlaces: PathPickerPlace[];
  recentPlaces: PathPickerPlace[];
}

export type PathPickerFocusId =
  | 'parent'
  | 'current'
  | 'refresh'
  | 'cancel'
  | 'confirm'
  | `entry:${string}`
  | `place:${string}`
  | `recent:${string}`;

export interface PathPickerState {
  mode: PathPickerMode;
  snapshot: PathPickerSnapshot;
  focusId: PathPickerFocusId;
  selectedPath: string | null;
  layout: PathPickerLayout;
  verticalPage: number;
  horizontalPage: number;
  entryRows: number;
  placeRows: number;
  entryColumns: number;
  placeColumns: number;
}

export interface CreatePathPickerStateOptions {
  mode: PathPickerMode;
  snapshot: PathPickerSnapshot;
  layout?: PathPickerLayout;
  entryRows?: number;
  placeRows?: number;
  entryColumns?: number;
  placeColumns?: number;
}

export type PathPickerDirection = 'up' | 'down' | 'left' | 'right';

interface PathPickerFocusPoint {
  id: PathPickerFocusId;
  x: number;
  y: number;
}

export function createPathPickerState(options: CreatePathPickerStateOptions): PathPickerState {
  const layout = options.layout ?? 'wide';
  const entryRows = positiveRows(options.entryRows ?? 8);
  const placeRows = positiveRows(options.placeRows ?? 8);
  const state: PathPickerState = {
    mode: options.mode,
    snapshot: cloneSnapshot(options.snapshot),
    focusId: 'refresh',
    selectedPath: null,
    layout,
    verticalPage: 0,
    horizontalPage: 0,
    entryRows,
    placeRows,
    entryColumns: positiveColumns(options.entryColumns ?? 40),
    placeColumns: positiveColumns(options.placeColumns ?? 40),
  };
  return { ...state, focusId: initialPathPickerFocus(state) };
}

export function replacePathPickerSnapshot(
  state: PathPickerState,
  snapshot: PathPickerSnapshot,
): PathPickerState {
  const hierarchyChanged = snapshot.currentPath !== state.snapshot.currentPath;
  const next: PathPickerState = {
    ...state,
    snapshot: cloneSnapshot(snapshot),
    selectedPath: hierarchyChanged ? null : state.selectedPath,
    verticalPage: hierarchyChanged ? 0 : state.verticalPage,
    horizontalPage: hierarchyChanged ? 0 : state.horizontalPage,
  };
  const selectedPath = isValidPathPickerSelection(next, next.selectedPath) ? next.selectedPath : null;
  const clamped = clampPathPickerPages({ ...next, selectedPath });
  return pathPickerFocusIds(clamped).includes(clamped.focusId)
    ? clamped
    : { ...clamped, focusId: initialPathPickerFocus(clamped) };
}

export function beginPathPickerNavigation(state: PathPickerState): PathPickerState {
  return state.selectedPath === null ? state : { ...state, selectedPath: null };
}

export function togglePathPickerSelection(state: PathPickerState): PathPickerState {
  const path = selectablePathForFocus(state, state.focusId);
  if (!path) return state;
  return { ...state, selectedPath: state.selectedPath === path ? null : path };
}

export function canConfirmPathPicker(state: PathPickerState): boolean {
  return isValidPathPickerSelection(state, state.selectedPath);
}

export function setPathPickerViewport(
  state: PathPickerState,
  options: {
    layout: PathPickerLayout;
    entryRows: number;
    placeRows: number;
    entryColumns: number;
    placeColumns: number;
  },
): PathPickerState {
  const next = clampPathPickerPages({
    ...state,
    layout: options.layout,
    entryRows: positiveRows(options.entryRows),
    placeRows: positiveRows(options.placeRows),
    entryColumns: positiveColumns(options.entryColumns),
    placeColumns: positiveColumns(options.placeColumns),
  });
  const visibleIds = pathPickerFocusIds(next);
  return visibleIds.includes(next.focusId)
    ? next
    : { ...next, focusId: initialPathPickerFocus(next) };
}

export function movePathPickerFocus(state: PathPickerState, direction: PathPickerDirection): PathPickerState {
  const points = pathPickerFocusPoints(state);
  const current = points.find((point) => point.id === state.focusId) ?? points[0];
  if (!current) return state;
  const candidates = points.filter((point) => {
    if (point.id === current.id) return false;
    if (direction === 'up') return point.y < current.y;
    if (direction === 'down') return point.y > current.y;
    if (direction === 'left') return point.x < current.x;
    return point.x > current.x;
  });
  const next = candidates.sort((left, right) => {
    const leftPrimary = direction === 'up' || direction === 'down'
      ? Math.abs(left.y - current.y)
      : Math.abs(left.x - current.x);
    const rightPrimary = direction === 'up' || direction === 'down'
      ? Math.abs(right.y - current.y)
      : Math.abs(right.x - current.x);
    const leftSecondary = direction === 'up' || direction === 'down'
      ? Math.abs(left.x - current.x)
      : Math.abs(left.y - current.y);
    const rightSecondary = direction === 'up' || direction === 'down'
      ? Math.abs(right.x - current.x)
      : Math.abs(right.y - current.y);
    return leftPrimary - rightPrimary || leftSecondary - rightSecondary || left.y - right.y || left.x - right.x;
  })[0];
  return next ? { ...state, focusId: next.id } : state;
}

export function movePathPickerVerticalPage(state: PathPickerState, delta: number): PathPickerState {
  const verticalPage = clampPageIndex(
    state.verticalPage + delta,
    pathPickerVerticalPageCount(state),
  );
  if (verticalPage === state.verticalPage) return state;
  return retainVisiblePathPickerFocus({ ...state, verticalPage });
}

export function movePathPickerHorizontalPage(state: PathPickerState, delta: number): PathPickerState {
  const horizontalPage = clampPageIndex(
    state.horizontalPage + delta,
    pathPickerHorizontalPageCount(state),
  );
  return horizontalPage === state.horizontalPage ? state : { ...state, horizontalPage };
}

export function visiblePathPickerEntries(state: PathPickerState): Array<PathPickerEntry & { focusId: `entry:${string}` }> {
  const items = pathPickerEntryItems(state);
  const start = state.verticalPage * state.entryRows;
  return items.slice(start, start + state.entryRows);
}

export function visiblePathPickerPlaceRows(state: PathPickerState): PathPickerPlaceRow[] {
  const items = pathPickerPlaceRows(state);
  const start = state.verticalPage * state.placeRows;
  return items.slice(start, start + state.placeRows);
}

export function pathPickerVerticalPageCount(state: PathPickerState): number {
  return Math.max(
    pageCount(pathPickerEntryItems(state).length, state.entryRows),
    pageCount(pathPickerPlaceRows(state).length, state.placeRows),
  );
}

export function pathPickerHorizontalPageCount(state: PathPickerState): number {
  const widestEntry = pathPickerEntryItems(state).reduce(
    (width, entry) => Math.max(width, 8 + measureTextWidth(entry.name)),
    0,
  );
  const widestPlace = pathPickerPlaceRows(state).reduce(
    (width, row) => row.kind === 'separator'
      ? width
      : Math.max(width, 7 + measureTextWidth(row.label)),
    0,
  );
  return Math.max(
    1,
    Math.ceil(widestEntry / positiveColumns(state.entryColumns)),
    Math.ceil(widestPlace / positiveColumns(state.placeColumns)),
  );
}

function initialPathPickerFocus(state: PathPickerState): PathPickerFocusId {
  return visiblePathPickerEntries(state).find((entry) => isPathPickerEntryFocusable(state.mode, entry))?.focusId
    ?? visiblePathPickerPlaceRows(state).find(isEnabledPathPickerPlace)?.focusId
    ?? (state.mode === 'directory' ? 'current' : 'refresh');
}

function pathPickerFocusIds(state: PathPickerState): PathPickerFocusId[] {
  return pathPickerFocusPoints(state).map((point) => point.id);
}

function pathPickerFocusPoints(state: PathPickerState): PathPickerFocusPoint[] {
  const header: PathPickerFocusPoint[] = [
    ...(state.snapshot.parentPath ? [{ id: 'parent' as const, x: 0, y: 0 }] : []),
    ...(state.mode === 'directory' ? [{ id: 'current' as const, x: 1, y: 0 }] : []),
    { id: 'refresh', x: 2, y: 0 },
  ];
  const places = visiblePathPickerPlaceRows(state)
    .flatMap((row, index) => isEnabledPathPickerPlace(row)
      ? [{ id: row.focusId, x: 0, y: index + 2 }]
      : []);
  const entryOffset = state.layout === 'wide' ? 2 : state.placeRows + 3;
  const entries = visiblePathPickerEntries(state)
    .map((item, index) => ({ item, index }))
    .filter(({ item }) => isPathPickerEntryFocusable(state.mode, item))
    .map(({ item, index }) => ({
      id: item.focusId,
      x: state.layout === 'wide' ? 2 : 0,
      y: index + entryOffset,
    }));
  const bodyRows = state.layout === 'wide'
    ? Math.max(state.placeRows, state.entryRows)
    : state.placeRows + state.entryRows + 1;
  const footerY = bodyRows + 4;
  const footer: PathPickerFocusPoint[] = [
    { id: 'cancel', x: 1, y: footerY },
    ...(canConfirmPathPicker(state) ? [{ id: 'confirm' as const, x: 2, y: footerY }] : []),
  ];
  return [...header, ...places, ...entries, ...footer];
}

function pathPickerEntryItems(state: PathPickerState): Array<PathPickerEntry & { focusId: `entry:${string}` }> {
  return state.snapshot.entries
    .filter((entry) => state.mode === 'file' || entry.type === 'directory')
    .map((entry) => ({ ...entry, focusId: `entry:${entry.id}` as const }));
}

function pathPickerPlaceRows(state: PathPickerState): PathPickerPlaceRow[] {
  const shortcuts: PathPickerPlaceRow[] = state.snapshot.shortcutPlaces
    .map((place) => ({ ...place, kind: 'shortcut', focusId: `place:${place.id}` }));
  const recent: PathPickerPlaceRow[] = state.snapshot.recentPlaces
    .map((place) => ({ ...place, kind: 'recent', focusId: `recent:${place.id}` }));
  return [
    ...shortcuts,
    ...(shortcuts.length > 0 && recent.length > 0 ? [{ kind: 'separator' as const }] : []),
    ...recent,
  ];
}

function isEnabledPathPickerPlace(
  row: PathPickerPlaceRow,
): row is Exclude<PathPickerPlaceRow, { kind: 'separator' }> {
  return row.kind !== 'separator' && !row.disabled;
}

function isPathPickerEntryFocusable(mode: PathPickerMode, entry: PathPickerEntry): boolean {
  if (!entry.selectable) return false;
  return entry.type === 'directory' || (mode === 'file' && entry.type === 'file');
}

function selectablePathForFocus(state: PathPickerState, focusId: PathPickerFocusId): string | null {
  if (focusId === 'current') return state.mode === 'directory' ? state.snapshot.currentPath : null;
  if (!focusId.startsWith('entry:')) return null;
  const entryId = focusId.slice('entry:'.length);
  const entry = state.snapshot.entries.find((candidate) => candidate.id === entryId);
  if (!entry?.selectable) return null;
  if (state.mode === 'directory' && entry.type === 'directory') return entry.path;
  if (state.mode === 'file' && entry.type === 'file') return entry.path;
  return null;
}

function isValidPathPickerSelection(state: PathPickerState, selectedPath: string | null): boolean {
  if (!selectedPath) return false;
  if (state.mode === 'directory' && selectedPath === state.snapshot.currentPath) return true;
  return state.snapshot.entries.some((entry) => (
    entry.path === selectedPath
    && entry.selectable
    && (state.mode === 'directory' ? entry.type === 'directory' : entry.type === 'file')
  ));
}

function clampPathPickerPages(state: PathPickerState): PathPickerState {
  return {
    ...state,
    verticalPage: clampPageIndex(state.verticalPage, pathPickerVerticalPageCount(state)),
    horizontalPage: clampPageIndex(state.horizontalPage, pathPickerHorizontalPageCount(state)),
  };
}

function retainVisiblePathPickerFocus(state: PathPickerState): PathPickerState {
  return pathPickerFocusIds(state).includes(state.focusId)
    ? state
    : { ...state, focusId: initialPathPickerFocus(state) };
}

function clampPageIndex(page: number, count: number): number {
  return Math.max(0, Math.min(Math.max(1, count) - 1, Math.floor(page)));
}

function pageCount(itemCount: number, rows: number): number {
  return Math.max(1, Math.ceil(Math.max(0, itemCount) / positiveRows(rows)));
}

function positiveRows(rows: number): number {
  return Math.max(1, Math.floor(rows));
}

function positiveColumns(columns: number): number {
  return Math.max(1, Math.floor(columns));
}

function cloneSnapshot(snapshot: PathPickerSnapshot): PathPickerSnapshot {
  return {
    server: { ...snapshot.server },
    currentPath: snapshot.currentPath,
    parentPath: snapshot.parentPath,
    entries: snapshot.entries.map((entry) => ({ ...entry })),
    shortcutPlaces: snapshot.shortcutPlaces.map((place) => ({ ...place })),
    recentPlaces: snapshot.recentPlaces.map((place) => ({ ...place })),
  };
}
