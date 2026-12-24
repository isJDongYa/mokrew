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
import type { SheetParticipant, SheetPosition, SheetPresence, SheetRelocation } from '@mokrew/contracts/document-engine';
import { sheetAddress, sheetLimits, sheetRange } from '@mokrew/document/sheet-layout';
import type { SheetViewAnchor } from './sheet-view.js';

export function relocateSheetSelection(source: SheetViewAnchor, changes: SheetRelocation[]): SheetViewAnchor {
  let selection = source;
  for (const change of changes) {
    let sheet = selection.sheet;
    let map: (point: SheetPosition) => SheetPosition;
    if (change.action === 'cut') {
      if (sheet !== (change.undo ? change.destinationSheet : change.sheet)) continue;
      const range = sheetRange(change.range), destination = sheetAddress(change.destination);
      if (!range || !destination) continue;
      const from = change.undo ? destination : range.start, to = change.undo ? range.start : destination;
      const inside = (p: SheetPosition) => p.row >= from.row && p.column >= from.column
        && p.row - from.row <= range.end.row - range.start.row && p.column - from.column <= range.end.column - range.start.column;
      if (!inside(selection.active)) continue;
      sheet = change.undo ? change.sheet : change.destinationSheet;
      map = p => inside(p) ? { row: p.row + to.row - from.row, column: p.column + to.column - from.column } : p;
      if (!inside(selection.origin) || !inside(selection.extent)) selection = { ...selection, origin: selection.active, extent: selection.active };
      if (selection.sheet !== sheet) selection = { ...selection, additional: [] };
    } else {
      if (change.sheet !== sheet) continue;
      const { axis, action, before } = change;
      const cross = axis === 'row' ? 'column' : 'row';
      const limit = axis === 'row' ? sheetLimits.rows : sheetLimits.columns;
      const range = change.range && sheetRange(change.range);
      const start = range ? range.start[axis] : change.start;
      const count = range ? range.end[axis] - start + 1 : change.count;
      if (!start || !count) continue;
      map = p => {
        if (range && (p[cross] < range.start[cross] || p[cross] > range.end[cross])) return p;
        const n = p[axis];
        let value = n;
        if (action === 'insert' && n >= start) value += count;
        if (action === 'delete' && n >= start) value = Math.max(start, n - count);
        if (action === 'move') {
          if (n >= start && n < start + count) value = n - start + (before > start ? before - count : before);
          else if (n >= before && n < start) value += count;
          else if (n >= start + count && n < before) value -= count;
        }
        return { ...p, [axis]: Math.min(limit, value) };
      };
    }
    selection = { ...selection, sheet, active: map(selection.active), origin: map(selection.origin), extent: map(selection.extent),
      additional: selection.additional.map(area => {
        const a = map(area.start), b = map(area.end);
        return { ...area, start: { row: Math.min(a.row,b.row), column: Math.min(a.column,b.column) },
          end: { row: Math.max(a.row,b.row), column: Math.max(a.column,b.column) } };
      }) };
  }
  return selection;
}

type PresenceOptions = {
  signal: AbortSignal;
  request: (fields: Record<string, unknown>, leave?: boolean) => Promise<SheetPresence>;
  view: () => { revision: number; name?: string; selection?: SheetViewAnchor } | undefined;
  paint: (peers: SheetParticipant[]) => void;
  changed: (revision: number) => void;
};

export function connectSheetPresence(options: PresenceOptions) {
  const client = crypto.randomUUID();
  let timer = 0, sending = false, pending = false, joined = false;
  let sent = '';
  const schedule = (ms: number) => {
    clearTimeout(timer);
    if (!options.signal.aborted) timer = window.setTimeout(poll, ms);
  };
  const leave = () => {
    clearTimeout(timer);
    if (joined) void options.request({ client, leave: true }, true).catch(() => undefined);
    joined = false;
  };
  async function poll() {
    if (sending) { pending = true; return }
    const view = options.view();
    if (!view || options.signal.aborted) return;
    const { revision, selection, name } = view;
    if (!selection) { leave(); options.paint([]); schedule(1200); return }
    const { sheet, origin, extent } = selection;
    sending = joined = true;
    pending = false;
    sent = JSON.stringify([revision,sheet,origin,extent]);
    try {
      const response = await options.request({ client, revision, name, selection: { sheet, origin, extent } });
      if (options.signal.aborted || options.view()?.revision !== revision) return;
      options.paint(response.revision === revision ? response.peers : []);
      if (response.revision > revision) options.changed(response.revision);
    } catch {
      if (!options.signal.aborted) options.paint([]);
    } finally {
      sending = false;
      schedule(pending ? 50 : 1200);
    }
  }
  options.signal.addEventListener('abort', leave, { once: true });
  window.addEventListener('pagehide', leave, { signal: options.signal });
  return {
    notify() {
      const view = options.view(), anchor = view?.selection;
      if (view && (!anchor || JSON.stringify([view.revision,anchor.sheet,anchor.origin,anchor.extent]) !== sent)) schedule(60);
    },
    async remap(source: SheetViewAnchor, since: number, until: number) {
      const result = await options.request({ client, since, until });
      return relocateSheetSelection(source, result.changes);
    },
  };
}
