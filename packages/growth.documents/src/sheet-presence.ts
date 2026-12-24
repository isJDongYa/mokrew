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
import { isObject, isList } from '@mokrew/contracts/field-values';
import type { DocumentFields, SheetParticipant, SheetPosition, SheetPresence, SheetRelocation } from '@mokrew/contracts/document-engine';

type Participant = { windowGroup?:string; seen: number; revision: number; selection: SheetParticipant };
type Room = { participants: Map<string, Participant>; changes: { revision: number; edits: SheetRelocation[] }[] };
const lifetime = 12_000;

function point(value: unknown): SheetPosition {
  const { row, column } = isObject(value) ? value : {};
  if (typeof row !== 'number' || typeof column !== 'number' || !Number.isInteger(row) || !Number.isInteger(column) || row < 1 || row > 1048576 || column < 1 || column > 16384) {
    throw new Error('无效的协同选区');
  }
  return { row, column };
}

// Project only coordinates. Cell contents, credentials and complete commands must never enter the presence feed.
function geometry(command: DocumentFields, undo: boolean): SheetRelocation[] {
  if (command.kind === 'document.batch' && isList(command.commands)) {
    const nested = undo ? command.commands.slice().reverse() : command.commands;
    return nested.flatMap(item => isObject(item) ? geometry(item, undo) : []);
  }
  if (command.kind === 'sheet.moveRange' || command.kind === 'sheet.moveCell') {
    return [{ action: 'cut', sheet: String(command.sourceSheetId), destinationSheet: String(command.destinationSheetId),
      range: String(command.range ?? command.sourceCell), destination: String(command.destinationCell), undo }];
  }
  const parts = /^sheet\.(insert|delete|move)(Rows|Columns|Cells)$/u.exec(String(command.kind));
  if (!parts) return [];
  const cells = parts[2] === 'Cells';
  const column = cells ? command.direction === 'left' || command.direction === 'right' : parts[2] === 'Columns';
  const count = Number(command.count ?? 1);
  let start = Number(command[(parts[1] === 'insert' ? 'before' : 'start') + (column ? 'Column' : 'Row')] ?? 0);
  let before = Number(command.before ?? 0);
  if (undo && parts[1] === 'move') {
    [start, before] = before > start ? [before - count, start] : [before, start + count];
  }
  return [{ sheet: String(command.sheetId), axis: column ? 'column' : 'row', start, before, count,
    action: parts[1] === 'move' ? 'move' : (parts[1] === 'insert') !== undo ? 'insert' : 'delete',
    ...(cells ? { range: String(command.range) } : {}) }];
}

// One room per live document, never per filename. Nothing here is persisted or added to the undo stack.
export class WorkbookPresence {
  private rooms = new Map<string, Room>();
  close(id: string): void { this.rooms.delete(id) }

  record(id: string, revision: number, command: DocumentFields | undefined, undo: boolean): void {
    const room = this.rooms.get(id);
    if (!room || !command) return;
    const edits = geometry(command, undo);
    if (!edits.length) return;
    room.changes.push({ revision, edits });
    if (room.changes.length > 256) room.changes.shift();
  }

  sync(id: string, revision: number, args: DocumentFields, now = Date.now()): SheetPresence {
    const key = args.client;
    if (typeof key !== 'string' || !/^[a-z0-9_-]{8,80}$/iu.test(key)) throw new Error('无效的协同视图');
    for (const [roomId, room] of this.rooms) {
      for (const [client, peer] of room.participants) if (now - peer.seen >= lifetime) room.participants.delete(client);
      if (!room.participants.size) this.close(roomId);
    }
    const room: Room = this.rooms.get(id) ?? { participants: new Map<string, Participant>(), changes: [] };
    if (args.leave) {
      room.participants.delete(key);
      if (!room.participants.size) this.close(id);
      return { revision, peers: [], changes: [] };
    }
    // Views in one native workbench still register for revision remapping. They
    // share an editor and must not draw one another as extra collaborators.
    const windowGroup=typeof args.windowGroup==='string'&&/^[0-9a-f-]{36}$/iu.test(args.windowGroup)?args.windowGroup:undefined;
    if (args.selection && args.revision === revision) {
      if (!isObject(args.selection)) throw new Error('无效的协同选区');
      const { sheet, origin, extent } = args.selection;
      if (typeof sheet !== 'string' || !sheet || sheet.length > 512) throw new Error('无效的工作表');
      const a = point(origin), b = point(extent);
      const start = { row: Math.min(a.row, b.row), column: Math.min(a.column, b.column) };
      const end = { row: Math.max(a.row, b.row), column: Math.max(a.column, b.column) };
      const used = new Set(Array.from(room.participants.values(), peer => peer.selection.color));
      let color = room.participants.get(key)?.selection.color ?? 0;
      if (!room.participants.has(key)) while (used.has(color)) color++;
      if (color >= 64) throw new Error('工作簿协同视图过多');
      const name = typeof args.name === 'string' ? args.name.replace(/[\p{Cc}\p{Cf}]/gu, '').trim().slice(0, 48) : '';
      room.participants.set(key, { revision, seen: now, ...(windowGroup?{windowGroup}:{}), selection: { name: name || 'Mokrew ' + (color + 1), color, sheet, start, end } });
      this.rooms.set(id, room);
    }
    const peers = Array.from(room.participants, ([client, peer]) => client !== key && peer.revision === revision
      && (!windowGroup||peer.windowGroup!==windowGroup) ? peer.selection : undefined)
      .filter((selection): selection is SheetParticipant => !!selection);
    const changes = room.changes.filter(step => step.revision > Number(args.since) && step.revision <= Number(args.until))
      .flatMap(step => step.edits);
    return { revision, peers, changes };
  }
}
