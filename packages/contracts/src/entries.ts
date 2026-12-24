import { isObject } from './field-values.js';
export const entryNames = ['cli', 'desktop', 'web', 'tui'] as const;
export type EntryName = (typeof entryNames)[number];

export type EventCursor = { tree: string; boot: string; sequence: number };

export function entryName(value: unknown): EntryName | undefined {
  return entryNames.find(name => name === value);
}
export function newerThan(cursor: EventCursor, current: EventCursor): boolean {
  return cursor.tree !== current.tree || cursor.boot !== current.boot || cursor.sequence > current.sequence;
}
export function eventReader(onEvent: (cursor: EventCursor) => void): (part: Uint8Array) => void {
  const decoder = new TextDecoder();
  let pending = '';
  return part => {
    pending += decoder.decode(part, { stream: true });
    let end: number;
    while ((end = pending.indexOf('\n\n')) >= 0) {
      const frame = pending.slice(0, end);
      pending = pending.slice(end + 2);
      const data = frame.split('\n').find(line => line.startsWith('data: '));
      if (!data) continue;
      const cursor: unknown = JSON.parse(data.slice(6));
      if (!isObject(cursor) || typeof cursor.tree !== 'string' || typeof cursor.boot !== 'string'
        || typeof cursor.sequence !== 'number' || !Number.isSafeInteger(cursor.sequence) || cursor.sequence < 0) throw new Error('工作台事件游标无效');
      onEvent({tree:cursor.tree,boot:cursor.boot,sequence:cursor.sequence});
    }
    if (pending.length > 65536) throw new Error('工作台事件超过允许长度');
  };
}
