import { omitUndefined } from '@mokrew/contracts/field-values';
// Local view coordinates alongside committed document operations. Cursors
// belong to one open document and are supplied by its transaction service.
export class SelectionHistory<T> {
  readonly #selections = new Map<number, { before?: T; after?: T }>();

  restore(direction: unknown, previous: number, current: number): T | undefined {
    if (direction === 'undo') return this.#selections.get(previous)?.before;
    if (direction === 'redo') return this.#selections.get(current)?.after;
    return undefined;
  }

  // A new edit at a previously visited cursor makes that redo branch obsolete.
  discardFrom(cursor: number): void {
    for (const position of this.#selections.keys()) {
      if (position >= cursor) this.#selections.delete(position);
    }
  }

  record(cursor: number, before: T | undefined, after: T | undefined, merge = false): void {
    const original = merge ? this.#selections.get(cursor)?.before ?? before : before;
    this.discardFrom(cursor);
    this.#selections.set(cursor, omitUndefined({ before: original, after }));
  }

  // A post-render correction must never create an independent undo step.
  refine(cursor: number, after: T): void {
    const existing = this.#selections.get(cursor);
    if (existing) existing.after = after;
  }

  clear(): void {
    this.#selections.clear();
  }
}
