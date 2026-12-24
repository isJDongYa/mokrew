import { choice, either, finite, flag, isObject, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { SheetPresence } from '@mokrew/contracts/document-engine';

const version = shape({ revision: finite });
export const readOpened = reader(shape({ id: text }), 'opened document');
export const readRevision = reader(version, 'document revision');
export const readPreview = reader(shape({ document: version, content: isObject }), 'worksheet preview');

const cell = shape({ row: finite, column: finite });
export const readPresence = reader(shape<SheetPresence>({
  revision: finite,
  peers: list(shape({ name: text, color: finite, sheet: text, start: cell, end: cell })),
  changes: list(either(
    shape({ action: choice('cut'), sheet: text, range: text, destination: text, destinationSheet: text, undo: flag }),
    shape({ action: choice('insert', 'delete', 'move'), sheet: text, axis: choice('row', 'column'),
      start: finite, count: finite, before: finite, range: optional(text) }),
  )),
}), 'sheet presence');
