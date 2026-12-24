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
import { searchEdit, solverEdits } from './sheet-planned-edits.js';
import type { SheetFindHit } from './sheet-find-replace.js';
import type { SheetOutlineGroup } from './sheet-outline.js';
import type { WorksheetFilterChoices } from './sheet-filter-tools.js';
import type { SpellingPage } from './sheet-spelling.js';
import type { SheetSolverPlan } from './sheet-solver.js';
import type { SheetPrintPage } from '@mokrew/document/sheet-layout';
import { choice, either, finite, flag, isObject, list, nullable, optional, strings, reader, shape, text } from '@mokrew/contracts/response-checks';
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

const expected = shape({ id: text, generation: finite });
const label = optional(text);
const bool = optional(flag);
const scalar = nullable(either(finite, flag, text));
export const readBlankRows = reader(shape({
  spans: list(shape({ startRow: finite, count: finite })), expected,
}), 'blank row plan');
export const readOutlineGroups = reader(list(shape<SheetOutlineGroup>({
  axis: choice('row', 'column'), first: finite, last: finite, level: finite, summary: finite, collapsed: flag,
})), 'worksheet outline');
export const isOrganization = shape({
  expected, locked: flag, nextSheetId: text,
  sheets: list(shape({
    id: text, name: text, visible: flag, blank: bool, unavailable: bool, protectedSheet: bool,
    outputConflict: label, backConflict: label,
  })),
});
export const isRemovalPlan = shape({
  expected,
  items: list(shape({
    id: text, name: text, cell: label, media: label, protected: label, clearFallback: bool,
    category: choice('picture', 'cellImage', 'shape', 'textbox', 'attachment', 'ole', 'other'),
  })),
});
export const readSheetMatches = reader(list(shape<SheetFindHit>({
  sheet: text, name: text, ref: text, text, formula: flag, replacement: label, command: optional(searchEdit), detail: label,
  issue: optional(choice('protected', 'formula-syntax', 'unsupported', 'unchanged', 'validation')),
})), 'worksheet search');
export const readSplitSource = reader(shape({
  rows: list(shape({ ref: text, text })), rowCount: finite,
}), 'split source');
export const readSplitPlan = reader(shape({
  rows: list(shape({ ref: text, fields: list(shape({ cell: text, token: text, value: scalar, type: text })) })),
  rowCount: finite, types: strings, outputIndexes: list(finite), targetDigest: text, collisions: strings,
  collisionCount: finite, destination: text, hasFormattedTarget: flag,
}), 'split plan');
export const readDuplicates = reader(shape({
  columns: optional(list(finite)), headers: optional(list(scalar)), retained: optional(finite),
  removed: optional(finite), total: optional(finite),
  groups: optional(list(shape({
    value: optional(scalar), values: optional(list(scalar)), cells: optional(strings),
    rows: optional(list(finite)), count: optional(finite), kind: label,
  }))),
}), 'duplicate values');
export const readSpellingPage = reader(shape<SpellingPage>({
  id: text, revision: finite, next: optional(finite),
  cells: list(shape({
    cell: text, text, writable: flag, noteId: label, author: label, commentId: label,
    runs: optional(list(shape({ text, preserveSpace: bool, properties: optional(isObject) }))),
  })),
}), 'spelling results');
export const readSolverPlan = reader(shape<SheetSolverPlan>({
  id: text, revision: finite, status: text, objective: label, optimum: optional(finite), original: optional(nullable(finite)),
  values: optional(list(shape({ cell: text, before: nullable(finite), after: finite }))),
  constraints: optional(list(list(shape({ cell: text, op: text, value: finite, right: optional(finite) })))),
  commands: optional(solverEdits),
}), 'solver results');
export const readFilterChoices = reader(shape<WorksheetFilterChoices>({
  header: label, dateSystem: optional(choice('1900', '1904', 'strict1900')), columnType: optional(choice('text', 'number', 'date')),
  colors: optional(shape({ fill: strings, font: strings })),
  choices: list(shape({
    date: optional(shape({ year: finite, month: finite, day: finite })), key: text, label: text, count: finite, selected: flag,
  })),
  months: optional(list(shape({ key: text, year: finite, month: finite, count: finite, selected: flag }))),
}), 'filter choices');
export const readPages = reader(list(shape<SheetPrintPage>({
  number: finite, top: finite, bottom: finite, left: finite, right: finite,
})), 'print pages');
export const readNumberPreview = reader(shape({ text, color: label, sample: bool }), 'number format');
export const readGoalPreview = reader(list(shape({ ref: text, value: finite })), 'goal seek preview');
