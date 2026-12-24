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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { choice, either, finite, flag, isObject, list, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import type { DocxSelection } from './docx-history.js';

const position = shape({
  kind: choice('text', 'join', 'split'), paragraphId: text, start: finite, end: finite,
  inserted: finite, nextParagraphId: optional(text),
});
const wordResult = shape({
  changedParts: optional(strings), changedNodeIds: optional(strings),
  structuralChanges: optional(list(shape({ kind: text, nodeId: text }))),
  positionChanges: optional(list(position)), historyMerged: optional(flag), typingGroup: optional(text),
  diagnostics: optional(list(shape({ reason: text }))),
  paragraphUpdate: optional(shape({ path: list(either(text, finite)), paragraph: isObject })),
});

// Replay commands, inverses, and undo snapshots must stay inside the engine.
// Select the public result fields individually, including for third-party engines.
export function wordChange(value: unknown, fromAgent: boolean) {
  if (!wordResult(value)) return;
  const { changedParts, changedNodeIds, structuralChanges, positionChanges, historyMerged, typingGroup, diagnostics, paragraphUpdate } = value;
  return omitUndefined({ changedParts, changedNodeIds, structuralChanges, positionChanges, historyMerged, typingGroup,
    ...(diagnostics && { warnings: diagnostics }), ...(paragraphUpdate && !fromAgent && { paragraphUpdate }) });
}

export type WordReceipt = Partial<NonNullable<ReturnType<typeof wordChange>>> & { selection?: DocxSelection['after'] };
export type WordPositions = NonNullable<WordReceipt['positionChanges']>;

const presentationResult = shape({
  changed: flag, changedNodeIds: optional(strings), affectedSlideIds: optional(strings),
  transactionId: optional(text), resourceChanges: optional(shape({ added: strings, removed: strings })),
  structuralChanges: optional(list(isObject)),
});
export function presentationChange(value: unknown, baseRevision: number) {
  if (!presentationResult(value)) return;
  const { changed, changedNodeIds, affectedSlideIds, resourceChanges, transactionId, structuralChanges } = value;
  const nodes = new Set(changedNodeIds);
  const changes = (structuralChanges ?? []).flatMap(item => {
    if (typeof item.nodeId !== 'string' || typeof item.kind !== 'string') return [];
    nodes.add(item.nodeId);
    return [{ kind: item.kind, nodeId: item.nodeId, ...(typeof item.field === 'string' ? { field: item.field } : {}) }];
  });
  return { changed, baseRevision, revision: baseRevision + (changed ? 1 : 0), changedNodeIds: [...nodes],
    changes, affectedSlideIds, resourceChanges, transactionId };
}

const workbookResult = shape({
  status: choice('success', 'unchanged', 'calculation-pending'), revision: optional(finite),
  summary: shape({ changed: flag, partCount: finite, nodeCount: finite, parts: strings, nodes: strings,
    referenceCount: finite, truncated: flag }),
});
export function workbookChange(value: unknown, cursor: number) {
  if (!workbookResult(value)) return;
  return { ...value.summary, status: value.status, historyPosition: value.revision ?? cursor };
}

const pdfResult = shape({
  changed: flag, revision: finite, previousRevision: finite, documentId: text, changedNodeIds: strings,
  changes: list(shape({ nodeId: text, kind: text })),
  affectedPages: list(shape({ pageId: text, before: optional(finite), after: optional(finite) })),
  pageRelations: optional(list(shape({ kind: text }))),
});
export function pdfChange(value: unknown) {
  if (!pdfResult(value)) return;
  const { changed, revision, previousRevision, documentId, changes, changedNodeIds, affectedPages, pageRelations } = value;
  return { changed, revision, previousRevision, documentId, changes, changedNodeIds, affectedPages,
    ...(pageRelations && { pageRelations }) };
}

export const readPdfOrigin = reader(shape({ documentId: text, revision: finite, pageCount: finite }), 'PDF output origin');
export type PdfOutputOrigin = { ast: ReturnType<typeof readPdfOrigin>; version: string } & (
  | { kind: 'active'; documentRevision: number }
  | { kind: 'saved' }
);
