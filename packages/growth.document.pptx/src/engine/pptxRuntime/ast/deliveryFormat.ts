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
import { itemAt } from '@mokrew/contracts/field-values';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { freezePptxSnapshot } from './immutable.js';

type Origin = 'inherited' | 'introduced' | 'unclassified';
type Issue = {
  part: string; detail: string; origin: Origin; xpath?: string; line?: number; column?: number;
  code?: string; sourcePart?: string; relationshipId?: string;
};
type Report = {
  family: string; edition: string; scope: string; checkedParts: number; invalidParts: number;
  issueCount: number; origins: Record<Origin, number>; verdict: string; preservation: string;
  issues: readonly Issue[]; omitted: readonly unknown[];
};
type Operation = { kind: string; revision: number; transactionId: string; ordinal: number };
type Edit = Operation & { changedParts: readonly string[] };
type Slide = { id: string; partPath: string };
type Snapshot = {
  revision: number; outputSnapshot: string; sourceHash: string; sha256: string; archiveMode: string;
};

// A package diagnostic is evidence about one serialized AST revision. Keep
// references to active commands, never command payloads, raw XML, URLs or
// validator detail (which may itself contain the document's text).
export function projectPptxDeliveryFormat(report: Report, slides: readonly Slide[], edits: readonly Edit[], snapshot: Snapshot) {
  const locations = new Map(slides.map((slide, index) => [slide.partPath, { page: index + 1, slideId: slide.id }]));
  const changes = new Map<string, Operation[]>();
  for (const { changedParts, ...operation } of edits) {
    for (const part of changedParts) {
      const list = changes.get(part);
      if (list) list.push(operation);
      else changes.set(part, [operation]);
    }
  }
  const diagnostics = report.issues.map(issue => {
    const { part, xpath, line, column, relationshipId, sourcePart, origin } = issue;
    const reason = issue.code ?? 'xml-schema';
    const target = { part, ...(xpath && { xpath }), ...(line && { line }), ...(column && { column }),
      ...(relationshipId && { relationshipId }), ...(sourcePart && { sourcePart }) };
    // Multiple changes to a part are candidates, not proof of which change
    // introduced the error. Do not blame the last unrelated command.
    const matched = origin === 'introduced' ? changes.get(part) ?? [] : [];
    const operation = origin === 'inherited' ? 'opened-package' : origin === 'unclassified' ? 'unknown'
      : matched.length === 1 ? itemAt(matched, 0).kind : matched.length ? 'multiple-edits' : 'serialization';
    const diagnosticId = sha256Hex(JSON.stringify([part, relationshipId ?? xpath, reason, issue.detail]));
    return { code: 'package-format', severity: 'error', reason, diagnosticId, target, origin, operation,
      ...locations.get(sourcePart ?? part), ...(matched.length ? { operations: { total: matched.length, items: matched.slice(-16) } } : {}) };
  });
  return freezePptxSnapshot({
    summary: { ...snapshot, basis: 'serialized-package', family: report.family, edition: report.edition, scope: report.scope,
      checkedParts: report.checkedParts, omittedParts: report.omitted.length, invalidParts: report.invalidParts,
      issueCount: report.issueCount, omittedDiagnostics: report.issueCount - diagnostics.length, origins: { ...report.origins },
      verdict: report.verdict, preservation: report.preservation },
    diagnostics,
  });
}

export type PptxDeliveryFormat = ReturnType<typeof projectPptxDeliveryFormat>;
