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
import { isObject, strings } from './field-values.js';
import type { DocumentTarget } from './document-engine.js';

// This is an optional extension of project/serialize. No additional mandatory
// trait operations or cross-format object model are required.
export const compatibilityProtocol = 'document-compatibility/2';
// Granted by a trusted host, never by a selector from the model. The format
// owns the meanings of the scopes. Older providers must fail closed.
export type DocumentReadAccess = Readonly<{id: string; scopes: readonly string[]}>;
export function isDocumentReadAccess(value: unknown): value is DocumentReadAccess {
  return isObject(value) && typeof value.id === 'string' && !!value.id.trim()
    && strings(value.scopes) && value.scopes.length > 0 && value.scopes.every(scope => !!scope.trim());
}
export const scopedReadProtocol = 'document-scoped-read/1';
export const reviewStages = ['inspect', 'display', 'print', 'calculate', 'save'] as const;
export type ReviewStage = typeof reviewStages[number];
export type TargetDecision = Readonly<{
  rule: string; behavior: string; basis: 'standard' | 'document' | 'observed' | 'local'; evidence?: string;
}>;
export type ReviewRequest = Readonly<{
  stage: ReviewStage;
  targets?: readonly Readonly<DocumentTarget>[];
  // An opaque object reference in the native AST, never a file path or code.
  object?: string;
  viewId?: string;
}>;
export type ReviewOrigin = Readonly<{
  binding: string; revision: number; version: string; source: 'active' | 'saved';
}>;
export type CompatibilityIssue = Readonly<{
  code: string; object: string; effect: 'unknown' | 'preserve' | 'loss' | 'blocked' | 'change';
}>;
export type ReviewFindings = Readonly<{
  local: 'allowed' | 'unknown' | 'blocked';
  recipient: 'supported' | 'unknown' | 'risk';
  checked: readonly string[];
  unchecked: readonly string[];
  issues: readonly CompatibilityIssue[];
  environment: string;
}>;
export type CompatibilityReport = Readonly<{
  protocol: typeof compatibilityProtocol;
  origin: ReviewOrigin;
  stage: ReviewStage;
  viewId?: string;
  object?: string;
  rulesVersion: string;
  targets?: readonly Readonly<DocumentTarget>[];
  results: readonly (ReviewFindings & {
    target?: Readonly<DocumentTarget>; decisions: readonly TargetDecision[]; key: string;
  })[];
}>;
