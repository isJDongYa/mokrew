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
type Key = { column: number; tag: string };
type Digest = { hash: number };
export type WordRecipientRule = { active: boolean } & (Key | Digest);
export type WordRecipientProblem = 'ambiguous' | 'unresolved' | 'invalid-target' | 'invalid-part';
export type MergeMappings = Record<string, string>;
export type HeaderProblem = { field: number; column: number; reason: 'missing-column' | 'different-name' };
export type WordMailMergeSource = { kind: 'missing' | 'external' | 'unsupported'; sourceName: string } | {
  headerProblems?: HeaderProblem[];
  kind: 'table'; sourceName: string; partPath: string; columns: string[]; records: string[][]; mappings: MergeMappings; recipientProblem?: WordRecipientProblem; recipientRules?: WordRecipientRule[]; excludedRecords?: number[];
};
