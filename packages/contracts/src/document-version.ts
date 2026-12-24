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
export const wordSaveConflictCode = 'word-save-conflict';
export const xlsxSaveConflictCode = 'xlsx-save-conflict';
export const pptxSaveConflictCode = 'pptx-save-conflict';
export const pdfSaveConflictCode = 'pdf-save-conflict';
export function isOfficeSaveConflictCode(code: unknown): code is
  typeof wordSaveConflictCode | typeof xlsxSaveConflictCode | typeof pptxSaveConflictCode | typeof pdfSaveConflictCode {
  return code === wordSaveConflictCode || code === xlsxSaveConflictCode || code === pptxSaveConflictCode || code === pdfSaveConflictCode;
}

export const officeSourceVersionViews = {
  docx: 'word-file-versions',
  xlsx: 'xlsx-source-version',
  pptx: 'pptx-file-versions',
  pdf: 'pdf-source-version',
} as const;

export type WordFileVersion = {
  version: string;
  size: number;
  modifiedAt?: string;
};

export type WordSourceVersions = {
  source: { kind: 'file' | 'resource'; name: string; path?: string; resourceId?: string; version: string };
  disk: { state: 'available'; file: WordFileVersion } | { state: 'missing' | 'unreadable' | 'resource' };
  backup?: WordFileVersion;
  loadedVersion: string;
  revision: number;
  dirty: boolean;
  conflict: boolean;
};
