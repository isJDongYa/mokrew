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
// External targets are URI references, even when their spelling matches a package part.
export function internalDocxTarget(relationship?: { targetMode?: string; target: string }) {
  if (!relationship || relationship.targetMode === 'External') return undefined;
  // The URI suffix belongs to the relationship, not to the ZIP entry name.
  const index = relationship.target.search(/[?#]/u);
  return index === -1 ? relationship.target : relationship.target.slice(0, index);
}
