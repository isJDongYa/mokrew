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
export interface FileObservation {
  kind: 'file' | 'directory' | 'tree';
  path: string;
}

export interface FileRevisions {
  skills: number;
  templates: number;
  paths: Record<string, number>;
}

export interface FileObservationSource {
  observe(client: unknown, paths: unknown): FileRevisions;
  snapshot(client?: unknown): FileRevisions;
  subscribe(listener: () => void): () => void;
}

export const fileObservationKey = ({ kind, path }: FileObservation): string => kind + ':' + path;

// Paths come from the host, which may use a different separator than the UI.
export function parentDirectory(path: string): string {
  const separator = path.startsWith('/') || !path.includes('\\') ? '/' : '\\';
  const end = path.lastIndexOf(separator);
  if (end < 0) return '';
  return path.slice(0, end === 0 || end === 2 && path[1] === ':' ? end + 1 : end);
}
