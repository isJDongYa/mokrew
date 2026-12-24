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
import { basename } from 'node:path';
import { officePackageFromArchive } from '../opc/package.js';
import { getMimeTypeByPartPath, normalizePartPath } from './pathUtils.js';

interface PreviewResource {
  id: string;
  path: string;
  mimeType: string;
  url: string;
}

interface PreviewInput<T extends object> {
  entries: Parameters<typeof officePackageFromArchive>[0];
  filePath: string;
  format: string;
  officeKind: string;
  parseContent: (context: {
    addResource: (partPath: string) => string;
    entries: Parameters<typeof officePackageFromArchive>[0];
    package: ReturnType<typeof officePackageFromArchive>;
  }) => T;
  resourceUrlBuilder?: typeof defaultResourceUrl;
}

export function createOpcDocumentPreview<T extends object>({
  entries,
  filePath,
  format,
  officeKind,
  parseContent,
  resourceUrlBuilder = defaultResourceUrl,
}: PreviewInput<T>) {
  const resources: Record<string, PreviewResource> = {};
  const addResource = (partPath: string) => {
    const normalizedPartPath = normalizePartPath(partPath);
    if (!normalizedPartPath) return '';
    resources[normalizedPartPath] ??= {
      id: normalizedPartPath,
      path: normalizedPartPath,
      mimeType: getMimeTypeByPartPath(normalizedPartPath),
      url: resourceUrlBuilder(filePath, normalizedPartPath),
    };
    return normalizedPartPath;
  };
  return {
    kind: 'office',
    path: filePath,
    format,
    officeKind,
    title: basename(filePath),
    warnings: [],
    resources,
    ...parseContent({
      addResource,
      entries,
      package: officePackageFromArchive(entries),
    }),
  };
}

function defaultResourceUrl(sourceFilePath: string, partPath: string): string {
  return `/api/workbench/office/resource?path=${encodeURIComponent(sourceFilePath)}&part=${encodeURIComponent(partPath)}`;
}
