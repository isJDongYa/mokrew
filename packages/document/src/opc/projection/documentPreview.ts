import { basename } from 'node:path';
import { officePackageFromArchive } from '../opc/package.js';
import { getMimeTypeByPartPath, normalizePartPath } from './pathUtils.js';

export function createOpcDocumentPreview({
  entries,
  filePath,
  format,
  officeKind,
  parseContent,
  resourceUrlBuilder = defaultResourceUrl,
}: Record<string, any>) {
  const resources: Record<string, any> = {};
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
