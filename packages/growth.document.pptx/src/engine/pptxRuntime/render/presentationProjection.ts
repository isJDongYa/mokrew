import { basename } from 'node:path';
import { getMimeTypeByPartPath, normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { assertPptxPresentationAst, type PptxPresentationSnapshot } from '../ast/model.js';

type ProjectableSlide = { timing?: unknown; timingPrefix?: string; timingAttributes?: readonly unknown[] };
type ProjectablePresentation = { slides: readonly ProjectableSlide[] };

type Resource = Readonly<{ id: string; path: string; mimeType: string }>;
type ResourceUrlBuilder = (filePath: string, partPath: string) => string;
type ProjectionOptions<Presentation> = {
  ast: PptxPresentationSnapshot<Presentation>;
  filePath: string;
  resourceUrlBuilder?: ResourceUrlBuilder;
  revision?: number;
};

function renderHandle(ast: PptxPresentationSnapshot, path: string): Resource {
  return { id: path, path, mimeType: ast.resourceMimeTypes?.[path] ?? getMimeTypeByPartPath(path) };
}

export function pptxPreviewResource(ast: PptxPresentationSnapshot, resourceId: string): Resource | undefined {
  assertPptxPresentationAst(ast);
  if (!resourceId || normalizePartPath(resourceId) !== resourceId || !ast.resourcePaths.includes(resourceId)) return undefined;
  return renderHandle(ast, resourceId);
}

export function projectPptxPresentationAst<Presentation extends ProjectablePresentation>({
  ast,
  filePath,
  resourceUrlBuilder = defaultResourceUrl,
  revision,
}: ProjectionOptions<Presentation>) {
  assertPptxPresentationAst(ast);
  const resources = Object.fromEntries(ast.resourcePaths.map(path =>
    [path, { ...renderHandle(ast, path), url: resourceUrlBuilder(filePath, path) }]));
  return {
    kind: 'office' as const,
    path: filePath,
    format: 'pptx' as const,
    officeKind: 'presentation' as const,
    title: basename(filePath),
    warnings: [],
    resources,
    presentation: ast.presentation.slides.some(slide => 'timing' in slide) ? {
      ...ast.presentation,
      slides: ast.presentation.slides.map(({ timing: _timing, timingPrefix: _timingPrefix, timingAttributes: _timingAttributes, ...slide }) => slide),
    } : ast.presentation,
    ...(revision === undefined ? {} : { revision }),
  };
}

function defaultResourceUrl(sourceFilePath: string, partPath: string): string {
  return `/api/workbench/office/resource?path=${encodeURIComponent(sourceFilePath)}&part=${encodeURIComponent(partPath)}`;
}
