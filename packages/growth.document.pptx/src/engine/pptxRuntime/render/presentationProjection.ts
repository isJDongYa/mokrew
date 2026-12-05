import { basename } from 'node:path';
import { getMimeTypeByPartPath, normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { assertPptxPresentationAst, type PptxPresentationSnapshot } from '../ast/model.js';

type ProjectableShape = { pictureEffectMarkup?: unknown; children?: readonly ProjectableShape[] };
type ProjectableSlide = {
  timing?: unknown;
  activeTiming?: unknown;
  timingPrefix?: string;
  timingAttributes?: readonly unknown[];
  transitionMarkup?: unknown;
  elements?: readonly ProjectableShape[];
  directElements?: readonly ProjectableShape[];
};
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

function renderShapes(shapes: readonly ProjectableShape[] | undefined): readonly ProjectableShape[] | undefined {
  if (!shapes) return undefined;
  const next = shapes.map(shape => {
    const children = renderShapes(shape.children);
    if (!('pictureEffectMarkup' in shape) && children === shape.children) return shape;
    const { pictureEffectMarkup: _syntax, ...renderable } = shape;
    return { ...renderable, ...(children ? { children } : {}) };
  });
  return next.every((shape, index) => shape === shapes[index]) ? shapes : next;
}

function renderSlide(slide: ProjectableSlide) {
  const elements = renderShapes(slide.elements);
  const directElements = renderShapes(slide.directElements);
  if (!('timing' in slide) && !('activeTiming' in slide) && !('transitionMarkup' in slide) && elements === slide.elements && directElements === slide.directElements) return slide;
  const { timing: _timing, activeTiming: _effectiveTiming, timingPrefix: _timingPrefix, timingAttributes: _timingAttributes,
    transitionMarkup: _transitionMarkup, ...renderable } = slide;
  return { ...renderable, ...(elements ? { elements } : {}), ...(directElements ? { directElements } : {}) };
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
  const slides = ast.presentation.slides.map(renderSlide);
  return {
    kind: 'office' as const,
    path: filePath,
    format: 'pptx' as const,
    officeKind: 'presentation' as const,
    title: basename(filePath),
    warnings: [],
    resources,
    presentation: slides.every((slide, index) => slide === ast.presentation.slides[index])
      ? ast.presentation : { ...ast.presentation, slides },
    ...(revision === undefined ? {} : { revision }),
  };
}

function defaultResourceUrl(sourceFilePath: string, partPath: string): string {
  return `/api/workbench/office/resource?path=${encodeURIComponent(sourceFilePath)}&part=${encodeURIComponent(partPath)}`;
}
