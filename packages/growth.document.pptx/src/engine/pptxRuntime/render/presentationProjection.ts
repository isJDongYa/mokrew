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
import { chartSharing } from '../ast/chartSharing.js';
import { staticModelPreview, type PptxModel3d } from '../ast/model3d.js';
import { projectZoom,type PptxZoom } from '../ast/slideAlternatives.js';
import { pptxSlideLabel } from '../ast/slideLabel.js';
import { basename } from 'node:path';
import { getMimeTypeByPartPath, normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { assertPptxPresentationAst, type PptxPresentationSnapshot } from '../ast/model.js';
import { pptxGroupCompensationReason } from '../ast/groupCompensation.js';

type ProjectableShape = Parameters<typeof pptxGroupCompensationReason>[0] & Parameters<typeof pptxGroupCompensationReason>[1] & {
  id?: string; resourceId?: string; workbookAst?: unknown; pictureEffectMarkup?: unknown; pictureFillMarkup?: unknown; diagramMarkup?: unknown;
  zoom?: PptxZoom; diagramChangedSlots?: unknown; children?: readonly ProjectableShape[] };
type ProjectableSlide = {
  id?:string;partPath?:string;creationId?:number;hidden?:boolean;
  models3d?: readonly PptxModel3d[];
  inferredName?: boolean;
  name?: string;
  timing?: unknown;
  activeTiming?: unknown;
  timingPrefix?: string;
  timingAttributes?: readonly unknown[];
  transitionMarkup?: unknown;
  themeSource?: import('../presentation/presentationModel.js').DesignPart['themeSource'];
  elements?: readonly ProjectableShape[];
  directElements?: readonly ProjectableShape[];
};
type ProjectableDesign = { themeSource?: import('../presentation/presentationModel.js').DesignPart['themeSource']; partPath: string };
type ProjectablePresentation = {
  slides: readonly ProjectableSlide[];
  sections?: readonly {id:string;slideIds:readonly string[];name?:string}[];
  masters?: readonly ProjectableDesign[];
  layouts?: readonly ProjectableDesign[];
  notesMasters?: readonly ProjectableDesign[];
  handoutMasters?: readonly ProjectableDesign[];
  tableStyles?: { source?: unknown; themes?: unknown };
};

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

function renderShapes(deck:ProjectablePresentation,shapes: readonly ProjectableShape[] | undefined, models?: ReadonlyMap<string|undefined, PptxModel3d>): readonly ProjectableShape[] | undefined {
  if (!shapes) return undefined;
  const next = shapes.map(shape => {
    const children = renderShapes(deck,shape.children, models);
    const model = shape.type === 'image' && shape.id ? models?.get(shape.id) : undefined;
    const modelPreview = model && staticModelPreview(model, shape.resourceId);
    const groupCompensation = shape.type === 'group' && children?.length === 1
      ? pptxGroupCompensationReason(shape, itemAt(children, 0)) : undefined;
    if (!('workbookAst' in shape) && !('pictureEffectMarkup' in shape) && !('pictureFillMarkup' in shape)
      && !shape.zoom && !('diagramMarkup' in shape) && !groupCompensation && !modelPreview && children === shape.children) return shape;
    const { workbookAst: _book, pictureEffectMarkup: _effects, pictureFillMarkup: _picture,
      diagramMarkup: _diagram, diagramChangedSlots: _diagramSlots, ...renderable } = shape;
    return { ...renderable, ...(shape.type === 'chart' ? chartSharing(deck,shape) : {}), ...(shape.zoom ? projectZoom(shape.zoom,deck):{}), ...(modelPreview ? { modelPreview } : {}), ...(children ? { children } : {}), ...(groupCompensation ? { groupCompensation } : {}) };
  });
  return next.every((shape, index) => shape === shapes[index]) ? shapes : next;
}

function renderSlide(deck:ProjectablePresentation,slide: ProjectableSlide, position: number) {
  const models = slide.models3d && new Map(slide.models3d.map(model=>[model.drawingId, model]));
  const elements = renderShapes(deck,slide.elements, models);
  const directElements = renderShapes(deck,slide.directElements, models);
  if (!slide.inferredName && !('timing' in slide) && !('activeTiming' in slide) && !('transitionMarkup' in slide) && !('themeSource' in slide)
    && elements === slide.elements && directElements === slide.directElements) return slide;
  const { timing: _timing, activeTiming: _effectiveTiming, timingPrefix: _timingPrefix, timingAttributes: _timingAttributes,
    transitionMarkup: _transitionMarkup, themeSource: _themeSource, inferredName, ...renderable } = slide;
  const localColorMap = Boolean(_themeSource?.mapping);
  return { ...renderable, ...(localColorMap ? { localColorMap } : {}), ...(inferredName ? { name: pptxSlideLabel(slide, position) } : {}), ...(elements ? { elements } : {}), ...(directElements ? { directElements } : {}) };
}

function renderDesign<T extends ProjectableDesign>(part: T) {
  const { themeSource: _source, ...renderable } = part;
  return renderable;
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
  const { slides, masters, layouts, notesMasters, handoutMasters, tableStyles, ...presentation } = ast.presentation;
  const { source: _tableStyleSource, ...renderTableStyles } = tableStyles ?? {};
  return {
    kind: 'office' as const,
    path: filePath,
    format: 'pptx' as const,
    officeKind: 'presentation' as const,
    title: basename(filePath),
    warnings: ast.identityConflicts?.map(c => c.partPath + ' · ' + c.message) ?? [],
    resources,
    presentation: {
      ...presentation, slides: slides.map((slide,index)=>renderSlide(ast.presentation,slide,index)),
      ...(masters ? { masters: masters.map(renderDesign) } : {}),
      ...(layouts ? { layouts: layouts.map(renderDesign) } : {}),
      ...(notesMasters ? { notesMasters: notesMasters.map(renderDesign) } : {}),
      ...(handoutMasters ? { handoutMasters: handoutMasters.map(renderDesign) } : {}),
      ...(tableStyles ? { tableStyles: renderTableStyles } : {}),
    },
    ...(revision === undefined ? {} : { revision }),
  };
}

function defaultResourceUrl(sourceFilePath: string, partPath: string): string {
  return `/api/workbench/office/resource?path=${encodeURIComponent(sourceFilePath)}&part=${encodeURIComponent(partPath)}`;
}
