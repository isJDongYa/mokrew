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
import { optionalField, omitUndefined, itemAt, isList } from '@mokrew/contracts/field-values';
import { pictureDevice } from '../pictureDevice.js';
import type { Path2D as NativePath } from '@napi-rs/canvas';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { resolveDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry';
import type { GeometryDefinition } from '@mokrew/document/drawing/shape-geometry';
import { visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PptxShapeMergeBounds, PptxShapeMergeCommand, PptxShapeMergeWrite } from '../ast/mergeShapes.js';
import { pptxLocalReferenceId, pptxTimingTargetReference } from '../ast/timingReferences.js';
import { validateBounds } from '../presentation/editorXmlSupport.js';
import { duplicatePptxAstDrawing } from './duplicateShape.js';
import { replaceDrawingText } from './wholeText.js';
import { splitShapeContours } from './shapeFragments.js';
import { deletePptxAstShape } from './deleteShape.js';
import { pointInParent } from './drawingFrame.js';

type Canvas = Pick<typeof import('@napi-rs/canvas'), 'Path2D' | 'PathOp'>;
type Shape = Readonly<{
  id: string; name?: string; type: string; text?:string; textBox?: boolean; bounds: PptxShapeMergeBounds; rotation?: number;
  flipHorizontal?: boolean; flipVertical?: boolean; transformExplicit?: boolean;
  geometry?: ReturnType<typeof resolveDrawingShapeGeometry>;
  children?: readonly Shape[]; locks?: Readonly<Record<string, boolean | undefined>>;
  startConnection?: { shapeId: string; index: number }; endConnection?: { shapeId: string; index: number };
  meta?: ReturnType<typeof createNodeMeta>;
}>;
type Contour = { kind: 'moveTo' | 'lnTo' | 'quadBezTo' | 'cubicBezTo' | 'close'; values: number[] };
const emuPerPoint = 12_700;
const locks = ['noMove', 'noResize', 'noEditPoints', 'noChangeShapeType'];
const superseded = new Set(['transform', 'resetPlaceholderTransform', 'geometryAdjustments', 'geometryPathPoints', 'geometryPreset']);

function locateShape(elements: readonly Shape[], id: string, parentId?: string): { shape: Shape; parentId?: string } | undefined {
  for (const shape of elements) {
    if (shape.id === id) return { shape, ...optionalField('parentId', parentId) };
    const nested = shape.children && locateShape(shape.children, id, shape.id);
    if (nested) return nested;
  }
  return undefined;
}

/** Shape outlines and the merge result occupy the shared parent's native coordinate system. */
function shapeArea(canvas: Canvas, shape: Shape): NativePath {
  const origin = pointInParent(shape, { x: 0, y: 0 });
  const horizontal = pointInParent(shape, { x: emuPerPoint, y: 0 });
  const vertical = pointInParent(shape, { x: 0, y: emuPerPoint });
  const squared = emuPerPoint ** 2;
  const transform = {
    a: (horizontal.x - origin.x) / squared, b: (horizontal.y - origin.y) / squared,
    c: (vertical.x - origin.x) / squared, d: (vertical.y - origin.y) / squared,
    e: origin.x / emuPerPoint, f: origin.y / emuPerPoint,
  };
  const geometry = shape.geometry;
  const paths = geometry && 'paths' in geometry ? geometry.paths.filter(path => path.fill !== 'none' && path.d) : undefined;
  if (!paths?.length) throw new Error('The selected shape has no area to combine: ' + shape.id);
  return paths.map(path => new canvas.Path2D(path.d).transform(transform))
    .reduce((left, right) => left.op(right, canvas.PathOp.Union)).asWinding();
}

function skiaDrawingContours(svg: string): Contour[] {
  const lexer = /[A-Z]|[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?|[\s,]+/gyu;
  const tokens: string[] = [];
  while (lexer.lastIndex < svg.length) {
    const token = lexer.exec(svg)?.[0];
    if (!token || tokens.length > 150_000) throw new Error('Native combined path has unsupported coordinates');
    if (!/^[\s,]/u.test(token)) tokens.push(token);
  }
  const arity = { M:2, L:2, H:1, V:1, Q:4, C:6, Z:0 } as const;
  const types = { M:'moveTo', L:'lnTo', H:'lnTo', V:'lnTo', Q:'quadBezTo', C:'cubicBezTo', Z:'close' } as const;
  type Step = keyof typeof arity;
  const isStep = (token: string): token is Step => Object.hasOwn(arity, token);
  let step: Step | undefined;
  let origin = [0,0];
  let end = [0,0];
  const result: Contour[] = [];
  for (let offset = 0; offset < tokens.length;) {
    const token = itemAt(tokens, offset);
    if (isStep(token)) { step = token; offset++ }
    if (!step || result.length === 0 && step !== 'M') throw new Error('Native combined path has an unsupported command');
    const count = arity[step];
    let values = tokens.slice(offset,offset+count).map(Number);
    if (values.length !== count || values.some(value => !Number.isFinite(value))) throw new Error('Malformed native combined path');
    offset += count;
    if (step === 'H') values = [itemAt(values, 0),itemAt(end, 1)];
    if (step === 'V') values = [itemAt(end, 0),itemAt(values, 0)];
    result.push({ kind:types[step],values });
    end = step === 'Z' ? origin : values.slice(-2);
    if (step === 'M') { origin = end; step = 'L' }
    if (step === 'Z') step = undefined;
  }
  return result;
}

function geometryDefinition(bounds: PptxShapeMergeBounds, contours: Contour[]): GeometryDefinition {
  const geometry: GeometryDefinition = {
    adjustments: [], guides: [], handles: [], connections: [],
    textRectangle: { l: 'l', t: 't', r: 'r', b: 'b' },
    paths: [{
      width: String(bounds.width), height: String(bounds.height), fill: 'norm',
      commands: contours.map(({ kind, values }) => {
        const points: { x: string; y: string }[] = [];
        for (let index = 0; index < values.length; index += 2) {
          points.push(Object.freeze({
            x: String(Math.round(itemAt(values, index) * emuPerPoint) - bounds.x),
            y: String(Math.round(itemAt(values, index + 1) * emuPerPoint) - bounds.y),
          }));
        }
        Object.freeze(points);
        return Object.freeze({ kind, points });
      }),
    }],
  };
  for (const list of [geometry.adjustments, geometry.guides, geometry.handles, geometry.connections, geometry.paths]) Object.freeze(list);
  Object.freeze(geometry.textRectangle);
  Object.freeze(itemAt(geometry.paths, 0).commands);
  Object.freeze(geometry.paths[0]);
  return Object.freeze(geometry);
}

function hasAttachedEndpoints(shapes: readonly Shape[], selected: ReadonlySet<string | undefined>): boolean {
  return shapes.some(shape =>
    Boolean(shape.startConnection && selected.has(pptxLocalReferenceId(shape.startConnection.shapeId)))
    || Boolean(shape.endConnection && selected.has(pptxLocalReferenceId(shape.endConnection.shapeId)))
    || Boolean(shape.children && hasAttachedEndpoints(shape.children, selected)));
}

function hasTimingTargets(timing: import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement | undefined, removed: ReadonlySet<string | undefined>): boolean {
  if (!timing) return false;
  let referenced = false;
  visitOoxmlElements(timing, node => {
    const ref = pptxTimingTargetReference(node, timing.name.namespaceUri);
    if (ref && removed.has(ref)) referenced = true;
  });
  return referenced;
}

function replaceShape(elements: readonly Shape[], shapeId: string, changes: Partial<Shape>): readonly Shape[] {
  let changed = false;
  const next = elements.map(shape => {
    if (shape.id === shapeId) {
      changed = true;
      return Object.freeze({ ...shape, ...changes, ...(shape.meta && {
        meta: shape.meta.dirtyState === 'clean' ? createNodeMeta({ ...shape.meta, dirtyState: 'modified' }) : shape.meta,
      }) });
    }
    if (!shape.children) return shape;
    const children = replaceShape(shape.children, shapeId, changes);
    if (children === shape.children) return shape;
    changed = true;
    return Object.freeze({ ...shape, children });
  });
  return changed ? Object.freeze(next) : elements;
}

function planPptxShapeMerge(ast: Parameters<typeof deletePptxAstShape>[0], command: PptxShapeMergeCommand) {
  const ids = command.shapeIds;
  if (!isList(ids) || ids.length < 2 || new Set(ids).size !== ids.length
    || !['union', 'intersect', 'subtract', 'combine', 'fragment'].includes(command.operation)) throw new TypeError('Invalid shape merge operation');
  const slide = ast.presentation.slides.find((item: { id: string }) => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found');
  const located = ids.map(id => {
    const entry = locateShape(slide.elements, id);
    if (!entry) throw new Error('PPTX shape was not found: ' + id);
    return entry;
  });
  const first = itemAt(located, 0);
  if (located.some(({ shape, parentId }) => shape.type !== 'shape' || parentId !== first.parentId)) {
    throw new Error('Select ordinary shapes in the same slide layer or group');
  }
  const selected = new Set(ids.map(pptxLocalReferenceId));
  const consumed = new Set(ids.slice(1).map(pptxLocalReferenceId));
  if (hasAttachedEndpoints(slide.elements, selected) || hasTimingTargets(slide.timing,command.operation==='fragment'?selected:consumed)) {
    throw new Error('Disconnect attached connectors or move effects from the other selected shapes before merging');
  }
  const models = located.map(({ shape }) => {
    for (const lock of locks) if (shape.locks?.[lock]) throw new Error(`PPTX shape merge is locked for shape ${shape.id} (${lock})`);
    if (shape.textBox || !(shape.bounds.width > 0 && shape.bounds.height > 0)) {
      throw new Error('The selected object does not have a mergeable shape geometry: ' + shape.id);
    }
    return shape;
  });
  const canvas = pictureDevice();
  const ops = { union:canvas.PathOp.Union, intersect:canvas.PathOp.Intersect, subtract:canvas.PathOp.Difference,
    combine:canvas.PathOp.Xor };
  const paths = models.map(shape => shapeArea(canvas,shape));
  const operation = command.operation;
  const pieces = operation==='fragment' ? splitShapeContours(canvas,paths)
    : [paths.reduce((left,right)=>left.op(right,ops[operation])).asWinding()];
  const [firstPiece,...fragments] = pieces.map(shapePiece);
  if (!firstPiece) throw new Error('The selected shapes do not produce a nonempty area');
  if (fragments.length && first.shape.text && first.shape.locks?.noTextEdit) throw new Error('PPTX fragment text is locked');
  return { slide, shapeId:first.shape.id, ...firstPiece, fragments, original:first.shape };
}

function shapePiece(merged: NativePath) {
  const [left, top, right, bottom] = merged.computeTightBounds();
  const svg = merged.toSVGString();
  if (!svg || ![left, top, right, bottom].every(Number.isFinite) || !(right > left && bottom > top)) {
    throw new Error('The selected shapes do not produce a nonempty area');
  }
  const x = Math.floor(left * emuPerPoint), y = Math.floor(top * emuPerPoint);
  const bounds: PptxShapeMergeBounds = Object.freeze(validateBounds({ x, y,
    width: Math.max(1, Math.ceil(right * emuPerPoint) - x), height: Math.max(1, Math.ceil(bottom * emuPerPoint) - y),
  }));
  const source = geometryDefinition(bounds, skiaDrawingContours(svg));
  const geometry = resolveDrawingShapeGeometry({ kind: 'custom', source, adjustments: source.adjustments }, bounds.width, bounds.height);
  return { bounds, source, geometry };
}

export function previewPptxShapeMerge(ast: Parameters<typeof deletePptxAstShape>[0], command: PptxShapeMergeCommand) {
  const plan = planPptxShapeMerge(ast, command);
  const outline = ({bounds,geometry}:ReturnType<typeof shapePiece>) => {
    if (!('paths' in geometry)) throw new Error('The selected shapes have no drawable merge result');
    return { bounds, view:geometry.view, paths:geometry.paths.map(path=>path.d) };
  };
  return { ...outline(plan), ...(plan.fragments.length ? {fragments:plan.fragments.map(outline)} : {}) };
}

export function editPptxAstMergeShapes(ast: Parameters<typeof deletePptxAstShape>[0], command: PptxShapeMergeCommand) {
  const { slide, shapeId, bounds, source, geometry, fragments, original } = planPptxShapeMerge(ast, command);
  const ids = command.shapeIds;
  const writer: PptxShapeMergeWrite = Object.freeze({
    kind: 'mergeShapeGeometry', slideId: slide.id, shapeId, sourceIds: Object.freeze([...ids]), bounds, geometry: source,
  });
  let next = Object.freeze({ ...ast, shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, writer]) });
  type Endpoints = Pick<import('../presentationTypes.js').PresentationDrawing,'startConnection' | 'endConnection'>;
  const changes: (Readonly<{ kind: 'insert'; nodeId: string; parentNodeId: string | undefined; position: number;
    copiedFromNodeId: string }> | Readonly<{ before: Endpoints; after: Endpoints; kind: string; nodeId: string;
    property: string }> | Readonly<{ kind: string; nodeId: string; parentNodeId: string; position: number }>)[] = [];
  const changedNodeIds = new Set<string>();
  for (const shapeId of ids.slice(1)) {
    const result = deletePptxAstShape(next, { kind: 'presentation.deleteShape', slideId: slide.id, shapeId });
    next = result.ast;
    changes.push(...result.structuralChanges);
    for (const nodeId of result.changedNodeIds) changedNodeIds.add(nodeId);
  }
  // Additional islands are first-class editable drawings. Reuse the native
  // copy allocator and staged text mutation so styles and resources retain
  // their original relationships. The first piece alone keeps the caption.
  const additional = new Map<string,ReturnType<typeof shapePiece>>();
  for (const [index,piece] of [...fragments].reverse().entries()) {
    const duplicate = duplicatePptxAstDrawing(next,{kind:'presentation.duplicateShape',slideId:slide.id,shapeId,
      name:(original.name || 'Shape')+' ('+(fragments.length-index+1)+')'}, omitUndefined({copyBounds:undefined,copyPlan:undefined,sourceEntries:undefined}));
    next = duplicate.ast;
    const id = duplicate.inverse.shapeId;
    const part:PptxShapeMergeWrite = Object.freeze({ kind:'mergeShapeGeometry',slideId:slide.id,shapeId:id,
      sourceIds:Object.freeze([id]),bounds:piece.bounds,geometry:piece.source });
    additional.set(id,piece);
    next = Object.freeze({ ...next,shapeStructureEdits:Object.freeze([...next.shapeStructureEdits,part]) });
    changes.push(...duplicate.structuralChanges);
    for (const changed of duplicate.changedNodeIds) changedNodeIds.add(changed);
    if (original.text) {
      const target = next.presentation.slides.find((page:typeof slide)=>page.id===slide.id);
      if (!target) throw new Error('PPTX fragment slide was not found');
      const clear = replaceDrawingText(next,target,{ kind:'presentation.setShapeText',slideId:slide.id,shapeId:id,
        paragraphs:[{runs:[{text:''}]}] },undefined);
      if (!clear || !('ast' in clear)) throw new Error('Unable to separate the fragment caption');
      next = clear.ast;
    }
  }
  const nodeId = `pptx:shape:${slide.id}:${shapeId}`;
  const fields = next.dirtyFields[nodeId]?.filter((field: string) => !superseded.has(field)) ?? [];
  const updates = { bounds, geometry, rotation: 0, flipHorizontal: false, flipVertical: false, transformExplicit: true };
  const replace = (elements:readonly Shape[]) => {
    let result = replaceShape(elements,shapeId,updates);
    for (const [id,piece] of additional) result = replaceShape(result,id,{ ...updates,bounds:piece.bounds,geometry:piece.geometry });
    return result;
  };
  const slides = next.presentation.slides.map((page: typeof slide) => page.id === slide.id ? Object.freeze({ ...page,
    elements: replace(page.elements),
    ...(page.directElements ? { directElements: replace(page.directElements) } : {}),
  }) : page);
  changedNodeIds.add(nodeId);
  return Object.freeze({
    ast: Object.freeze({ ...next, presentation: Object.freeze({ ...next.presentation, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...next.dirtyNodeIds, nodeId])]),
      dirtyFields: Object.freeze({ ...next.dirtyFields, [nodeId]: Object.freeze(fields) }),
    }),
    changed: true,
    changedNodeIds: Object.freeze([...changedNodeIds]),
    reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId, property: 'geometry' }), ...changes]),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}
