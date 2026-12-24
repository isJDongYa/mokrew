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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { validateBounds } from '../presentation/editorXmlSupport.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { pptxSelectedPictureSource, resolvePptxPictureSelection } from '../ast/pictureBatch.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { allocatePptxSlideShapeId } from '../ast/nodeIdentity.js';
import {
  createPptxConnectorMarkup, createPptxPresetShapeMarkup, createPptxSlidePlaceholderMarkup, createPptxTextShapeMarkup, pptxDrawingMarkupProfile,
} from '../ast/drawingCreation.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { createPptxMathDrawingMarkup } from '../ast/mathDrawing.js';
import { activePptxMathDrawing, createPptxMathFallbackIndex } from '../parser/mathMarkup.js';
import { parsePptxShapeTree } from '../presentation/drawingModel.js';
import { pptxSlideTextInheritance, resolvePptxSlidePlaceholders } from '../presentation/presentationModel.js';
import { nonnegativeInteger, validatedId } from '../presentation/editorXmlSupport.js';
import { preparePptxTextPictures } from './textPictureAssets.js';

type DrawingConstructor = (profile: ReturnType<typeof pptxDrawingMarkupProfile>, id: string, edit: PresentationEdit) => OoxmlXmlElement;
const constructors = new Map<string, DrawingConstructor>([
  ['presentation.addShape', createPptxPresetShapeMarkup],
  ['presentation.addTextShape', createPptxTextShapeMarkup],
  ['presentation.addConnector', createPptxConnectorMarkup],
]);

export function addPptxAstDrawing(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries, makeMarkup = constructors.get(command.kind)) {
  if (!makeMarkup && command.kind !== 'presentation.insertMath') return undefined;
  const slideIndex = ast.presentation.slides.findIndex((slide: PresentationSlide) => slide.id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  // OCR stays a disposable draft. A confirmed conversion is a normal
  // text creation edit, guarded by the original picture's current identity.
  if (command.fromPicture !== undefined) {
    if (command.kind !== 'presentation.addTextShape' || !command.fromPicture) throw new TypeError('Invalid picture text conversion');
    const { shapeId, resourceId, sourceHash } = command.fromPicture;
    const [image] = resolvePptxPictureSelection(ast, { slideId: slide.id, shapeIds: [shapeId] });
    if (!image) throw new Error('PPTX source picture was not found');
    const { part } = pptxSelectedPictureSource(image);
    const bytes = part === resourceId && readPptxResourceBytes(ast, sourceEntries, part);
    if (!bytes || image.locks?.noSelect || sha256Hex(bytes) !== sourceHash) {
      throw new Error('图片已修改或不可用，请重新识别。');
    }
  }
  const id = allocatePptxSlideShapeId(ast, slide, command.shapeId);
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  const isMath = command.kind === 'presentation.insertMath';
  const { width, height } = ast.presentation.slideSize;
  const drawingCommand = isMath && !command.bounds ? { ...command, bounds: {
    x: Math.round(width * .25), y: Math.round(height * .4), width: Math.round(width * .5), height: Math.round(height * .25),
  } } : command;
  const nativeDrawing = makeMarkup && freezePptxTextMarkup(makeMarkup === createPptxConnectorMarkup
    ? createPptxConnectorMarkup(profile, id, command, validateConnection(slide, id, command.startConnection, 'startConnection'),
      validateConnection(slide, id, command.endConnection, 'endConnection'))
    : makeMarkup(profile, id, drawingCommand));
  if (!nativeDrawing && typeof drawingCommand.text !== 'string') throw new TypeError('PPTX math drawing requires text');
  const syntax = nativeDrawing ?? freezePptxTextMarkup(createPptxMathDrawingMarkup(profile, id, {
    text: drawingCommand.text ?? '', bounds: validateBounds(drawingCommand.bounds), name: drawingCommand.name,
  }));
  const math = isMath ? activePptxMathDrawing(syntax) : undefined;
  const fallbacks = math ? createPptxMathFallbackIndex(syntax, profile) : undefined;
  const projectedMarkup = math?.shape ?? nativeDrawing;
  if (!projectedMarkup) throw new Error('PPTX drawing has no active shape');
  const authored = ast.textBodiesBySlide[slide.id];
  const sourcePart = authored?.sourcePart ?? slide.partPath;
  const isPlaceholder = makeMarkup === createPptxSlidePlaceholderMarkup;
  const layout = isPlaceholder ? ast.presentation.layouts.find((item) => item.partPath === slide.layout?.partPath) : undefined;
  const master = isPlaceholder ? ast.presentation.masters.find((item) => item.partPath === slide.master?.partPath) : undefined;
  const inheritance = isPlaceholder && pptxSlideTextInheritance(command.placeholder && 'type' in command.placeholder ? command.placeholder : undefined, layout, master, ast.textInheritance);
  const { entries, relationshipMap, contentTypes } = preparePptxTextPictures(ast, slide, sourcePart, sourceEntries, undefined, profile);
  const resources = new Set(ast.resourcePaths);
  const mimeTypes = { ...ast.resourceMimeTypes };
  let textBody: PresentationSnapshot['textBodiesBySlide'][string]['boxes'][string] | undefined;
  const [drawing] = parsePptxShapeTree({
    entries, shapeTree: { children: [projectedMarkup] }, relationships: [...relationshipMap.values()],
    packageModel: { contentTypes, relationshipSets: ast.source.relationshipSets }, theme: slide.theme,
    ...(inheritance ? { inheritedTextStyles: () => inheritance.styles } : {}),
    addResource(path: string, mime?: string) {
      resources.add(path);
      if (mime) mimeTypes[path] = mime;
      return path;
    },
    captureTextBody(_, body) {
      const source = body && (math?.textSources.get(body) ?? body);
      const mathFallback = source && fallbacks?.get(source);
      textBody = Object.freeze({ syntax: source,
        ...(mathFallback ? { mathFallback } : {}),
        inheritedListStyles: (inheritance as Exclude<typeof inheritance, "" | false | 0>)?.styles ?? Object.freeze([]), inheritedBoxProperties: (inheritance as Exclude<typeof inheritance, "" | false | 0>)?.properties ?? Object.freeze({}),
      });
    },
  });
  if (drawing?.id !== id) throw new Error(`PPTX drawing markup did not preserve its allocated ID: ${id}`);
  const parentNodeId = `pptx:slide:${slide.id}`;
  const nodeId = `pptx:shape:${slide.id}:${id}`;
  const shape = Object.freeze({ ...drawing, meta: createNodeMeta({ nodeId, dirtyState: 'created' }) });
  const projected = isPlaceholder ? resolvePptxSlidePlaceholders([shape], layout?.elements ?? [], master?.elements ?? [], {
    directPartPath: slide.partPath, layoutPartPath: layout?.partPath, masterPartPath: master?.partPath,
  })[0] ?? shape : shape;
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({
    ...slide, elements: Object.freeze([...slide.elements, projected]),
    directElements: Object.freeze([...(slide.directElements ?? slide.elements), shape]),
    meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }),
  });
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const changedNodeIds = Object.freeze([parentNodeId, nodeId]);
  const insertion = Object.freeze({ kind: 'insertDrawing', slideId: slide.id, shapeId: id, syntax });
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta, presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides) }),
      ...(textBody ? { textBodiesBySlide: Object.freeze({
        ...ast.textBodiesBySlide, [slide.id]: Object.freeze({ ...authored, sourcePart,
          boxes: Object.freeze({ ...authored?.boxes, [id]: textBody }),
        }),
      }) } : {}),
      resourcePaths: Object.freeze([...resources].sort()),
      resourceMimeTypes: Object.freeze(mimeTypes),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, insertion]),
    }),
    changed: true, changedNodeIds, reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze({ kind: 'insert', nodeId, parentNodeId, position: slide.elements.length })]),
    inverse: Object.freeze({ kind: 'presentation.deleteShape', slideId: slide.id, shapeId: id }),
  });
}

function validateConnection(slide: PresentationSlide, connectorId: string, value: { shapeId: string; index: number } | null | undefined, field: string) {
  if (value == null) return undefined;
  if (typeof value !== 'object' || isList(value)) throw new TypeError(`PPTX ${field} must be a connection object or null`);
  const shapeId = validatedId(value.shapeId, `${field}.shapeId`);
  if (shapeId === connectorId) throw new TypeError(`PPTX ${field} cannot target its own connector shape`);
  const target = findDrawing(slide.elements, shapeId);
  if (!target) throw new Error(`PPTX shape was not found: ${shapeId}`);
  const index = nonnegativeInteger(value.index, `${field}.index`);
  if (target.locks?.noSelect) throw new RangeError('The target shape does not allow attachment');
  if (!target.geometry || !("connections" in target.geometry) || !target.geometry.connections?.[index]) throw new RangeError('Choose a valid connection site on a shape on the current slide');
  return Object.freeze({ shapeId, index });
}

function findDrawing(elements: readonly PresentationDrawing[], id: string): PresentationDrawing | undefined {
  for (const element of elements) {
    if (element.id === id) return element;
    const descendant = element.children && findDrawing(element.children, id);
    if (descendant) return descendant;
  }
}
