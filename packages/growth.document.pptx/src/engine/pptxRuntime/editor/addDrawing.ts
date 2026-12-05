// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { allocatePptxSlideShapeId } from '../ast/nodeIdentity.js';
import {
  createPptxConnectorMarkup, createPptxPresetShapeMarkup, createPptxTextShapeMarkup, pptxDrawingMarkupProfile,
} from '../ast/drawingCreation.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { createPptxMathDrawingMarkup } from '../ast/mathDrawing.js';
import { activePptxMathDrawing, createPptxMathFallbackIndex } from '../parser/mathMarkup.js';
import { parsePptxShapeTree } from '../presentation/drawingModel.js';
import { nonnegativeInteger, validatedId } from '../presentation/editorXmlSupport.js';
import { preparePptxTextPictures } from './textPictureAssets.js';

const constructors = new Map([
  ['presentation.addShape', createPptxPresetShapeMarkup],
  ['presentation.addTextShape', createPptxTextShapeMarkup],
  ['presentation.addConnector', createPptxConnectorMarkup],
  ['presentation.insertMath', createPptxMathDrawingMarkup],
]);

export function addPptxAstDrawing(ast, command, sourceEntries) {
  const makeMarkup = constructors.get(command.kind);
  if (!makeMarkup) return undefined;
  const slideIndex = ast.presentation.slides.findIndex(slide => slide.id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[slideIndex];
  const id = allocatePptxSlideShapeId(ast, slide, command.shapeId);
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  const isMath = command.kind === 'presentation.insertMath';
  const { width, height } = ast.presentation.slideSize;
  const drawingCommand = isMath && !command.bounds ? { ...command, bounds: {
    x: Math.round(width * .25), y: Math.round(height * .4), width: Math.round(width * .5), height: Math.round(height * .25),
  } } : command;
  const syntax = freezePptxTextMarkup(makeMarkup === createPptxConnectorMarkup
    ? makeMarkup(profile, id, command, validateConnection(slide, id, command.startConnection, 'startConnection'),
      validateConnection(slide, id, command.endConnection, 'endConnection'))
    : makeMarkup(profile, id, drawingCommand));
  const math = isMath ? activePptxMathDrawing(syntax) : undefined;
  const fallbacks = math ? createPptxMathFallbackIndex(syntax, profile) : undefined;
  const authored = ast.textBodiesBySlide[slide.id];
  const sourcePart = authored?.sourcePart ?? slide.partPath;
  const { entries, relationshipMap, contentTypes } = preparePptxTextPictures(ast, slide, sourcePart, sourceEntries, undefined, profile);
  const resources = new Set(ast.resourcePaths);
  const mimeTypes = { ...ast.resourceMimeTypes };
  let textBody;
  const [drawing] = parsePptxShapeTree({
    entries, shapeTree: { children: [math?.shape ?? syntax] }, relationships: [...relationshipMap.values()],
    packageModel: { contentTypes }, theme: slide.theme,
    addResource(path, mime) {
      resources.add(path);
      if (mime) mimeTypes[path] = mime;
      return path;
    },
    captureTextBody(_, body) {
      const source = math?.textSources.get(body) ?? body;
      const mathFallback = fallbacks?.get(source);
      textBody = Object.freeze({ syntax: source,
        ...(mathFallback ? { mathFallback } : {}),
        inheritedListStyles: Object.freeze([]), inheritedBoxProperties: Object.freeze({}),
      });
    },
  });
  if (drawing?.id !== id) throw new Error(`PPTX drawing markup did not preserve its allocated ID: ${id}`);
  const parentNodeId = `pptx:slide:${slide.id}`;
  const nodeId = `pptx:shape:${slide.id}:${id}`;
  const shape = Object.freeze({ ...drawing, meta: createNodeMeta({ nodeId, dirtyState: 'created' }) });
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({
    ...slide, elements: Object.freeze([...slide.elements, shape]),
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

function validateConnection(slide, connectorId, value, field) {
  if (value == null) return undefined;
  if (typeof value !== 'object' || Array.isArray(value)) throw new TypeError(`PPTX ${field} must be a connection object or null`);
  const shapeId = validatedId(value.shapeId, `${field}.shapeId`);
  if (shapeId === connectorId) throw new TypeError(`PPTX ${field} cannot target its own connector shape`);
  if (!containsDrawing(slide.elements, shapeId)) throw new Error(`PPTX shape was not found: ${shapeId}`);
  return Object.freeze({ shapeId, index: nonnegativeInteger(value.index, `${field}.index`) });
}

function containsDrawing(elements, id) {
  return elements.some(element => element.id === id || Boolean(element.children && containsDrawing(element.children, id)));
}
