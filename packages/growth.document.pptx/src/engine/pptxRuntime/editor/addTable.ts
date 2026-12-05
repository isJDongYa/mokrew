// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { allocatePptxNativeId, PPTX_MAX_SHAPE_ID } from '../ast/nodeIdentity.js';
import { createPptxTableShape } from '../ast/tableCreation.js';
import { nonemptyString, validateBounds } from '../presentation/editorXmlSupport.js';

export function addPptxAstTable(ast, command) {
  const slideIndex = ast.presentation.slides.findIndex(slide => slide.id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = ast.presentation.slides[slideIndex];
  const used = new Set([
    '1', ...(ast.authoredShapeIdsBySlide?.[slide.id] ?? []), ...(ast.retiredIdentities.shapes[slide.id] ?? []),
  ]);
  addShapeIds(slide.elements, used);
  const id = allocatePptxNativeId(used, 1, PPTX_MAX_SHAPE_ID, command.shapeId);
  const name = command.name === undefined ? `Table ${id}` : nonemptyString(command.name, 'name');
  const parentNodeId = `pptx:slide:${slide.id}`;
  const nodeId = `pptx:shape:${slide.id}:${id}`;
  const table = Object.freeze({
    ...createPptxTableShape(id, name, validateBounds(command.bounds), command.rows, command.columns, command.cells,
      ast.source.conformance === 'strict'),
    meta: createNodeMeta({ nodeId, dirtyState: 'created' }),
  });
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({
    ...slide, elements: Object.freeze([...slide.elements, table]),
    directElements: Object.freeze([...(slide.directElements ?? slide.elements), table]),
    meta: createNodeMeta({ ...slide.meta, dirtyState: 'modified' }),
  });
  const meta = createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  const changedNodeIds = Object.freeze([parentNodeId, nodeId]);
  const insertion = Object.freeze({ kind: 'insertTable', slideId: slide.id, shapeId: id, table });
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta, presentation: Object.freeze({ ...ast.presentation, meta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, insertion]),
    }),
    changed: true, changedNodeIds, reportChangedParts: true,
    structuralChanges: Object.freeze([Object.freeze({ kind: 'insert', nodeId, parentNodeId, position: slide.elements.length })]),
    inverse: Object.freeze({ kind: 'presentation.deleteShape', slideId: slide.id, shapeId: id }),
  });
}

function addShapeIds(shapes, used) {
  for (const shape of shapes) {
    used.add(shape.id);
    if (shape.children) addShapeIds(shape.children, used);
  }
}
