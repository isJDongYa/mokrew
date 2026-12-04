// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/ast/viewProperties.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { validatePptxViewProperties } from '../presentation/viewProperties.js';

export function setPptxAstViewProperties(ast, command) {
  const validated = validatePptxViewProperties(command);
  const previous = ast.presentation.viewProperties;
  const value = Object.freeze({ ...previous, ...freezeViewProperties(validated) });
  if (JSON.stringify(previous) === JSON.stringify(value)) {
    return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
  }
  const nodeId = 'pptx:presentation:view-properties';
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({
        ...ast.presentation,
        meta: rootMeta,
        viewProperties: value,
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
      dirtyFields: Object.freeze({
        ...ast.dirtyFields,
        [nodeId]: Object.freeze(['showGuides', 'snapToGrid', 'snapToObjects', 'gridSpacing', 'guides']),
      }),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property',
      nodeId: 'pptx:presentation',
      property: 'viewProperties',
      before: previous,
      after: value,
    })]),
    inverse: Object.freeze({ kind: 'presentation.setViewProperties', ...previous }),
  });
}

function freezeViewProperties(value) {
  return Object.freeze({
    showGuides: value.showGuides,
    snapToGrid: value.snapToGrid,
    snapToObjects: value.snapToObjects,
    gridSpacing: Object.freeze({ ...value.gridSpacing }),
    guides: Object.freeze(value.guides.map((guide) => Object.freeze({ ...guide }))),
  });
}

function dirtyNodeMeta(meta) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}
