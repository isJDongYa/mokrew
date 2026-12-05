// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { writePptxSlideDesign } from '../compiler/slideDesign.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';

export const pptxSlideDesignCommands = new Set([
  'presentation.setSlideBackgroundImage', 'presentation.setDiagramNodeText',
  'presentation.insertDiagramNode', 'presentation.changeDiagramNodeLevel', 'presentation.splitDiagramShapes',
  'presentation.setDiagramLayout', 'presentation.setDiagramPalette', 'presentation.resetDiagramStyle',
  'presentation.convertListToDiagram', 'presentation.convertPicturesToDiagram',
  'presentation.setSlideFooter',
  'presentation.setPresentationTheme', 'presentation.setSlideMasterPalette', 'presentation.replacePresentationFonts',
]);

export function editPptxSlideDesign(previous, ast, command) {
  const { entries, changes } = writePptxSlideDesign(previous, ast, command);
  if (!changes.length) return { entries: previous, ast, result: { changed: false, changedNodeIds: [] } };
  validatePptxPackageForSave(entries);
  const next = parsePptxPresentationAst(entries);
  const meta = createNodeMeta({ ...next.meta, dirtyState: 'modified' });
  const changedNodeIds = Object.freeze(changes.map(change => change.nodeId));
  const changedParts = [...new Set([...previous.keys(), ...entries.keys()])].filter(part => previous.get(part) !== entries.get(part));
  return {
    entries, ast: Object.freeze({ ...next, meta, dirtyNodeIds: changedNodeIds, presentation: Object.freeze({ ...next.presentation, meta }) }),
    result: Object.freeze({ changed: true, changedNodeIds, changedParts: Object.freeze(changedParts), structuralChanges: Object.freeze(changes),
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }) }),
  };
}
