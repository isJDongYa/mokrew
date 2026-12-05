import { posix } from 'node:path';

const content = 'application/vnd.openxmlformats-officedocument.drawingml.';

export const pptxDiagramCreationSlots = Object.freeze({
  data: Object.freeze({ type: 'diagramData', contentType: content + 'diagramData+xml' }),
  layout: Object.freeze({ type: 'diagramLayout', contentType: content + 'diagramLayout+xml' }),
  quickStyle: Object.freeze({ type: 'diagramQuickStyle', contentType: content + 'diagramStyle+xml' }),
  colors: Object.freeze({ type: 'diagramColors', contentType: content + 'diagramColors+xml' }),
  drawing: Object.freeze({ type: 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
    contentType: 'application/vnd.ms-office.drawingml.diagramDrawing+xml' }),
});

export type PptxDiagramPartSlot = keyof typeof pptxDiagramCreationSlots;
export type PptxDiagramPartPaths = Readonly<Record<PptxDiagramPartSlot, string>>;
type Relationship = Readonly<{ id: string; type: string; targetMode: string; target: string; resolvedTarget?: string }>;
type MarkupPart = Readonly<{ partPath: string; syntax: unknown; relationships: readonly Relationship[] }>;

type Source = Readonly<{
  presentationPart: string;
  parts: readonly Readonly<{ partPath: string }>[];
}>;

export function allocatePptxDiagramParts(source: Source, slideId: string, shapeId: string): PptxDiagramPartPaths {
  const folder = posix.join(posix.dirname(source.presentationPart), 'diagrams');
  const occupied = new Set(source.parts.map(part => part.partPath.toLowerCase()));
  const name = 'mokrew-diagram-' + slideId + '-' + shapeId;
  for (let index = 0; ; index++) {
    const stem = index ? name + '-' + index : name;
    const parts = Object.fromEntries(Object.keys(pptxDiagramCreationSlots).map(slot =>
      [slot, posix.join(folder, stem + '-' + slot + '.xml')])) as Record<PptxDiagramPartSlot, string>;
    const paths = Object.values(parts);
    const relationships = paths.map(path => posix.join(folder, '_rels', posix.basename(path) + '.rels'));
    if ([...paths, ...relationships].every(path => !occupied.has(path.toLowerCase()))) {
      return Object.freeze(parts);
    }
  }
}

export function rebasePptxCreatedDiagramMarkup(markup: Readonly<Record<PptxDiagramPartSlot, MarkupPart>>, paths: PptxDiagramPartPaths) {
  const slots = Object.keys(paths) as PptxDiagramPartSlot[];
  const relocated = new Map(slots.map(slot => [markup[slot].partPath, paths[slot]]));
  return Object.freeze(Object.fromEntries(slots.map(slot => {
    const part = markup[slot];
    const partPath = paths[slot];
    const relationships = Object.freeze(part.relationships.map(relationship => {
      if (!relationship.resolvedTarget || relationship.targetMode !== 'Internal') return relationship;
      const resolvedTarget = relocated.get(relationship.resolvedTarget) ?? relationship.resolvedTarget;
      const target = posix.relative(posix.dirname(partPath),resolvedTarget);
      return Object.freeze({ ...relationship, resolvedTarget, target });
    }));
    return [slot,Object.freeze({ ...part, partPath, relationships })];
  })));
}
