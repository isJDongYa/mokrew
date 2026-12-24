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
export const pptxDiagramSlots = ['data', 'layout', 'quickStyle', 'colors', 'drawing'] as const;
export function mapPptxDiagramSlots<T>(read: (slot: PptxDiagramPartSlot) => T): Readonly<Record<PptxDiagramPartSlot, T>> {
  return Object.freeze({
    data: read('data'), layout: read('layout'), quickStyle: read('quickStyle'), colors: read('colors'), drawing: read('drawing'),
  });
}

export type PptxDiagramPartPaths = Readonly<Record<PptxDiagramPartSlot, string>>;
type MarkupPart = import('../presentation/diagramModel.js').DiagramMarkup[string];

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
    const parts = mapPptxDiagramSlots(slot => posix.join(folder, stem + '-' + slot + '.xml'));
    const paths = Object.values(parts);
    const relationships = paths.map(path => posix.join(folder, '_rels', posix.basename(path) + '.rels'));
    if ([...paths, ...relationships].every(path => !occupied.has(path.toLowerCase()))) {
      return Object.freeze(parts);
    }
  }
}

type CreatedMarkup = Readonly<Record<PptxDiagramPartSlot, MarkupPart>>;
type Markup = import('../presentation/diagramModel.js').DiagramMarkup;

export function rebasePptxCreatedDiagramMarkup(markup: CreatedMarkup, paths: PptxDiagramPartPaths): CreatedMarkup;
export function rebasePptxCreatedDiagramMarkup(markup: Markup, paths: Readonly<Record<string,string>>): Markup;
export function rebasePptxCreatedDiagramMarkup(markup: Markup, paths: Readonly<Record<string,string>>): Markup {
  const slots = Object.entries(paths);
  const relocated = new Map(slots.map(([slot, path]) => [markup[slot]?.partPath, path]));
  return Object.freeze(Object.fromEntries(slots.map(([slot, partPath]) => {
    const part = markup[slot];
    if (!part) throw new Error('Missing diagram part: ' + slot);
    const relationships = Object.freeze(part.relationships.map(relationship => {
      if (!relationship.resolvedTarget || relationship.targetMode !== 'Internal') return relationship;
      const resolvedTarget = relocated.get(relationship.resolvedTarget) ?? relationship.resolvedTarget;
      const target = posix.relative(posix.dirname(partPath),resolvedTarget);
      return Object.freeze({ ...relationship, resolvedTarget, target });
    }));
    return [slot, Object.freeze({ ...part, partPath, relationships })] as const;
  })));
}
