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
import { posix as path } from 'node:path';
import { rebasePptxCreatedDiagramMarkup, pptxDiagramSlots } from '../ast/diagramCreation.js';
import { pptxSourceGraph } from '../ast/sourceGraph.js';
import { allocatePart, relationshipPart } from '../presentation/editorXmlSupport.js';

type Markup = Parameters<typeof rebasePptxCreatedDiagramMarkup>[0];
type Slot = import('../ast/diagramCreation.js').PptxDiagramPartSlot;
type Diagram = {
  id: string;
  diagramMarkup?: import('../presentation/diagramModel.js').DiagramMarkup;
  diagramChangedSlots?: readonly Slot[];
  children?: readonly Diagram[];
};
type Slide = { id:string; partPath:string; elements: readonly Diagram[] };
type Snapshot = { source:Parameters<typeof pptxSourceGraph>[0]; presentation:{ slides:readonly Slide[] } };

function collect(elements: readonly Diagram[], result: Diagram[] = []) {
  for (const element of elements) {
    if (element.diagramMarkup) result.push(element);
    if (element.children) collect(element.children,result);
  }
  return result;
}

// Reserve a destination in the editing snapshot, before publishing a new
// projection. Moving or deleting another dirty frame must not renumber this one.
export function splitSharedDiagramMarkup(ast:Snapshot, page:Slide, shape:Diagram, markup:Markup, edits:readonly Slot[]) {
  const graph = pptxSourceGraph(ast.source);
  const frames = collect(page.elements);
  const shared = (slot:Slot) => {
    const file = markup[slot]?.partPath;
    return !!file && (graph.incoming(file).length>1 || frames.some(other =>
      shape.id!==other.id && other.diagramMarkup?.[slot]?.partPath===file));
  };
  const copies = new Set<Slot>();
  if (shared('data') || shared('drawing')) {
    copies.add('data');
    copies.add('drawing');
  }
  for (const slot of edits) if (shared(slot)) copies.add(slot);
  if (!copies.size) return markup;
  const occupied = new Set(ast.source.parts.map(item=>item.partPath.toLowerCase()));
  for (const slide of ast.presentation.slides) for (const item of collect(slide.elements)) {
    for (const part of Object.values(item.diagramMarkup ?? {})) occupied.add(part.partPath.toLowerCase());
  }
  const paths = Object.fromEntries(Object.entries(markup).map(([key,part])=>[key,part.partPath] as const));
  const entries = {has:(file:string)=>occupied.has(file.toLowerCase()) || occupied.has(relationshipPart(file).toLowerCase())};
  for (const slot of copies) {
    const original = paths[slot];
    if (!original) throw new Error('Missing diagram part: ' + slot);
    paths[slot] = allocatePart(entries,path.dirname(original),slot,'.xml');
    occupied.add(paths[slot].toLowerCase());
  }
  return rebasePptxCreatedDiagramMarkup(markup,paths);
}

export function diagramEditParts(page:Slide, shape:Diagram, before?:Diagram): string[] {
  const result = new Set<string>();
  const parts = shape.diagramMarkup;
  for (const key of pptxDiagramSlots) {
    const part = parts?.[key];
    if (!part) continue;
    const prior = before?.diagramMarkup?.[key];
    if (part.partPath !== prior?.partPath) {
      result.add('[Content_Types].xml');
      result.add(page.partPath);
      result.add(relationshipPart(page.partPath));
      result.add(part.partPath);
      if (part.relationships.length) result.add(relationshipPart(part.partPath));
    } else if (part.syntax !== prior.syntax && shape.diagramChangedSlots?.includes(key)) {
      result.add(part.partPath);
    }
  }
  return [...result];
}
