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
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { mapPptxDiagramSlots } from '../ast/diagramCreation.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { isPptxDiagramComposite } from '@mokrew/pptx-shared/pptx-diagram-layouts';
import { randomUUID } from 'node:crypto';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { allocatePptxDiagramParts, pptxDiagramCreationSlots } from '../ast/diagramCreation.js';
import { pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { createPptxDiagramNodes } from '../presentation/diagramCreation.js';
import { relativeTarget } from '../presentation/editorXmlSupport.js';
import { pptxContentPlacement, withPptxContentPlaceholder } from './placeholderContent.js';
import { removeDrawings } from './deleteShape.js';
import { projectCurrentPptxDiagram } from './diagram.js';
import { currentPptxDiagramPicture } from './diagramPicture.js';
import { removePptxShapeTiming } from './removeShapeTiming.js';

const label = (value: string) => Array.from(String(value ?? '').replace(/[\u0000-\u001f\ufffe\uffff]/gu,' ').trim()).slice(0,280).join('');
const editableMetadata = new Set(['clickAction','hoverAction','hidden','decorative']);

export function createPptxAstDiagram(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  const slide = ast.presentation.slides.find((item: PresentationSlide) => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const direct = slide.directElements ?? slide.elements;
  const directIds = new Set(direct.map(shape => shape.id));
  const picture = command.kind === 'presentation.convertPicturesToDiagram';
  const placement = command.placeholderId === undefined ? undefined : pptxContentPlacement(ast,slide,command,'diagram');
  if (placement && (picture || !isList(command.labels) || command.labels.some(text => typeof text !== 'string' || !label(text)))) {
    throw new TypeError('Choose a text diagram and provide a label for every placeholder node');
  }
  const ids = picture ? command.shapeIds : [placement?.id ?? command.shapeId];
  if (!isList(ids) || ids.length < (picture ? 2 : 1) || ids.length > 12 || new Set(ids).size !== ids.length) {
    throw new Error('Select a text list or between two and twelve embedded pictures');
  }
  const selected = slide.elements.filter((shape: PresentationDrawing) => ids.includes(shape.id));
  if (selected.length !== ids.length || selected.some((shape) => !directIds.has(shape.id) || shape.placeholder && !placement
    || shape.locks?.noSelect || shape.type !== (picture ? 'image' : 'shape')
    || shape.bounds.width <= 0 || shape.bounds.height <= 0)) {
    throw new Error('SmartArt conversion requires editable top-level objects with native bounds');
  }
  const anchor = itemAt(selected, 0);
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  const cards = placement && command.labels ? command.labels.map((text: string) => ({ label:label(text), level:0 })) : picture ? selected.map((shape: PresentationDrawing) => ({
    label:label(shape.description || shape.title || shape.name || ''), size:shape.bounds,
    ...currentPptxDiagramPicture(ast,slide,shape,profile,sourceEntries),
  })) : (anchor.textBody?.paragraphs ?? []).filter((item) => item.text?.trim()).map((item) => ({
    label: item.text ?? '', level: item.level ?? 0,
  }));
  if (cards.length < 2 || cards.length > 12) throw new Error('Select a text shape with two to twelve items');
  const layout = command.layout;
  if (layout !== undefined) {
    if (picture ? layout !== 'picture' : !['process','hierarchy'].includes(layout) && !isPptxDiagramComposite(layout)) {
      throw new TypeError('The diagram layout does not match the source objects');
    }
    if (layout === 'hierarchy' && !cards.some(card => 'level' in card && card.level > 0)) {
      for (const card of cards.slice(1)) if ('level' in card) card.level = 1;
    } else if (!picture && layout !== 'hierarchy' && cards.some(card => 'level' in card && card.level > 0)) {
      throw new Error('Select a hierarchy layout to preserve a multi-level outline');
    }
  }
  const bounds = unionBounds(selected);
  const parts = allocatePptxDiagramParts(ast.source,slide.id,anchor.id);
  const relationshipIds = allocateDiagramRelationshipIds(ast,slide.id,anchor.id);
  const identity = Object.freeze({
    id:anchor.id,name:anchor.name ?? 'SmartArt',
    ...(anchor.title === undefined ? {} : {title:anchor.title}),
    ...(anchor.description === undefined ? {} : {descr:anchor.description}),
  });
  const { graphic, documents, images } = createPptxDiagramNodes({
    profile,selection:{ picture,cards,bounds,...optionalField('layout', layout) },identity,ids:relationshipIds,
    newId:() => '{' + randomUUID().toUpperCase() + '}',
  });
  const markup = mapPptxDiagramSlots(slot => {
    const element = documents[slot];
    const relationships = ['data','drawing'].includes(slot) ? images.map(({ id,relation }) => Object.freeze({
      ...relation,id,target:relation.targetMode === 'External' ? relation.target : relativeTarget(parts[slot],relation.resolvedTarget),
    })) : [];
    if (slot === 'data') relationships.push(Object.freeze({
      id:relationshipIds.drawing,type:pptxDiagramCreationSlots.drawing.type,targetMode:'Internal',
      resolvedTarget:parts.drawing,target:relativeTarget(parts.data,parts.drawing),
    }));
    return Object.freeze({
      partPath:parts[slot], syntax:freezePptxTextMarkup({kind:'document' as const,children:[element]}),
      relationships:Object.freeze(relationships),
    });
  });
  const diagram = projectCurrentPptxDiagram(ast,slide,markup,sourceEntries);
  const shapeKey = (id: string) => 'pptx:shape:' + slide.id + ':' + id;
  const slideKey = 'pptx:slide:' + slide.id;
  const shape = withPptxContentPlaceholder(Object.freeze(omitUndefined({
    type:'diagram',id:anchor.id,name:identity.name,title: anchor.title,description: anchor.description,
    decorative: anchor.decorative,hidden: anchor.hidden,clickAction: anchor.clickAction,hoverAction: anchor.hoverAction,
    bounds,rotation:0,flipHorizontal:false,flipVertical:false,transformExplicit:true,locks:Object.freeze({}),
    graphicUri:profile.drawingml.replace(/\/main$/u,'/diagram'),
    relationshipIds:Object.freeze(Object.entries(relationshipIds).filter(([slot])=>slot!=='drawing').map(([,id])=>id)),
    text:'',diagram,diagramMarkup:markup,meta: anchor.meta && modified(anchor.meta),
  })), placement ? { ...placement, source:{ ...anchor,
    placeholderSources:Object.freeze({ ...anchor.placeholderSources, transform:'direct' }),
  } } : {});
  const removed = new Set<string>(selected.slice(1).map((item)=>item.id));
  const changed = new Map<string, import('./deleteShape.js').ConnectorChange>();
  const replace = (elements: readonly PresentationDrawing[], changes?: Parameters<typeof removeDrawings>[2]) => Object.freeze(removeDrawings(elements,removed,changes)
    .map((item)=>item.id===anchor.id ? shape : item));
  const timing = removed.size ? removePptxShapeTiming(slide,removed) : undefined;
  const slides = Object.freeze(ast.presentation.slides.map((item: PresentationSlide)=>item===slide ? Object.freeze({
    ...slide,...timing,elements:replace(slide.elements,changed),directElements:replace(direct),meta:modified(slide.meta),
  }) : item));
  const removedKeys = new Set([...removed].map(shapeKey));
  const anchorKey = shapeKey(anchor.id);
  const dirtyFields = Object.fromEntries(Object.entries(ast.dirtyFields).filter(([id])=>!removedKeys.has(id)));
  dirtyFields[anchorKey] = Object.freeze((dirtyFields[anchorKey] ?? []).filter(field=>editableMetadata.has(field)));
  dirtyFields[slideKey] = Object.freeze([...new Set([...(dirtyFields[slideKey] ?? []),'shapeTree',...(timing ? ['animations'] : [])])]);
  const edits = Object.freeze({
    kind:'insertDiagram',slideId:slide.id,shapeId:anchor.id,sourceIds:Object.freeze(selected.map((item)=>item.id)),
    identity, syntax:freezePptxTextMarkup(graphic), markup, relationshipIds,
    ...(placement ? { placeholder:placement.placeholder } : {}),
  });
  const text = ast.textBodiesBySlide[slide.id];
  const meta = modified(ast.meta);
  const changedNodeIds = Object.freeze([anchorKey,slideKey,...removedKeys,...[...changed.keys()].map(shapeKey)]);
  return Object.freeze({
    ast:Object.freeze({...ast,meta,presentation:Object.freeze({...ast.presentation,meta,slides}),
      ...(text ? { textBodiesBySlide:Object.freeze({...ast.textBodiesBySlide,[slide.id]:Object.freeze({...text,
        boxes:Object.freeze(Object.fromEntries(Object.entries(text.boxes).filter(([id])=>!ids.includes(id)))),
      })}) } : {}),
      dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds.filter((id: string)=>!removedKeys.has(id)),...changedNodeIds])]),
      dirtyFields:Object.freeze(dirtyFields),
      shapeStructureEdits:Object.freeze([...ast.shapeStructureEdits,edits]),
    }),
    changed:true,changedNodeIds,reportChangedParts:true,
    structuralChanges:Object.freeze([
      Object.freeze({kind:'replace',nodeId:anchorKey,property:'drawingType',after:'diagram'}),
      ...[...removed].map(id=>Object.freeze({kind:'delete',nodeId:shapeKey(id),parentNodeId:slideKey})),
    ]),
    inverse:Object.freeze({kind:'pptx.internal.restore',commandKind:command.kind}),
  });
}

function modified(meta: ReturnType<typeof createNodeMeta>) {
  return meta.dirtyState === 'created' || meta.dirtyState === 'modified' ? meta : createNodeMeta({...meta,dirtyState:'modified'});
}

function unionBounds(shapes: readonly PresentationDrawing[]) {
  const boxes = shapes.map(shape=>shape.bounds);
  const x = Math.min(...boxes.map(box=>box.x)), y = Math.min(...boxes.map(box=>box.y));
  const width = Math.max(...boxes.map(box=>box.x+box.width)) - x;
  const height = Math.max(...boxes.map(box=>box.y+box.height)) - y;
  return Object.freeze({x,y,width,height});
}

function allocateDiagramRelationshipIds(ast: PresentationSnapshot, slideId: string, shapeId: string) {
  const used = new Set(ast.source.relationshipSets.flatMap((set)=>set.relationships.map((relation)=>relation.id)));
  for (const edit of ast.shapeStructureEdits) {
    if (edit.kind === 'insertDiagram') for (const id of Object.values(edit.relationshipIds)) if (typeof id === "string") used.add(id);
  }
  return mapPptxDiagramSlots(slot => {
    const base = 'rIdMokrewDiagram' + slideId + '_' + shapeId + '_' + slot;
    let id = base;
    for (let index=1; used.has(id); index++) id = base + '_' + index;
    used.add(id);
    return id;
  });
}
