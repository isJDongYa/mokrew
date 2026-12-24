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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { diagramEditParts } from './diagramChangePlan.js';
import { pptxSourceGraph } from '../ast/sourceGraph.js';
import { relationshipPart } from '../presentation/editorXmlSupport.js';
import { allocatePptxPresentationPropertiesPath } from '../ast/printProperties.js';
import { allocateViewPropertiesPath } from '../ast/slideViewport.js';
import { assertPptxPresentationAst } from '../ast/model.js';
import { isSealedPptxSnapshot } from '../ast/immutable.js';

type Deck = PresentationSnapshot['presentation'];
export type EditChange = {
  changedParts?: readonly string[];
  changedNodeIds?: readonly string[];
  structuralChanges?: readonly {kind:string; nodeId?:string; property?:string}[];
  textRelationshipsAdded?: boolean;
  textRelationshipsRemoved?: boolean;
};

const manifest = '[Content_Types].xml';
const relationships = (owner: string) => owner ? relationshipPart(owner) : '_rels/.rels';

function drawings(elements: readonly PresentationDrawing[], map = new Map<string,PresentationDrawing>()) {
  for (const element of elements) {
    if (map.has(element.id)) throw new Error('Ambiguous PPTX drawing identity: ' + element.id);
    map.set(element.id, element);
    if (element.children) drawings(element.children, map);
  }
  return map;
}

// Inspect live semantics only. Source snapshots, undo records and previous syntax
// remain reachable for preservation but cannot keep a retired resource visible.
const ignoredResourceFields = new Set([
  'meta','directElements','directBackground','syntax','raw','package','dataBase64','workbookAst','text','name','description','title',
]);
function resources(root: Deck | readonly PresentationSlide[], paths: ReadonlySet<string>) {
  const found = new Set<string>();
  const seen = new Set<object>();
  function container(value: unknown): value is Readonly<Record<string, unknown>> {
    return value !== null && typeof value === 'object';
  }
  function visit(value: unknown) {
    if (typeof value === 'string') {
      if (paths.has(value)) found.add(value);
      return;
    }
    if (!container(value) || seen.has(value)) return;
    seen.add(value);
    // Walk the same own enumerable fields without allocating an array of
    // key/value pairs for every node. Stop only once all targets are live.
    for (const key in value) {
      if (found.size === paths.size) return;
      if (!Object.hasOwn(value,key) || ignoredResourceFields.has(key)) continue;
      const item = value[key];
      if (typeof item === 'string') {
        if (paths.has(item)) found.add(item);
      } else if (item && typeof item === 'object') visit(item);
    }
  }
  visit(root);
  return found;
}

function resourceDelta(before: PresentationSnapshot, after: PresentationSnapshot, touched: readonly PresentationSlide[], dirty: Set<string>) {
  const oldPaths = new Set(before.resourcePaths);
  const removed = new Set<string>();
  if (before.resourcePaths !== after.resourcePaths) {
    const newPaths = new Set(after.resourcePaths);
    for (const part of newPaths) if (!oldPaths.has(part)) dirty.add(part);
    for (const part of oldPaths) if (!newPaths.has(part)) dirty.add(part);
  }
  if (oldPaths.size && touched.length) {
    const previous = resources(touched, oldPaths);
    if (previous.size) {
      const retained = resources(after.presentation, previous);
      for (const part of previous) if (!retained.has(part)) {
        dirty.add(part);
        removed.add(part);
      }
    }
  }
  if (!removed.size) return after;
  // Content types belong to physical parts, not to shape references. Retiring
  // the final asset of an extension also retires its default type.
  const { defaults, overrides } = before.source.contentTypes;
  const extension = (path: string) => path.slice(path.lastIndexOf('.') + 1).toLowerCase();
  const originals = new Set(before.source.resources.map(item => item.partPath));
  const live = new Set(after.resourcePaths);
  for (const { partPath } of before.source.parts) if (!originals.has(partPath)) live.add(partPath);
  for (const part of removed) live.delete(part);
  for (const part of removed) {
    const type = extension(part);
    if (overrides['/' + part] || defaults[type] && ![...live].some(path => extension(path) === type)) dirty.add(manifest);
  }
  const keep = <T>(obj: Readonly<Record<string,T>>) => Object.freeze(Object.fromEntries(Object.entries(obj).filter(([path]) => !removed.has(path))));
  return { ...after, resourcePaths: after.resourcePaths.filter((path: string) => !removed.has(path)),
    resourceMimeTypes: keep(after.resourceMimeTypes),
    ...(after.transitionSoundAssets ? { transitionSoundAssets: keep(after.transitionSoundAssets) } : {}) };
}

function designParts(before: PresentationSnapshot, after: PresentationSnapshot, command: PresentationEdit, change: EditChange, add: (...parts: (string | undefined)[]) => void, rel: (part?: string) => void) {
  const old = before.presentation, current = after.presentation;
  const edit = after.structuralEdits.at(-1);
  const plan = after.structuralEdits !== before.structuralEdits ? edit : undefined;
  if (command.kind === 'presentation.replacePresentationFonts') {
    const scoped = plan?.command?.partPaths;
    if (scoped) for (const part of scoped) add(part);
    else for (const [part,faces] of Object.entries(before.typefacesByPart ?? {})) {
      if (after.typefacesByPart?.[part] !== faces) add(part);
    }
  }
  const layout = command.layoutPartPath;
  const master = command.masterPartPath;
  for (const entry of plan?.parts ?? []) {
    const part = typeof entry === 'string' ? entry : entry.partPath;
    add(part);
    if (current.layouts.some(l => l.partPath === part) || current.masters.some(m => m.partPath === part)) rel(part);
  }
  for (const { owner } of plan?.relations ?? []) rel(owner);
  if (plan?.parts?.length) add(manifest);
  const themeReference = command.kind === 'presentation.setPresentationTheme';
  const scheme = command.kind === 'presentation.setSlideMasterPalette' ||
    command.kind === 'presentation.setSlideMasterFonts' || themeReference && command.component;
  for (const id of change.changedNodeIds ?? []) {
    if (id.startsWith('pptx:design:') && !plan?.layoutOrder) {
      const part = id.slice('pptx:design:'.length);
      if (themeReference && !scheme) rel(part);
      else if (!scheme) add(part);
    }
    if (id.startsWith('pptx:shape:')) add(current.slides.find((s: PresentationSlide) => s.id === id.split(':')[2])?.partPath);
  }
  const owner = old.layouts.find(l => l.partPath === layout)?.master?.partPath ?? master;
  if (plan?.layoutOrder) add(owner);
  if (scheme) {
    const ownerTheme = (deck: Deck) => [...deck.masters, ...deck.notesMasters, ...deck.handoutMasters]
      .find(item => item.partPath === master)?.theme?.partPath;
    const original = ownerTheme(old), destination = ownerTheme(current);
    if (destination) add(destination);
    if (destination && destination !== original) {
      rel(master);
      if (before.source.relationshipSets.some(set => set.sourcePart === original && set.relationships.length)) rel(destination);
    }
  }
  if (plan?.relations?.some(r => r.owner === current.partPath)) add(current.partPath);
  if (plan?.relations?.some(r => r.owner === owner && r.destination.includes('slideLayout'))) add(owner);
  for (const key of ['masters','layouts','themes'] as const) {
    const existing = new Set(current[key].map(part => part.partPath));
    for (const part of old[key]) if (!existing.has(part.partPath)) {
      add(manifest, part.partPath);
      if (before.source.relationshipSets.some(set => set.sourcePart === part.partPath)) rel(part.partPath);
      if (key !== 'themes') {
        const parent = key === 'masters' ? current.partPath : 'master' in part ? part.master?.partPath : undefined;
        add(parent);
        rel(parent);
      }
    }
  }
}

// A receipt describes the logical write set. The compiler independently verifies
// actual bytes and OPC closure when an archive is requested.
export function planPptxEdit(before: PresentationSnapshot, after: PresentationSnapshot, command: PresentationEdit, change: EditChange, collectAffectedSlides = false) {
  assertPptxPresentationAst(after);
  const old = before.presentation, next = after.presentation;
  if (after.source !== before.source || next.conformance !== old.conformance) {
    throw new Error('PPTX edit replaced the source or changed conformance');
  }
  const dirty = new Set(change.changedParts ?? []);
  const add = (...parts: (string | undefined)[]) => { for (const part of parts) if (typeof part === 'string' && part) dirty.add(part); };
  const rel = (part?: string) => add(relationships(part ?? ''));
  // Only use positional lookup when both frozen lists still describe
  // exactly the same pages. The uniqueness check below runs in both paths.
  // Insertions, moves, changed parts and mutable inputs always reconcile by ID.
  const inPlace = old.slides.length === next.slides.length && isSealedPptxSnapshot(old.slides) &&
    Object.isFrozen(next.slides) && old.slides.every((slide: PresentationSlide, index: number) => {
      const page = next.slides[index];
      return page === slide || (!!page && Object.isFrozen(page) && slide.id === page.id && slide.partPath === page.partPath);
    });
  // A single top-level edit needs the same page identity comparison for
  // its receipt. The lists must be frozen, in order, and pass the complete
  // ID and part-path checks below. Never retain the list across operations.
  const affectedSlideIds: string[] | undefined = inPlace && collectAffectedSlides ? [] : undefined;
  const previous = inPlace ? undefined : new Map(old.slides.map((s: PresentationSlide) => [s.id, s]));
  const touched: PresentationSlide[] = [];
  const ids = new Set<string>(), paths = new Set<string>();
  const kind = command.kind;
  const diagramPicture = kind==='presentation.replaceImage' && command.nodeId!==undefined;
  const last = after.structuralEdits !== before.structuralEdits ? after.structuralEdits.at(-1) : undefined;
  const design = ['pptx.themeDesign','pptx.masterDesign'].includes(last?.kind ?? '')
    || change.changedNodeIds?.some((id: string) => id.startsWith('pptx:design:'));
  if (design) designParts(before, after, command, change, add, rel);
  for (let index = 0; index < next.slides.length; index++) {
    const page = next.slides[index];
    if (!page || !page.id || ids.has(page.id) || paths.has(page.partPath)) throw new Error('Duplicate PPTX slide identity or path');
    ids.add(page.id);
    paths.add(page.partPath);
    const original = previous ? previous.get(page.id) : old.slides[index];
    previous?.delete(page.id);
    if (original === page) continue;
    affectedSlideIds?.push(page.id);
    if (!original) {
      add(next.partPath, page.partPath, manifest);
      rel(next.partPath);
      rel(page.partPath);
    }
    if (original && original.elements !== page.elements) {
      const shapes = drawings(page.elements);
      const prior = drawings(original.elements);
      if (kind === 'presentation.reorderShape') {
        for (const members of after.drawingWrappers?.[page.id] ?? []) {
          const check = (siblings: PresentationSlide['elements']) => {
            const selected = siblings.flatMap((s, i) => members.includes(s.id) ? [i] : []);
            if (selected.length > 1 && itemAt(selected, selected.length - 1) - itemAt(selected, 0) + 1 !== selected.length) {
              throw new Error('PPTX drawing order cannot split the objects of a compatibility wrapper');
            }
            for (const item of siblings) if (item.children) check(item.children);
          };
          check(page.elements);
        }
      }
      for (const [id, shape] of prior) {
        if (shapes.has(id)) continue;
        for (const action of [shape.clickAction, shape.hoverAction]) {
          const rid = action?.relationshipId;
          if (rid && ![...shapes.values()].some(s => s.clickAction?.relationshipId === rid ||
            s.hoverAction?.relationshipId === rid)) rel(page.partPath);
        }
      }
      for (const [id, item] of shapes) {
        const was = prior.get(id);
        if (item === was) continue;
        if (item.modificationId !== was?.modificationId) add(page.partPath);
        if (item.type === 'chart' && command.appendRows && kind==='presentation.setEmbeddedWorkbookCells'
            && was && was.workbookAst!==item.workbookAst) add(item.sourceWorkbook?.partPath);
        if (item.type === 'chart' && item.partPath && (!was || was.series !== item.series || was.chartAppearance !== item.chartAppearance
            || was.plots !== item.plots || was.seriesFilter !== item.seriesFilter || was.chartFields !== item.chartFields
            || was.chartType !== item.chartType || was.axes !== item.axes || was.title !== item.title)) {
          if (was && was.partPath === item.partPath && (kind !== 'presentation.setChartData' || command.plotIndex !== undefined) && /Chart/u.test(kind)) {
            const owners = pptxSourceGraph(after.source).incoming(item.partPath);
            const uses = [...shapes.values()].filter(shape => shape.type === 'chart' && shape.partPath === item.partPath);
            if (owners.length > 1 || uses.length !== 1) throw new Error('PPTX chart shares its native part with another drawing');
          }
          add(item.partPath);
          if (!was || kind === 'presentation.setChartData' && command.plotIndex === undefined || kind === 'presentation.setEmbeddedWorkbookCells') add(item.sourceWorkbook?.partPath);
          if (!was) { rel(item.partPath); rel(page.partPath); add(manifest, page.partPath); }
        }
        if (item.type === 'embedded-object' && was && item.workbookAst !== was.workbookAst) {
          if (!item.embeddedObject?.fallback || !was.embeddedObject?.fallback) throw new Error('Missing embedded object fallback');
          add(item.embeddedObject.sourcePartPath, item.embeddedObject.fallback.resourceId);
          if (item.embeddedObject.fallback.resourceId !== was.embeddedObject.fallback.resourceId) { rel(page.partPath); add(manifest); }
        }
        if (item.type === 'diagram' && item.diagramMarkup !== was?.diagramMarkup) {
          // A converted list or picture keeps its anchor id. All of the diagram
          // parts are new even though there are no edited slots on the new frame.
          const converted = !was?.diagramMarkup && (kind === 'presentation.convertListToDiagram'
            || kind === 'presentation.convertPicturesToDiagram');
          if (converted || item.diagramChangedSlots?.length) add(...diagramEditParts(page,item,was));
          if (diagramPicture && item.diagramMarkup) {
            add(manifest);
            for (const [slot,part] of Object.entries(item.diagramMarkup)) {
              if (part.retiredImageIds!==was?.diagramMarkup?.[slot]?.retiredImageIds) rel(part.partPath);
            }
          }
        }
      }
    }
    if (original && !design && !['presentation.setSlideSize','presentation.setHandoutPaper','presentation.setAuxiliaryMasterPlaceholder'].includes(kind ?? '')) {
      if (original.notes !== page.notes) add(page.notes?.partPath);
      if (original.notes !== page.notes && original.elements === page.elements) continue;
      // The layout reference lives in slideN.xml.rels. Inherited paints and
      // projected text can change without changing the slide XML itself.
      const layoutOnly = kind === 'presentation.setSlideLayout'
        && original.layout?.partPath !== page.layout?.partPath
        && change.structuralChanges?.every(item => item.property === 'layout');
      const ownThread = after.modernCommentEdits !== before.modernCommentEdits
        && original.modernComments !== page.modernComments;
      if (!diagramPicture && !layoutOnly && !ownThread && (!/Chart|Diagram|EmbeddedWorkbook/u.test(kind) || !dirty.size)) add(page.partPath);
      if (original.layout?.partPath !== page.layout?.partPath || change.textRelationshipsRemoved || change.textRelationshipsAdded
        || ['presentation.setShapeAction','presentation.setSlideTransitionSound'].includes(kind ?? '')) rel(page.partPath);
    }
    // An image crop moves only the source rectangle and optionally its
    // frame. It cannot detach an image, so do not search the whole deck
    // for retired resources when the edit reports only those properties.
    const cropOnly = kind === 'presentation.setImageCrop' && command.slideId === page.id &&
      before.resourcePaths === after.resourcePaths && change.structuralChanges?.length &&
      change.structuralChanges.every(item => item.kind === 'property' &&
        item.nodeId === 'pptx:shape:' + page.id + ':' + command.shapeId &&
        (item.property === 'crop' || item.property === 'bounds'));
    if (original && ((original.elements !== page.elements && !cropOnly) || original.background !== page.background
      || original.transition !== page.transition)) touched.push(original);
  }
  for (const page of previous?.values() ?? []) {
    touched.push(page);
    add(page.partPath, page.notes?.partPath, manifest, next.partPath);
    rel(page.partPath);
    rel(next.partPath);
  }
  if (!inPlace && old.slides.some((s: PresentationSlide, i: number) => s.id !== next.slides[i]?.id)) add(next.partPath);
  if (old.declaredConformance !== next.declaredConformance) add(next.partPath);
  if (kind === 'presentation.setDocumentDefaults' && old.tableStyles !== next.tableStyles) {
    add(next.tableStyles.source?.partPath);
    if (!old.tableStyles.source) { add(manifest); rel(next.partPath); }
  }
  if (old.viewProperties !== next.viewProperties) {
    const priorSettings = new Map(Object.entries(old.viewProperties));
    const settings = new Map(Object.entries(next.viewProperties));
    const changed = (field: string) => JSON.stringify(priorSettings.get(field)) !== JSON.stringify(settings.get(field));
    if (Object.keys(next.viewProperties).some(field => field !== 'readOnlyRecommended' && changed(field))) {
      const part = before.source.viewPropertiesPart;
      if (!part) { add(manifest); rel(next.partPath); }
      add(part ?? allocateViewPropertiesPath(next.partPath,before.source.parts.map(p => p.partPath)));
      if ((changed('guides') && next.viewProperties.extendedGuides)
        || (changed('notesGuides') && next.viewProperties.extendedNotesGuides)) add(next.partPath);
    }
  }
  if (old.printProperties !== next.printProperties || old.showProperties !== next.showProperties || old.recentColors !== next.recentColors
    || old.viewProperties?.readOnlyRecommended !== next.viewProperties?.readOnlyRecommended) {
    const part = before.source.presentationPropertiesPart;
    if (!part) { add(manifest); rel(next.partPath); }
    add(part ?? allocatePptxPresentationPropertiesPath(next.partPath, before.source.parts.map(p => p.partPath)));
  }
  if (kind === 'presentation.deleteSlide') for (const item of last?.retiredCustomXml ?? []) {
    add(item.partPath,item.propertiesPart);
    if (item.hasRelationships) rel(item.partPath);
  }
  if (kind === 'presentation.setCustomXmlMetadata') {
    const edit = after.customXmlEdits?.at(-1);
    if (edit) add(edit.partPath);
  }
  if (kind === 'presentation.setExtendedProperty') {
    add(next.package.propertyParts.extended);
    if (!old.package.propertyParts.extended) add(manifest, '_rels/.rels');
  }
  if (kind === 'presentation.setCustomProperty') {
    const part = before.source.parts.find(item => item.contentType?.endsWith('custom-properties+xml'))?.partPath;
    add(part ?? 'docProps/custom.xml');
    if (!part) add(manifest, '_rels/.rels');
  }
  if (kind === 'document.removeDigitalSignatures') add(manifest, '_rels/.rels');
  if (after.auxiliaryPaperEdits !== before.auxiliaryPaperEdits) {
    const paper = after.auxiliaryPaperEdits.at(-1);
    add(paper && paper.kind !== 'resize' ? paper.partPath : next.partPath);
  }
  if (after.structuralEdits !== before.structuralEdits && last?.kind === 'presentation.importSlides') {
    if (last.commentAuthors && 'partPath' in last.commentAuthors && typeof last.commentAuthors.partPath === 'string') add(last.commentAuthors.partPath);
    if (last.modernCommentAuthors) add(last.modernCommentAuthors.partPath);
    for (const part of last.parts ?? []) { if (typeof part === 'string') continue; add(part.partPath); if (part.relationships.length) rel(part.partPath); }
  }
  if (kind === 'presentation.addInk') {
    const ink = after.shapeStructureEdits.at(-1);
    if (ink?.kind === 'insertInk') add(ink.source.partPath, ink.thumbnail.partPath, manifest);
    const slide = next.slides.find(slide => slide.id === command.slideId);
    if (!slide) throw new Error('Missing PPTX slide: ' + command.slideId);
    rel(slide.partPath);
  }
  if (kind === 'presentation.duplicateShape' && after.shapeStructureEdits.at(-1)?.pictures) {
    add(manifest);
    const slide = next.slides.find(slide => slide.id === command.slideId);
    if (!slide) throw new Error('Missing PPTX slide: ' + command.slideId);
    rel(slide.partPath);
  }
  if (before.attachmentAssets !== after.attachmentAssets) {
    const assets = new Set([...Object.keys(before.attachmentAssets ?? {}), ...Object.keys(after.attachmentAssets ?? {})]);
    for (const path of assets) if (before.attachmentAssets?.[path] !== after.attachmentAssets?.[path]) {
      add(path, manifest);
      rel(old.slides.find((slide: PresentationSlide) => slide.id === command.slideId)?.partPath ?? next.partPath);
    }
  }
  const count = dirty.size;
  const ast = resourceDelta(before, after, touched, dirty);
  if (!diagramPicture && dirty.size !== count) for (const page of touched) rel(page.partPath);
  if (!dirty.size) add(next.partPath);
  return { ast, changedParts: Object.freeze([...dirty].sort()),
    ...(affectedSlideIds && ast.presentation === next ? { affectedSlideIds } : {}) };
}
