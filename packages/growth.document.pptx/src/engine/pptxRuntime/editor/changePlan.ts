// @ts-nocheck
import { diagramEditParts } from './diagramChangePlan.js';
import { pptxSourceGraph } from '../ast/sourceGraph.js';
import { relationshipPart } from '../presentation/editorXmlSupport.js';
import { allocatePptxPresentationPropertiesPath } from '../ast/printProperties.js';
import { assertPptxPresentationAst } from '../ast/model.js';

const manifest = '[Content_Types].xml';
const relationships = owner => owner ? relationshipPart(owner) : '_rels/.rels';

function drawings(elements, map = new Map()) {
  for (const element of elements) {
    if (map.has(element.id)) throw new Error('Ambiguous PPTX drawing identity: ' + element.id);
    map.set(element.id, element);
    if (element.children) drawings(element.children, map);
  }
  return map;
}

// Inspect live semantics only. Source snapshots, undo records and previous syntax
// remain reachable for preservation but cannot keep a retired resource visible.
function resources(root, paths) {
  const found = new Set();
  const seen = new Set();
  function visit(value) {
    if (typeof value === 'string') {
      if (paths.has(value)) found.add(value);
      return;
    }
    if (!value || typeof value !== 'object' || seen.has(value)) return;
    seen.add(value);
    for (const [key, item] of Object.entries(value)) {
      if (['meta','directElements','directBackground','syntax','raw','package','dataBase64','workbookAst','text','name','description','title'].includes(key)) continue;
      visit(item);
    }
  }
  visit(root);
  return found;
}

function resourceDelta(before, after, touched, dirty) {
  const oldPaths = new Set(before.resourcePaths);
  const newPaths = new Set(after.resourcePaths);
  const removed = new Set();
  for (const part of newPaths) if (!oldPaths.has(part)) dirty.add(part);
  for (const part of oldPaths) if (!newPaths.has(part)) dirty.add(part);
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
  const keep = obj => Object.freeze(Object.fromEntries(Object.entries(obj).filter(([path]) => !removed.has(path))));
  return { ...after, resourcePaths: after.resourcePaths.filter(path => !removed.has(path)),
    resourceMimeTypes: keep(after.resourceMimeTypes),
    ...(after.transitionSoundAssets ? { transitionSoundAssets: keep(after.transitionSoundAssets) } : {}) };
}

function designParts(before, after, command, change, add, rel) {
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
  for (const part of plan?.parts ?? []) {
    add(part);
    if (current.layouts.some(l => l.partPath === part) || current.masters.some(m => m.partPath === part)) rel(part);
  }
  for (const { owner } of plan?.relations ?? []) rel(owner);
  if (plan?.parts?.length) add(manifest);
  for (const id of change.changedNodeIds) {
    if (id.startsWith('pptx:design:') && !plan?.layoutOrder && command.kind !== 'presentation.setSlideMasterFonts') {
      add(id.slice('pptx:design:'.length));
    }
    if (id.startsWith('pptx:shape:')) add(current.slides.find(s => s.id === id.split(':')[2])?.partPath);
  }
  const owner = old.layouts.find(l => l.partPath === layout)?.master?.partPath ?? master;
  if (plan?.layoutOrder) add(owner);
  if (command.kind === 'presentation.setSlideMasterFonts') {
    if (plan?.parts?.length) rel(master);
    add(current.masters.find(item => item.partPath === master)?.theme?.partPath);
  }
  if (plan?.relations?.some(r => r.owner === current.partPath)) add(current.partPath);
  if (plan?.relations?.some(r => r.owner === owner && r.destination.includes('slideLayout'))) add(owner);
  for (const key of ['masters','layouts','themes']) {
    const existing = new Set(current[key].map(part => part.partPath));
    for (const part of old[key]) if (!existing.has(part.partPath)) {
      add(manifest, part.partPath);
      if (before.source.relationshipSets.some(set => set.sourcePart === part.partPath)) rel(part.partPath);
      if (key !== 'themes') {
        const parent = key === 'masters' ? current.partPath : part.master?.partPath;
        add(parent);
        rel(parent);
      }
    }
  }
}

// A receipt describes the logical write set. The compiler independently verifies
// actual bytes and OPC closure when an archive is requested.
export function planPptxEdit(before, after, command, change) {
  assertPptxPresentationAst(after);
  const old = before.presentation, next = after.presentation;
  if (after.source !== before.source || next.conformance !== old.conformance) {
    throw new Error('PPTX edit replaced the source or changed conformance');
  }
  const dirty = new Set(change.changedParts ?? []);
  const add = (...parts) => { for (const part of parts) if (typeof part === 'string' && part) dirty.add(part); };
  const rel = part => add(relationships(part));
  const previous = new Map(old.slides.map(s => [s.id, s]));
  const touched = [];
  const ids = new Set(), paths = new Set();
  const kind = command.kind;
  const last = after.structuralEdits !== before.structuralEdits && after.structuralEdits.at(-1);
  const design = ['pptx.themeDesign','pptx.masterDesign'].includes(last?.kind)
    || change.changedNodeIds?.some(id => id.startsWith('pptx:design:'));
  if (design) designParts(before, after, command, change, add, rel);
  for (const page of next.slides) {
    if (!page.id || ids.has(page.id) || paths.has(page.partPath)) throw new Error('Duplicate PPTX slide identity or path');
    ids.add(page.id);
    paths.add(page.partPath);
    const original = previous.get(page.id);
    previous.delete(page.id);
    if (original === page) continue;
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
          const check = siblings => {
            const selected = siblings.flatMap((s, i) => members.includes(s.id) ? [i] : []);
            if (selected.length > 1 && selected.at(-1) - selected[0] + 1 !== selected.length) {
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
        if (item.type === 'chart' && item.partPath && (!was || was.series !== item.series || was.chartAppearance !== item.chartAppearance
            || was.seriesFilter !== item.seriesFilter
            || was.chartType !== item.chartType || was.axes !== item.axes || was.title !== item.title)) {
          if (was && was.partPath === item.partPath && kind !== 'presentation.setChartData' && /Chart/u.test(kind)) {
            const owners = pptxSourceGraph(after.source).incoming(item.partPath);
            const uses = [...shapes.values()].filter(shape => shape.type === 'chart' && shape.partPath === item.partPath);
            if (owners.length > 1 || uses.length !== 1) throw new Error('PPTX chart shares its native part with another drawing');
          }
          add(item.partPath);
          if (!was || kind === 'presentation.setChartData' || kind === 'presentation.setEmbeddedWorkbookCells') add(item.sourceWorkbook?.partPath);
          if (!was) { rel(item.partPath); rel(page.partPath); add(manifest, page.partPath); }
        }
        if (item.type === 'embedded-object' && was && item.workbookAst !== was.workbookAst) {
          add(item.embeddedObject.sourcePartPath, item.embeddedObject.fallback.resourceId);
          if (item.embeddedObject.fallback.resourceId !== was.embeddedObject.fallback.resourceId) { rel(page.partPath); add(manifest); }
        }
        if (item.type === 'diagram' && item.diagramMarkup !== was?.diagramMarkup) {
          if (item.diagramChangedSlots?.length) add(...diagramEditParts(after,page,item));
        }
      }
    }
    if (original && !design && !['presentation.setSlideSize','presentation.setHandoutPaper','presentation.setAuxiliaryMasterPlaceholder'].includes(kind)) {
      if (original.notes !== page.notes) add(page.notes?.partPath);
      if (original.notes !== page.notes && original.elements === page.elements) continue;
      if (!/Chart|Diagram|EmbeddedWorkbook/u.test(kind) || !dirty.size) add(page.partPath);
      if (original.layout?.partPath !== page.layout?.partPath || change.textRelationshipsRemoved || change.textRelationshipsAdded
        || ['presentation.setShapeAction','presentation.setSlideTransitionSound'].includes(kind)) rel(page.partPath);
    }
    if (original && (original.elements !== page.elements || original.background !== page.background
      || original.transition !== page.transition)) touched.push(original);
  }
  for (const page of previous.values()) {
    touched.push(page);
    add(page.partPath, page.notes?.partPath, manifest, next.partPath);
    rel(page.partPath);
    rel(next.partPath);
  }
  if (old.slides.some((s, i) => s.id !== next.slides[i]?.id)) add(next.partPath);
  if (old.printProperties !== next.printProperties || old.showProperties !== next.showProperties) {
    const part = before.source.presentationPropertiesPart;
    if (!part) { add(manifest); rel(next.partPath); }
    add(part ?? allocatePptxPresentationPropertiesPath(next.partPath, before.source.parts.map(p => p.partPath)));
  }
  if (kind === 'presentation.deleteSlide') for (const item of last?.retiredCustomXml ?? []) {
    add(item.partPath,item.propertiesPart);
    if (item.hasRelationships) rel(item.partPath);
  }
  if (kind === 'presentation.setCustomXmlMetadata') add(after.customXmlEdits.at(-1).partPath);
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
  if (after.auxiliaryPaperEdits !== before.auxiliaryPaperEdits) add(after.auxiliaryPaperEdits.at(-1)?.partPath ?? next.partPath);
  if (after.structuralEdits !== before.structuralEdits && last?.kind === 'presentation.importSlides') {
    if (last.commentAuthors) add(last.commentAuthors.partPath);
    if (last.modernCommentAuthors) add(last.modernCommentAuthors.partPath);
    for (const part of last.parts) { add(part.partPath); if (part.relationships.length) rel(part.partPath); }
  }
  if (kind === 'presentation.duplicateShape' && after.shapeStructureEdits.at(-1)?.pictures) {
    add(manifest);
    rel(next.slides.find(slide => slide.id === command.slideId).partPath);
  }
  if (before.attachmentAssets !== after.attachmentAssets) {
    const assets = new Set([...Object.keys(before.attachmentAssets ?? {}), ...Object.keys(after.attachmentAssets ?? {})]);
    for (const path of assets) if (before.attachmentAssets?.[path] !== after.attachmentAssets?.[path]) {
      add(path, manifest);
      rel(old.slides.find(slide => slide.id === command.slideId)?.partPath ?? next.partPath);
    }
  }
  const count = dirty.size;
  const ast = resourceDelta(before, after, touched, dirty);
  if (dirty.size !== count) for (const page of touched) rel(page.partPath);
  if (!dirty.size) add(next.partPath);
  return { ast, changedParts: Object.freeze([...dirty].sort()) };
}
