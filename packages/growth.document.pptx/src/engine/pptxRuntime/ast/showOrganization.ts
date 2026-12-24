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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';

const SECTION_ID_PREFIX = '{00000000-0000-0000-0000-';

export function editPptxAstShowOrganization(ast: PresentationSnapshot, command: PresentationEdit) {
  if (['presentation.addCustomShow', 'presentation.updateCustomShow', 'presentation.deleteCustomShow'].includes(command.kind ?? '')) {
    return editCustomShows(ast, command);
  }
  if (['presentation.addSection', 'presentation.updateSection', 'presentation.deleteSection', 'presentation.moveSection', 'presentation.mergeSections'].includes(command.kind ?? '')) {
    return editSections(ast, command);
  }
  return undefined;
}

function editCustomShows(ast: PresentationSnapshot, command: PresentationEdit) {
  const shows = ast.presentation.customShows;
  if (command.kind === 'presentation.addCustomShow') {
    const name = collectionName(command.name, 'custom show name');
    assertUniqueName(shows, name, 'custom show');
    const slideIds = presentationSlideIds(ast, command.slideIds, 'custom show slideIds');
    const id = allocateNumericId(shows);
    const value = Object.freeze({
      id,
      name,
      slideIds: Object.freeze(slideIds),
      relationshipIds: slideRelationshipIds(ast, slideIds),
    });
    return collectionChange(ast, {
      collection: 'customShows',
      after: Object.freeze([...shows, value]),
      command: Object.freeze({ kind: command.kind, name, slideIds: Object.freeze(slideIds) }),
      itemNodeId: `pptx:custom-show:${id}`,
      structuralChange: { kind: 'insert', nodeId: `pptx:custom-show:${id}`, parentNodeId: 'pptx:presentation:custom-shows' },
      inverse: { kind: 'presentation.deleteCustomShow', customShowId: id },
    });
  }
  const index = shows.findIndex(({ id }: { id: string }) => id === command.customShowId);
  const previous = shows[index];
  if (!previous) throw new Error(`PPTX custom show was not found: ${command.customShowId}`);
  if (command.kind === 'presentation.deleteCustomShow') {
    const showProperties = ast.presentation.showProperties.selection.kind === 'customShow'
      && ast.presentation.showProperties.selection.id === previous.id
      ? Object.freeze({
        ...ast.presentation.showProperties,
        selection: Object.freeze({ kind: 'all' }),
      })
      : ast.presentation.showProperties;
    return collectionChange(ast, {
      collection: 'customShows',
      after: Object.freeze(shows.filter(({ id }: { id: string }) => id !== previous.id)),
      command: Object.freeze({ kind: command.kind, customShowId: previous.id }),
      itemNodeId: `pptx:custom-show:${previous.id}`,
      structuralChange: { kind: 'delete', nodeId: `pptx:custom-show:${previous.id}`, parentNodeId: 'pptx:presentation:custom-shows' },
      inverse: { kind: 'presentation.restoreCustomShowSnapshot', value: previous, position: index },
      presentationPatch: { showProperties },
    });
  }
  if (command.name === undefined && command.slideIds === undefined) {
    throw new TypeError('PPTX custom show update must change name or slideIds');
  }
  const name = command.name === undefined ? previous.name : collectionName(command.name, 'custom show name');
  assertUniqueName(shows, name, 'custom show', previous.id);
  const slideIds = command.slideIds === undefined
    ? previous.slideIds
    : presentationSlideIds(ast, command.slideIds, 'custom show slideIds');
  const value = Object.freeze({
    ...previous,
    name,
    slideIds: Object.freeze([...slideIds]),
    relationshipIds: slideRelationshipIds(ast, slideIds),
  });
  if (JSON.stringify(value) === JSON.stringify(previous)) return noChange(ast);
  const after = [...shows];
  after[index] = value;
  return collectionChange(ast, {
    collection: 'customShows',
    after: Object.freeze(after),
    command: Object.freeze({
      kind: 'presentation.updateCustomShow',
      customShowId: previous.id,
      ...(command.name === undefined ? {} : { name }),
      ...(command.slideIds === undefined ? {} : { slideIds: Object.freeze([...slideIds]) }),
    }),
    itemNodeId: `pptx:custom-show:${previous.id}`,
    structuralChange: { kind: 'replace', nodeId: `pptx:custom-show:${previous.id}` },
    inverse: {
      kind: 'presentation.updateCustomShow', customShowId: previous.id,
      name: previous.name, slideIds: previous.slideIds,
    },
  });
}

function editSections(ast: PresentationSnapshot, command: PresentationEdit) {
  const sections = ast.presentation.sections;
  if (command.kind === 'presentation.addSection') {
    const name = collectionName(command.name, 'section name');
    assertUniqueName(sections, name, 'section');
    let after = [...sections];
    let position = sections.length;
    let slideIds: string[];
    if (command.startSlideId !== undefined) {
      if (command.slideIds !== undefined) throw new TypeError('PPTX section creation accepts one slide range');
      const slides = ast.presentation.slides.map(({ id }: { id: string }) => id);
      const start = slides.indexOf(command.startSlideId);
      if (start < 0) throw new Error('PPTX section start slide was not found');
      const owner = sections.findIndex((section) => section.slideIds.includes(command.startSlideId ?? ''));
      if (owner >= 0) {
        const previous = sections[owner];
        if (!previous) throw new Error('Missing PPTX section owner');
        const split = previous.slideIds.indexOf(command.startSlideId);
        slideIds = previous.slideIds.slice(split);
        after[owner] = Object.freeze({ ...previous, slideIds: Object.freeze(previous.slideIds.slice(0, split)) });
        position = owner + 1;
      } else {
        const assigned = new Set(sections.flatMap((section) => section.slideIds));
        const end = slides.findIndex((slide, index: number) => index > start && assigned.has(slide));
        slideIds = slides.slice(start, end < 0 ? undefined : end);
        if (end >= 0) position = sections.findIndex((section) => section.slideIds.includes(slides[end] ?? ''));
      }
    } else slideIds = sectionSlideIds(ast, command.slideIds, sections);
    const id = allocateSectionId(sections);
    const value = Object.freeze({ id, name, slideIds: Object.freeze(slideIds) });
    after.splice(position, 0, value);
    return collectionChange(ast, {
      collection: 'sections',
      after: Object.freeze(after),
      itemNodeId: `pptx:section:${id}`,
      structuralChange: { kind: 'insert', nodeId: `pptx:section:${id}`, parentNodeId: 'pptx:presentation:sections' },
      inverse: { kind: 'presentation.deleteSection', sectionId: id },
    });
  }
  const index = sections.findIndex(({ id }: { id: string }) => id === command.sectionId);
  const previous = sections[index];
  if (!previous) throw new Error(`PPTX section was not found: ${command.sectionId}`);
  if (command.kind === 'presentation.moveSection') {
    const destination = command.position;
    if (typeof destination !== 'number' || !Number.isSafeInteger(destination) || destination < 0 || destination >= sections.length) throw new RangeError('PPTX section position is out of range');
    if (destination === index) return noChange(ast);
    const after = [...sections];
    after.splice(index, 1);
    after.splice(destination, 0, previous);
    const moving = new Set(previous.slideIds);
    const slides = ast.presentation.slides.filter((slide) => !moving.has(slide.id));
    const next = after.slice(destination + 1).find(section => section.slideIds.length)?.slideIds[0];
    const prior = after.slice(0, destination).findLast(section => section.slideIds.length)?.slideIds.at(-1);
    const insertion = next ? slides.findIndex((slide) => slide.id === next) : prior ? slides.findIndex((slide) => slide.id === prior) + 1 : slides.length;
    slides.splice(insertion < 0 ? slides.length : insertion, 0, ...ast.presentation.slides.filter((slide) => moving.has(slide.id)));
    return collectionChange(ast, {
      collection: 'sections', after: Object.freeze(after), slideOrderDirty: true,
      itemNodeId: `pptx:section:${previous.id}`,
      structuralChange: { kind: 'move', nodeId: `pptx:section:${previous.id}`, before: index, after: destination },
      presentationPatch: { slides: Object.freeze(slides) },
      inverse: { kind: command.kind, sectionId: previous.id, position: index },
    });
  }
  if (command.kind === 'presentation.mergeSections') {
    const targetIndex = sections.findIndex(({ id }: { id: string }) => id === command.targetSectionId);
    const target = sections[targetIndex];
    if (!target || Math.abs(index - targetIndex) !== 1) throw new RangeError('PPTX merge requires adjacent sections');
    const slides = new Set([...previous.slideIds, ...target.slideIds]);
    const otherSections = sections.filter((section) => section !== previous && section !== target);
    const members = ast.presentation.slides.filter((slide) => slides.has(slide.id)).map((slide) => slide.id);
    if (members.length) sectionSlideIds(ast, members, otherSections);
    const after = sections.map((section) => section === target ? Object.freeze({ ...target, slideIds: Object.freeze(members) }) : section)
      .filter((section) => section !== previous);
    return collectionChange(ast, {
      collection: 'sections', after: Object.freeze(after), itemNodeId: `pptx:section:${previous.id}`,
      structuralChange: { kind: 'delete', nodeId: `pptx:section:${previous.id}`, parentNodeId: 'pptx:presentation:sections' },
      inverse: { kind: 'presentation.restoreSectionsSnapshot', sections },
    });
  }
  if (command.kind === 'presentation.deleteSection') {
    return collectionChange(ast, {
      collection: 'sections',
      after: Object.freeze(sections.filter(({ id }: { id: string }) => id !== previous.id)),
      itemNodeId: `pptx:section:${previous.id}`,
      structuralChange: { kind: 'delete', nodeId: `pptx:section:${previous.id}`, parentNodeId: 'pptx:presentation:sections' },
      inverse: { kind: 'presentation.restoreSectionSnapshot', value: previous, position: index },
    });
  }
  if (command.name === undefined && command.slideIds === undefined) {
    throw new TypeError('PPTX section update must change name or slideIds');
  }
  const name = command.name === undefined ? previous.name : collectionName(command.name, 'section name');
  assertUniqueName(sections, name, 'section', previous.id);
  const otherSections = sections.filter(({ id }: { id: string }) => id !== previous.id);
  const slideIds = command.slideIds === undefined
    ? previous.slideIds
    : sectionSlideIds(ast, command.slideIds, otherSections);
  const value = Object.freeze({ ...previous, name, slideIds: Object.freeze([...slideIds]) });
  if (JSON.stringify(value) === JSON.stringify(previous)) return noChange(ast);
  const after = [...sections];
  after[index] = value;
  return collectionChange(ast, {
    collection: 'sections',
    after: Object.freeze(after),
    itemNodeId: `pptx:section:${previous.id}`,
    structuralChange: { kind: 'replace', nodeId: `pptx:section:${previous.id}` },
    inverse: {
      kind: 'presentation.updateSection', sectionId: previous.id,
      name: previous.name, slideIds: previous.slideIds,
    },
  });
}

function collectionChange(ast: PresentationSnapshot, options: {
  collection: 'sections' | 'customShows';
  after: PresentationSnapshot['presentation']['sections' | 'customShows'];
  presentationPatch?: Partial<PresentationSnapshot['presentation']>;
  command?: PresentationSnapshot['structuralEdits'][number];
  inverse: PresentationEdit;
  structuralChange: { kind: string; nodeId: string; parentNodeId?: string; before?: number; after?: number };
  itemNodeId: string;
  slideOrderDirty?: boolean;
}) {
  const rootNodeId = `pptx:presentation:${options.collection === 'customShows' ? 'custom-shows' : 'sections'}`;
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({
        ...ast.presentation,
        ...options.presentationPatch,
        meta: rootMeta,
        [options.collection]: options.after,
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, rootNodeId, options.itemNodeId])]),
      dirtyFields: Object.freeze({ ...ast.dirtyFields, [rootNodeId]: Object.freeze(['children']) }),
      structuralEdits: options.command ? Object.freeze([...ast.structuralEdits, options.command]) : ast.structuralEdits,
      ...(options.slideOrderDirty ? { slideOrderDirty: true } : {}),
    }),
    changed: true,
    changedNodeIds: Object.freeze([rootNodeId, options.itemNodeId]),
    structuralChanges: Object.freeze([Object.freeze(options.structuralChange)]),
    inverse: Object.freeze(options.inverse),
  });
}

function presentationSlideIds(ast: PresentationSnapshot, value: readonly string[] | undefined, label: string) {
  if (!isList(value) || value.length === 0) throw new TypeError(`PPTX ${label} must be a non-empty array`);
  if (value.some((slideId) => typeof slideId !== 'string' || slideId.length === 0)) {
    throw new TypeError(`PPTX ${label} must contain non-empty slide identities`);
  }
  const available = new Set(ast.presentation.slides.map(({ id }: { id: string }) => id));
  const ordered: readonly string[] = value;
  const missing = ordered.find((slideId) => !available.has(slideId));
  if (missing) throw new Error(`PPTX slide was not found: ${missing}`);
  return [...ordered];
}

function sectionSlideIds(ast: PresentationSnapshot, value: readonly string[] | undefined, otherSections: PresentationSnapshot['presentation']['sections']) {
  const slideIds = presentationSlideIds(ast, value, 'section slideIds');
  if (new Set(slideIds).size !== slideIds.length) throw new TypeError('PPTX section slideIds must contain unique slide identities');
  const assigned = new Set(otherSections.flatMap((section) => section.slideIds));
  if (slideIds.some((slideId) => assigned.has(slideId))) {
    throw new Error('PPTX slide already belongs to another section');
  }
  const order = new Map(ast.presentation.slides.map(({ id }: { id: string }, index: number) => [id, index]));
  const indexes = slideIds.map((slideId) => order.get(slideId));
  if (indexes.some((index, position) => position > 0 && index !== itemAt(indexes, position - 1) + 1)) {
    throw new TypeError('PPTX section slideIds must be one contiguous range in presentation order');
  }
  return slideIds;
}

function slideRelationshipIds(ast: PresentationSnapshot, slideIds: readonly string[]) {
  const byId = new Map(ast.presentation.slides.map((slide) => [slide.id, slide.relationshipId]));
  return Object.freeze(slideIds.map((slideId: string) => byId.get(slideId)).filter(Boolean));
}

function collectionName(value: string | undefined, label: string) {
  if (typeof value !== 'string' || value.length === 0 || value.trim() !== value
    || value.length > 255 || /[\u0000-\u001F\u007F]/u.test(value)) {
    throw new TypeError(`PPTX ${label} must be trimmed, contain no control characters, and use at most 255 characters`);
  }
  return value;
}

function assertUniqueName(values: readonly { name: string; id: string }[], name: string, label: string, excludedId?: unknown) {
  if (values.some((value) => value.id !== excludedId
    && value.name.toLocaleLowerCase() === name.toLocaleLowerCase())) {
    throw new Error(`PPTX ${label} already exists: ${name}`);
  }
}

function allocateNumericId(values: readonly { name: string; id: string }[]) {
  const used = new Set(values.map(({ id }) => id));
  let id = 1;
  while (used.has(String(id))) id += 1;
  return String(id);
}

function allocateSectionId(values: readonly { name: string; id: string }[]) {
  const used = new Set(values.map(({ id }) => id.toUpperCase()));
  for (let value = 1; value <= Number.MAX_SAFE_INTEGER; value += 1) {
    const id = `${SECTION_ID_PREFIX}${value.toString(16).toUpperCase().padStart(12, '0')}}`;
    if (!used.has(id)) return id;
  }
  throw new RangeError('PPTX section identity space is exhausted');
}

function dirtyNodeMeta(meta: ReturnType<typeof createNodeMeta>) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
