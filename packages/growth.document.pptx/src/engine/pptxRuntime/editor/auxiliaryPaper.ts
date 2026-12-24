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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PptxAuxiliaryPaperEdit, PptxPaperBounds, PptxPaperSize } from '../ast/auxiliaryPaper.js';
import { scalePaperCoordinate } from '../ast/auxiliaryPaper.js';
import { projectPptxNotesDrawing } from '../presentation/presentationModel.js';

type PaperDrawing = import('../presentationTypes.js').PresentationDrawing;
type PaperMaster = Readonly<{ partPath: string; elements: readonly PaperDrawing[];
  headerFooter?: Readonly<Record<string, boolean>> }>;
type Notes = Readonly<{
  partPath?: string;
  directElements?: readonly PaperDrawing[];
  master?: Readonly<{ partPath: string }>;
  showMasterShapes?: boolean;
}>;
type PaperDeck = Readonly<{
  notesSize: PptxPaperSize;
  notesMasters: readonly PaperMaster[];
  handoutMasters: readonly PaperMaster[];
  slides: readonly Readonly<{ notes?: Notes }>[];
}>;
type PaperCommand =
  | Readonly<{ kind: 'presentation.setHandoutPaper'; masterPartPath: string; width: number; height: number }>
  | Readonly<{ kind: 'presentation.setAuxiliaryMasterPlaceholder'; masterPartPath: string; shapeId: string;
      type?: string; bounds?: PptxPaperBounds; visible?: boolean }>;

const placeholderTypes = new Set(['title', 'body', 'ctrTitle', 'subTitle', 'dt', 'sldNum', 'ftr', 'hdr', 'obj', 'chart',
  'tbl', 'clipArt', 'dgm', 'media', 'sldImg', 'pic']);

export function editPptxAuxiliaryPaper<T extends PaperDeck>(deck: T, command: PaperCommand) {
  if (command.kind === 'presentation.setHandoutPaper') return resizePaper(deck, command);
  const collection = deck.notesMasters.some(master => master.partPath === command.masterPartPath)
    ? 'notesMasters' : 'handoutMasters';
  const masters = deck[collection];
  const master = masters.find(item => item.partPath === command.masterPartPath);
  if (!master) throw new Error('PPTX notes or handout master was not found: ' + command.masterPartPath);
  const { shapeId, type } = command;
  if (type !== undefined && !placeholderTypes.has(type)) throw new TypeError('Invalid PPTX placeholder type');
  const bounds = command.bounds === undefined ? undefined : paperBounds(command.bounds);
  if (type === undefined && !bounds && command.visible === undefined) throw new TypeError('PPTX placeholder update requires a type or bounds');
  const shape = findPlaceholder(master.elements, shapeId);
  if (!shape?.placeholder) throw new Error('PPTX design placeholder was not found: ' + shapeId);
  if (command.visible !== undefined) {
    const role = shape.placeholder.type;
    const headerFooter = ['hdr', 'ftr', 'dt', 'sldNum'].includes(role);
    if (typeof command.visible !== 'boolean' || type !== undefined || bounds
      || (!headerFooter && !(collection === 'notesMasters' && ['sldImg', 'body'].includes(role)))) {
      throw new TypeError('Invalid PPTX auxiliary master visibility edit');
    }
    const before = headerFooter ? master.headerFooter?.[role] !== false : !shape.hidden;
    if (before === command.visible) return undefined;
    const nextMaster = headerFooter ? Object.freeze({ ...master, headerFooter: Object.freeze({
      hdr: true, ftr: true, dt: true, sldNum: true, ...master.headerFooter, [role]: command.visible,
    }) }) : Object.freeze({ ...master,
      elements: replacePlaceholder(master.elements, shapeId, { ...shape, hidden: !command.visible }) });
    const nextMasters = Object.freeze(masters.map(item => item === master ? nextMaster : item));
    const edit: PptxAuxiliaryPaperEdit = Object.freeze({ kind: 'visibility', partPath: master.partPath, shapeId,
      ...(headerFooter ? { headerFooter: role } : {}), visible: command.visible });
    return {
      edit, presentation: { ...deck, [collection]: nextMasters },
      nodeId: `pptx:auxiliary-master:${master.partPath}:shape:${shapeId}`,
      field: 'placeholderVisible', before, after: command.visible,
    };
  }
  const newType = type !== shape.placeholder.type ? type : undefined;
  const oldBounds = shape.bounds;
  const newBounds = bounds && (!shape.transformExplicit || bounds.x !== oldBounds.x || bounds.y !== oldBounds.y
    || bounds.width !== oldBounds.width || bounds.height !== oldBounds.height) ? bounds : undefined;
  if (!newType && !newBounds) return undefined;
  const edit: PptxAuxiliaryPaperEdit = Object.freeze({
    kind: 'placeholder', partPath: master.partPath, shapeId, ...optionalField('type', newType), ...optionalField('bounds', newBounds),
  });
  const elements = replacePlaceholder(master.elements, shapeId, {
    ...shape,
    ...(newType ? { placeholder: Object.freeze({ ...shape.placeholder, type: newType }) } : {}),
    ...(newBounds ? { bounds: newBounds, transformExplicit: true } : {}),
  });
  const nextMaster = Object.freeze({ ...master, elements });
  const nextMasters = Object.freeze(masters.map(item => item === master ? nextMaster : item));
  const slides = collection === 'notesMasters'
    ? Object.freeze(deck.slides.map(slide => slide.notes?.master?.partPath === master.partPath ? withNotesDrawing(slide, nextMaster) : slide))
    : deck.slides;
  return {
    edit,
    presentation: { ...deck, [collection]: nextMasters, slides },
    nodeId: `pptx:auxiliary-master:${master.partPath}:shape:${shapeId}`,
    field: newBounds ? 'placeholderBounds' : 'placeholderType',
    before: newBounds ? oldBounds : shape.placeholder.type,
    after: newBounds ?? newType,
  };
}

function resizePaper<T extends PaperDeck>(deck: T, command: Extract<PaperCommand, { kind: 'presentation.setHandoutPaper' }>) {
  if (![...deck.handoutMasters, ...deck.notesMasters].some(master => master.partPath === command.masterPartPath)) {
    throw new Error('PPTX handout master was not found: ' + command.masterPartPath);
  }
  const { width, height } = command;
  if (![width, height].every(value => Number.isSafeInteger(value) && value >= 914_400 && value <= 51_206_400)) {
    throw new RangeError('PPTX paper dimensions must be between 1 and 56 inches');
  }
  const before = deck.notesSize;
  if (width === before.width && height === before.height) return undefined;
  const size = Object.freeze({ width, height });
  const edit: PptxAuxiliaryPaperEdit = Object.freeze({ kind: 'resize', before, size });
  const scaleDrawings = (elements: readonly PaperDrawing[]) => Object.freeze(elements.map(shape => {
    if (!shape.transformExplicit) return shape;
    const bounds = shape.bounds;
    return Object.freeze({ ...shape, bounds: Object.freeze({
      x: scalePaperCoordinate(bounds.x, 'width', edit), y: scalePaperCoordinate(bounds.y, 'height', edit),
      width: scalePaperCoordinate(bounds.width, 'width', edit), height: scalePaperCoordinate(bounds.height, 'height', edit),
    }) });
  }));
  const scaleMaster = (master: PaperMaster) => Object.freeze({ ...master, elements: scaleDrawings(master.elements) });
  const notesMasters = Object.freeze(deck.notesMasters.map(scaleMaster));
  const handoutMasters = Object.freeze(deck.handoutMasters.map(scaleMaster));
  const notesMasterByPart = new Map(notesMasters.map(master => [master.partPath, master]));
  const slides = Object.freeze(deck.slides.map(slide => {
    if (!slide.notes?.directElements) return slide;
    const master = slide.notes.master && notesMasterByPart.get(slide.notes.master.partPath);
    return withNotesDrawing(slide, master, scaleDrawings(slide.notes.directElements));
  }));
  return {
    edit, presentation: { ...deck, notesSize: size, notesMasters, handoutMasters, slides },
    nodeId: 'pptx:presentation:notes-size', field: 'notesSize', before, after: size,
  };
}

function paperBounds(bounds: PptxPaperBounds): PptxPaperBounds {
  if (!bounds || ![bounds.x, bounds.y, bounds.width, bounds.height].every(Number.isSafeInteger)
    || bounds.width <= 0 || bounds.height <= 0) {
    throw new TypeError('PPTX placeholder bounds must contain integer coordinates and positive dimensions');
  }
  return Object.freeze({ x: bounds.x, y: bounds.y, width: bounds.width, height: bounds.height });
}

function findPlaceholder(elements: readonly PaperDrawing[], shapeId: string): PaperDrawing | undefined {
  for (const shape of elements) {
    if (shape.id === shapeId) return shape;
    if (shape.children) {
      const found = findPlaceholder(shape.children, shapeId);
      if (found) return found;
    }
  }
  return undefined;
}

function replacePlaceholder(elements: readonly PaperDrawing[], shapeId: string, replacement: PaperDrawing): readonly PaperDrawing[] {
  let changed = false;
  const next = elements.map(shape => {
    if (shape.id === shapeId) {
      changed = true;
      return Object.freeze(replacement);
    }
    if (!shape.children) return shape;
    const children = replacePlaceholder(shape.children, shapeId, replacement);
    if (children === shape.children) return shape;
    changed = true;
    return Object.freeze({ ...shape, children });
  });
  return changed ? Object.freeze(next) : elements;
}

function withNotesDrawing(slide: PaperDeck['slides'][number], master?: PaperMaster, directElements = slide.notes?.directElements) {
  if (!directElements) return slide;
  return Object.freeze({ ...slide, notes: Object.freeze({
    ...slide.notes, directElements,
    ...projectPptxNotesDrawing(directElements, master, slide.notes?.partPath, slide.notes?.showMasterShapes !== false),
  }) });
}
