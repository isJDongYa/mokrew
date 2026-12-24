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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import { randomInt } from 'node:crypto';

import type { PresentationDrawing as Shape, PresentationSlide as Slide, PresentationSnapshot as State } from '../presentationTypes.js';
type Allocate = (occupied: Set<number>) => number;

function freshId(occupied: Set<number>) {
  let id: number;
  do { id = randomInt(0x100000000); } while (occupied.has(id));
  return id;
}

// Recovery replays a committed revision, not a fresh modification.
export function drawingRevisionJournal(replay?: readonly number[]) {
  if (replay !== undefined && !isList(replay)) throw new TypeError('Invalid PPTX modification IDs');
  const recorded: readonly number[] | undefined = replay;
  const values: number[] = [];
  return {
    allocate(occupied: Set<number>) {
      const id = replay ? recorded?.[values.length] : freshId(occupied);
      if (id === undefined || !Number.isInteger(id) || id < 0 || id > 0xffffffff || occupied.has(id)) {
        throw new Error('Invalid or conflicting PPTX modification ID');
      }
      values.push(id);
      return id;
    },
    finish() {
      if (replay && replay.length !== values.length) throw new Error('Unexpected PPTX modification ID count');
      return values;
    },
  };
}

// Preserve depth-first allocation order, including the IDs of unedited
// neighbours. Most imported drawings have no modification tracking.
type RevisionTargets = { occupied?: Set<number>; selected?: Shape[] };
function collectTargets(elements: readonly Shape[], prefix: string, targets: ReadonlySet<string>, found: RevisionTargets) {
  for (const element of elements) {
    if (element.modificationId !== undefined) {
      (found.occupied ??= new Set<number>()).add(element.modificationId);
      if (targets.has(prefix + element.id)) (found.selected ??= []).push(element);
    }
    if (element.children) collectTargets(element.children, prefix, targets, found);
  }
}

function patch(elements: readonly Shape[], ids: Map<string, number>): readonly Shape[] {
  let changed = false;
  const result = elements.map(element => {
    const children = element.children && patch(element.children, ids);
    const modificationId = ids.get(element.id);
    if (modificationId === undefined && element.children === children) return element;
    changed = true;
    return Object.freeze({ ...element, ...(children ? { children } : {}),
      ...(modificationId === undefined ? {} : { modificationId }) });
  });
  return changed ? Object.freeze(result) : elements;
}

// Allocate in the transaction, never in either compiler. A change in the
// derived layout alone is not an edit to the underlying slide drawing.
export function revisePptxDrawings(ast: State, changed: readonly string[] = [], allocate: Allocate = freshId) {
  let targets: Set<string> | undefined;
  for (const key of changed) if (key.startsWith('pptx:shape:')) (targets ??= new Set<string>()).add(key);
  if (!targets) return ast;
  const fields: Record<string, readonly string[]> = {};
  let slides: Slide[] | undefined;
  const pages = ast.presentation.slides;
  for (let index = 0; index < pages.length; index++) {
    const slide = itemAt(pages, index);
    const prefix = 'pptx:shape:' + slide.id + ':';
    if (!changed.some(key => key.startsWith(prefix))) continue;
    const found: RevisionTargets = {};
    collectTargets(slide.elements, prefix, targets, found);
    const { selected, occupied } = found;
    if (!selected || !occupied) continue;
    slides ??= pages.slice();
    const ids = new Map<string, number>();
    for (const item of selected) {
      const id = allocate(occupied);
      occupied.add(id);
      ids.set(item.id, id);
      const key = prefix + item.id;
      fields[key] = Object.freeze([...new Set([...(ast.dirtyFields[key] ?? []), 'modificationId'])]);
    }
    slides[index] = Object.freeze({ ...slide, elements: patch(slide.elements, ids),
      ...(slide.directElements ? { directElements: patch(slide.directElements, ids) } : {}) });
  }
  if (!slides) return ast;
  const keys = Object.keys(fields);
  return Object.freeze({ ...ast,
    presentation: Object.freeze({ ...ast.presentation, slides: Object.freeze(slides) }),
    dirtyFields: Object.freeze({ ...ast.dirtyFields, ...fields }),
    dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...keys])]),
  });
}
