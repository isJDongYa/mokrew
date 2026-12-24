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
import { optionalField, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import type { SlideEditorCursor } from './slide-editor-host.js';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { slideTargets } from './slide-canvas-controls.js';
import { slideAuthoredParagraphs, slideEditableParagraphs, type SlideTextEntry, type SlideInlineDraft } from './slide-inline-text.js';
import { slideDraftsFor, type FailedSlideText, type SlideTextAddress, type SlideTextBoxBounds } from './slide-text-drafts.js';

export type SlideTextSource = { address: SlideTextAddress; key: string };

type RecoveryHost = {
  id: string;
  changed(): void;
  jumpToNativeSlide(id: string): HTMLElement | undefined;
  textEditors: WeakMap<HTMLElement, (range?: SlideTextEntry) => void>;
  textBoxPlacers: WeakMap<HTMLElement, (bounds: SlideTextBoxBounds, recovery?: FailedSlideText) => void>;
};

export function createSlideTextRecovery(cursor: SlideEditorCursor, host: RecoveryHost) {
  const { app, currentSlideSurface, selectShape } = cursor;
  const { id, jumpToNativeSlide } = host;
  const local = (label: Caption) => officeLabel(app, label);
  const drafts = slideDraftsFor(app);
  const writes = new Set<Promise<void>>();
  let requested: FailedSlideText | undefined;

  function matches(presentation: Fields, source: SlideTextSource) {
    const paragraphs = slideTextSourceAt(presentation, source.address);
    return paragraphs !== undefined && source.key === slideDraftKey(source.address, paragraphs);
  }

  function slideDraftKey(address: SlideTextAddress, paragraphs: Fields[]): string {
    const source = sha256Hex(JSON.stringify(slideAuthoredParagraphs(paragraphs)));
    return JSON.stringify([id, address.slideId, address.shapeId, address.cellId, source]);
  }

  function slideTextSourceAt(presentation: Fields, { slideId, shapeId, cellId }: SlideTextAddress): Fields[] | undefined {
    const page = list(presentation.slides).find(page => page.id === slideId);
    const shape = slideTargets(list(page?.elements)).find(({ shape }) => shape.id === shapeId)?.shape;
    const locks = obj(shape?.locks);
    if (locks.noSelect === true || locks.noTextEdit === true) return;
    const target = cellId ? list(shape?.rows).flatMap(row => list(row.cells)).find(cell => cell.id === cellId) : shape;
    if (target) return slideEditableParagraphs(list(obj(target.textBody).paragraphs), text(target.text));
    return undefined;
  }

  function forgetSlideTextDraft(entry: FailedSlideText): void {
    if (requested === entry) requested = undefined;
    drafts.discard(entry);
    host.changed();
  }

  function slideTextDraftOptions(address: SlideTextAddress, source: Fields[],
    write: (paragraphs: Fields[], target: SlideTextSource) => Promise<void>, placementBounds?: SlideTextBoxBounds) {
    const key = slideDraftKey(address, source);
    const initial = drafts.get(key);
    const retainDraft = (draft: SlideInlineDraft) => {
      drafts.retain({ documentId: id, key, address, draft, ...optionalField('placementBounds', placementBounds) });
      host.changed();
    };
    return {
      ...(initial ? { recovery: initial.draft } : {}),
      retainDraft,
      onDiscard: () => { if (initial) forgetSlideTextDraft(initial) },
      commit: (draft: SlideInlineDraft) => {
        const save = async () => write(draft.paragraphs, { address, key });
        const result = save().then(() => {
          if (initial) forgetSlideTextDraft(initial);
        }, (error: unknown) => {
          // A newer recovery can already exist when a delayed write rejects.
          if (drafts.get(key) === initial) retainDraft(draft);
          throw error;
        });
        writes.add(result);
        const done = () => { writes.delete(result) };
        void result.then(done, done);
        return result;
      },
      onError: (error: unknown) => app.alert(error),
    };
  }

  function showSlideTextDrafts(anchor: HTMLElement): void {
    const { presentation } = cursor;
    const pages = list(presentation.slides);
    app.popups.menu(anchor, drafts.list(id).map(entry => {
      const { slideId, shapeId, cellId } = entry.address;
      const index = pages.findIndex(page => page.id === slideId);
      const shape = slideTargets(list(pages[index]?.elements)).find(({ shape }) => shape.id === shapeId)?.shape;
      const restore = cursor.editable && (entry.placementBounds ? index >= 0 : matches(presentation, entry));
      const name = entry.placementBounds ? local(['新文本框', 'New text box']) : text(shape?.name) || shapeId;
      const target = [index >= 0 ? String(index + 1) : undefined, name, cellId?.split(':').slice(-2)
        .map(position => Number(position) + 1).join(' × ')].filter(Boolean).join(' · ');
      return { label: target, icon: 'text-cursor-input', run: () => {}, children: [
        { label: local(['继续编辑', 'Continue editing']), icon: 'pencil', disabled: !restore, run: () => {
          if (!cursor.editable || drafts.get(entry.key) !== entry) return;
          requested = entry;
          restoreSlideTextDraft(jumpToNativeSlide(slideId));
        } },
        { label: local(['复制草稿文字', 'Copy draft text']), icon: 'copy', run: () => app.act(() => navigator.clipboard.writeText(
          entry.draft.paragraphs.map(paragraph => list(paragraph.runs).map(run => text(run.text)).join('')).join('\n'))) },
        { label: local(['放弃此草稿', 'Discard this draft']), icon: 'trash-2', danger: true, run: () => forgetSlideTextDraft(entry) },
      ] };
    }));
  }

  function restoreSlideTextDraft(surface: HTMLElement | undefined): void {
    const entry = requested;
    if (!entry || !surface || surface !== currentSlideSurface() || surface.dataset.slideId !== entry.address.slideId) return;
    if (!cursor.editable || drafts.get(entry.key) !== entry || (!entry.placementBounds && !matches(cursor.presentation, entry))) {
      requested = undefined;
      return;
    }
    if (entry.placementBounds) {
      const place = host.textBoxPlacers.get(surface);
      if (!place) return;
      requested = undefined;
      place(entry.placementBounds, entry);
      return;
    }
    const { shapeId, cellId } = entry.address;
    const shape = surface.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(shapeId) + '"]');
    if (!shape) return;
    const cell = cellId ? shape.querySelector<HTMLElement>('[data-slide-cell="' + CSS.escape(cellId) + '"]') : undefined;
    const edit = cellId ? cell && cursor.cellEditors.get(cell) : host.textEditors.get(shape);
    requested = undefined;
    if (!edit) return;
    selectShape(shape, cellId);
    edit(entry.draft.selection);
  }

  return {
    matches,
    get pending() { return writes.size > 0 },
    get hasDraft() { return drafts.list(id).length > 0 },
    flush: (keepRejected: boolean) => keepRejected ? Promise.allSettled(writes) : Promise.all(writes),
    forget: forgetSlideTextDraft,
    options: slideTextDraftOptions,
    show: showSlideTextDrafts,
    restore: restoreSlideTextDraft,
    pageChanged(slideId: string | undefined) {
      if (requested && requested.address.slideId !== slideId) requested = undefined;
    },
  };
}
