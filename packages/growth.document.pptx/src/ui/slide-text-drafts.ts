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
import type { SlideInlineDraft } from './slide-inline-text.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type SlideTextAddress = { slideId: string; shapeId: string; cellId?: string };
export type SlideTextRange = SlideTextAddress & { start: number; end: number };
export type SlideTextBoxBounds = { x: number; y: number; width: number; height: number };
export type FailedSlideText = { documentId: string; key: string; address: SlideTextAddress; draft: SlideInlineDraft;
  placementBounds?: SlideTextBoxBounds };

function createDrafts() {
  const drafts = new Map<string, FailedSlideText>();
  return {
    list(documentId: string) {
      return [...drafts.values()].filter(entry => entry.documentId === documentId);
    },
    get(key: string) { return drafts.get(key) },
    retain(entry: FailedSlideText) { drafts.set(entry.key, entry) },
    discard(entry: FailedSlideText) {
      // A pending write or a close confirmation can finish after the next edit.
      if (drafts.get(entry.key) === entry) drafts.delete(entry.key);
    },
  };
}

const workspaces = new WeakMap<Workbench, ReturnType<typeof createDrafts>>();

export function slideDraftsFor(app: Workbench) {
  let drafts = workspaces.get(app);
  if (!drafts) workspaces.set(app, drafts = createDrafts());
  return drafts;
}
