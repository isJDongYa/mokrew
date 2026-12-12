import type { SlideInlineDraft } from './slide-inline-text.js';
import type { Workbench } from './web.js';

export type SlideTextAddress = { slideId: string; shapeId: string; cellId?: string };
export type SlideTextBoxBounds = { x: number; y: number; width: number; height: number };
export type FailedSlideText = { documentId: string; key: string; address: SlideTextAddress; draft: SlideInlineDraft;
  placementBounds?: SlideTextBoxBounds };

export const failedSlideTexts = new WeakMap<Workbench, Map<string, FailedSlideText>>();

export function slideTextDraftsFor(app: Workbench, documentId: string): FailedSlideText[] {
  return [...failedSlideTexts.get(app)?.values() ?? []].filter(entry => entry.documentId === documentId);
}
