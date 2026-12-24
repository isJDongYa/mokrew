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
import type { DocumentTarget, TargetDecision } from '@mokrew/contracts/document-engine';
import { docxLayoutProfiles, docxLayoutTarget } from '@mokrew/docx-shared/reflow';

const digitEvidence = 'DOCX-07-ST-05/06';

export function docxPolicy(target:Readonly<DocumentTarget>): readonly TargetDecision[] {
  return [
    {rule:'pagination',behavior:'section-and-paragraph-constraints',basis:'document'},
    {rule:'keep-lines',behavior:'relax-only-if-taller-than-empty-page',basis:'standard'},
    {rule:'word-wrap',behavior:'explicit-paragraph-before-legacy-default',basis:'document'},
    docxLayoutTarget(target)===docxLayoutProfiles.desktop
      ? {rule:'implicit-digits',behavior:'whole-word-then-emergency-split',basis:'observed',evidence:digitEvidence}
      : {rule:'implicit-digits',behavior:'language-line-break',basis:'standard'},
  ];
}

export function breakDecision(source:string):TargetDecision {
  if (source==='consecutive-digits')
    return {rule:'break-source',behavior:source,basis:'observed',evidence:digitEvidence};
  return {rule:'break-source',behavior:source,basis:source==='standard'?'standard':'document'};
}

// This observation is scoped to a review request. Ordinary saves retain
// the authored switches regardless of the reviewed environment.
export function bandResaveDecision(stage:string, profile:ReturnType<typeof docxLayoutTarget>): TargetDecision|undefined {
  if (stage==='save' && profile===docxLayoutProfiles.desktop) return {
    rule:'row-banding-resave',behavior:'keep-authored-switches-warn-resave',basis:'observed',
    evidence:'DOCX-07-DS-05/D008/07aca519153f/1d599d7a56',
  };
  return undefined;
}
