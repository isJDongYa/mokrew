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
import { documentTarget } from '@mokrew/contracts/document-review';
import { resolveDecisions } from '@mokrew/document/native';
import type { DocumentTarget, TargetDecision } from '@mokrew/contracts/document-engine';

// Measurements describe receivers, never the source of a document. Only the
// read-only projection may request a profile. Normal saves take no profile.
const environment = { platform:'macos', language:'zh-CN', fonts:'Courier New', purpose:'display' } as const;
const profiles = [
  { target: Object.freeze({ ...environment, product:'desktop-slides', version:'12.1.29182' }),
    behavior:'measured-steps', evidence:'PPTX-07-PF-05' },
  { target: Object.freeze({ ...environment, product:'powerpoint', version:'16.118.26121439' }),
    behavior:'joint-reflow', evidence:'PPTX-07-PF-06/07/08/09/10' },
] as const;
export const slideTargets = Object.freeze(profiles.map(entry => entry.target));

export type SlideRules = Readonly<{
  target: Readonly<DocumentTarget>;
  fit?: 'measured-steps' | 'measure-and-reflow';
  masterGraphics?: 'as-authored' | 'omit-decoration';
}>;

export function localSlideRules(input?: SlideRules): SlideRules | undefined {
  if (!input) return;
  const { fit, masterGraphics } = input;
  if (fit !== undefined && fit !== 'measure-and-reflow' && fit !== 'measured-steps' ||
      masterGraphics !== undefined && masterGraphics !== 'as-authored' && masterGraphics !== 'omit-decoration')
    throw new TypeError('未知的幻灯片输出规则');
  return Object.freeze({ target:documentTarget(input.target), ...optionalField('fit', fit), ...optionalField('masterGraphics', masterGraphics) });
}

function sameReceiver(a: DocumentTarget, b: DocumentTarget) {
  return a.product === b.product && a.version === b.version && a.platform === b.platform &&
    a.language === b.language && a.fonts === b.fonts;
}

function override(target: DocumentTarget, rules?: SlideRules) {
  if (rules && target.purpose === rules.target.purpose && sameReceiver(target,rules.target)) return rules;
  return undefined;
}

function fitRules(target: DocumentTarget, local?: SlideRules): TargetDecision[] {
  const rule = 'normal-autofit';
  const standard: TargetDecision = { rule, behavior:'measure-and-reflow', basis:'standard' };
  const profile = profiles.find(entry => sameReceiver(entry.target,target));
  const observed: TargetDecision | undefined = profile &&
    { rule, behavior:profile.behavior, evidence:profile.evidence, basis:'observed' };
  if (!local?.fit) return [observed ?? standard];
  const custom: TargetDecision = { rule, behavior:local.fit, basis:'local' };
  // The report and renderer share the same conflict and fallback decisions.
  if (observed && observed.behavior !== custom.behavior) return [standard, observed, custom];
  return [observed ?? custom];
}

export function slidePolicy(target: DocumentTarget, rules?: SlideRules): TargetDecision[] {
  const local = override(target,rules);
  return [
    { rule:'typeface', behavior:'theme-and-script', basis:'document' },
    { rule:'master-text', behavior:'explicit-run-before-layout-and-master', basis:'document' },
    ...(local?.masterGraphics ? [{ rule:'master-graphics', behavior:local.masterGraphics, basis:'local' as const }] : []),
    ...fitRules(target,local),
    { rule:'shape-autofit', behavior:'report-required-extent', basis:'standard' },
  ];
}

export type FitProfile = 'measure-and-reflow' | 'local-steps' | typeof profiles[number]['behavior'];

export function slideRenderOptions(input: unknown, rules?: SlideRules) {
  if (input === undefined) return {};
  const target = documentTarget(input);
  const local = override(target,rules);
  const fit = resolveDecisions(fitRules(target,local)).decisions[0];
  const fitProfile: FitProfile = fit?.behavior === 'measured-steps'
    ? fit.basis === 'local' ? 'local-steps' : 'measured-steps'
    : fit?.behavior === 'joint-reflow' ? 'joint-reflow' : 'measure-and-reflow';
  return { fitProfile, omitMasterDecoration:local?.masterGraphics === 'omit-decoration', renderTarget:JSON.stringify(target) };
}
