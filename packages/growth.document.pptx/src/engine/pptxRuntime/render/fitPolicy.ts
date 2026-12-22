import { documentTarget } from '@mokrew/contracts/document-review';
import { resolveDecisions } from '@mokrew/document/native';
import type { DocumentTarget, TargetDecision } from '@mokrew/contracts/document-engine';

export const slideTargets:readonly Readonly<DocumentTarget>[] = Object.freeze([
  Object.freeze({product:'desktop-slides',version:'12.1.29182',platform:'macos',language:'zh-CN',fonts:'Courier New',purpose:'display' as const}),
  Object.freeze({product:'powerpoint',version:'16.118.26121439',platform:'macos',language:'zh-CN',fonts:'Courier New',purpose:'display' as const}),
]);

// Opt-in output profile. It affects only measured normal AutoFit. The
// document's run sizes and explicit noAutoFit and spAutoFit remain authoritative.
export function steppedFit(target: Readonly<DocumentTarget>) {
  return target.product === 'desktop-slides' && target.version === '12.1.29182' &&
    target.platform === 'macos' && target.language === 'zh-CN' && target.fonts === 'Courier New' && target.purpose !== 'compatible-copy';
}

// Supplied by the format's composition root. An individual read may select a
// target, but cannot introduce new behavior or change the current session.
export type SlideRules = Readonly<{
  target: Readonly<DocumentTarget>;
  fit?: 'measured-steps' | 'measure-and-reflow';
  masterGraphics?: 'as-authored' | 'omit-decoration';
}>;

export function localSlideRules(input?: SlideRules): SlideRules | undefined {
  if (!input) return;
  const {fit, masterGraphics} = input;
  if (fit !== undefined && fit !== 'measure-and-reflow' && fit !== 'measured-steps' ||
      masterGraphics !== undefined && masterGraphics !== 'as-authored' && masterGraphics !== 'omit-decoration')
    throw new TypeError('未知的幻灯片输出规则');
  return Object.freeze({target: documentTarget(input.target), fit, masterGraphics});
}

export function overrides(target: Readonly<DocumentTarget>, rules?: SlideRules) {
  if (!rules) return;
  const match = rules.target;
  if (target.product === match.product && target.version === match.version && target.platform === match.platform &&
      target.language === match.language && target.fonts === match.fonts && target.purpose === match.purpose) return rules;
}

export function fitRules(target:Readonly<DocumentTarget>,rules?:SlideRules):TargetDecision[] {
  const rule='normal-autofit';
  const standard:TargetDecision={rule,behavior:'measure-and-reflow',basis:'standard'};
  const observed:TargetDecision|undefined=jointFit(target)
    ? {rule,behavior:'joint-reflow',basis:'observed',evidence:'PPTX-07-PF-06/07/08/09/10'}
    : steppedFit(target) ? {rule,behavior:'measured-steps',basis:'observed',evidence:'PPTX-07-PF-05'} : undefined;
  const behavior=overrides(target,rules)?.fit;
  if(!behavior) return [observed??standard];
  const local:TargetDecision={rule,behavior,basis:'local'};
  // Keep both observations for the common report. The renderer uses the
  // same conflict resolution, including its unambiguous standard fallback.
  if(observed && observed.behavior!==behavior) return [standard,observed,local];
  return [observed??local];
}

export function slideRenderOptions(input: unknown, rules?: SlideRules) {
  if (input === undefined) return {};
  const target = documentTarget(input);
  const local = overrides(target, rules);
  const fit = resolveDecisions(fitRules(target,rules)).decisions[0];
  return {fitSteps:fit?.behavior==='measured-steps',fitJoint:fit?.behavior==='joint-reflow',
    measuredFace:fit?.basis==='observed',omitMasterDecoration:local?.masterGraphics==='omit-decoration',
    renderTarget:JSON.stringify(target)};
}

// An observation applies only to this build, purpose and actual face.
// A requested family alone cannot identify a specific font installation.
export const measuredRegularFace = 'c886ca3172d8ce9189976992d145ec090500a4ff516ecb9d4df56b1a78336247';
export function jointFit(target: Readonly<DocumentTarget>) {
  return target.product === 'powerpoint' && target.version === '16.118.26121439' &&
    target.platform === 'macos' && target.language === 'zh-CN' && target.fonts === 'Courier New' &&
    target.purpose !== 'compatible-copy';
}
