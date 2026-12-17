import { documentTarget } from '@mokrew/document/native';
import type { DocumentTarget } from '@mokrew/contracts/document-engine';

// Opt-in output profile. It affects only measured normal AutoFit. The
// document's run sizes and explicit noAutoFit and spAutoFit remain authoritative.
export function steppedFit(target: Readonly<DocumentTarget>) {
  return target.product === 'desktop-slides' && target.version === '12.1.29182' &&
    target.platform === 'macos' && target.purpose !== 'compatible-copy';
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

export function slideRenderOptions(input: unknown, rules?: SlideRules) {
  if (input === undefined) return {};
  const target = documentTarget(input);
  const local = overrides(target, rules);
  const fitSteps = local?.fit === undefined ? steppedFit(target) : local.fit === 'measured-steps';
  return { fitSteps, omitMasterDecoration: local?.masterGraphics === 'omit-decoration', renderTarget: JSON.stringify(target) };
}
