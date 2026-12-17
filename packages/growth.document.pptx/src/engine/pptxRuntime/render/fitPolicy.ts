import { documentTarget } from '@mokrew/document/native';
import type { DocumentTarget } from '@mokrew/contracts/document-engine';

// Opt-in output profile. It affects only measured normal AutoFit. The
// document's run sizes and explicit noAutoFit and spAutoFit remain authoritative.
export function steppedFit(target: Readonly<DocumentTarget>) {
  return target.product === 'desktop-slides' && target.version === '12.1.29182' &&
    target.platform === 'macos' && target.purpose !== 'compatible-copy';
}

export function slideRenderOptions(input:unknown) {
  if (input === undefined) return {};
  const target = documentTarget(input);
  return { fitSteps: steppedFit(target), renderTarget: JSON.stringify(target) };
}
