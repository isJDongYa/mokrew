/** Effective duration in milliseconds. Advance delay is a separate slideshow
 * setting. Preserve an authored zero and never write defaults back into OOXML. */
export function pptxTransitionDuration(transition: Readonly<Record<string, unknown>>): number {
  const explicit = transition.durationMs;
  if (typeof explicit === 'number' && Number.isFinite(explicit)) return Math.max(0, explicit);
  if (transition.speed === 'slow') return 1000;
  if (transition.speed === 'med') return 750;
  return 250;
}
