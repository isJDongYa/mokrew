/** Effective duration in milliseconds. Advance delay is a separate slideshow
 * setting. Preserve an authored zero and never write defaults back into OOXML. */
export function pptxTransitionDuration(transition: Readonly<Record<string, unknown>>): number {
  const explicit = transition.durationMs;
  if (typeof explicit === 'number' && Number.isFinite(explicit)) return Math.max(0, explicit);
  if (transition.speed === 'slow') return 1000;
  if (transition.speed === 'med') return 750;
  return 250;
}

type Fields = Readonly<Record<string, unknown>>;
const playable = new Set(['none', 'cut', 'fade', 'push', 'cover', 'pull', 'wipe', 'split', 'wheel',
  'zoom', 'comb', 'blinds', 'newsflash', 'dissolve']);

export function pptxTransitionPlayback(authored: Fields, fallback: Fields = {},
  incoming: readonly Fields[] = [], previous: readonly Fields[] = []) {
  const type = String(authored.type ?? 'none');
  const matches: { from: string; to: string; translate: string; scale: string }[] = [];
  if (playable.has(type)) return { type, mode: 'direct', matches, transition: authored };
  const objectMode = type === 'morph' && (authored.morphOption ?? 'byObject') === 'byObject';
  if (objectMode) {
    // Numeric drawing IDs are slide-local. Reject ambiguous names on either
    // side, including repeated default names. Group children use local frames.
    const unique = (items: readonly Fields[]) => {
      const map = new Map<string, Fields | undefined>();
      for (const item of items) {
        if (item.hidden || typeof item.name !== 'string' || !item.name.trim() || typeof item.id !== 'string') continue;
        const key = item.type + '\0' + item.name;
        map.set(key, map.has(key) ? undefined : item);
      }
      return map;
    };
    const sources = unique(previous);
    type Box = { x: number; y: number; width: number; height: number };
    for (const [key, target] of unique(incoming)) {
      const source = sources.get(key);
      if (!target || !source || source.rotation !== target.rotation) continue;
      const a = source.bounds as Box, b = target.bounds as Box;
      if (![a,b].every(v => v && [v.x,v.y,v.width,v.height].every(Number.isFinite) && v.width > 0 && v.height > 0)) continue;
      const dx = ((a.x - b.x) + (a.width - b.width) / 2) / b.width;
      const dy = ((a.y - b.y) + (a.height - b.height) / 2) / b.height;
      matches.push({ from: String(source.id), to: String(target.id),
        translate: dx * 100 + '% ' + dy * 100 + '%', scale: a.width / b.width + ' ' + a.height / b.height });
    }
    if (matches.length) return { type, mode: 'object', matches, transition: authored };
  }
  const reason = objectMode ? 'no-unique-pair' : type === 'morph' ? 'text-morph-unavailable' : 'unsupported-effect';
  const transition: Fields = playable.has(String(fallback.type)) ? fallback : { type: 'fade', durationMs: pptxTransitionDuration(authored) };
  return { type: String(transition.type), mode: fallback === transition ? 'authored-fallback' : 'fade', reason, matches, transition };
}
