export type PptxPlaceholder = {
  type: string;
  index?: number;
  extendedType?: 'cameo' | 'unknown';
  extensionIssue?: 'invalid-placeholder-type';
};

export function masterPlaceholderType(type: string) {
  if (type === 'ctrTitle') return 'title';
  return ['obj', 'chart', 'tbl', 'dgm', 'media', 'pic', 'clipArt'].includes(type) ? 'body' : type;
}

// An omitted idx means zero. Slide -> layout uses idx first. Layout -> master
// uses the placeholder role first. Neither step may break ties by drawing order.
export function matchPptxSlot<T>(slot: PptxPlaceholder, shapes: readonly T[],
  describe: (shape: T) => PptxPlaceholder | undefined, layer: 'layout' | 'master') {
  const index = slot.index ?? 0;
  const candidates = shapes.flatMap(shape => {
    const info = describe(shape);
    return info && info.index !== 0xffffffff ? [{ shape, info }] : [];
  });
  const exactIndex = ({ info }: typeof candidates[number]) => (info.index ?? 0) === index;
  const exactType = ({ info }: typeof candidates[number]) => info.type === slot.type;
  const role = masterPlaceholderType(slot.type);
  let matches = candidates.filter(layer === 'layout' ? exactIndex : exactType);
  if (layer === 'master' && !matches.length) matches = candidates.filter(({ info }) => info.type === role);
  if (matches.length > 1) {
    const precise = matches.filter(layer === 'layout' ? exactType : exactIndex);
    if (precise.length) matches = precise;
    else if (layer === 'layout') {
      const compatible = matches.filter(({ info }) => masterPlaceholderType(info.type) === role);
      if (compatible.length) matches = compatible;
    }
  }
  return { shape: matches.length === 1 ? matches[0]!.shape : undefined,
    ambiguous: matches.length > 1 ? matches.map(match => match.shape) : [] };
}
