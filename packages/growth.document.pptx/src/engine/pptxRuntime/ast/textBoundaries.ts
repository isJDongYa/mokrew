// Both the document model and the GUI use half-open UTF-16 offsets.
// Test the displayed text, not each run in isolation. A single grapheme
// may cross a formatting boundary in an imported document.
export const pptxGraphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

export function textBoundaries(value: string) {
  const segments = /[^\x00-\x7f]|\r\n/u.test(value) ? pptxGraphemes.segment(value) : undefined;
  const floor = (index: number) => segments?.containing(index)?.index ?? index;
  const ceil = (index: number) => {
    const hit = segments?.containing(index);
    return hit && hit.index < index ? hit.index + hit.segment.length : index;
  };
  function valid(start: number, end: number) {
    return Number.isSafeInteger(start) && Number.isSafeInteger(end) && start >= 0 && end >= start
      && end <= value.length && floor(start) === start && floor(end) === end;
  }
  return { floor, ceil, valid };
}

export function assertPptxUnicode(text: string) {
  if (/[\uD800-\uDFFF]/u.test(text)) throw new RangeError('PPTX text contains an unpaired UTF-16 surrogate');
}
