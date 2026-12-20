type Paragraph = { numberingId?: unknown; numberingLevel?: unknown; listMarker?: unknown };
type Marker = { numberFormat?: string; text?: string; label?: string; fieldCounters?: number[]; referenceNumbers?: string[] };

/** REF n uses the displayed number, w includes the hierarchy, r omits shared ancestors. */
export function referenceNumber(source: Paragraph | undefined, destination: Paragraph | undefined, mode: 'n'|'r'|'w') {
  const marker = source?.listMarker as Marker | undefined;
  if (!marker || marker.numberFormat === 'bullet') return;
  const displayed = (marker.text ?? marker.label)?.replace(/[.。]$/u, '');
  if (mode === 'n' || !marker.referenceNumbers?.length) return displayed;
  let first = 0;
  const other = destination?.listMarker as Marker | undefined;
  if (mode === 'r' && source?.numberingId && source.numberingId === destination?.numberingId && other?.fieldCounters) {
    const depth = Math.min(Number(source.numberingLevel ?? 0), Number(destination.numberingLevel ?? 0) + 1);
    while (first < depth && marker.fieldCounters?.[first] !== undefined
      && marker.fieldCounters[first] === other.fieldCounters[first]) first++;
  }
  return marker.referenceNumbers[first] ?? displayed;
}

/** Locate the visible SEQ by its AST identity. Chapter prefixes or labels
 * can contain the same digits as the sequence, even within a single run. */
export function captionReferenceParts(runs: readonly {fieldId?: unknown; text?: unknown}[], fieldId:string) {
  let text = '', end = -1;
  for (const run of runs) {
    if (typeof run.text === 'string') text += run.text;
    if (run.fieldId === fieldId) end = text.length;
  }
  if (end < 0) return;
  const remainder = text.slice(end);
  // Native captions delimit the description with a spaced em dash. Preserve
  // punctuation within the title, including a leading minus sign.
  const description = remainder.replace(/^\s*(?:[—–:：]\s*|-\s+)?/u, '');
  return {labelNumber:text.slice(0,end), description};
}
