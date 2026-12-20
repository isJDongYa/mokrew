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
