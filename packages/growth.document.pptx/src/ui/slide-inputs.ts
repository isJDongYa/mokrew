import { reader, shape, finite } from '@mokrew/contracts/response-checks';
import { isList } from '@mokrew/contracts/field-values';
// The document projection contains heterogeneous arrays. Check each value at its point of use.
export function slideValues(value: unknown): readonly unknown[] | undefined {
  return isList(value) ? value : undefined;
}

// AbortController accepts an arbitrary rejection reason. Forward it unchanged to the caller.
export function abortReason(signal: { readonly reason: unknown } | undefined): unknown {
  return signal?.reason;
}

export const readShapeBounds = reader(shape({ x: finite, y: finite, width: finite, height: finite }), 'PPTX drawing bounds');
