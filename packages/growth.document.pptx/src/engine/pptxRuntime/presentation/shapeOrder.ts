export function relativePptxShapePosition(current: number, anchor: number, placement: unknown): number {
  if (anchor < 0 || current < 0 || anchor === current) {
    throw new Error('PPTX reading order requires a different object in the same drawing parent');
  }
  if (placement !== 'before' && placement !== 'after') throw new TypeError('PPTX relative placement must be before or after');
  return anchor - Number(current < anchor) + Number(placement === 'after');
}
