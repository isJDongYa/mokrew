// Only descendants already visited by this walk are immutable. Many input nodes are
// shallow-frozen, so Object.isFrozen alone is not enough to skip a subtree.
const sealed = new WeakSet<object>();

export function freezePptxSnapshot<T>(value: T): T {
  if (!value || typeof value !== 'object' || sealed.has(value)) return value;
  if (ArrayBuffer.isView(value) || value instanceof ArrayBuffer || value instanceof Map || value instanceof Set) {
    throw new TypeError('PPTX snapshots require immutable data. Store binary resources outside the tree.');
  }
  sealed.add(value);
  for (const child of Object.values(value)) freezePptxSnapshot(child);
  return Object.freeze(value);
}
