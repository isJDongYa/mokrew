/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
// Only descendants already visited by this walk are immutable. Many input nodes are
// shallow-frozen, so Object.isFrozen alone is not enough to skip a subtree.
const sealed = new WeakSet<object>();

// A shallow freeze on an arbitrary caller's array does not guarantee that
// its page objects have been traversed and frozen as well.
export function isSealedPptxSnapshot(value: object): boolean {
  return sealed.has(value) && Object.isFrozen(value);
}

export function freezePptxSnapshot<T>(value: T): T {
  if (!value || typeof value !== 'object' || sealed.has(value)) return value;
  if (ArrayBuffer.isView(value) || value instanceof ArrayBuffer || value instanceof Map || value instanceof Set) {
    throw new TypeError('PPTX snapshots require immutable data. Store binary resources outside the tree.');
  }
  // A rejected binary leaf must not make its parent eligible for the
  // fast path on retry. Keep the cycle guard during the traversal.
  sealed.add(value);
  try {
    for (const key in value) if (Object.hasOwn(value, key)) freezePptxSnapshot(value[key]);
    return Object.freeze(value);
  } catch (error) {
    sealed.delete(value);
    throw error;
  }
}
