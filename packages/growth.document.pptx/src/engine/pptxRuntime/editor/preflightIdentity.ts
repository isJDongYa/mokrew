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
import { types } from 'node:util';

// Only deterministic, self-contained commands are eligible. Read plain
// enumerable data properties, never getters or a caller's JSON conversion.
function data(value: unknown, keys: readonly string[]): value is Record<string, unknown> {
  if (!value || typeof value !== 'object' || types.isProxy(value) ||
      Reflect.getPrototypeOf(value) !== Object.prototype || Reflect.ownKeys(value).length !== keys.length) return false;
  for (const key of keys) {
    const property = Object.getOwnPropertyDescriptor(value, key);
    if (!property?.enumerable || !('value' in property)) return false;
  }
  return true;
}

const visibility = ['kind', 'slideId', 'hidden'];
const transform = ['kind', 'slideId', 'shapeId', 'bounds'];
const rectangle = ['x', 'y', 'width', 'height'];
const nativeId = (id: unknown): id is string => typeof id === 'string' && /^[1-9]\d{0,9}$/u.test(id);

export function pptxPreflightKey(command: unknown): string | undefined {
  if (!command || typeof command !== 'object' || types.isProxy(command)) return;
  if (data(command, visibility) && command.kind === 'presentation.setSlideHidden' &&
      nativeId(command.slideId) && typeof command.hidden === 'boolean') {
    return 'hidden/' + command.slideId + '/' + command.hidden;
  }
  if (!data(command, transform) || command.kind !== 'presentation.setShapeTransform' ||
      !nativeId(command.slideId) || !nativeId(command.shapeId) || !data(command.bounds, rectangle)) return;
  const parts = [command.slideId, command.shapeId];
  for (const key of rectangle) {
    const value = command.bounds[key];
    if (!Number.isSafeInteger(value) || Object.is(value, -0)) return;
    parts.push(String(value));
  }
  return 'bounds/' + parts.join('/');
}
