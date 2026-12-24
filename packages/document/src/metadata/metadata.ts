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
import { isList, isObject } from '@mokrew/contracts/field-values';
// Document AST values carried over from the Studio engine.

export const DOCUMENT_DIRTY_STATES = Object.freeze(['clean', 'modified', 'created', 'deleted']);

export function createSourceAnchor(value: unknown) {
  const record = requireRecord(value, 'source anchor');
  const sourceSpan = record.sourceSpan === undefined
    ? undefined
    : normalizeSourceSpan(record.sourceSpan);
  return Object.freeze({
    containerId: requireText(record.containerId, 'containerId'),
    locator: requireText(record.locator, 'locator'),
    ...(sourceSpan === undefined ? {} : { sourceSpan }),
  });
}

export function createOpaqueExtensionSlot(value: unknown) {
  const record = requireRecord(value, 'opaque extension slot');
  const order = requireNonnegativeInteger(record.order, 'order');
  return Object.freeze({
    parentNodeId: requireText(record.parentNodeId, 'parentNodeId'),
    order,
    bytesBase64: requireBase64(record.bytesBase64, 'bytesBase64'),
    ...(record.anchor === undefined ? {} : { anchor: createSourceAnchor(record.anchor) }),
  });
}

export function createNodeMeta(value: unknown) {
  const record = requireRecord(value, 'node metadata');
  const dirtyState = requireText(record.dirtyState ?? 'clean', 'dirtyState');
  const extensionSlots = record.extensionSlots ?? [];
  if (!DOCUMENT_DIRTY_STATES.includes(dirtyState)) {
    throw new TypeError(`unsupported dirty state: ${dirtyState}`);
  }
  if (!isList(extensionSlots)) throw new TypeError('extensionSlots must be an array');
  return Object.freeze({
    nodeId: requireText(record.nodeId, 'nodeId'),
    ...(record.sourceAnchor === undefined
      ? {}
      : { sourceAnchor: createSourceAnchor(record.sourceAnchor) }),
    dirtyState,
    extensionSlots: Object.freeze(extensionSlots.map(createOpaqueExtensionSlot)),
    diagnostics: Object.freeze(structuredClone(record.diagnostics ?? [])),
  });
}

function normalizeSourceSpan(value: unknown) {
  const record = requireRecord(value, 'sourceSpan');
  const start = requireNonnegativeInteger(record.start, 'sourceSpan.start');
  const end = requireNonnegativeInteger(record.end, 'sourceSpan.end');
  if (end < start) throw new RangeError('sourceSpan.end must not precede sourceSpan.start');
  return Object.freeze({ start, end });
}

export function requireRecord(value: unknown, field: string): Record<string, unknown> {
  if (!isObject(value)) {
    throw new TypeError(`${field} must be an object`);
  }
  return value;
}

export function requireText(value: unknown, field: string): string {
  if (typeof value !== 'string' || !value.trim()) {
    throw new TypeError(`${field} must be non-empty text`);
  }
  return value.trim();
}

export function requireNonnegativeInteger(value: unknown, field: string): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) {
    throw new TypeError(`${field} must be a non-negative integer`);
  }
  return value;
}

function requireBase64(value: unknown, field: string) {
  const text = requireText(value, field);
  if (text.length % 4 !== 0 || !/^[A-Za-z0-9+/]*={0,2}$/u.test(text)) {
    throw new TypeError(`${field} must be canonical base64`);
  }
  return text;
}
