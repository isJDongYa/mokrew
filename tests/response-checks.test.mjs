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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { choice, either, finite, flag, list, nullable, optional, reader, shape, text, valuesOf } from '../dist/tree/node_modules/@mokrew/contracts/dist/response-checks.js';

test('response projections validate fields and preserve the original document including extension data', () => {
  const read = reader(shape({ id: text, revision: finite, dirty: optional(flag), metadata: valuesOf(nullable(text)) }), 'document');
  const document = { id: 'd', revision: 4, metadata: { name: null }, extension: { text: 'abc' } };
  assert.equal(read(document), document);
  assert.throws(() => read({ ...document, metadata: { name: 0 } }), /Invalid document/);
  for (const revision of [undefined, '4', NaN, Infinity, false]) assert.throws(() => read({ ...document, revision }));
  assert.throws(() => read({ ...document, dirty: null }));
  assert.throws(() => read(Object.create(document)));
});

test('each element of a response collection must match one complete alternative', () => {
  const check = list(either(shape({ kind: choice('text'), value: text }), shape({ kind: choice('number'), value: finite })));
  assert.ok(check([{ kind: 'text', value: '4' }, { kind: 'number', value: 4 }]));
  assert.equal(check([{ kind: 'text', value: '4' }, { kind: 'number', value: '4' }]), false);
  assert.equal(check([{}]), false);
  assert.equal(check(new Array(1)), false);
  assert.equal(check({ length: 0 }), false);
});
