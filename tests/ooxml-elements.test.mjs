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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { childOoxmlElements, parseOoxmlXml } from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/xmlAst.js';

test('OOXML child filters apply to direct elements by expanded name, in document order', () => {
  const tree = parseOoxmlXml('<root xmlns:x="urn:test">text<x:item/><item/><x:group><x:item/></x:group></root>', 'part.xml');
  const [root] = childOoxmlElements(tree);
  const all = childOoxmlElements(root);
  assert.equal(all.length, 3);
  assert.deepEqual(childOoxmlElements(root, 'urn:test'), [all[0], all[2]]);
  assert.deepEqual(childOoxmlElements(root, undefined, 'item'), all.slice(0, 2));
  assert.deepEqual(childOoxmlElements(root, '', 'item'), [all[1]]);
  assert.deepEqual(childOoxmlElements(root, 'urn:test', 'item'), [all[0]]);
  assert.deepEqual(childOoxmlElements(root, 'urn:other'), []);
});
