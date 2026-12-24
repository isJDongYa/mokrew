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
import { decodeOoxmlXmlSource, encodeOoxmlXmlSource, ooxmlXmlEncoding } from '../dist/tree/node_modules/@mokrew/document/dist/opc/ooxml/xmlAst.js';

test('XML source encoding follows the part view, including byte order and a single signature', () => {
  const text = '<?xml version="1.0"?>\r\n<doc>🎨汉字\r &amp; \uFEFF</doc>';
  for (const charset of ['utf-8', 'utf-16le', 'utf-16be']) {
    for (const bom of [false, true]) {
      const input = Buffer.from((bom ? '\ufeff' : '') + text, charset === 'utf-8' ? 'utf8' : 'utf16le');
      if (charset === 'utf-16be') input.swap16();
      const storage = Buffer.concat([Buffer.of(0xff, 0xfe, 2), input, Buffer.of(1)]);
      const bytes = storage.subarray(3, -1);
      const detected = ooxmlXmlEncoding(bytes);
      assert.deepEqual(detected, { charset, bom });
      assert.equal(decodeOoxmlXmlSource(bytes), text);
      assert.deepEqual(encodeOoxmlXmlSource(text, detected), input);
      assert.deepEqual(bytes, input);
    }
  }
});

test('truncated input cannot silently introduce replacement characters into the XML tree', () => {
  for (const data of [[0xff,0xfe,0x3c], [0xfe,0xff,0], [0x3c,0xff], [0x3c,0,0,0xd8]]) {
    assert.throws(() => decodeOoxmlXmlSource(Uint8Array.from(data)), TypeError);
  }
});
