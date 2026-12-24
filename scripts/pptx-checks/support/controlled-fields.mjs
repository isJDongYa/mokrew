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
// Controlled donors alter only the selected fields on a fresh, schema-projected copy.
import assert from 'node:assert/strict';
import { installed } from '../../document-check.mjs';
import { alter, boundNode } from './typed-probes.mjs';

const { readArchiveText, writeArchiveText, writeOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { parseOoxmlXml, serializeOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { prepareOoxmlSchemaXml } = await installed('document/dist/opc/ooxml/schemaXml.js');
const { ooxmlSchemaProfile } = await installed('document/dist/opc/ooxml/schemaValidation.js');

export function controlled(entries, family) {
  const bases = new Map();
  const { namespaces } = ooxmlSchemaProfile(family === 'S' ? 'strict' : 'transitional');
  return changes => {
    const copy = new Map(entries), documents = new Map(), used = new Set();
    for (const { item, key, value } of changes) {
      const part = item.part;
      if (!bases.has(part)) {
        const xml = parseOoxmlXml(readArchiveText(entries, part), part);
        bases.set(part, prepareOoxmlSchemaXml(xml, namespaces));
      }
      if (!documents.has(part)) documents.set(part, parseOoxmlXml(bases.get(part), part));
      const slot = JSON.stringify([part, item.path, key]);
      assert.ok(!used.has(slot), slot);
      used.add(slot);
      alter(boundNode(documents.get(part), item), ['field', key, value]);
    }
    for (const [part, doc] of documents) writeArchiveText(copy, part, serializeOoxmlXml(doc));
    return writeOoxmlArchive(copy);
  };
}

export function storedFields(entries, changes) {
  const docs = new Map();
  for (const { item, key, value } of changes) {
    if (!docs.has(item.part)) docs.set(item.part, parseOoxmlXml(readArchiveText(entries, item.part), item.part));
    const element = boundNode(docs.get(item.part), item);
    const actual = key ? element.attributes.find(a => a.name.qualifiedName === key)?.value ?? null
      : element.children.map(c => c.value ?? '').join('');
    assert.equal(actual, value, item.declaration + ' ' + item.xpath);
  }
}
