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
// Independent plans describe small mutations of a real, schema-bound subtree.
// The package under test stays unchanged throughout all validation probes.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { installed } from '../../document-check.mjs';
import { sha256 } from '../../pptx-external-agent-roundtrip.mjs';
import { open, readOoxmlArchive, validateOoxmlSchema } from './declaration-imports.mjs';
import { applyWithHistory, archiveModes, validateParts, writeCopy } from './native-edits.mjs';

const { validatePptxLexical } = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/schemaReport.js');
const { readArchiveText, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
const { childOoxmlElements, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, ooxmlName, ooxmlElement } =
  await installed('document/dist/opc/ooxml/xmlAst.js');
const { prepareOoxmlSchemaXml } = await installed('document/dist/opc/ooxml/schemaXml.js');
const { ooxmlSchemaProfile } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const family = item => item.family === 'S' ? 'strict' : 'transitional';
const tag = item => item.name.namespaceUri ? '{' + item.name.namespaceUri + '}' + item.name.localName : item.name.localName;
const root = doc => childOoxmlElements(doc)[0];
export function boundNode(doc, item) {
  let node = root(doc);
  assert.equal(tag(node), item.root);
  for (const index of item.path) node = childOoxmlElements(node)[index];
  assert.equal(tag(node), item.tag, item.declaration + ' ' + item.xpath);
  return node;
}

function fieldName(element, key) {
  const existing = element.attributes.find(a => tag(a) === key);
  if (existing) return existing.name;
  assert.ok(!key.startsWith('{'), key);
  return ooxmlName('', key, '');
}

export function alter(element, [op, key, value]) {
  if (op === 'rename') element.name = ooxmlName(element.name.prefix, 'unregisteredWitness', element.name.namespaceUri);
  else if (op === 'field' && key === null) element.children = [{ kind: 'text', value }];
  else if (op === 'field') setOoxmlAttribute(element, fieldName(element, key), value ?? undefined);
  else if (op === 'order') element.children.reverse();
  else if (op === 'content') element.children = childOoxmlElements(root(parseOoxmlXml(value, 'witness.xml')));
  else if (op === 'nested') element.children.push(structuredClone(element));
  else if (op === 'count') {
    const match = child => child.kind === 'element' && tag(child) === key;
    const index = element.children.findIndex(match);
    const uri = key.slice(1, key.indexOf('}'));
    const child = index < 0 ? ooxmlElement(ooxmlName('witness', 'extLst', uri), [
      { name: ooxmlName('xmlns', 'witness', 'http://www.w3.org/2000/xmlns/'), value: uri },
    ]) : element.children[index];
    assert.equal(tag(child), key);
    element.children = element.children.filter(c => !match(c));
    element.children.splice(index < 0 ? element.children.length : index, 0, ...Array(value).fill(child));
  } else throw new Error('Unknown mutation ' + op);
}


const schemaFiles = new Map();
function alternate(family) {
  const label = family === 'S' ? 'Strict' : 'Transitional';
  if (!schemaFiles.has(label)) {
    const file = 'OfficeOpenXML-XMLSchema-' + label + '.zip';
    schemaFiles.set(label, readFileSync(join(process.env.MOKREW_OOXML_2026_SCHEMA_DIR, file)));
  }
  return schemaFiles.get(label);
}

export function checkProbes(entries, item) {
  const target = [{ path: item.part, contentType: 'application/xml' }];
  const original = parseOoxmlXml(readArchiveText(entries, item.part), item.part);
  const base = prepareOoxmlSchemaXml(original, ooxmlSchemaProfile(family(item)).namespaces);
  const data = new Map();
  function check(probe) {
    const doc = parseOoxmlXml(base, item.part);
    const host = boundNode(doc, item);
    if (probe) alter(host, probe);
    writeArchiveText(data, item.part, serializeOoxmlXml(doc));
    return [undefined, alternate(item.family)].map((iso2026, index) => {
      const report = validateOoxmlSchema(data, target, family(item), undefined, { validateLexical: validatePptxLexical, iso2026 });
      const [issue] = report.issues;
      assert.equal(report.checkedParts, 1);
      const valid = probe ? probe[3 + index] : true;
      const diagnostic = probe?.[5];
      if (diagnostic) {
        // The independent plan identifies a valid XSD instance with an inconsistent property container.
        assert.equal(valid, true);
        const schema = validateOoxmlSchema(data, target, family(item), undefined, { iso2026 });
        assert.equal(schema.checkedParts, 1);
        assert.equal(schema.invalidParts, 0);
        assert.equal(report.invalidParts, 1);
        assert.equal(issue.part, item.part);
        assert.equal(issue.detail, diagnostic[1]);
        assert.ok(issue.xpath.endsWith('/@' + diagnostic[0]));
        return { valid: false, schemaValid: true, xpath: issue.xpath, detail: issue.detail };
      }
      assert.equal(report.invalidParts, valid ? 0 : 1, JSON.stringify({ id: item.declaration, index, probe, issue }));
      if (valid) return { valid };
      assert.equal(issue.part, item.part);
      assert.ok(issue.xpath);
      return { valid, xpath: issue.xpath, detail: issue.detail };
    });
  }
  check();
  return item.probes.map(check);
}

function normalizedSlide(xml, part) {
  const doc = parseOoxmlXml(xml, part);
  const current = root(doc);
  current.attributes = current.attributes.filter(item => item.name.qualifiedName !== 'show');
  return serializeOoxmlXml(doc);
}


// Verify that hiding an adjacent slide preserves unrelated content byte-for-byte.
// A single-slide source may carry the declaration on the edited slide itself.
export async function preserveHosts(bytes, parts, output, label, modes = archiveModes) {
  const original = readOoxmlArchive(bytes);
  const session = open(join(output, label + '.pptx'), bytes);
  const results = [];
  try {
    const slides = session.ast().presentation.slides;
    const page = slides.find(p => !parts.includes(p.partPath)) ?? slides[0];
    const action = { kind: 'presentation.setSlideHidden', slideId: page.id, hidden: !page.hidden };
    applyWithHistory(session, action);
    const target = page.partPath;
    for (const archiveMode of modes) {
      const file = label + '-adjacent-' + archiveMode + '.pptx';
      const path = join(output, file);
      const saved = writeCopy(session, path, archiveMode, target);
      const archive = readOoxmlArchive(saved);
      assert.deepEqual(new Set(archive.keys()), new Set(original.keys()));
      assert.deepEqual([...original.keys()].filter(n => !Buffer.from(original.get(n)).equals(archive.get(n))), [target]);
      if (parts.includes(target)) {
        assert.equal(normalizedSlide(readArchiveText(archive, target), target),
          normalizedSlide(readArchiveText(original, target), target));
      }
      const cold = open(path, saved);
      try {
        assert.equal(cold.ast().presentation.slides.find(p => p.id === page.id).hidden, action.hidden);
        const checked = [...new Set([...parts, target])];
        const validation = await validateParts(cold, ...checked);
        results.push({ file, archiveMode, action, target, sha256: sha256(saved), parts: checked, validation });
      } finally { cold.close() }
    }
  } finally { session.close() }
  return results;
}
