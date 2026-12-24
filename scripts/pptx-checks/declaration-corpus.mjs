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
// Supply the declaration catalog directory, shared witness directory and official OPC schema ZIP.
// The native projection is compared with independently bound original XML, with no sample edits.
import assert from 'node:assert/strict';
import { resolve } from 'node:path';
import { test } from 'node:test';
import { installed } from '../document-check.mjs';
import { sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { rejectEdit } from './support/native-edits.mjs';
import { open } from './support/declaration-imports.mjs';
import { sharedCases } from './support/shared-declarations.mjs';
import { sourceAttributes } from './support/source-attributes.mjs';
import { verifyParts } from './support/verify-parts.mjs';

const { processMarkupCompatibility } = await installed('document/dist/opc/ooxml/mce.js');
const { prepareOoxmlSchemaXml } = await installed('document/dist/opc/ooxml/schemaXml.js');
const { ooxmlSchemaProfile } = await installed('document/dist/opc/ooxml/schemaValidation.js');
const { decodeOoxmlXmlSource, parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { catalog, directory, fixtures, output, sample, read, record, checked } = sharedCases('declaration-corpus');
const sources = catalog('源包与编译').records;
catalog('来源与版本');
assert.deepEqual(read('catalogs').catalogs, {
  '规范条款与值域': '1c5e1cd936357e5c0dc2f84191b36aacea121311290c60c41b8416d6563d1ce9',
  '来源与版本': '787b90262466d98ec98d171872e2780ac2f0d992354984e5cfc3e0accff5d718',
  '源包与编译': 'd99f214d88560847bdd2486b1210625d692235540cd1a8eaf9262933a77cba67',
});

function reachable(source, counts) {
  const links = new Map(source.relationshipSets.map(set => [set.sourcePart, set.relationships]));
  const edges = [...links.values()].flat();
  assert.equal(links.size, source.relationshipSets.length);
  assert.equal(source.parts.length, counts.logical);
  assert.equal(edges.length, counts.rels);
  assert.equal(edges.filter(edge => edge.targetMode === 'External').length, counts.external);
  const names = new Set(['']);
  for (const part of names) {
    for (const edge of links.get(part) ?? []) {
      if (edge.targetMode === 'Internal') names.add(edge.resolvedTarget);
    }
  }
  assert.ok(names.has(source.presentationPart));
  const members = new Set(['[Content_Types].xml', ...names]);
  for (const set of source.relationshipSets) {
    if (names.has(set.sourcePart)) members.add(set.relationshipPart);
  }
  return members;
}

// Projecting a fallback or ProcessContent can change the ordinal of every
// following sibling. Record the original element, even when siblings look alike.
function project(part, body, namespaces) {
  const raw = decodeOoxmlXmlSource(body);
  const source = parseOoxmlXml(raw, part);
  const xml = prepareOoxmlSchemaXml(source, namespaces);
  if (!raw.includes('http://schemas.openxmlformats.org/markup-compatibility/2006')) return { xml };
  function elements(document) {
    const nodes = [];
    function visit(parent) {
      for (const node of parent.children) {
        if (node.kind !== 'element') continue;
        nodes.push(node);
        visit(node);
      }
    }
    visit(document);
    return nodes;
  }
  const positions = new Map(elements(source).map((node, index) => [node, index]));
  const origins = new Map();
  const effective = processMarkupCompatibility(source, namespaces, {
    ignorePreservation: true, validateOrder: true, opaqueSpreadsheetExtensions: true,
    onElement(original, active) { origins.set(active, positions.get(original)); },
  });
  const mapping = elements(effective).map(node => origins.get(node));
  assert.ok(mapping.every(Number.isInteger), part);
  return mapping.length === positions.size && mapping.every((index, i) => index === i) ? { xml } : { xml, mapping };
}

const rejected = {
  P151: /slide relationship target is missing/,
  P152: /MCE MustUnderstand namespace is unavailable/,
};

test('Resolve reachable declarations and check authored attribute paths across the catalog', () => {
  const files = [], unique = new Map();
  for (const row of sources) {
    const { name, id, hash } = row;
    const bytes = sample(name);
    assert.equal(sha256(bytes), hash, id);
    const file = { id, hash, hosts: {} };
    files.push(file);
    if (rejected[id]) {
      assert.throws(() => open(name, bytes), rejected[id]);
      file.status = 'rejected';
      continue;
    }
    const session = open(name, bytes);
    try {
      const source = session.ast().source;
      const reachableParts = reachable(source, row.source.counts);
      if (!row.inc) {
        file.status = 'read-only';
        const [slide] = session.ast().presentation.slides;
        const reason = id === 'P086' ? /digitally signed/u
          : id === 'P214' ? /修改密码验证方式不受支持/u : { code: 'pptx-modify-password-required' };
        rejectEdit(session, { kind: 'presentation.setSlideHidden', slideId: slide.id, hidden: !slide.hidden }, reason);
        assert.equal(session.state().dirty, false);
        assert.deepEqual(session.serialize(), bytes);
        file.main = source.presentationPart;
        file.profile = source.conformance;
        if (id === 'P086') {
          const signatures = source.parts.filter(item => item.contentType.endsWith('digital-signature-xmlsignature+xml'));
          assert.equal(signatures.length, 1);
          file.signature = signatures[0].partPath;
          assert.ok(reachableParts.has(file.signature));
        }
        continue;
      }
      const { namespaces } = ooxmlSchemaProfile(source.conformance);
      file.family = source.conformance === 'strict' ? 'S' : 'T';
      for (const { partPath: part } of source.parts) {
        if (!/\.(xml|rels|vml)$/i.test(part) || !reachableParts.has(part)) continue;
        const body = session.readPart(part);
        const sha = sha256(body);
        file.hosts[part] = sha;
        const key = file.family + sha;
        if (unique.has(key)) continue;
        unique.set(key, { id, part, sha, family: file.family, ...project(part, body, namespaces) });
      }
    } finally {
      session.close();
    }
  }
  assert.deepEqual(files.filter(f => f.status === 'read-only').map(f => f.id),
    ['P086', 'P213', 'P214', 'P215', 'P216', 'P217']);
  assert.equal(files.filter(f => f.family).length, 246);
  record('files', files);
  record('hosts', [...unique.values()]);
  assert.ok(process.argv[4], 'Pass the Open Packaging Conventions schema ZIP');
  verifyParts('declaration-corpus-parts', [directory, fixtures, output, resolve(process.argv[4])]);
  const observations = read('attributes');
  const native = [];
  for (const { id, name, hash } of sources) {
    if (!observations[id]) continue;
    const data = sample(name);
    assert.equal(sha256(data), hash);
    const session = open(name, data);
    try {
      native.push({ id, matches: sourceAttributes(session, observations[id]) });
    } finally {
      session.close();
    }
  }
  record('native', native);
  const keys = native.flatMap(file => file.matches.map(match => JSON.stringify(match.key)));
  assert.equal(keys.length, new Set(keys).size);
  assert.equal(keys.length, read('summary').attributes);
  checked();
});
