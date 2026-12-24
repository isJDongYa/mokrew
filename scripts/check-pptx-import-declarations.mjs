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
// Import slide dependencies with deliberately different, schema-bound donor fields.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { extname, join, resolve } from 'node:path';
import { test } from 'node:test';
import { installed } from './document-check.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { open, readOoxmlArchive } from './pptx-checks/support/declaration-imports.mjs';
import { declarationSamples } from './pptx-checks/support/declaration-samples.mjs';
import { applyWithHistory, archiveModes, rejectEdit, validateParts, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

const { readArchiveText } = await installed('document/dist/opc/opc/package.js');
const { childOoxmlElements, parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { directory, output, fixtures, sample, catalog } = declarationSamples('import-declarations');
assert.ok(process.argv[3], 'Pass the reference directory with the shared declaration and import reports');
const references = {};
for (const name of ['standard-imports.json', 'standard-shared.json']) {
  const path = resolve(process.argv[3], name);
  references[path] = sha256(readFileSync(path));
}
function record(name, data) {
  writeFileSync(join(output, name + '.json'), JSON.stringify(data) + '\n');
}
record('references', references);
catalog('规范条款与值域');
const independent = mode => verifyParts('import-parts', [mode, directory, fixtures, output]);
independent('plan');
const plans = JSON.parse(readFileSync(join(output, 'plans.json'), 'utf8'));
assert.equal(plans.length, 53);

function select(hosts, ast) {
  const slides = ast.presentation.slides;
  const parts = new Set(slides.map(s=>s.partPath));
  const links = new Map(ast.source.relationshipSets.map(s=>[s.sourcePart,s.relationships]));
  const needed = new Set(hosts);
  const selected = [];
  for (const [i,{partPath}] of slides.entries()) {
    const reachable = new Set([partPath]);
    for (const source of reachable) for (const rel of links.get(source) ?? []) {
      // A presentation owns only one notes master. The destination's
      // existing master is reused by the product, not copied from the donor.
      if (rel.type.endsWith('/notesMaster') && ast.presentation.notesMasters.length) continue;
      const dest = rel.resolvedTarget?.replace(/[?#].*$/u,'');
      if (rel.targetMode==='Internal' && dest && !parts.has(dest)) reachable.add(dest);
    }
    if ([...needed].some(target=>reachable.has(target))) {
      selected.push(i+1);
      for (const part of reachable) needed.delete(part);
    }
    if (!needed.size) break;
  }
  return {selected,unreachable:[...needed]};
}

function fields(entries, rows, targets, incoming = false) {
  const documents = new Map();
  const qname = n => n.name.namespaceUri ? '{' + n.name.namespaceUri + '}' + n.name.localName : n.name.localName;
  for (const { part, changes } of rows) {
    const name = targets?.[part] ?? part;
    if (!documents.has(name)) {
      const document = parseOoxmlXml(readArchiveText(entries, name), name);
      documents.set(name, childOoxmlElements(document)[0]);
    }
    for (const edit of changes) {
      let node = documents.get(name);
      for (const index of edit.route) node = childOoxmlElements(node)[index];
      const actual = edit.attribute === '#child' ? childOoxmlElements(node).map(qname)
        : edit.attribute ? node.attributes.find(a => qname(a) === edit.attribute)?.value ?? null
        : node.children.map(n => n.value ?? '').join('');
      assert.deepEqual(actual, incoming ? edit.after : edit.before, name + ' ' + edit.attribute);
    }
  }
}

function importedParts(edit, sources) {
  const targets = {};
  for (const part of sources) {
    const ext = extname(part);
    const stem = part.slice(0, -ext.length) + '-import';
    const copies = edit.parts.filter(({ partPath: n }) =>
      n.startsWith(stem) && n.endsWith(ext) && /^\d+$/u.test(n.slice(stem.length, -ext.length)));
    assert.equal(copies.length, 1, part);
    targets[part] = copies[0].partPath;
  }
  return targets;
}

const completed = new Set();
for (const plan of plans) {
  test(plan.id + ' imports typed dependencies and preserves the receiving originals', async () => {
    const original = sample(plan.original.name);
    const donor = readFileSync(join(output, plan.donor));
    assert.equal(sha256(original), plan.original.sha256);
    assert.equal(sha256(donor), plan.hash);
    const entries = readOoxmlArchive(original);
    fields(entries, plan.fields);
    fields(readOoxmlArchive(donor), plan.fields, undefined, true);
    const hosts = new Set(plan.fields.map(row => row.part));
    const source = open(join(output, plan.donor), donor);
    let selection;
    try { selection = select(hosts, source.ast()) }
    finally { source.close() }
    const { selected, unreachable } = selection;
    assert.deepEqual(unreachable, []);
    const doc = open(join(fixtures, plan.original.name), original);
    try {
      const position = doc.ast().presentation.slides.length;
      const command = { kind: 'presentation.importSlides', theme: 'source', position, slideNumbers: selected };
      assert.deepEqual(command, plan.expected.command);
      if (plan.conflict) {
        const bytes = readFileSync(join(output, plan.conflict.file));
        assert.equal(sha256(bytes), plan.conflict.hash);
        rejectEdit(doc, { ...command, dataBase64: bytes.toString('base64') }, /自定义 XML 数据项 ID 冲突/u);
        assert.deepEqual(Buffer.from(doc.serialize()), original);
      }
      applyWithHistory(doc, { ...command, dataBase64: donor.toString('base64') });
      const edit = doc.ast().structuralEdits.at(-1);
      assert.equal(edit.kind, command.kind);
      const targets = importedParts(edit, hosts);
      assert.deepEqual(targets, plan.expected.targets);
      const identify = ast => ast.presentation.slides.slice(position).map(s => [s.id, s.partPath]);
      const imported = identify(doc.ast());
      assert.equal(imported.length, selected.length);
      assert.deepEqual(imported, plan.expected.imported);
      const writes = [];
      for (const archiveMode of archiveModes) {
        const file = plan.id + '-' + archiveMode + '.pptx';
        const path = join(output, file);
        const bytes = writeCopy(doc, path, archiveMode);
        const archive = readOoxmlArchive(bytes);
        const cold = open(path, bytes);
        try {
          assert.deepEqual(identify(cold.ast()), imported);
          if (plan.conflict) {
            const seen = cold.ast().presentation.package.customXml.filter(item => item.itemId);
            assert.equal(seen.length, 2);
            assert.deepEqual(new Set(seen.map(item => item.itemId)), new Set([plan.conflict.previous, plan.conflict.new]));
            assert.ok(seen.find(item => item.itemId === plan.conflict.new).propertiesPart.includes('-import'));
          }
          assert.deepEqual(select(Object.values(targets), cold.ast()).unreachable, []);
          for (const part of hosts) assert.deepEqual(archive.get(part), entries.get(part), part);
          fields(archive, plan.fields);
          fields(archive, plan.fields, targets, true);
          const validation = await validateParts(cold, ...hosts, ...Object.values(targets));
          writes.push({ file, archiveMode, sha256: sha256(bytes), validation });
        } finally { cold.close() }
      }
      record(plan.id, { command, imported, targets, unreachable, writes, conflictRefused: Boolean(plan.conflict) });
      completed.add(plan.id);
    } finally { doc.close() }
  });
}

test('Independent typed fields, relationships and list domains after importing', () => {
  assert.equal(completed.size, plans.length);
  independent('verify');
});
