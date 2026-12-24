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
import { readFileSync, writeFileSync } from 'node:fs';
import { join, relative, resolve, sep } from 'node:path';
import { test } from 'node:test';
import { documentSamples, installed } from './document-check.mjs';
import { sha256 as hash } from './pptx-external-agent-roundtrip.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { archiveModes, applyWithHistory, writeCopy } from './pptx-checks/support/native-edits.mjs';

assert.ok(process.argv[2], 'Pass the directory containing 必填属性.json');
assert.ok(process.env.MOKREW_OOXML_2026_SCHEMA_DIR, 'Set MOKREW_OOXML_2026_SCHEMA_DIR');
const { fixtures, output, sample } = documentSamples('pptx', 'schema-report');
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime/';
const { createPptxDocumentSession } = await session();
const { inspectPptxRelationshipTargets } = await installed(runtime + 'presentation/schemaReport.js');
const { validatePptxSchema } = await installed(runtime + 'presentation/packageInspection.js');
const { parseOoxmlPackageModel } = await installed('document/dist/opc/ooxml/packageModel.js');
const { readOoxmlArchive, writeOoxmlArchive, readArchiveText, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
const { parseOoxmlXml, serializeOoxmlXml, childOoxmlElements, findOoxmlElements } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { OOXML_NAMESPACE: ns } = await installed('document/dist/opc/ooxml/namespaces.js');
const { processMarkupCompatibility } = await installed('document/dist/opc/ooxml/mce.js');
const { ooxmlSchemaProfile } = await installed('document/dist/opc/ooxml/schemaValidation.js');

function read(file) {
  if (file.startsWith(fixtures + sep)) return sample(relative(fixtures, file));
  assert.ok(file.startsWith(output + sep), file);
  return readFileSync(file);
}

const open = file => createPptxDocumentSession(file, read(file));
function mutate(doc, index = 0) {
  const { id: slideId, hidden } = doc.ast().presentation.slides[index];
  applyWithHistory(doc, { kind: 'presentation.setSlideHidden', slideId, hidden: !hidden });
  assert.equal(doc.ast().presentation.slides[index].hidden, !hidden);
}

async function save(session, label, part, expected, edition = 'ecma-2016') {
  const result = [];
  for (const archiveMode of archiveModes) {
    const delivery = await session.validateSchema({ part, edition, purpose: 'delivery', archiveMode });
    assert.equal(delivery.basis, 'serialized-package');
    assert.equal(delivery.invalidParts, expected, JSON.stringify(delivery.issues));
    assert.equal(delivery.origins.introduced, 0);
    assert.equal(delivery.origins.unclassified, 0);
    const path = join(output, label + '-' + archiveMode + '.pptx');
    const data = writeCopy(session, path, archiveMode);
    assert.equal(delivery.sha256, hash(data));
    const reopened = open(path);
    try {
      const report = await reopened.validateSchema({ part, edition });
      assert.equal(report.invalidParts, expected);
      assert.deepEqual(report.issues, delivery.issues);
      assert.equal(reopened.ast().presentation.slides[0].hidden, session.ast().presentation.slides[0].hidden);
      result.push({ archiveMode, sha256: delivery.sha256, checked: report.checkedParts, invalid: report.invalidParts,
        inherited: report.origins.inherited, verdict: report.verdict, xpath: report.issues[0]?.xpath });
    } finally { reopened.close() }
  }
  return result;
}

{
  const negatives = join(resolve(process.argv[2]), '必填属性.json');
  const cases = JSON.parse(readFileSync(negatives, 'utf8'));
  assert.equal(new Set(cases.map(row => row.name)).size, 115);
  assert.equal(cases.length, 115);
  for (const row of cases) test('DV-02 ' + row.name + ' ' + row.attr, async () => {
    assert.match(row.name, /^Q[0-9]{3}\.pptx$/u);
    const path = join(fixtures, row.source);
    assert.ok(path.startsWith(fixtures + sep), row.source);
    const control = open(path);
    try {
      const valid = await control.validateSchema({ part: row.path });
      assert.equal(valid.invalidParts, 0);
      assert.equal(valid.checkedParts, 1);
    } finally { control.close() }
    const archive = readOoxmlArchive(read(path));
    const xml = parseOoxmlXml(readArchiveText(archive, row.path), row.path);
    const originals = new WeakMap();
    let node = processMarkupCompatibility(xml, ooxmlSchemaProfile(row.profile === 'ES' ? 'strict' : 'transitional').namespaces, {
      ignorePreservation: true, onElement(original, effective) { originals.set(effective, original); },
    });
    for (const step of row.node.slice(1).split('/')) {
      const [, localName, ordinal = 1] = /^(?:\w+:)?(\w+)(?:\[(\d+)\])?$/u.exec(step);
      node = childOoxmlElements(node, undefined, localName)[Number(ordinal) - 1];
      assert.ok(node, step + ' in ' + row.node);
    }
    const original = originals.get(node);
    const rel = row.profile === 'ES' ? ns.strictRelationshipAttributes : ns.relationshipAttributes;
    const wanted = original.attributes.find(a => row.attr === 'r:id'
      ? a.name.namespaceUri === rel && a.name.localName === 'id' : a.name.qualifiedName === row.attr);
    assert.ok(wanted, row.attr + ' in ' + row.node);
    original.attributes.splice(original.attributes.indexOf(wanted), 1);
    writeArchiveText(archive, row.path, serializeOoxmlXml(xml));
    const negativePath = join(output, row.name);
    writeFileSync(negativePath, writeOoxmlArchive(archive));
    if (row.no.error) {
      assert.throws(() => open(negativePath), /relationship Id/u);
      return;
    }
    const session = open(negativePath);
    try {
      const input = await session.validateSchema({ part: row.path, purpose: 'source' });
      assert.equal(input.verdict, 'invalid');
      assert.equal(input.invalidParts, 1);
      assert.ok(input.origins.inherited > 0);
      assert.equal(input.origins.introduced, 0);
      mutate(session);
      const report = await session.validateSchema({ part: row.path });
      assert.equal(report.verdict, 'invalid');
      assert.equal(report.origins.inherited, input.issueCount);
      assert.equal(report.origins.introduced, 0);
      const written = await save(session, row.name.slice(0, -5), row.path, 1);
      writeFileSync(negativePath + '.json', JSON.stringify({ id: row.name, path: row.path, attr: row.attr, written }));
    } finally { session.close() }
  });
}

for (const [id, source] of [
  ['P022', 'comparison-36-opaque-mce-lexicals.pptx'],
  ['P028', 'comparison-38-schema-invalid.pptx'],
  ['P083', 'pptx-36-dispatch-package.pptx'],
  ['P085', 'pptx-38-interleaved-dispatch.pptx'],
  ['P086', 'pptx-39-signed-dispatch-register.pptx'],
  ['P151', 'regressions/parser-source/pptx-36-dangling-slide-target.pptx'],
  ['P152', 'regressions/parser-source/pptx-36-must-understand.pptx'],
  ['P176', 'regressions/relationship-witnesses/pptx-relationships-transitional-core-variant.pptx'],
  ['P178', 'regressions/relationship-witnesses/pptx-relationships-transitional-metadata.pptx'],
  ['P208', 'regressions/xsd-declarations/pptx-v004-relationships-transitional-metadata.pptx'],
]) test('PK-06 ' + id, async () => {
  const path = join(fixtures, source);
  const archive = readOoxmlArchive(read(path));
  const issues = [];
  const links = inspectPptxRelationshipTargets(archive, parseOoxmlPackageModel(archive), undefined, issue => issues.push(issue));
  assert.ok(links.external > 0 && links.internal > 0);
  const [uri] = issues.filter(item => item.code === 'invalid-target-uri');
  assert.deepEqual([uri.sourcePart, uri.relationshipId, uri.target, uri.targetMode],
    ['package/hall/inspection.xml', 'invalidExampleUri', 'https://example.com/a%Q0', 'External']);
  assert.match(uri.xpath, /^\/Relationships\/Relationship\[\d+\]\/@Target$/u);
  assert.equal(issues.filter(item => item.code === 'missing-target').length, id === 'P151' ? 1 : 0);
  if (['P151', 'P152'].includes(id)) {
    assert.throws(() => open(path), /missing|MustUnderstand/u);
    return;
  }
  const session = open(path);
  try {
    const input = await session.validateSchema({ purpose: 'source' });
    assert.deepEqual(input.issues.find(i => i.code === 'invalid-target-uri'), { ...uri, origin: 'inherited' });
    assert.equal(input.verdict, 'invalid');
    if (id === 'P086') return;
    mutate(session);
    const written = await save(session, id, uri.part, 1);
    writeFileSync(join(output, id + '.json'), JSON.stringify({ id, uri, written }));
  } finally { session.close() }
});

test('ST-05 a newly invalid slide cannot inherit another part’s diagnostic', async () => {
  const original = readOoxmlArchive(read(join(fixtures, 'pptx-36-dispatch-package.pptx')));
  const edited = new Map(original);
  const part = 'package/hall/inspection.xml';
  const xml = parseOoxmlXml(readArchiveText(original, part), part);
  const [slide] = childOoxmlElements(xml);
  assert.equal(slide.name.localName, 'sld');
  assert.ok(!slide.attributes.some(a => a.name.qualifiedName === 'show'));
  slide.attributes.push({ name: { prefix: '', namespaceUri: '', qualifiedName: 'show', localName: 'show' }, value: 'bad' });
  writeArchiveText(edited, part, serializeOoxmlXml(xml));
  const report = await validatePptxSchema(edited, {}, undefined, original);
  assert.equal(report.verdict, 'invalid');
  assert.equal(report.origins.inherited, 1);
  assert.equal(report.origins.introduced, 1);
  assert.ok(report.issues.some(i => i.part === part && i.origin === 'introduced'));
  assert.ok(report.omitted.some(item => item.reason === 'non-xml'));
  assert.ok(report.checked.includes(part));
  const unknown = await validatePptxSchema(edited, { part: 'docProps/core.xml' });
  assert.equal(unknown.verdict, 'no-matching-xml-schema');
  assert.equal(unknown.omitted[0].reason, 'no-schema');
  await assert.rejects(validatePptxSchema(edited, { edition: 'other' }), /版本/u);
});

// The ISO annexes are supplied locally, never fetched while opening a document.
const iso = 'iso-2026';
{
  assert.throws(() => ooxmlSchemaProfile('strict', Buffer.from('untrusted')), /checksum/u);
  const first = (root, name) => findOoxmlElements(root, root.name.namespaceUri, name)[0];
  const element = (parent, localName) => {
    const name = { ...parent.name, localName, qualifiedName: parent.name.prefix + ':' + localName };
    return { kind: 'element', name, attributes: [], children: [] };
  };
  function set(node, localName, value) {
    const attr = node.attributes.find(a => a.name.qualifiedName === localName);
    if (attr) attr.value = String(value);
    else node.attributes.push({ name: { prefix: '', namespaceUri: '', localName, qualifiedName: localName }, value: String(value) });
  }
  const add = (parent, name) => {
    const child = element(parent, name);
    parent.children.push(child);
    return child;
  };
  for (const family of ['S', 'T']) {
    const strict = family === 'S';
    const brief = strict ? 'pptx-37-strict-channel-survey.pptx' : 'pptx-01-operations-briefing.pptx';
    const chart = strict ? 'regressions/relationship-witnesses/pptx-relationships-strict-drawings.pptx' : 'comparison-32-e240.pptx';
    const chartPart = strict ? 'ppt/charts/relationship/chart.xml' : 'ppt/charts/chart2.xml';
    const timing = strict ? 'regressions/xsd-presentation-owners/pptx-v004-strict-presentation-owners.pptx'
      : 'pptx-48-timing-contexts-and-transition-gallery.pptx';
    const timingPart = 'ppt/slides/slide' + (strict ? '1' : '5') + '.xml';

    const compare = (label, file, part, edit, invalid, attribute) => test(label + '-' + family, async () => {
      const original = readOoxmlArchive(read(join(fixtures, file)));
      const source = new Map(original);
      const xml = parseOoxmlXml(readArchiveText(original, part), part);
      edit(childOoxmlElements(xml)[0]);
      writeArchiveText(source, part, serializeOoxmlXml(xml));
      const labelCase = label + '-' + family;
      const path = join(output, labelCase + '.pptx');
      writeFileSync(path, writeOoxmlArchive(source));
      const session = open(path);
      try {
        const current = await session.validateSchema({ part, edition: iso });
        assert.equal(current.edition, iso);
        assert.equal(current.schemas[part], part.startsWith('ppt/charts/') ? 'dml-chart.xsd' : 'pml.xsd');
        assert.equal(current.invalidParts, invalid, JSON.stringify(current.issues));
        assert.equal(current.checkedParts, 1);
        if (invalid) assert.ok(current.issues.some(i => (i.detail + i.xpath).includes(attribute)));
        const old = await session.validateSchema({ part });
        assert.equal(old.edition, 'ecma-2016');
        assert.equal(old.schemas[part], current.schemas[part]);
        assert.equal(old.invalidParts, 0, JSON.stringify(old.issues));
        assert.equal(old.checkedParts, 1);
        mutate(session);
        const written = await save(session, labelCase, part, invalid, iso);
        const preserved = readOoxmlArchive(read(join(output, labelCase + '-incremental.pptx')));
        const after = parseOoxmlXml(readArchiveText(preserved, part), part);
        const root = childOoxmlElements(after)[0];
        if (part === 'ppt/slides/slide1.xml') root.attributes = root.attributes.filter(a => a.name.qualifiedName !== 'show');
        assert.equal(serializeOoxmlXml(after), serializeOoxmlXml(xml));
        writeFileSync(path + '.json', JSON.stringify({ labelCase, part, source: file, written }));
      } finally { session.close() }
    });

    for (const lang of [undefined, 'zh-CN']) compare('IS-02-' + (lang ?? 'missing'), brief, 'ppt/presentation.xml', root => {
      const kinsoku = add(root, 'kinsoku');
      set(kinsoku, 'invalStChars', '，');
      set(kinsoku, 'invalEndChars', '（');
      if (lang) set(kinsoku, 'lang', lang);
    }, lang ? 0 : 1, 'lang');
    for (const points of ['AFts', 'M?9']) compare('IS-03-' + (points === 'AFts' ? 'valid' : 'invalid'), timing, timingPart,
      root => set(first(root, 'animMotion'), 'ptsTypes', points), Number(points !== 'AFts'), 'ptsTypes');
    for (const [attribute, value] of [['rot', 30000], ['spcFirstLastPara', 1]]) {
      compare('IS-07-' + attribute, brief, 'ppt/slides/slide1.xml', root => {
        const dml = strict ? 'http://purl.oclc.org/ooxml/drawingml/main' : 'http://schemas.openxmlformats.org/drawingml/2006/main';
        set(findOoxmlElements(root, dml, 'bodyPr')[0], attribute, value);
      }, Number(!strict), attribute);
    }
    for (const field of ['x', 'y', 'w', 'h']) {
      const min = field === 'x' || field === 'y' ? -1 : 0;
      for (const value of [min, min - 0.01, 1, 1.01]) compare('IS-08-' + field + value, chart, chartPart, root => {
        const plot = first(root, 'plotArea');
        const old = childOoxmlElements(plot, plot.name.namespaceUri, 'layout')[0];
        if (old) plot.children.splice(plot.children.indexOf(old), 1);
        const layout = element(plot, 'layout');
        plot.children.unshift(layout);
        set(add(add(layout, 'manualLayout'), field), 'val', value);
      }, Number(value < min || value > 1), field);
    }
    for (const value of [1, 999]) compare('IS-09-' + value, chart, chartPart, root => {
      let settings = first(root, 'printSettings');
      if (!settings) {
        settings = element(root, 'printSettings');
        const index = root.children.findIndex(node => ['userShapes', 'extLst'].includes(node.name?.localName));
        root.children.splice(index === -1 ? root.children.length : index, 0, settings);
      }
      const setup = first(settings, 'pageSetup') ?? add(settings, 'pageSetup');
      set(setup, 'paperSize', value);
    }, Number(value === 999), 'paperSize');
  }
  test('IS-07 P198 theme retains both existing legacy attributes', async () => {
    const source = join(fixtures, 'regressions/xsd-declarations/pptx-v004-10-saved-view-and-guides.pptx');
    const part = 'ppt/theme/theme1.xml';
    const session = open(source);
    try {
      const old = await session.validateSchema({ part });
      assert.equal(old.invalidParts, 0);
      const next = await session.validateSchema({ part, edition: iso });
      assert.equal(next.issueCount, 2);
      for (const field of ['rot', 'spcFirstLastPara']) assert.ok(next.issues.some(i => i.detail.includes(field)));
      mutate(session);
      await save(session, 'IS-07-P198', part, 1, iso);
      const saved = readOoxmlArchive(read(join(output, 'IS-07-P198-full.pptx')));
      assert.deepEqual(saved.get(part), readOoxmlArchive(read(source)).get(part));
    } finally { session.close() }
  });
}

for (const [id, file, counts] of [
  ['P068', 'pptx-21-text-ranges-symbols-and-fields.pptx', [2]],
  ['P069', 'pptx-22-paragraph-properties-and-lists.pptx', [3]],
  ['P092', 'pptx-45-native-text-flow-and-fit.pptx', [19, 24]],
]) test('DR-07 ' + id + ' untouched text, whitespace and paragraph levels survive a sibling edit', async () => {
  const path = join(fixtures, file);
  const doc = open(path);
  try {
    for (const [index, count] of counts.entries()) {
      const { partPath: part } = doc.ast().presentation.slides[index];
      const xml = data => {
        const parent = childOoxmlElements(parseOoxmlXml(Buffer.from(data).toString(), part))[0];
        const bodies = findOoxmlElements(parent, parent.name.namespaceUri, 'txBody');
        assert.ok(bodies.length);
        return bodies.map(node => serializeOoxmlXml({ children: [node] }));
      };
      const before = xml(doc.readPart(part));
      const baseline = await doc.validateSchema({ purpose: 'source', part });
      assert.equal(baseline.issueCount, count);
      assert.ok(baseline.issues.some(issue => issue.detail.includes('space')));
      if (id === 'P069') assert.ok(baseline.issues.some(issue => issue.xpath.endsWith('lvl1pPr[2]')));
      mutate(doc, index);
      assert.deepEqual(xml(doc.readPart(part)), before);
      const after = await doc.validateSchema({ part });
      assert.deepEqual(after.issues.map(i => [i.xpath, i.detail, i.origin]), baseline.issues.map(i => [i.xpath, i.detail, i.origin]));
      assert.equal(after.origins.inherited, count);
      assert.equal(after.origins.introduced, 0);
      await save(doc, id + '-' + index, part, 1);
      for (const mode of archiveModes) {
        const parts = readOoxmlArchive(read(join(output, id + '-' + index + '-' + mode + '.pptx')));
        assert.deepEqual(xml(parts.get(part)), before);
      }
    }
  } finally { doc.close() }
});

for (const [id, file, part, pattern] of [
  ['P028', 'comparison-38-schema-invalid.pptx', 'package/hall/inspection.xml', /not-a-native-preset/u],
  ['P070', 'pptx-23-picture-editing-and-shared-assets.pptx', 'ppt/slides/slide1.xml', /hlinkClick/u],
  ['P073', 'pptx-26-icon-paint-and-shared-vector-resources.pptx', 'ppt/slides/slide1.xml', /hlinkClick/u],
  ['P115', 'pptx-70-large-composite-geometry.pptx', 'ppt/slides/composite160.xml', /attribute 'cy'.*'-1'/u],
]) test('DR-17 ' + id + ' retains all drawings and resources while reporting a local error', async () => {
  const path = join(fixtures, file);
  const before = readOoxmlArchive(read(path));
  const doc = open(path);
  try {
    const current = () => doc.ast().presentation.slides.find(s => s.partPath === part);
    const ids = current().elements.map(shape => [shape.id, shape.type]);
    const { id: slideId, hidden } = current();
    const report = await doc.validateSchema({ part });
    assert.equal(report.invalidParts, 1);
    assert.equal(report.issues.length, 1);
    assert.match(report.issues[0].detail, pattern);
    assert.ok(report.issues[0].xpath.includes('spTree'));
    applyWithHistory(doc, { kind: 'presentation.setSlideHidden', slideId, hidden: !hidden });
    assert.deepEqual(current().elements.map(shape => [shape.id, shape.type]), ids);
    const delivery = await doc.validateSchema({ part, purpose: 'delivery', archiveMode: 'incremental' });
    assert.equal(delivery.origins.inherited, 1);
    assert.equal(delivery.origins.introduced, 0);
    assert.deepEqual(delivery.issues.map(i => [i.xpath, i.detail]), report.issues.map(i => [i.xpath, i.detail]));
    const saved = join(output, id + '-shape-error.pptx');
    const data = writeCopy(doc, saved, 'incremental', part);
    assert.equal(hash(data), delivery.sha256);
    const after = readOoxmlArchive(data);
    assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
    for (const [key, bytes] of before) if (key !== part) assert.deepEqual(after.get(key), bytes, key);
    const reopened = open(saved);
    try {
      const slide = reopened.ast().presentation.slides.find(s => s.partPath === part);
      assert.deepEqual(slide.elements.map(shape => [shape.id, shape.type]), ids);
      assert.equal(slide.hidden, !hidden);
      const cold = await reopened.validateSchema({ part });
      assert.deepEqual(cold.issues, delivery.issues);
      writeFileSync(saved + '.json', JSON.stringify({ id, part, sha256: delivery.sha256, drawings: ids.length,
        unchangedParts: before.size - 1, issue: cold.issues[0] }));
    } finally { reopened.close() }
  } finally { doc.close() }
});

for (const ungroup of [false, true]) {
  test('IS-07 P111 diagram split ' + (ungroup ? 'ungrouped' : 'grouped'), async () => {
    const doc = open(join(fixtures, 'pptx-66-smartart-split-picture-relationships.pptx'));
    const slideId = '256';
    const part = 'ppt/slides/slide1.xml';
    const slide = () => doc.ast().presentation.slides[0];
    try {
      assert.equal((await doc.validateSchema({ part, edition: iso })).invalidParts, 0);
      doc.apply({ kind: 'presentation.splitDiagramShapes', slideId, shapeId: '31' });
      if (ungroup) doc.apply({ kind: 'presentation.ungroupShape', slideId, shapeId: '31' });
      const objects = ungroup ? slide().elements : slide().elements.find(e => e.id === '31').children;
      const shapeId = objects.find(e => e.text === 'Pressure log').id;
      applyWithHistory(doc, { kind: 'presentation.setShapeText', slideId, shapeId,
        paragraphs: [{ runs: [{ text: 'Pressure log confirmed' }] }] });
      const delivery = await doc.validateSchema({ part, edition: iso, purpose: 'delivery' });
      assert.equal(delivery.invalidParts, 1);
      assert.equal(delivery.origins.introduced, delivery.issueCount);
      assert.ok(delivery.issues.every(i => i.detail.includes('spcFirstLastPara')));
      const path = join(output, 'IS-07-P111-' + (ungroup ? 'ungrouped' : 'grouped') + '.pptx');
      writeFileSync(path, doc.serialize());
      assert.equal(hash(read(path)), delivery.sha256);
      const cold = open(path);
      try {
        assert.equal((await cold.validateSchema({ part })).invalidParts, 0);
        const current = await cold.validateSchema({ part, edition: iso });
        assert.equal(current.origins.inherited, delivery.issueCount);
        assert.equal(current.origins.introduced, 0);
        assert.ok(cold.readPart(part).toString().includes('spcFirstLastPara'));
        writeFileSync(path + '.json', JSON.stringify({ part, sha256: delivery.sha256, introduced: delivery.issues }));
      } finally { cold.close() }
    } finally { doc.close() }
  });
}
