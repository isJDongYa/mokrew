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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { installed } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { open, readOoxmlArchive, validateOoxmlSchema } from './pptx-checks/support/declaration-imports.mjs';
import { declarationSamples } from './pptx-checks/support/declaration-samples.mjs';
import { archiveModes, editions, applyWithHistory, rejectEdit, writeCopy } from './pptx-checks/support/native-edits.mjs';

const { validatePptxLexical } = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/schemaReport.js');
const { readArchiveText, writeArchiveText, writeOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { childOoxmlElements, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, ooxmlName, ooxmlElement } =
  await installed('document/dist/opc/ooxml/xmlAst.js');
const { processMarkupCompatibility } = await installed('document/dist/opc/ooxml/mce.js');
const { ooxmlSchemaProfile } = await installed('document/dist/opc/ooxml/schemaValidation.js');
assert.ok(process.env.MOKREW_OOXML_2026_SCHEMA_DIR, 'The lexical cases require both schema editions');
const { fixtures, output, sample, catalog } = declarationSamples('pml-declarations');
const { summary, schema, tests } = catalog('声明与样例');
const cases = [...tests];
for (const spec of catalog('必填属性')) {
  if (['complexType:CT_Extension', 'attributeGroup:AG_TLBuild'].includes(spec.host)) {
    cases.push({ ...spec, id: spec.name.slice(0, -5), name: spec.host, context: spec.node, mutation: 'remove ' + spec.attr });
  }
}
assert.equal(tests.length, 451);
assert.deepEqual(new Set(cases.map(row => row.name)), new Set(Object.keys(summary.ids)));
assert.equal(Object.keys(summary.ids).length, 230);
assert.equal(cases.length, 457);
assert.equal(new Set(cases.map(row => row.id)).size, cases.length);
const counts = { declarations: Object.keys(summary.ids).length, witnesses: 0, saved: 0, locked: 0,
  invalid: 0, constraints: 0, probes: 0, directed: 0, lexical: 0 };
function record(name, data) {
  writeFileSync(join(output, name + '.json'), JSON.stringify(data) + '\n');
}
after(() => {
  record('summary', counts);
  assert.equal(counts.witnesses, cases.length);
  assert.equal(counts.locked, 2);
  assert.equal(counts.lexical, 2);
  assert.equal(counts.saved, 902);
  assert.equal(counts.invalid, 508);
  assert.equal(counts.constraints, 207);
  assert.equal(counts.probes, 2442);
  assert.equal(counts.directed, 70);
});

// A union is checked via the containing attribute, including both legal representations.
function variants(name, strict) {
  const type = schema[name][strict ? 'S' : 'T'];
  const list = type.options.filter(([key]) => key === 'enumeration').map(([, value]) => value);
  if (name === 'simpleType:ST_TransitionEightDirectionType') list.push('l', 'u', 'r', 'd', 'lu', 'ru', 'ld', 'rd');
  if (list.length) return { yes: list, no: ['!!!out-of-domain!!!'] };
  if (type.bases[0] === 'xsd:string') return { yes: ['', '文稿-🙂', ' leading spaces & <符号> '], no: [] };
  if (name === 'simpleType:ST_TLTimeAnimateValueTime') return {
    yes: ['indefinite', '0%', '99.9%', '100%', ...strict ? [] : ['0', '100000']],
    no: ['-1%', '101%', ...strict ? ['0', '100000'] : ['-1', '100001']],
  };
  assert.ok(['xsd:unsignedInt', 'a:ST_PositiveCoordinate32'].includes(type.bases[0]) || name === 'simpleType:ST_TLTime', name);
  const clauses = Object.fromEntries(type.options);
  const min = Number(clauses.minInclusive ?? 0);
  const max = Number(clauses.maxInclusive ?? (Number(clauses.maxExclusive ?? 4294967296) - 1));
  return { yes: [String(min), String(max), ...name === 'simpleType:ST_TLTime' ? ['indefinite'] : []],
    no: [String(min - 1), String(max + 1), '1.5', '!!!out-of-domain!!!'] };
}

function at(doc, path) {
  let node = doc;
  for (const step of path.slice(1).split('/')) {
    const [, name, ordinal = 1] = /^(?:\w+:)?(\w+)(?:\[(\d+)\])?$/u.exec(step);
    node = childOoxmlElements(node, undefined, name)[Number(ordinal) - 1];
    assert.ok(node, step + ' in ' + path);
  }
  return node;
}

function addNotesView(doc) {
  const root = childOoxmlElements(doc)[0];
  const p = (name, ...children) => ooxmlElement(ooxmlName(root.name.prefix, name, root.name.namespaceUri), [], children);
  const a = name => ooxmlElement(ooxmlName('a', name, 'http://purl.oclc.org/ooxml/drawingml/main'),
    ['n', 'd'].map(key => ({ name: ooxmlName('', key, ''), value: '1' })));
  const origin = p('origin');
  for (const key of ['x', 'y']) setOoxmlAttribute(origin, ooxmlName('', key, ''), '0');
  const notes = p('notesViewPr', p('cSldViewPr', p('cViewPr', p('scale', a('sx'), a('sy')), origin)));
  const position = root.children.findIndex(child => ['gridSpacing', 'extLst'].includes(child.name?.localName));
  root.children.splice(position === -1 ? root.children.length : position, 0, notes);
}

function alter(doc, row, value) {
  const node = at(doc, row.context);
  const [action, target] = row.mutation.split(' ');
  const rename = (n, local) => { n.name = ooxmlName(n.name.prefix, local, n.name.namespaceUri) };
  if (action.startsWith('@')) {
    const local = action.slice(1);
    const old = node.attributes.find(prop => prop.name.qualifiedName === local);
    setOoxmlAttribute(node, old?.name ?? ooxmlName('', local, ''), value);
  } else if (action === 'remove') {
    const index = node.attributes.findIndex(a => a.name.qualifiedName === target);
    assert.ok(index >= 0, row.mutation);
    node.attributes.splice(index, 1);
  } else if (action === 'root') rename(node, 'invalidRootAudit');
  else if (action === 'append') node.children.push(ooxmlElement(ooxmlName(node.name.prefix, 'invalidChildAudit', node.name.namespaceUri)));
  else {
    assert.equal(action, 'rename');
    const subject = row.id.startsWith('Y') ? node : childOoxmlElements(node, node.name.namespaceUri, target)[0];
    assert.equal(subject.name.localName, target);
    rename(subject, 'invalidChildAudit');
  }
}

function normalize(xml, part) {
  const doc = parseOoxmlXml(xml, part);
  const root = childOoxmlElements(doc)[0];
  if (root.name.localName === 'sld') root.attributes = root.attributes.filter(attr => attr.name.qualifiedName !== 'show');
  return serializeOoxmlXml(doc);
}

// Rebuild each positive or negative from the same expanded source, so no two
// field mutations can leak into each other.
function sourceCase(row) {
  const family = row.profile === 'ES' ? 'strict' : 'transitional';
  const original = sample(row.source);
  const entries = readOoxmlArchive(original);
  const doc = parseOoxmlXml(readArchiveText(entries, row.path), row.path);
  const effective = processMarkupCompatibility(doc, ooxmlSchemaProfile(family).namespaces, { ignorePreservation: true });
  if (row.id === 'Y18') addNotesView(effective);
  const base = serializeOoxmlXml(effective);
  const target = [{ path: row.path, contentType: 'application/xml' }];
  function probe(mutate, valid, detail) {
    const xml = parseOoxmlXml(base, row.path);
    mutate(xml);
    writeArchiveText(entries, row.path, serializeOoxmlXml(xml));
    const report = validateOoxmlSchema(entries, target, family, undefined, { validateLexical: validatePptxLexical });
    assert.equal(report.checkedParts, 1);
    assert.equal(report.invalidParts, valid ? 0 : 1, JSON.stringify({ detail, issues: report.issues.slice(0, 1) }));
    const issue = report.issues[0];
    if (!valid) {
      assert.equal(issue.part, row.path);
      assert.ok(issue.xpath);
    }
    return issue;
  }
  return { family, original, entries, effective, probe };
}

async function save(entries, row, label, archiveMode) {
  const name = join(output, label + '.pptx');
  const session = open(name, writeOoxmlArchive(entries));
  let saved, slide;
  try {
    const candidates = session.ast().presentation.slides;
    slide = candidates.find(item => item.partPath !== row.path) ?? candidates[0];
    const { id: slideId, hidden } = slide;
    const command = { kind: 'presentation.setSlideHidden', slideId, hidden: !hidden };
    if (row.name === 'complexType:CT_ModifyVerifier') {
      // Protected source fixtures deliberately exercise a locked preview.
      // Neither a refused edit nor a no-op save counts as a round trip.
      rejectEdit(session, command, row.profile === 'ES'
        ? error => error.code === 'pptx-modify-password-required'
        : /修改密码验证方式不受支持/u);
      assert.equal(session.state().dirty, false);
      return { lockedPreview: true };
    }
    applyWithHistory(session, command);
    saved = writeCopy(session, name, archiveMode);
  } finally { session.close() }
  const after = readOoxmlArchive(saved);
  const original = readArchiveText(entries, row.path);
  const written = readArchiveText(after, row.path);
  if (row.path === slide.partPath) assert.equal(normalize(written, row.path), normalize(original, row.path));
  else assert.equal(written, original);
  assert.notEqual(readArchiveText(entries, slide.partPath), readArchiveText(after, slide.partPath));
  const loaded = open(name, saved);
  try {
    assert.equal(loaded.ast().presentation.slides.find(s => s.id === slide.id).hidden, !slide.hidden);
    const report = await loaded.validateSchema({ part: row.path, purpose: 'source' });
    assert.equal(report.checkedParts, 1);
    assert.equal(report.invalidParts, 0, JSON.stringify(report.issues));
  } finally { loaded.close() }
  return { label, archiveMode, sha256: sha(saved), sibling: slide.partPath, xmlSha256: sha(written) };
}

for (const row of cases) {
  const id = summary.ids[row.name];
  test([id, row.profile, row.id, row.name].join(' '), async () => {
    const { family, original, entries, probe } = sourceCase(row);
    const strict = family === 'strict';
    const matrix = row.name.startsWith('simpleType:') ? variants(row.name, strict)
      : { yes: [], no: ['!!!out-of-domain!!!'] };
    const results = { id, case: row.id, family, source: row.source, sourceSha256: sha(original),
      part: row.path, context: row.context, change: row.mutation, accepted: [], rejected: [] };
    probe(() => {}, true, 'original');
    for (const value of matrix.no) {
      const issue = probe(xml => alter(xml, row, value), false, value);
      const result = { value: row.mutation.startsWith('@') ? value : undefined, xpath: issue.xpath, detail: issue.detail };
      if (row.no.stage === 'open') {
        assert.throws(() => open(row.source, writeOoxmlArchive(entries)),
          error => error.message === row.no.message);
        result.rejectedOnOpen = true;
      }
      results.rejected.push(result);
    }
    const values = matrix.yes.length ? matrix.yes : [undefined];
    for (const [n, value] of values.entries()) {
      probe(xml => { if (value !== undefined) alter(xml, row, value) }, true, value);
      const archiveMode = archiveModes[(n + 1) % 2];
      const saved = await save(entries, row, row.id + '-' + n, archiveMode);
      results.accepted.push({ value, ...saved });
    }
    record(row.id, results);
    counts.witnesses++;
    counts.invalid += results.rejected.length;
    for (const item of results.accepted) counts[item.lockedPreview ? 'locked' : 'saved']++;
  });
}

// Directed writes are separate from the scalar witnesses. Generate commands
// through the native editor, never by injecting edits into a serialized file.
for (const [family, input] of [['S', 'pptx-37-strict-channel-survey.pptx'], ['T', 'pptx-01-operations-briefing.pptx']]) {
  test('Directed ' + family + ' PM-101/166/174/175/180/181 print, range and paper', async () => {
    const path = join(fixtures, input);
    const original = sample(input);
    const session = open(path, original);
    const actions = [];
    const model = doc => doc.ast().presentation;
    const values = key => variants('simpleType:ST_' + key, family === 'S').yes;
    async function apply(command, expected, project) {
      applyWithHistory(session, command);
      assert.deepEqual(project(model(session)), expected);
      const archiveMode = archiveModes[(actions.length + 1) % 2];
      const label = 'directed-' + family + '-' + actions.length;
      const file = join(output, label + '.pptx');
      const saved = writeCopy(session, file, archiveMode);
      const reopened = open(file, saved);
      try {
        assert.deepEqual(project(model(reopened)), expected);
        const report = await reopened.validateSchema({ purpose: 'source' });
        assert.equal(report.invalidParts, 0, JSON.stringify(report.issues));
        actions.push({ label, archiveMode, command, sha256: sha(saved), checked: report.checkedParts });
      } finally { reopened.close() }
    }
    try {
      const size = 'presentation.setSlideSize';
      const print = 'presentation.setPrintProperties';
      const show = 'presentation.setShowProperties';
      const count = model(session).slides.length;
      for (const invalid of [
        { kind: size, width: 914399, height: 51206400 }, { kind: size, width: 914400, height: 51206401 },
        { kind: size, width: 914400, height: 51206400, type: 'invalid' },
        { kind: print, printWhat: 'handouts5' }, { kind: print, colorMode: 'rgb' },
        { kind: show, selection: { kind: 'range', start: 2, end: 1 } },
        { kind: show, mode: 'kiosk', restartMilliseconds: -1 },
        { kind: show, mode: 'kiosk', restartMilliseconds: 4294967296 },
        { kind: show, mode: 'browse', showScrollbar: 2 },
      ]) {
        rejectEdit(session, invalid);
      }
      for (const [index, type] of values('SlideSizeType').entries()) {
        const [width, height] = index % 2 ? [914400, 51206400] : [51206400, 914400];
        await apply({ kind: size, width, height, type }, [width, height, type],
          deck => [deck.slideSize.width, deck.slideSize.height, deck.slideSizeType]);
      }
      const colors = values('PrintColorMode');
      for (const [index, printWhat] of values('PrintWhat').entries()) {
        const colorMode = colors[index % colors.length];
        const flip = index % 2 === 0;
        const props = { printWhat, colorMode, frameSlides: flip, printHiddenSlides: flip, scaleToFitPaper: !flip };
        await apply({ kind: print, ...props }, props, deck => deck.printProperties);
      }
      for (const [start, end] of [[1, count], [count, count]]) {
        const selection = { kind: 'range', start, end };
        await apply({ kind: show, selection }, selection, deck => deck.showProperties.selection);
      }
      for (const mode of [{ mode: 'kiosk', restartMilliseconds: 0 }, { mode: 'kiosk', restartMilliseconds: 4294967295 },
        { mode: 'browse', showScrollbar: false }, { mode: 'browse', showScrollbar: true }, { mode: 'present' }]) {
        await apply({ kind: show, ...mode }, mode, deck => {
          const { mode, showScrollbar, restartMilliseconds } = deck.showProperties;
          return { mode, ...(showScrollbar !== undefined ? { showScrollbar } : {}),
            ...(restartMilliseconds !== undefined ? { restartMilliseconds } : {}) };
        });
      }
      const page = model(session).slides[0];
      const pageVisibility = { kind: 'presentation.setSlideMasterShapes', slideId: page.id, showMasterShapes: !page.showMasterShapes };
      await apply(pageVisibility, pageVisibility.showMasterShapes, deck => deck.slides[0].showMasterShapes);
      const pages = model(session).slides;
      const slideIds = [pages.at(-1).id, pages[0].id, pages.at(-1).id];
      const name = 'Audit & 演示';
      const custom = deck => deck.customShows.find(item => item.name === name);
      await apply({ kind: 'presentation.addCustomShow', name, slideIds }, slideIds, deck => custom(deck)?.slideIds);
      const selection = { kind: 'customShow', id: custom(model(session)).id };
      await apply({ kind: show, selection }, selection, deck => deck.showProperties.selection);
      record('directed-' + family, { family, input, sha256: sha(original), actions });
      counts.directed += actions.length;
    } finally { session.close() }
  });
}

// Expand unambiguous particles and scalar restrictions in the existing owner.
// Choice/extension models require hand-authored cases, so they stay outside
// this generic pass. These are XML witnesses, not generated editing commands.
function attributeValues(type, strict) {
  if (schema['simpleType:' + type]) return variants('simpleType:' + type, strict);
  switch (type) {
    case 'a:ST_FixedPercentage': case 'a:ST_PositiveFixedPercentage':
    case 'a:ST_Percentage': case 'a:ST_PositivePercentage': {
      const positive = type.includes('Positive');
      const fixed = type.includes('Fixed');
      const min = positive ? 0 : fixed ? -100000 : -2147483648;
      const max = fixed ? 100000 : 2147483647;
      return {
        yes: [positive ? '0%' : '-100%', '100%', '0.05%', ...strict ? [] : [String(min), String(max)]],
        no: ['invalid', ...positive ? ['-1%'] : [], ...fixed ? ['101%'] : [],
          ...strict ? ['1'] : [String(min - 1), String(max + 1)]],
      };
    }
    case 'xsd:boolean': return { yes: ['0', '1', 'false', 'true'], no: ['yes', '2'] };
    case 'a:ST_ShapeID': return { yes: ['', 'metadata-42', '123'], no: [] };
    case 'a:ST_Coordinate32': return { yes: ['-2147483648', '2147483647', '1in', '-2.75mm'], no: ['-2147483649', '2147483648', '1px'] };
    case 'a:ST_PositiveCoordinate32': return { yes: ['0', '2147483647'], no: ['-1', '2147483648'] };
    case 'a:ST_Angle':
    case 'xsd:int': return { yes: ['-2147483648', '2147483647'], no: ['-2147483649', '2147483648', '2.5'] };
    case 'a:ST_DrawingElementId':
    case 'xsd:unsignedInt': return { yes: ['0', '4294967295'], no: ['-1', '4294967296', '2.5'] };
    case 'xsd:float': return { yes: ['-3.4E+38', '3.4E+38', 'INF', '-INF', 'NaN'], no: ['1.5e', '-4E+', 'NaN1'] };
    case 'xsd:string': case 'xsd:token': return { yes: ['', '  A&B 中文  '], no: [] };
    case 'xsd:dateTime': return { yes: ['2000-02-29T00:00:00Z', '2026-01-01T23:59:59+08:00'], no: ['2001-02-29T00:00:00Z', '2026-02-01'] };
    default: return undefined;
  }
}

for (const row of cases) {
  let decl = schema[row.name][row.profile[1]];
  const group = row.name.startsWith('group:');
  if (decl.groups.length === 1 && decl.groups[0] === 'EG_ExtensionList') {
    decl = { ...decl, groups: [], elements: schema['group:EG_ExtensionList'][row.profile[1]].elements };
  }
  if (!group && ((!row.name.startsWith('complexType:') && !row.name.startsWith('attributeGroup:'))
    || decl.groups.length || decl.bases.length || decl.content.some(kind => !['sequence', 'any'].includes(kind)))) continue;
  if ((!group && decl.elements.length > 2) || row.name === 'complexType:CT_ModifyVerifier') continue;
  const id = summary.ids[row.name];
  test(['Constraints', id, row.id, row.name].join(' '), () => {
    const { family, effective, probe } = sourceCase(row);
    const context = row.id === 'Y18' ? '/p:viewPr/p:notesViewPr'
      : group ? row.context.slice(0, row.context.lastIndexOf('/')) : row.context;
    const witness = { id, case: row.id, name: row.name, family, path: row.path, context, probes: [] };
    function check(label, value, valid, mutate) {
      const issue = probe(xml => mutate(at(xml, context)), valid, { label, value });
      witness.probes.push({ label, value, valid, xpath: issue?.xpath });
    }
    function finish() {
      record('constraints-' + row.id, witness);
      counts.constraints++;
      counts.probes += witness.probes.length;
    }
    check('undeclared-attribute', 'x', false, node => setOoxmlAttribute(node, ooxmlName('', 'unregisteredPmlField', ''), 'x'));
    for (const [key, type, use, defaultValue] of decl.attrs) {
      const set = value => node => {
        const old = node.attributes.find(a => a.name.qualifiedName === key || key === 'r:id' && a.name.localName === 'id'
          && a.name.namespaceUri.endsWith('/relationships'));
        if (key.includes(':')) assert.ok(old, key);
        setOoxmlAttribute(node, old?.name ?? ooxmlName('', key, ''), value);
      };
      check('@' + key, null, use !== 'required', set(undefined));
      if (defaultValue !== null) check('@' + key, defaultValue, true, set(defaultValue));
      if (key === 'r:id') continue;
      const domain = attributeValues(type, family === 'strict');
      assert.ok(domain, row.name + ' @' + key + ' ' + type);
      for (const value of domain.yes) check('@' + key, value, true, set(value));
      for (const value of domain.no) check('@' + key, value, false, set(value));
    }
    if (decl.content.includes('any')) {
      for (const count of [0, 2]) check('any', count, true, node => {
        node.children = Array.from({ length: count }, () => ooxmlElement(ooxmlName('', 'vendor', 'urn:vendor:unknown'),
          [{ name: ooxmlName('', 'xmlns', 'http://www.w3.org/2000/xmlns/'), value: 'urn:vendor:unknown' }]));
      });
    }
    if (group && decl.content.includes('choice')) {
      const alternatives = row.name === 'group:EG_ShowType' ? ['present', 'browse', 'kiosk']
        : row.name === 'group:EG_Background' ? ['bgRef', 'bgPr'] : ['sldAll', 'sldRg', 'custShow'];
      const sourceName = at(effective, row.context).name.localName;
      const option = names => parent => {
        const index = parent.children.findIndex(item => item.name?.localName === sourceName);
        assert.ok(index >= 0);
        const p = key => ooxmlName(parent.name.prefix, key, parent.name.namespaceUri);
        const branch = key => {
          if (key === sourceName) return parent.children[index];
          if (key === 'bgPr') {
            const uri = family === 'strict' ? 'http://purl.oclc.org/ooxml/drawingml/main' : 'http://schemas.openxmlformats.org/drawingml/2006/main';
            return ooxmlElement(p('bgPr'), [], [ooxmlElement(ooxmlName('a', 'noFill', uri), [
              { name: ooxmlName('xmlns', 'a', 'http://www.w3.org/2000/xmlns/'), value: uri },
            ])]);
          }
          const attrs = key === 'sldRg' ? ['st', 'end'] : key === 'custShow' ? ['id'] : [];
          return ooxmlElement(p(key), attrs.map(name => ({ name: ooxmlName('', name, ''), value: '1' })));
        };
        parent.children.splice(index, 1, ...names.map(branch));
      };
      check('no-branch', 0, context.endsWith(':showPr'), option([]));
      for (const name of alternatives) {
        check('one-branch', name, true, option([name]));
        check('two-branches', name, false, option([name, sourceName]));
      }
      finish();
      return;
    }
    const missing = (node, key) => {
      const element = ooxmlElement(ooxmlName(node.name.prefix, key, node.name.namespaceUri));
      if (key === 'progress') element.children.push(ooxmlElement(ooxmlName(node.name.prefix, 'fltVal', node.name.namespaceUri),
        [{ name: ooxmlName('', 'val', ''), value: '0.5' }]));
      if (key === 'custData') {
        // This schema-only probe uses the neighboring tags element's qualified
        // relationship attribute. No artificial relationship is written to disk.
        const tags = node.children.find(child => has(child, 'tags'));
        const id = tags.attributes.find(a => a.name.localName === 'id' && a.name.namespaceUri.endsWith('/relationships'));
        assert.ok(id);
        setOoxmlAttribute(element, ooxmlName('xmlns', id.name.prefix, 'http://www.w3.org/2000/xmlns/'), id.name.namespaceUri);
        setOoxmlAttribute(element, id.name, id.value);
      }
      return element;
    };
    const has = (child, key) => child.kind === 'element' && child.name.localName === key;
    for (const [key, , min, max] of decl.elements) {
      const source = at(effective, context);
      assert.ok(source.children.some(child => has(child, key)) || ['extLst', 'progress', 'custData'].includes(key), key);
      const changeCount = count => node => {
        const idx = node.children.findIndex(child => has(child, key));
        const child = idx === -1 ? missing(node, key) : node.children[idx];
        node.children = node.children.filter(child => !has(child, key));
        const position = idx >= 0 ? idx : key === 'custData' ? 0 : node.children.length;
        node.children.splice(position, 0, ...Array(count).fill(child));
      };
      for (const count of max === 'unbounded' ? [0, 1, 2] : [...new Set([0, 1, Number(max), Number(max) + 1])]) {
        check('count:' + key, count, count >= Number(min) && (max === 'unbounded' || count <= Number(max)), changeCount(count));
      }
    }
    if (decl.elements.length === 2) {
      check('reversed-sequence', 2, false, node => {
        const ordered = decl.elements.map(([name]) => node.children.find(child => has(child, name))
          ?? missing(node, name));
        node.children = ordered.reverse();
      });
    }
    finish();
  });
}

for (const row of cases.filter(item => item.name === 'complexType:CT_TLAnimVariantFloatVal')) {
  test('Lexical PM-112 ' + row.id + ' diagnoses a missing exponent in the active timing tree', async () => {
    const { entries, effective } = sourceCase(row);
    const target = at(effective, row.context);
    setOoxmlAttribute(target, ooxmlName('', 'val', ''), '1.5e');
    writeArchiveText(entries, row.path, serializeOoxmlXml(effective));
    mkdirSync(join(output, 'negative'), { recursive: true });
    const path = join(output, 'negative', 'lexical-' + row.id + '.pptx');
    const bytes = writeOoxmlArchive(entries);
    writeFileSync(path, bytes);
    const session = open(path, readFileSync(path));
    const results = [];
    try {
      for (const edition of editions) {
        const report = await session.validateSchema({ purpose: 'source', edition, part: row.path });
        assert.equal(report.invalidParts, 1);
        assert.equal(report.issues.length, 1);
        const [issue] = report.issues;
        assert.equal(issue.origin, 'inherited');
        assert.match(issue.detail, /xsd:float/u);
        assert.match(issue.xpath, /fltVal\[1\]\/@val$/u);
        results.push({ edition, issue });
      }
    } finally { session.close() }
    record('lexical-' + row.id, results);
    counts.lexical++;
  });
}
