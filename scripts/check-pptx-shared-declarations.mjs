// Run after the "index" and "plan" modes of check-pptx-shared-declarations.py.
// Only controlled fixture construction changes XML directly. Every saved edit
// must go through a PPTX AST session, including undo and redo.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1', '__echoink_document_fixtures__/pptx'));
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-shared-declarations');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { validatePptxLexical } = await load('growth.document.pptx/dist/engine/pptxRuntime/presentation/schemaReport.js');
const { readArchiveText, writeArchiveText, readOoxmlArchive, writeOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { childOoxmlElements, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, ooxmlName, ooxmlElement } = await load('document/dist/opc/ooxml/xmlAst.js');
const { prepareOoxmlSchemaXml } = await load('document/dist/opc/ooxml/schemaXml.js');
const { ooxmlSchemaProfile, validateOoxmlSchema } = await load('document/dist/opc/ooxml/schemaValidation.js');
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const read = file => JSON.parse(readFileSync(file, 'utf8'));
const directory = join(output, 'results');
mkdirSync(directory, { recursive: true });
const write = (name, data) => writeFileSync(join(directory, name + '.json'), JSON.stringify(data) + '\n');
const family = item => item.family === 'S' ? 'strict' : 'transitional';
const tag = item => item.name.namespaceUri ? '{' + item.name.namespaceUri + '}' + item.name.localName : item.name.localName;
const root = doc => childOoxmlElements(doc)[0];
const partsOf = plan => [...new Set(plan.witnesses.map(w => w.part))];

function at(doc, item) {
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

function alter(element, [op, key, value]) {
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

function projected(entries, items) {
  const inputs = new Map();
  for (const item of items) {
    if (!inputs.has(item.part)) {
      const { namespaces } = ooxmlSchemaProfile(family(item));
      const xml = parseOoxmlXml(readArchiveText(entries, item.part), item.part);
      inputs.set(item.part, prepareOoxmlSchemaXml(xml, namespaces));
    }
  }
  return inputs;
}

function checkScopes(plan, entries) {
  const records = [];
  const originals = projected(entries, plan.witnesses);
  for (const item of plan.witnesses) {
    const target = [{ path: item.part, contentType: 'application/xml' }];
    const base = originals.get(item.part);
    const report = { id: item.declaration, part: item.part, passed: 0, rejected: 0, mismatches: [] };
    const data = new Map();
    const validate = doc => {
      writeArchiveText(data, item.part, serializeOoxmlXml(doc));
      return validateOoxmlSchema(data, target, family(item), undefined, { validateLexical: validatePptxLexical });
    };
    const doc = parseOoxmlXml(base, item.part);
    const control = validate(doc);
    assert.equal(control.checkedParts, 1);
    assert.equal(control.invalidParts, 0, JSON.stringify(control.issues));
    const node = at(doc, item);
    const attrs = node.attributes;
    const children = node.children;
    const name = node.name;
    for (const [i, probe] of item.probes.entries()) {
      node.attributes = attrs.map(a => ({ ...a }));
      node.children = [...children];
      node.name = name;
      alter(node, probe);
      const actual = validate(doc);
      const [issue] = actual.issues;
      if (!actual.checkedParts || Boolean(actual.invalidParts) === probe[3] || (issue && !issue.xpath)) {
        report.mismatches.push({ i, probe, issue: issue ?? null });
      } else if (probe[3]) report.passed++;
      else {
        report.rejected++;
        report.diagnostic ??= { xpath: issue.xpath, detail: issue.detail.slice(0, 200) };
      }
    }
    records.push(report);
  }
  write(plan.source + '-probes', records);
  assert.deepEqual(records.filter(r => r.mismatches.length), []);
}

function normalizedSlide(xml, part) {
  const doc = parseOoxmlXml(xml, part);
  const current = root(doc);
  current.attributes = current.attributes.filter(item => item.name.qualifiedName !== 'show');
  return serializeOoxmlXml(doc);
}

function apply(doc, action) {
  const previous = doc.ast().presentation;
  const result = doc.apply(action);
  assert.equal(result.changed, true, action.kind);
  const edited = doc.ast().presentation;
  assert.ok(doc.undo());
  assert.deepEqual(doc.ast().presentation, previous);
  assert.ok(doc.redo());
  assert.deepEqual(doc.ast().presentation, edited);
  assert.equal(doc.state().legacyFallbackCount, 0);
  return result;
}

async function saveHidden(bytes, plan, label, modes, verify) {
  const path = join(directory, label + '.pptx');
  const input = readOoxmlArchive(bytes);
  const session = createPptxDocumentSession(path, bytes);
  const parts = partsOf(plan);
  const results = [];
  try {
    const pages = session.ast().presentation.slides;
    const page = pages.find(p => !parts.includes(p.partPath)) ?? pages[0];
    const action = { kind: 'presentation.setSlideHidden', slideId: page.id, hidden: !page.hidden };
    apply(session, action);
    for (const archiveMode of modes) {
      const output = join(directory, label + '-' + archiveMode + '.pptx');
      writeFileSync(output, session.serialize({ archiveMode }));
      const saved = readFileSync(output);
      const archive = readOoxmlArchive(saved);
      const changed = [...input.keys()].filter(part => !Buffer.from(input.get(part)).equals(archive.get(part)));
      assert.deepEqual(changed, [page.partPath]);
      assert.equal(input.size, archive.size);
      if (parts.includes(page.partPath)) assert.equal(normalizedSlide(readArchiveText(archive, page.partPath), page.partPath),
        normalizedSlide(readArchiveText(input, page.partPath), page.partPath));
      const cold = createPptxDocumentSession(output, saved);
      try {
        assert.equal(cold.ast().presentation.slides.find(p => p.id === action.slideId).hidden, action.hidden);
        if (verify) verify(cold, archive);
        const schema = validateOoxmlSchema(archive, parts.map(path => ({ path, contentType: 'application/xml' })),
          family(plan.witnesses[0]), undefined, { validateLexical: validatePptxLexical });
        assert.equal(schema.checkedParts, parts.length);
        assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
        results.push({ file: label + '-' + archiveMode + '.pptx', sha256: sha(saved), changed, action, checked: parts.length });
      } finally { cold.close() }
    }
  } finally { session.close() }
  return results;
}

const files = readdirSync(join(output, 'plans')).filter(name => /^P\d+\.json$/u.test(name)).sort();
assert.ok(files.length);
for (const file of files) {
  const plan = read(join(output, 'plans', file));
  const source = readFileSync(join(fixtures, plan.file.name));
  assert.equal(sha(source), plan.file.sha256, plan.file.name);
  test('Probe ' + plan.source, () => checkScopes(plan, readOoxmlArchive(source)));
  if (plan.members || plan.file.locked) continue;
  test('Preserve ' + plan.source, async () => {
    const saved = await saveHidden(source, plan, plan.source, ['incremental', 'full']);
    write(plan.source + '-preserve', saved);
  });
}

// The input corpus is created before opening a session. Pack independent
// changes into the same fixture when their attributes occupy distinct slots.
function lexicalRounds(plan) {
  const rounds = [];
  for (const item of plan.witnesses) {
    if (item.kind !== 'simpleType' || item.name === 'ST_RelationshipId') continue;
    const values = item.probes.filter(probe => probe[0] === 'field' && probe[1] === item.attribute && probe[3]);
    for (const [n, probe] of values.entries()) {
      const round = rounds[n] ??= [];
      assert.ok(!round.some(change => change.item.part === item.part && change.item.xpath === item.xpath
        && change.item.attribute === item.attribute), item.declaration);
      round.push({ item, probe });
    }
  }
  return rounds;
}

function lexicalFixture(entries, docs, changes) {
  const mutated = new Map(entries);
  const parts = new Map();
  for (const { item, probe } of changes) {
    if (!parts.has(item.part)) parts.set(item.part, parseOoxmlXml(docs.get(item.part), item.part));
    const owner = at(parts.get(item.part), item);
    alter(owner, probe);
  }
  for (const [path, doc] of parts) writeArchiveText(mutated, path, serializeOoxmlXml(doc));
  return writeOoxmlArchive(mutated);
}

for (const file of files) {
  const plan = read(join(output, 'plans', file));
  if (plan.members || plan.file.case) continue;
  const rounds = lexicalRounds(plan);
  if (!rounds.length) continue;
  test('Values ' + plan.source, async () => {
    const source = readFileSync(join(fixtures, plan.file.name));
    assert.equal(sha(source), plan.file.sha256, plan.file.name);
    const entries = readOoxmlArchive(source);
    const inputs = projected(entries, plan.witnesses);
    const records = [];
    const attempt = async (changes, suffix, mode) => {
      const input = lexicalFixture(entries, inputs, changes);
      const label = plan.source + '-values-' + suffix;
      const selected = { witnesses: changes.map(change => change.item) };
      const values = changes.map(({ item, probe }) => [item.declaration, probe[2]]);
      try {
        const [saved] = await saveHidden(input, selected, label, [mode], (_session, data) => {
          const documents = new Map();
          for (const { item, probe } of changes) {
            if (!documents.has(item.part)) documents.set(item.part, parseOoxmlXml(readArchiveText(data, item.part), item.part));
            const owner = at(documents.get(item.part), item);
            const stored = item.attribute ? owner.attributes.find(attr => tag(attr) === item.attribute)?.value ?? null
              : owner.children.map(c => c.value ?? '').join('');
            assert.equal(stored, probe[2], item.declaration);
          }
        });
        records.push({ values, saved });
      } catch (error) {
        if (changes.length > 1) {
          const mid = Math.floor(changes.length / 2);
          await attempt(changes.slice(0, mid), suffix + 'a', mode);
          await attempt(changes.slice(mid), suffix + 'b', mode);
        } else if (changes[0].item.name === 'ST_ShapeID' && changes[0].item.tag.endsWith('}subSp')
            && /p:subSp references a missing local shape/u.test(error.message)) {
          // Schema-valid strings may still be dangling references. These
          // cases count as semantic rejections and never as saved files.
          records.push({ values, rejectedReference: error.message.slice(0, 300) });
        } else records.push({ values, error: error.message.slice(0, 300) });
      }
    };
    for (const [n, changes] of rounds.entries()) {
      await attempt(changes, String(n), n % 2 ? 'full' : 'incremental');
    }
    write(plan.source + '-values', records);
    const errors = records.filter(r => r.error);
    assert.equal(errors.length, 0, JSON.stringify(errors.slice(0, 3)));
  });
}

for (const file of files) {
  const plan = read(join(output, 'plans', file));
  if (plan.members || plan.file.case) continue;
  const guide = plan.witnesses.find(item => item.name === 'ST_Coordinate32' && item.tag.endsWith('}guide'));
  if (!guide) continue;
  test('Grid ' + plan.source, () => {
    const source = readFileSync(join(fixtures, plan.file.name));
    const data = readOoxmlArchive(source);
    const docs = projected(data, [guide]);
    const records = [];
    const checks = [['3in', 2743200], ['-1.5pt', -19050], ['1.2mm', 43200]];
    for (const [pos, emu] of checks) {
      const input = lexicalFixture(data, docs, [{item: guide, probe: ['field', 'pos', pos]}]);
      const label = plan.source + '-grid-' + pos;
      const doc = createPptxDocumentSession(join(directory, label + '.pptx'), input);
      try {
        const initial = doc.ast().presentation.viewProperties.guides;
        assert.equal(initial[0].position, emu);
        const update = width => ({kind: 'presentation.setViewProperties', gridSpacing: {width, height: 27273042316900}});
        for (const bad of [-1, 1.5, 27273042316901]) {
          assert.throws(() => doc.apply(update(bad)), /gridSpacing/u);
        }
        const action = update(0);
        apply(doc, action);
        for (const archiveMode of ['incremental', 'full']) {
          const file = label + '-' + archiveMode + '.pptx';
          const path = join(directory, file);
          writeFileSync(path, doc.serialize({archiveMode}));
          const bytes = readFileSync(path);
          const cold = createPptxDocumentSession(path, bytes);
          try {
            const actual = cold.ast().presentation.viewProperties;
            assert.deepEqual(actual.guides, initial);
            assert.deepEqual(actual.gridSpacing, action.gridSpacing);
            const item = at(parseOoxmlXml(readArchiveText(readOoxmlArchive(bytes), guide.part), guide.part), guide);
            assert.equal(item.attributes.find(a => tag(a) === 'pos').value, pos);
            records.push({file, sha256: sha(bytes), part: guide.part, pos, emu, action});
          } finally { cold.close() }
        }
      } finally { doc.close() }
    }
    const session = createPptxDocumentSession(join(directory, plan.source + '-view.pptx'), source);
    try {
      const before = session.ast().presentation.viewProperties;
      const guides = before.guides.map((item,i) => i ? item : {...item, position: 15875});
      const action = {kind:'presentation.setViewProperties', guides, gridSpacing:{...before.gridSpacing, width: 12700}};
      assert.notEqual(guides[0].position, before.guides[0].position);
      assert.notEqual(action.gridSpacing.width, before.gridSpacing.width);
      apply(session, action);
      for (const archiveMode of ['incremental','full']) {
        const file = plan.source + '-view-' + archiveMode + '.pptx';
        const path = join(directory, file);
        writeFileSync(path,session.serialize({archiveMode}));
        const saved = readFileSync(path);
        const cold = createPptxDocumentSession(path, saved);
        try {
          assert.deepEqual(cold.ast().presentation.viewProperties.guides, guides);
          assert.deepEqual(cold.ast().presentation.viewProperties.gridSpacing, action.gridSpacing);
          records.push({file, sha256:sha(saved), part:guide.part, action});
        } finally { cold.close() }
      }
    } finally { session.close() }
    write(plan.source + '-grid', records);
  });
}

// Locate the actual owner by its non-visual id. A diagram's source data,
// generated view, style and layout can live in separate package parts.
function owningShape(doc, item) {
  let owner;
  let node = root(doc);
  for (const index of item.path) {
    node = childOoxmlElements(node)[index];
    const nv = childOoxmlElements(node).find(e => /^nv(Sp|Pic|GrpSp|CxnSp|GraphicFrame)Pr$/u.test(e.name.localName));
    const props = nv && childOoxmlElements(nv).find(e => e.name.localName === 'cNvPr');
    const id = props?.attributes.find(a => tag(a) === 'id')?.value;
    if (id) owner = id;
  }
  return owner;
}

function directedActions(doc, plan, entries) {
  const parts = partsOf(plan);
  const actions = [];
  const pages = doc.ast().presentation.slides;
  const text = '文稿 & ' + plan.source;
  const seen = new Set();
  const selected = new Map();
  for (const page of pages.filter(page => parts.includes(page.partPath))) {
    const items = plan.witnesses.filter(item => item.part === page.partPath);
    const xml = parseOoxmlXml(projected(entries, items).get(page.partPath), page.partPath);
    selected.set(page.partPath, new Set(items.map(item => owningShape(xml, item))));
  }
  for (const page of pages) {
    for (const shape of page.elements) {
      const target = {slideId: page.id, shapeId: shape.id};
      const addressed = selected.get(page.partPath)?.has(shape.id);
      const add = (part, operation, args) => {
        const key = part + '-' + operation + (part === page.partPath ? '-' + shape.id : '');
        if (seen.has(key)) return;
        seen.add(key);
        actions.push({part, action: {kind: 'presentation.' + operation, ...target, ...args}});
      };
      if (shape.type === 'chart' && parts.includes(shape.partPath)) {
        if (shape.editableData !== false && shape.series.some(s => s.values.some(Number.isFinite))) {
          const series = shape.series.map(({ index, values, xValues, bubbleSizes }) => ({
            index, values: values.map((v,i) => i || !Number.isFinite(v) ? v : v + 1),
            ...(xValues?.length ? {xValues: xValues.map((v,i) => i ? v : v + 1)} : {}),
            ...(bubbleSizes?.length ? {bubbleSizes: bubbleSizes.map((v,i) => i ? v : v + 1)} : {}),
          }));
          add(shape.partPath, 'setChartData', {series});
        }
        add(shape.partPath, 'setChartTitle', {text});
      } else if (shape.type === 'diagram' && Object.values(shape.diagram.parts).some(path => parts.includes(path))) {
        const node = shape.diagram.nodes.find(node => node.editable);
        if (node) add(shape.diagram.parts.data, 'setDiagramNodeText', {nodeId:node.id, text});
      }
      if (!addressed) continue;
      add(page.partPath, 'setShapeTransform', {bounds:{ ...shape.bounds, x: shape.bounds.x + 12700 }});
      if (shape.type === 'shape' && shape.textBody?.paragraphs?.length) {
        add(page.partPath, 'setShapeText', {paragraphs:[{runs:[{text}]}]});
      } else if (shape.type === 'image') {
        add(page.partPath, 'setImageCrop', {crop:{top:1, bottom:2, left:3, right:4}});
      } else if (shape.type === 'table') {
        const cell = shape.rows.flatMap(row => row.cells).find(c => !c.merged);
        if (cell) add(page.partPath, 'setTableCellText', {cellId:cell.id, paragraphs:[{runs:[{text}]}]});
      }
      add(page.partPath, 'setShapeName', {name:text + '-' + shape.id});
    }
  }
  return actions;
}

function targetShape(doc, action) {
  const page = doc.ast().presentation.slides.find(p => p.id === action.slideId);
  const shape = page.elements.find(e => e.id === action.shapeId);
  assert.ok(shape);
  return shape;
}

function verifyAction(doc, action, record) {
  const shape = targetShape(doc, action);
  switch (action.kind) {
    case 'presentation.setChartData':
      for (const edit of action.series) {
        const actual = shape.series.find(s => s.index === edit.index);
        for (const [name,value] of Object.entries(edit)) assert.deepEqual(actual[name], value);
      }
      break;
    case 'presentation.setChartTitle': assert.equal(shape.title, action.text); break;
    case 'presentation.setDiagramNodeText':
      assert.equal(shape.diagram.nodes.find(node => node.id === action.nodeId).text, action.text); break;
    case 'presentation.setShapeTransform':
      if (record.connector) {
        // The connector's endpoints drive the resolved bounds when attached.
        assert.deepEqual([shape.startConnection, shape.endConnection], record.connector.endpoints);
        assert.notDeepEqual(shape.bounds, record.connector.initial);
        record.connector.resolved ??= shape.bounds;
        assert.deepEqual(shape.bounds, record.connector.resolved);
      } else assert.deepEqual(shape.bounds, action.bounds);
      break;
    case 'presentation.setShapeText': assert.equal(shape.text, action.paragraphs[0].runs[0].text); break;
    case 'presentation.setImageCrop': assert.deepEqual(shape.crop, action.crop); break;
    case 'presentation.setShapeName': assert.equal(shape.name, action.name); break;
    case 'presentation.setTableCellText': {
      const cell = shape.rows.flatMap(r => r.cells).find(c => c.id === action.cellId);
      assert.equal(cell.text, action.paragraphs[0].runs[0].text);
      break;
    }
    default: assert.fail(action.kind);
  }
}

for (const file of files) {
  const plan = read(join(output, 'plans', file));
  if (plan.members || plan.file.case) continue;
  test('Directed ' + plan.source, () => {
    const source = readFileSync(join(fixtures, plan.file.name));
    const original = readOoxmlArchive(source);
    const records = [];
    const doc = createPptxDocumentSession(join(directory, plan.source + '-directed.pptx'), source);
    try {
      for (const [index,{part, action}] of directedActions(doc, plan, original).entries()) {
        const record = {part, action, writes: []};
        records.push(record);
        try {
          assert.equal(doc.preflight(action).changed, true);
        } catch (error) {
          record.unavailable = error.message.slice(0, 240);
          continue;
        }
        try {
          const originalShape = targetShape(doc, action);
          if (action.kind === 'presentation.setShapeTransform' && originalShape.startConnection && originalShape.endConnection) {
            record.connector = {endpoints:[originalShape.startConnection,originalShape.endConnection], initial:originalShape.bounds};
          }
          const edited = apply(doc, action);
          verifyAction(doc, action, record);
          // Shared diagram data is split on write. Validate the new target
          // and require the original bytes to survive for the second owner.
          for (const archiveMode of ['incremental', 'full']) {
            const file = plan.source + '-directed-' + index + '-' + archiveMode + '.pptx';
            const path = join(directory, file);
            writeFileSync(path, doc.serialize({archiveMode}));
            const bytes = readFileSync(path);
            const saved = readOoxmlArchive(bytes);
            const changed = [...new Set([...original.keys(), ...saved.keys()])].filter(name =>
              !original.has(name) || !saved.has(name) || !Buffer.from(original.get(name)).equals(saved.get(name)));
            const cold = createPptxDocumentSession(path, bytes);
            try {
              verifyAction(cold, action, record);
              const actualPart = action.kind === 'presentation.setDiagramNodeText'
                ? targetShape(cold, action).diagram.parts.data : part;
              record.actualPart ??= actualPart;
              assert.equal(actualPart, record.actualPart);
              if (actualPart !== part) {
                assert.equal(original.has(actualPart), false);
                assert.equal(changed.includes(part), false);
                const page = cold.ast().presentation.slides.find(p => p.id === action.slideId);
                const rels = page.partPath.replace(/([^/]+)$/u, '_rels/$1.rels');
                const drawing = targetShape(cold, action).diagram.parts.drawing;
                assert.equal(original.has(drawing), false);
                assert.deepEqual(changed.slice().sort(), ['[Content_Types].xml', page.partPath, rels, actualPart, drawing].sort());
                assert.deepEqual(edited.changedParts, changed.slice().sort());
              } else assert.deepEqual(changed.filter(name => !edited.changedParts.includes(name)), []);
              assert.ok(changed.includes(actualPart), actualPart + ' vs ' + changed.join(', '));
              const schema = validateOoxmlSchema(saved, [{path:actualPart, contentType:'application/xml'}],
                family(plan.witnesses[0]), undefined, {validateLexical: validatePptxLexical});
              assert.equal(schema.checkedParts, 1);
              assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
              record.writes.push({file, sha256:sha(bytes), changed});
            } finally { cold.close() }
          }
        } catch (error) {
          record.error = String(error.stack).slice(0, 700);
        } finally {
          if (doc.state().canUndo) doc.undo();
        }
      }
    } finally {
      doc.close();
      write(plan.source + '-directed', records);
    }
    assert.deepEqual(records.filter(r => r.error).map(r => r.error), []);
  });
}

// Exercise native, object-scoped authoring separately from in-place changes.
// A fixture with legal alternate properties is copied through the product's
// shape clipboard. The destination starts with the untouched original as a
// second reference and receives exactly one new top-level drawing at a time.
function transferField(item, element) {
  if (item.kind === 'element' || item.kind === 'attribute') return;
  if (/(?:Id|ID|ModelId|Guid|Relationship|DrawingElement)/u.test(item.name)) return;
  const options = [];
  for (const probe of item.probes) {
    const [operation, key, value, valid] = probe;
    if (!valid || operation !== 'field' || value == null || !value || value === 'invalid') continue;
    // The graphicData URI is the payload discriminator. Replacing it
    // with an arbitrary schema-valid string changes the object's type.
    if (key === 'uri' && item.tag.endsWith('}graphicData')) continue;
    if (key && (key.startsWith('{') || /^(?:id|spid|modelId|cxnId|srcId|destId|idx|count|rowSpan|gridSpan|hMerge|vMerge)$/iu.test(key))) continue;
    if (item.kind === 'simpleType' && key !== item.attribute) continue;
    // Use an interoperable finite value for authoring, including the newer
    // chart position restrictions. Legacy-only inputs remain in the probes.
    if (['INF', '-INF', 'NaN', '1.234E+3', '-1e4'].includes(value)) continue;
    if (item.tag.endsWith('}bodyPr') && ['spcFirstLastPara','rot'].includes(key)) continue;
    if (key === 'val' && /(?:Id|Count|UnsignedInt|Index|Order|AxisId)$/iu.test(item.name)) continue;
    const original = key ? element.attributes.find(a => tag(a) === key)?.value ?? null
      : element.children.map(c => c.value ?? '').join('');
    if (original === value || key === 'invalidWitnessAttribute') continue;
    // Prefer ordinary positive values. Bounds and omissions have dedicated
    // slot-by-slot coverage in the schema and lexical round trips.
    const rank = (original == null ? 4 : 0) + (value.startsWith('-') ? 3 : 0)
      + (value === '0' || value === '0%' ? 2 : 0) + (value.length > 7 ? 1 : 0);
    options.push({item, probe, original, rank});
  }
  return options.sort((a,b) => a.rank - b.rank)[0];
}

function transferPlans(doc, plan, docs) {
  const fields = [];
  const seen = new Set();
  const xml = new Map([...docs].map(([part, body]) => [part, parseOoxmlXml(body, part)]));
  for (const item of plan.witnesses.slice().sort((a,b) => (b.kind === 'simpleType') - (a.kind === 'simpleType'))) {
    const change = transferField(item, at(xml.get(item.part), item));
    if (!change) continue;
    const location = [item.part, item.xpath, change.probe[1]].join('#');
    if (seen.has(location)) continue;
    seen.add(location);
    fields.push(change);
  }
  const pending = new Set(fields);
  const groups = [];
  for (const page of doc.ast().presentation.slides) {
    for (const shape of page.elements) {
      const changes = [];
      for (const field of pending) {
        const {item} = field;
        let matched = item.part === shape.partPath || Object.values(shape.diagram?.parts ?? {}).includes(item.part);
        if (item.part === page.partPath) {
          let node = root(xml.get(item.part));
          for (const [depth,index] of item.path.entries()) {
            node = childOoxmlElements(node)[index];
            const nv = childOoxmlElements(node).find(e => /^nv(Sp|Pic|GrpSp|CxnSp|GraphicFrame)Pr$/u.test(e.name.localName));
            if (!nv || node.name.localName === 'spTree') continue;
            const props = childOoxmlElements(nv).find(e => e.name.localName === 'cNvPr');
            const id = props?.attributes.find(a => tag(a) === 'id')?.value;
            if (id === shape.id) {
              field.depth = depth;
              matched = true;
            }
            break;
          }
        }
        if (!matched) continue;
        pending.delete(field);
        changes.push(field);
      }
      if (changes.length) groups.push({slideId:page.id, page:page.partPath, shapeId:shape.id, changes});
    }
  }
  return groups;
}

function copiedLocations(archive, group, copy, original, changes) {
  const parts = new Map();
  const locations = [];
  for (const {item, probe, depth, original: before} of changes) {
    const [_, key, value] = probe;
    let actual = item.part;
    let path = item.path.slice();
    if (item.part === group.page) {
      const page = parseOoxmlXml(projected(archive, [item]).get(group.page), group.page);
      let parent = root(page);
      for (const index of path.slice(0,depth)) parent = childOoxmlElements(parent)[index];
      path[depth] = childOoxmlElements(parent).findIndex(shape => {
        const nv = childOoxmlElements(shape).find(e => /^nv(Sp|Pic|GrpSp|CxnSp|GraphicFrame)Pr$/u.test(e.name.localName));
        const props = nv && childOoxmlElements(nv).find(e => e.name.localName === 'cNvPr');
        return props?.attributes.find(a => tag(a) === 'id')?.value === copy.id;
      });
      assert.ok(path[depth] >= 0 && path[depth] !== item.path[depth]);
    } else {
      const property = Object.keys(original.diagram?.parts ?? {}).find(k => original.diagram.parts[k] === item.part);
      actual = property ? copy.diagram.parts[property] : copy.partPath;
      assert.ok(actual && actual !== item.part);
    }
    for (const [part,route,expected] of [[item.part,item.path,before],[actual,path,value]]) {
      if (!parts.has(part)) parts.set(part, parseOoxmlXml(projected(archive, [{...item,part}]).get(part), part));
      const target = at(parts.get(part), {...item, path:route});
      const read = key ? target.attributes.find(a => tag(a) === key)?.value ?? null
        : target.children.map(c => c.value ?? '').join('');
      assert.equal(read, expected, item.declaration + '@' + key);
    }
    locations.push({id:item.declaration, part:item.part, target:actual, path, key, before, value});
  }
  return locations;
}

for (const file of files) {
  const plan = read(join(output, 'plans', file));
  if (plan.members || plan.file.case) continue;
  test('Transfer ' + plan.source, () => {
    const source = readFileSync(join(fixtures, plan.file.name));
    const archive = readOoxmlArchive(source);
    const docs = projected(archive, plan.witnesses);
    const records = [];
    const destination = createPptxDocumentSession(join(directory, plan.source + '-transfer.pptx'), source);
    const attempt = (group, changes, suffix) => {
      const input = lexicalFixture(archive, docs, changes);
      const label = plan.source + '-transfer-' + suffix;
      const record = {slideId:group.slideId, shapeId:group.shapeId, ids:changes.map(c => c.item.declaration), writes:[]};
      try {
        const origin = createPptxDocumentSession(join(directory, label + '-source.pptx'), input);
        try {
          const clip = origin.preview({view:'shape-clipboard', slideId:group.slideId, shapeIds:[group.shapeId], includeTiming:false});
          assert.equal(clip.count, 1);
          const {dataBase64} = clip;
          const page = () => destination.ast().presentation.slides.find(page => page.id === group.slideId);
          const oldIds = page().elements.map(shape => shape.id);
          const action = {kind:'presentation.pasteShapes', slideId:group.slideId, dataBase64};
          assert.equal(destination.preflight(action).changed, true);
          apply(destination, action);
          const copies = page().elements.filter(shape => !oldIds.includes(shape.id));
          assert.equal(copies.length, 1);
          record.copyId = copies[0].id;
          for (const archiveMode of ['incremental','full']) {
            const file = label + '-' + archiveMode + '.pptx';
            const path = join(directory, file);
            writeFileSync(path, destination.serialize({archiveMode}));
            const bytes = readFileSync(path);
            const saved = readOoxmlArchive(bytes);
            const cold = createPptxDocumentSession(path, bytes);
            try {
              const shapes = cold.ast().presentation.slides.find(s => s.id === group.slideId).elements;
              const original = shapes.find(s => s.id === group.shapeId);
              const copy = shapes.find(s => s.id === record.copyId);
              assert.ok(copy && original && copy.type === original.type && shapes.length === oldIds.length + 1);
              const fields = copiedLocations(saved, group, copy, original, changes);
              record.fields ??= fields;
              assert.deepEqual(record.fields, fields);
              const targets = [...new Set(fields.flatMap(f => [f.target,f.part]))];
              const validation = validateOoxmlSchema(saved, targets.map(path => ({path,contentType:'application/xml'})),
                family(plan.witnesses[0]), undefined, {validateLexical:validatePptxLexical});
              assert.equal(validation.checkedParts, targets.length);
              assert.equal(validation.invalidParts, 0, JSON.stringify(validation.issues));
              record.writes.push({file, sha256:sha(bytes)});
            } finally { cold.close() }
          }
        } finally { origin.close() }
        records.push(record);
      } catch (error) {
        if (destination.state().canUndo) destination.undo();
        if (changes.length > 1) {
          const split = Math.floor(changes.length / 2);
          attempt(group, changes.slice(0,split), suffix + 'a');
          attempt(group, changes.slice(split), suffix + 'b');
        } else {
          record.error = String(error.stack).slice(0,500);
          records.push(record);
        }
      } finally { if (destination.state().canUndo) destination.undo() }
    };
    try {
      const groups = transferPlans(destination, plan, docs);
      for (const [i,group] of groups.entries()) attempt(group, group.changes, String(i));
    } finally {
      destination.close();
      write(plan.source + '-transfer', records);
    }
    assert.deepEqual(records.filter(r => r.error).map(r => [r.ids,r.error]), []);
  });
}

// A union can share a lexical form across several members. Exercise a
// member only with identifiable values in the real carrier. Both the
// untouched destination and the copied object are independently inspected.
function memberRounds(plan) {
  const rounds = [];
  for (const item of plan.witnesses) {
    const {shapeId,slideId,depth} = item;
    for (let i=0; i<item.values.length; i+=2) {
      const original = item.values[i];
      const next = item.values[(i+1) % item.values.length];
      assert.notEqual(original, next);
      let group = rounds.find(row => row.slideId === slideId && row.shapeId === shapeId && !row.changes.some(c =>
        item.part === c.item.part && item.xpath === c.item.xpath && item.attribute === c.item.attribute));
      if (!group) {
        group = {slideId,shapeId,changes:[]};
        rounds.push(group);
      }
      group.changes.push({item, original, depth, probe:['field', item.attribute, next, true]});
    }
  }
  return rounds;
}

for (const file of files) {
  const plan = read(join(output, 'plans', file));
  if (!plan.members) continue;
  test('Member ' + plan.source, () => {
    const source = readFileSync(join(fixtures, plan.file.name));
    const archive = readOoxmlArchive(source);
    const docs = projected(archive, plan.witnesses);
    const receipts = [];
    for (const [i,group] of memberRounds(plan).entries()) {
      const {slideId,shapeId,changes} = group;
      const label = plan.source + '-members-' + i;
      const alternate = lexicalFixture(archive, docs, changes);
      const control = lexicalFixture(archive, docs, changes.map(({item, original}) =>
        ({item, probe:['field',item.attribute,original]})));
      const origin = createPptxDocumentSession(join(directory,label + '-source.pptx'),alternate);
      try {
        const snapshot = origin.preview({view:'shape-clipboard', slideId, shapeIds:[shapeId], includeTiming:false});
        assert.equal(snapshot.count,1);
        const destination = createPptxDocumentSession(join(directory,label + '-control.pptx'),control);
        try {
          const page = doc => doc.ast().presentation.slides.find(page => page.id === slideId);
          group.page = page(destination).partPath;
          const oldIds = page(destination).elements.map(s => s.id);
          const action = {kind:'presentation.pasteShapes', slideId, dataBase64:snapshot.dataBase64};
          apply(destination,action);
          const inserted = page(destination).elements.filter(s => !oldIds.includes(s.id));
          assert.equal(inserted.length,1);
          const record = {slideId, shapeId, copyId:inserted[0].id, writes:[]};
          for (const archiveMode of ['incremental','full']) {
            const file = label + '-' + archiveMode + '.pptx';
            const path = join(directory,file);
            writeFileSync(path,destination.serialize({archiveMode}));
            const bytes = readFileSync(path);
            const saved = readOoxmlArchive(bytes);
            const cold = createPptxDocumentSession(path,bytes);
            try {
              const target = page(cold).elements.find(s => s.id === record.copyId);
              const original = page(cold).elements.find(s => s.id === shapeId);
              assert.ok(original && target && target.type === original.type);
              const fields = copiedLocations(saved,group,target,original,changes);
              assert.deepEqual(record.fields ??= fields, fields);
              const parts = [...new Set(fields.flatMap(f => [f.part,f.target]))];
              const validation = validateOoxmlSchema(saved,parts.map(path => ({path,contentType:'application/xml'})),
                family(plan.witnesses[0]),undefined,{validateLexical:validatePptxLexical});
              assert.equal(validation.checkedParts,parts.length);
              assert.equal(validation.invalidParts,0,JSON.stringify(validation.issues));
              record.writes.push({file,sha256:sha(bytes)});
            } finally { cold.close() }
          }
          receipts.push(record);
        } finally { destination.close() }
      } finally { origin.close() }
    }
    write(plan.source + '-members',receipts);
  });
}
