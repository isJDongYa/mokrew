import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { createInterface } from 'node:readline';
import { pathToFileURL } from 'node:url';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = (pkg, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', path)).href);
const [
  { readOoxmlArchive },
  { parseOoxmlPackageModel, ooxmlContentTypeForPart },
  { processMarkupCompatibility },
  { prepareOoxmlSchemaXml },
  { decodeOoxmlXmlSource, parseOoxmlXml },
] = await Promise.all([
  load('document', 'opc/opc/package.js'),
  load('document', 'opc/ooxml/packageModel.js'),
  load('document', 'opc/ooxml/mce.js'),
  load('document', 'opc/ooxml/schemaXml.js'),
  load('document', 'opc/ooxml/xmlAst.js'),
]);
const officeFamilies = new Map([
  ['http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument', 'Transitional'],
  ['http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument', 'Strict'],
]);
const namespace = node => node.name.namespaceUri ? '{' + node.name.namespaceUri + '}' + node.name.localName : node.name.localName;
const hash = bytes => createHash('sha256').update(bytes).digest('hex');

function paths(document) {
  const result = new Map();
  function add(parent, prefix) {
    const siblings = new Map();
    for (const node of parent.children ?? []) {
      if (node.kind !== 'element') continue;
      const name = namespace(node);
      const index = (siblings.get(name) ?? 0) + 1;
      siblings.set(name, index);
      const path = prefix + '/' + name + '[' + index + ']';
      result.set(node, path);
      add(node, path);
    }
  }
  add(document, '');
  return result;
}

function graph(file) {
  const bytes = readFileSync(file);
  const archive = readOoxmlArchive(bytes);
  const model = parseOoxmlPackageModel(archive);
  const byParent = new Map(model.relationshipSets.map(set => [set.sourcePart, set]));
  const main = byParent.get('')?.relationships.filter(value =>
    officeFamilies.has(value.type) && value.targetMode === 'Internal' && archive.has(value.resolvedTarget));
  if (main?.length !== 1) throw new Error('Root office-document relationship is missing or ambiguous');
  const [document] = main;
  const reachable = new Set(['[Content_Types].xml']);
  const vmlParts = new Set();
  const queued = [''];
  for (let cursor = 0; cursor < queued.length; cursor++) {
    const relationships = byParent.get(queued[cursor]);
    if (!relationships) continue;
    reachable.add(relationships.relationshipPart);
    for (const target of relationships.relationships) {
      if (target.targetMode !== 'Internal' || !archive.has(target.resolvedTarget)) continue;
      if (target.type === 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing'
        && ooxmlContentTypeForPart(model.contentTypes, target.resolvedTarget)
          === 'application/vnd.openxmlformats-officedocument.vmlDrawing') {
        vmlParts.add(target.resolvedTarget);
      }
      if (reachable.has(target.resolvedTarget)) continue;
      reachable.add(target.resolvedTarget);
      queued.push(target.resolvedTarget);
    }
  }
  return { family: officeFamilies.get(document.type), main: document.resolvedTarget, sha256: hash(bytes),
    signed: Boolean(model.specialParts.signatures.length), reachable: [...reachable].sort(), vmlParts: [...vmlParts].sort() };
}

function effective({ part, base64, supported }) {
  const source = parseOoxmlXml(decodeOoxmlXmlSource(Buffer.from(base64, 'base64')), part);
  const sourcePaths = paths(source);
  const origin = new WeakMap();
  const compatibility = new Set(supported);
  const projection = processMarkupCompatibility(source, compatibility, {
    ignorePreservation: true,
    validateOrder: true,
    onElement(authored, projected) { origin.set(projected, sourcePaths.get(authored)) },
  });
  const mapping = Object.fromEntries([...paths(projection)].map(([node, path]) => [path, origin.get(node)]));
  assert.ok(Object.values(mapping).every(path => typeof path === 'string'));
  return { xml: prepareOoxmlSchemaXml(source, compatibility), mapping };
}

async function bridge() {
  const requests = createInterface({ input: process.stdin, crlfDelay: Infinity });
  for await (const line of requests) {
    let id;
    try {
      const request = JSON.parse(line);
      id = request.id;
      if (request.mode !== 'graph' && request.mode !== 'effective') throw new Error('Unknown XSD bridge mode');
      const value = request.mode === 'graph' ? graph(request.file) : effective(request);
      console.log(JSON.stringify({ id, value }));
    } catch (error) {
      console.log(JSON.stringify({ id, error: error instanceof Error ? error.message : String(error) }));
    }
  }
}

const exactQuery = expected => 'name=' + expected.attribute + ' parent=' + expected.owner + ' path=' + expected.path;

function readAttributeValue(session, request, initial) {
  if (initial.rawNextOffset === undefined && initial.valueNextOffset === undefined) return initial;
  let page = initial;
  let raw = page.raw;
  let value = page.value;
  while (page.rawNextOffset !== undefined || page.valueNextOffset !== undefined) {
    const next = session.inspectPackage({ ...request, sourceRawOffset: page.rawNextOffset ?? page.rawLength,
      sourceValueOffset: page.valueNextOffset ?? page.valueLength });
    assert.equal(next.total, 1, request.query);
    page = next.rows[0].detail;
    assert.equal(page.rawOffset, raw.length, request.query);
    assert.equal(page.valueOffset, value.length, request.query);
    assert.ok(page.raw.length + page.value.length > 0, request.query);
    raw += page.raw;
    value += page.value;
  }
  assert.equal(raw.length, initial.rawLength, request.query);
  assert.equal(value.length, initial.valueLength, request.query);
  return { ...initial, raw, value, rawNextOffset: undefined, valueNextOffset: undefined, truncated: undefined };
}

function readWitness(session, expected, exactPaths) {
  const query = exactPaths ? exactQuery(expected) : 'name=' + expected.attribute + ' parent=' + expected.owner;
  const request = { section: 'source-attributes', part: expected.part, query };
  let offset = 0;
  const records = [];
  while (true) {
    const page = session.inspectPackage({ ...request, offset });
    records.push(...page.rows);
    offset += page.pageSize;
    if (offset >= page.total) break;
  }
  const found = records.filter(({ detail }) => detail.path === expected.path && detail.name === expected.attribute);
  assert.equal(found.length, 1, query);
  if (exactPaths) assert.equal(records.length, 1, 'The native query resolves one authored owner path: ' + query);
  const detail = exactPaths ? readAttributeValue(session, request, found[0].detail) : found[0].detail;
  assert.equal(detail.parent, expected.owner, query);
  assert.equal(detail.value, expected.value, query);
  assert.match(detail.quote, /^["']$/u);
  const source = decodeOoxmlXmlSource(session.readPart(detail.part));
  const lexical = source.slice(detail.position, detail.end);
  assert.ok(lexical.endsWith(detail.quote + detail.raw + detail.quote), query);
  assert.equal(source.slice(0, detail.position).split(/\r\n|[\r\n]/u).length, detail.line, query);
  assert.equal(source.slice(0, detail.position).split(/\r\n|[\r\n]/u).at(-1).length + 1, detail.column, query);
  return { ...detail, lexical };
}

async function verify(sourceRoot, witnessIndex, output, exactPaths) {
  const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
  const index = JSON.parse(readFileSync(witnessIndex, 'utf8'));
  const cold = join(output, 'cold');
  mkdirSync(cold, { recursive: true });
  const verification = [];
  for (const item of index.fixtures) {
    const sourceFile = join(sourceRoot, item.file);
    const bytes = readFileSync(sourceFile);
    assert.equal(hash(bytes), item.sha256);
    const session = createPptxDocumentSession(sourceFile, bytes);
    try {
      const initialSchema = await session.validateSchema({});
      assert.equal(initialSchema.invalidParts, 0, JSON.stringify(initialSchema.issues));
      const before = item.observations.map(witness => readWitness(session, witness, exactPaths));
      const model = session.ast().presentation;
      const unrelated = model.slides.find(slide => !item.observations.some(witness => witness.part === slide.partPath)) ?? model.slides.at(-1);
      assert.ok(unrelated, item.file);
      const change = { kind: 'presentation.setSlideHidden', slideId: unrelated.id, hidden: !unrelated.hidden };
      assert.equal(session.apply(change).changed, true, item.file);
      assert.equal(session.state().legacyFallbackCount, 0, item.file);
      assert.equal(session.ast().presentation.slides.find(slide => slide.id === unrelated.id).hidden, change.hidden);
      assert.deepEqual(item.observations.map(witness => readWitness(session, witness, exactPaths)).map(row => row.value),
        before.map(row => row.value));
      const outputBytes = session.save();
      const sourceParts = readOoxmlArchive(bytes);
      const savedParts = readOoxmlArchive(outputBytes);
      assert.deepEqual([...savedParts.keys()].sort(), [...sourceParts.keys()].sort());
      assert.deepEqual([...sourceParts].filter(([part, data]) => !Buffer.from(data).equals(savedParts.get(part)))
        .map(([part]) => part), [unrelated.partPath], item.file);
      const saved = createPptxDocumentSession(sourceFile, outputBytes);
      try {
        assert.equal(saved.ast().presentation.slides.find(slide => slide.id === unrelated.id).hidden, change.hidden);
        const after = item.observations.map(witness => readWitness(saved, witness, exactPaths));
        const savedSchema = await saved.validateSchema({});
        assert.equal(savedSchema.invalidParts, 0, JSON.stringify(savedSchema.issues));
        for (const [index, record] of before.entries()) {
          for (const property of ['parent', 'name', 'part', 'path', 'raw', 'value', 'quote', 'lexical']) {
            assert.equal(record[property], after[index][property], record.path + '@' + record.name);
          }
        }
        const filename = join(cold, item.file);
        mkdirSync(dirname(filename), { recursive: true });
        writeFileSync(filename, outputBytes);
        verification.push({ file: item.file, sha256: item.sha256, savedSha256: hash(outputBytes),
          change, schemaCounts: [initialSchema.checkedParts, savedSchema.checkedParts],
          witnesses: item.observations.map((witness, i) => ({ key: witness.key, before: before[i], cold: after[i] })) });
      } finally { saved.close() }
    } finally { session.close() }
  }
  writeFileSync(join(output, 'fixture-native-verification.json'), JSON.stringify({
    treeLockSha256: hash(readFileSync(join(tree, 'tree-lock.json'))), fixtures: verification,
    filter: exactPaths ? 'exact authored path' : 'name and owner, with authored path matched among paged results',
    pathsLongerThan512: index.fixtures.flatMap(item => item.observations).filter(witness => exactQuery(witness).length > 512).length,
    longestExactQuery: Math.max(...index.fixtures.flatMap(item => item.observations).map(witness => exactQuery(witness).length)),
  }, null, 2) + '\n');
  console.log('Saved and cold-reopened ' + verification.reduce((sum, file) => sum + file.witnesses.length, 0) + ' source attribute witnesses in ' + verification.length + ' packages.');
}

if (process.argv[2] === 'bridge') await bridge();
else if (process.argv[2] === 'verify' && (process.argv.length === 6 || process.argv.length === 7 && process.argv[6] === '--exact-paths')) {
  await verify(...process.argv.slice(3, 6), process.argv[6] === '--exact-paths');
} else throw new Error('Usage: check-pptx-xsd-declarations.mjs bridge | verify TEST1 WITNESS_INDEX OUTPUT [--exact-paths]');
