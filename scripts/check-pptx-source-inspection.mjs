import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const runtime = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const design = resolve(process.argv[3] ?? '../design');
const artifacts = resolve(process.argv[4] ?? 'dist/test-results/pptx-source-inspection');
const load = (name, path) => import(pathToFileURL(join(runtime, 'node_modules/@mokrew', name, 'dist', path)));
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { OOXML_NAMESPACE: ns } = await load('document', 'opc/ooxml/namespaces.js');
const { decodeOoxmlXmlSource } = await load('document', 'opc/ooxml/xmlAst.js');
const source = 'comparison-36-opaque-mce-lexicals.pptx';
const strict = 'pptx-37-strict-channel-survey.pptx';
const embedded = 'pptx-06-embedded-pictures-and-links.pptx';
const slidePart = 'package/hall/inspection.xml';
const strictSlide = 'ppt/slides/slide1.xml';
const p = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const q = 'urn:echoink:fixture:transfer';
const relation = 'http://schemas.openxmlformats.org/package/2006/relationships';
const types = 'http://schemas.openxmlformats.org/package/2006/content-types';
const strictNamespace = ns.strictPresentationml;
const mc = ns.markupCompatibility;
const clark = (namespace, name) => '{' + namespace + '}' + name;
const fresh = (name, bytes = readFileSync(join(fixtures, name))) => createPptxDocumentSession(name, bytes);
const nodeQuery = (session, part, query, offset) => session.inspectPackage({ section: 'source-elements', part, query, offset });
const attributeQuery = (session, part, query, offset) => session.inspectPackage({ section: 'source-attributes', part, query, offset });

function checkPosition(session, { detail }, expected) {
  const text = decodeOoxmlXmlSource(session.readPart(detail.part));
  assert.equal(text.slice(detail.position, detail.end), expected);
  const lines = text.slice(0, detail.position).split(/\r\n|[\r\n]/u);
  assert.equal(detail.line, lines.length);
  assert.equal(detail.column, lines.at(-1).length + 1);
}

function report(name, bytes) {
  mkdirSync(artifacts, { recursive: true });
  writeFileSync(join(artifacts, name), bytes);
}

test('native table text preserves surrounding spaces in a schema-valid DrawingML run', async () => {
  const current = fresh(embedded);
  const text = ' Valve ';
  try {
    const before = await current.validateSchema({});
    assert.equal(before.invalidParts, 0, JSON.stringify(before.issues));
    const page = current.ast().presentation.slides[0];
    assert.equal(current.apply({ kind: 'presentation.addTable', slideId: page.id,
      bounds: { x: 1828800, y: 1234440, width: 4000001, height: 2606041 }, rows: 1, columns: 1,
      cells: [[text]] }).changed, true);
    assert.equal(current.state().legacyFallbackCount, 0);
    const saved = current.save();
    const reopened = fresh(embedded, saved);
    try {
      const schema = await reopened.validateSchema({});
      assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
      const table = reopened.ast().presentation.slides[0].elements.find(shape => shape.type === 'table');
      assert.equal(table.rows[0].cells[0].text, text);
      assert.match(decodeOoxmlXmlSource(reopened.readPart(page.partPath)), /<a:t> Valve <\/a:t>/u);
      report('pptx-06-native-table-space-reopened.pptx', saved);
    } finally { reopened.close() }
  } finally { current.close() }
});

test('PPTX-V003 indexes each reachable normative source declaration by clause, component, and QName', () => {
  const [header, ...table] = readFileSync(join(design, 'pptx-xsd-coverage.tsv'), 'utf8').trimEnd().split('\n');
  const columns = header.split('\t');
  const rows = table.map(line => Object.fromEntries(line.split('\t').map((value, index) => [columns[index], value])));
  assert.equal(rows.length, 7289);
  for (const row of rows) {
    assert.ok(row.clause && row.line > 0 && row.context && row.component && row.reachable_from && row.expected, row.xml);
    assert.equal(row.query, 'name=' + (row.namespace ? clark(row.namespace, row.local) : row.local), row.xml);
  }
  const expected = new Map([['Strict', '1 A.3'], ['Transitional', '4 A.4']]);
  for (const [profile, clause] of expected) {
    assert.ok(rows.some(row => row.profile === profile && row.clause === clause && row.schema === 'pml.xsd'
      && row.kind === 'element' && row.probe === 'strict-root' && row.component === 'p:sld'));
  }
  assert.ok(rows.some(row => row.profile === 'OPC' && row.clause === '2 C.5' && row.probe === 'opc-relationship-type'));
  assert.ok(rows.some(row => row.profile === 'Transitional' && row.clause === '4 A.7.5'));
});

test('PPTX-V004 source records expose scoped strict, Transitional, and OPC attributes through save/reopen', () => {
  const original = fresh(source);
  try {
    const alternates = nodeQuery(original, slidePart, 'name=' + clark(mc, 'Fallback'));
    assert.equal(alternates.total, 1);
    const fallback = alternates.rows[0].detail;
    const node = attributeQuery(original, slidePart, 'name=' + clark(q, 'stamp')).rows[0];
    assert.equal(node.detail.parent, clark(q, 'receipt'));
    assert.ok(node.detail.path.startsWith(fallback.path + '/'), node.detail.path);
    assert.equal(node.detail.value, 'A');
    assert.equal(node.detail.raw, '&#x41;');
    assert.equal(node.detail.quote, "'");
    checkPosition(original, node, "q:stamp = '&#x41;'");
    const local = attributeQuery(original, slidePart, 'name=label parent=' + clark(q, 'receipt')).rows[0];
    assert.equal(local.detail.value, 'Inspection & custody');
    checkPosition(original, local, "label='Inspection &amp; custody'");
    const other = attributeQuery(original, slidePart, 'name={urn:echoink:fixture:unknown}stamp').rows[0];
    assert.equal(other.detail.value, 'U9');
    assert.notEqual(other.detail.path, node.detail.path);

    assert.equal(nodeQuery(original, slidePart, 'name=' + clark(p, 'sld')).total, 1);
    assert.equal(nodeQuery(original, slidePart, 'name=' + clark(strictNamespace, 'sld')).total, 0);
    const repeated = nodeQuery(original, slidePart, 'name=' + clark(p, 'sp'));
    assert.ok(repeated.total > 3);
    assert.equal(new Set(repeated.rows.map(record => record.detail.path)).size, repeated.rows.length);
    assert.equal(nodeQuery(original, slidePart, 'path=' + repeated.rows[1].detail.path).total, 1);
    const firstPage = attributeQuery(original, slidePart);
    const secondPage = attributeQuery(original, slidePart, '', firstPage.pageSize);
    assert.ok(firstPage.total > firstPage.pageSize);
    assert.equal(firstPage.total, secondPage.total);
    assert.notEqual(firstPage.rows[0].detail.position, secondPage.rows[0].detail.position);

    const overrides = attributeQuery(original, '[Content_Types].xml', 'name=PartName parent=' + clark(types, 'Override') + ' ' + slidePart);
    assert.ok(overrides.rows.some(row => row.detail.value === '/' + slidePart));
    const relationFile = 'package/_rels/dispatch.xml.rels';
    const targets = attributeQuery(original, relationFile, 'name=Target parent=' + clark(relation, 'Relationship'));
    assert.ok(targets.rows.some(row => row.detail.value.includes('inspection.xml')));
    const declaredType = attributeQuery(original, relationFile, 'name=Type parent=' + clark(relation, 'Relationship') + ' /slide');
    assert.ok(declaredType.rows.some(row => row.detail.value.endsWith('/slide')));
    const imageRelationships = attributeQuery(original, slidePart, 'name=' + clark(ns.relationshipAttributes, 'embed'));
    assert.ok(imageRelationships.total > 0);
    assert.ok(imageRelationships.rows.some(row => row.detail.parent.endsWith('}blip')));
    assert.equal(original.apply({ kind: 'presentation.replaceText', slideId: '256', search: 'Dock transfer inspection',
      replacement: 'Dock transfer inspection with a confirmed native source' }).changed, true);
    assert.equal(original.state().legacyFallbackCount, 0);
    const saved = original.save();
    report('pptx-36-source-attributes-reopened.pptx', saved);
    const reopened = fresh(source, saved);
    try {
      const anchor = attributeQuery(reopened, slidePart, 'name=' + clark(q, 'stamp')).rows[0];
      assert.equal(anchor.detail.path, node.detail.path);
      assert.notEqual(anchor.detail.position, node.detail.position);
      checkPosition(reopened, anchor, "q:stamp = '&#x41;'");
      assert.match(reopened.preview().presentation.slides[0].elements.find(element => element.id === '2').text, /confirmed native source/u);
      assert.deepEqual(reopened.readPart(relationFile), original.readPart(relationFile));
    } finally { reopened.close() }
  } finally { original.close() }

  const strictFile = fresh(strict);
  try {
    const root = nodeQuery(strictFile, strictSlide, 'name=' + clark(strictNamespace, 'sld'));
    assert.equal(root.total, 1);
    const size = attributeQuery(strictFile, 'ppt/presentation.xml', 'name=cx parent=' + clark(strictNamespace, 'sldSz')).rows[0];
    assert.ok(Number(size.detail.value) > 1_000_000);
    const order = attributeQuery(strictFile, 'ppt/presentation.xml', 'name=id parent=' + clark(strictNamespace, 'sldId')).rows[0];
    assert.equal(order.detail.value, strictFile.ast().presentation.slides[0].id);
    assert.equal(strictFile.apply({ kind: 'presentation.setSlideHidden', slideId: order.detail.value, hidden: true }).changed, true);
    assert.equal(strictFile.apply({ kind: 'presentation.setSlideBackground', slideId: order.detail.value, background: { color: '#B9D4E3' } }).changed, true);
    const saved = strictFile.save();
    const reopened = fresh(strict, saved);
    try {
      const shown = attributeQuery(reopened, strictSlide, 'name=show parent=' + clark(strictNamespace, 'sld')).rows[0];
      assert.equal(shown.detail.value, '0');
      assert.equal(reopened.preview().presentation.slides[0].hidden, true);
      const swatch = attributeQuery(reopened, strictSlide, 'name=val parent=' + clark(ns.strictDrawingml, 'srgbClr') + ' B9D4E3').rows[0];
      checkPosition(reopened, swatch, 'val="B9D4E3"');
    } finally { reopened.close() }
  } finally { strictFile.close() }
});

test('MS-PPTX Appendix A declarations locate modern comment and caption XML after native edits', () => {
  const [header, ...lines] = readFileSync(join(design, 'pptx-extension-schema-coverage.tsv'), 'utf8').trimEnd().split('\n');
  const columns = header.split('\t');
  const rows = lines.map(line => Object.fromEntries(line.split('\t').map((value, index) => [columns[index], value])));
  assert.equal(new Set(rows.map(row => row.clause)).size, 20);
  assert.deepEqual(Object.fromEntries(Map.groupBy(rows, row => row.kind).entries().map(([key, declarations]) => [key, declarations.length])),
    { element: 205, attribute: 137, any: 9 });
  const p188 = 'http://schemas.microsoft.com/office/powerpoint/2018/8/main';
  const review = 'pptx-52-native-review-anchors.pptx';
  const part = 'ppt/comments/thread2.xml';
  const reviewSession = fresh(review);
  try {
    const reply = rows.find(row => row.clause === '5.14' && row.local === 'reply' && row.kind === 'element');
    assert.equal(reply.query, 'name=' + clark(p188, 'reply'));
    assert.equal(nodeQuery(reviewSession, part, reply.query).total, 1);
    const slide = reviewSession.ast().presentation.slides[1];
    const originalThread = slide.modernComments[0];
    assert.equal(reviewSession.apply({ kind: 'presentation.replyModernComment', slideId: slide.id, commentId: originalThread.id,
      text: 'The source address matches the native reply.',
      authorName: 'Maris Crane', authorInitials: 'MC', authorUserId: 'maris-crane', authorProviderId: 'fictional-local',
      createdAt: '2026-03-19T05:20:00Z' }).changed, true);
    assert.equal(reviewSession.state().legacyFallbackCount, 0);
    const bytes = reviewSession.save();
    const reopened = fresh(review, bytes);
    try {
      const source = nodeQuery(reopened, part, reply.query);
      assert.equal(source.total, 2);
      assert.match(source.rows[1].detail.path, /reply\[2\]$/u);
      const recorded = reopened.preview().presentation.slides[1].modernComments[0];
      assert.equal(recorded.replies[1].text, 'The source address matches the native reply.');
      const id = attributeQuery(reopened, part, 'name=authorId parent=' + clark(p188, 'reply')).rows[1];
      assert.equal(id.detail.value, recorded.replies[1].authorId);
    } finally { reopened.close(); }
  } finally { reviewSession.close(); }

  const p173 = 'http://schemas.microsoft.com/office/powerpoint/2017/3/main';
  const subtitle = 'pptx-55-audio-video-captions.pptx';
  const subtitleSession = fresh(subtitle);
  try {
    const track = rows.find(row => row.clause === '5.12' && row.local === 'track' && row.kind === 'element');
    assert.equal(track.query, 'name=' + clark(p173, 'track'));
    const before = nodeQuery(subtitleSession, strictSlide, track.query).rows[0];
    assert.ok(before.detail.path.includes('tracksInfo'));
    const pathFilter = 'path=' + before.detail.path;
    const language = 'name=lang parent=' + clark(p173, 'track') + ' ' + pathFilter;
    assert.ok(pathFilter.length > 512);
    assert.equal(nodeQuery(subtitleSession, strictSlide, pathFilter).total, 1);
    const lang = attributeQuery(subtitleSession, strictSlide, language).rows[0];
    checkPosition(subtitleSession, lang, 'lang="zh-CN"');
    const slide = subtitleSession.ast().presentation.slides[0];
    assert.equal(subtitleSession.apply({ kind: 'presentation.setSlideBackground', slideId: slide.id, background: { color: '#B9D4E3' } }).changed, true);
    assert.equal(subtitleSession.state().legacyFallbackCount, 0);
    const reopened = fresh(subtitle, subtitleSession.save());
    try {
      assert.equal(reopened.preview().presentation.slides[0].background.fill.color, '#B9D4E3');
      const after = nodeQuery(reopened, strictSlide, pathFilter).rows[0];
      assert.equal(after.detail.path, before.detail.path);
      checkPosition(reopened, attributeQuery(reopened, strictSlide, language).rows[0], 'lang="zh-CN"');
    } finally { reopened.close(); }
  } finally { subtitleSession.close(); }
});
