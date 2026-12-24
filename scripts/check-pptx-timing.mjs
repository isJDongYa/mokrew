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
import { tree } from './document-check.mjs';
import { timingReader } from './pptx-timing-inspection.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { after, test } from 'node:test';
import { timingClauses } from './pptx-timing-cases.mjs';

const name = 'pptx-48-timing-contexts-and-transition-gallery.pptx';
const source = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx', name);
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-timing');
const modulePath = path => pathToFileURL(join(tree, 'node_modules/@mokrew', path));
const { createPptxDocumentSession } = await import(modulePath('growth.document.pptx/dist/engine/pptxRuntime/session.js'));
const readPptxTimingAst = await timingReader(tree);
const session = createPptxDocumentSession(source, readFileSync(source));
after(() => session.close());
const slides = session.ast().presentation.slides;
const entries = session.entries();
const all = slides.flatMap(slide => flatten(readPptxTimingAst(entries, slide.partPath)));
const cue = all.filter(node => node.partPath === 'ppt/slides/slide5.xml');
const pml = 'http://schemas.openxmlformats.org/presentationml/2006/main';

function flatten(nodes) {
  return nodes.flatMap(node => [node, ...flatten(node.children)]);
}
function attr(node, name) {
  return node?.attributes.find(attribute => attribute.name.localName === name)?.value;
}
function element(name, predicate = () => true) {
  const found = cue.find(node => node.name.localName === name && predicate(node));
  assert.ok(found, name);
  return found;
}
function named(node, name) {
  const found = node.children.find(child => child.name.localName === name);
  assert.ok(found, name);
  return found;
}

function compareLiveTiming(document, archive) {
  const rows = [];
  for (const { id: slideId, partPath } of document.ast().presentation.slides) {
    const expected = flatten(readPptxTimingAst(archive, partPath)).map(({ children, ...node }) => node);
    const inspector = [];
    for (let offset = 0; offset === 0 || offset < expected.length; offset += 50) {
      const page = document.preview({ view: 'presentation-timing-structure', slideId, offset });
      assert.equal(page.revision, document.state().revision);
      assert.equal(page.partPath, partPath);
      assert.equal(page.total, expected.length);
      inspector.push(...page.rows);
    }
    const agent = [];
    let offset = 0, snapshot;
    do {
      const response = document.preview({ view: 'pptx-agent-ast', selector: { scope: 'timing', slideId, detail: true, offset, limit: 100, snapshot } });
      snapshot ??= response.snapshot;
      assert.equal(response.revision, document.state().revision);
      assert.equal(response.pptx.nodes.total, expected.length);
      agent.push(...response.pptx.nodes.items);
      offset = response.pptx.nodes.nextOffset;
    } while (offset !== undefined);
    assert.deepEqual(inspector, expected, partPath + ' inspector rows');
    assert.deepEqual(agent, expected, partPath + ' Agent rows');
    rows.push(...inspector);
  }
  return rows;
}

function clauseNode(records, name, type, parent) {
  return records.find(node => node.name.namespaceUri === pml && node.name.localName === name
    && node.kind === type && (parent === undefined || node.parentType === parent));
}

for (const [index, [name, type, parent]] of timingClauses.entries()) {
  const identifier = 'PPTX-V' + String(index + 23).padStart(3, '0');
  test(identifier + ' §19.5.' + (index + 1) + ' ' + name + ' → ' + type, () => {
    const match = clauseNode(all, name, type, parent);
    assert.ok(match, name + ' in its declared context');
    assert.match(match.partPath, /^ppt\/slides\/slide\d+\.xml$/u);
    assert.ok(match.path.includes('/p:sld/p:'));
  });
}

test('PPTX-P206 PPTX-P207 PPTX-P208 reads the actual parallel, ordered and exclusive timeline hierarchy', () => {
  const sequence = element('seq');
  const time = named(sequence, 'cTn');
  assert.equal(attr(time, 'nodeType'), 'mainSeq');
  const children = named(time, 'childTnLst').children;
  assert.equal(children[0].kind, 'CT_TLTimeNodeParallel');
  assert.equal(children[1].kind, 'CT_TLTimeNodeExclusive');
  assert.equal(attr(named(children[0], 'cTn'), 'id'), '3');
  assert.equal(attr(named(children[1], 'cTn'), 'id'), '13');
  assert.equal(sequence.kind, 'CT_TLTimeNodeSequence');
});

test('PPTX-P209 PPTX-P210 PPTX-P211 reads click targets, delays, end conditions and runtime synchronisation', () => {
  const time = element('cTn', node => attr(node, 'id') === '3');
  const start = named(named(time, 'stCondLst'), 'cond');
  assert.equal(attr(start, 'evt'), 'onClick');
  assert.equal(attr(named(named(start, 'tgtEl'), 'spTgt'), 'spid'), '2');
  assert.equal(attr(start, 'delay'), '100');
  const end = named(named(time, 'endCondLst'), 'cond');
  assert.equal(attr(end, 'evt'), 'onEnd');
  assert.equal(attr(end, 'delay'), '750');
  assert.equal(attr(named(end, 'tn'), 'val'), '14');
  assert.equal(attr(named(named(time, 'endSync'), 'rtn'), 'val'), 'last');
});

test('PPTX-P212 PPTX-P213 reads repeat duration, repeat count and separately authored acceleration and deceleration', () => {
  const time = element('cTn', node => attr(node, 'id') === '3');
  assert.deepEqual(['repeatCount', 'repeatDur', 'accel', 'decel'].map(name => attr(time, name)), ['2000', '2800', '15000', '10000']);
});

test('PPTX-P214 PPTX-P215 resolves an animation target and preserves character and paragraph ranges', () => {
  const animation = slides[4].animations.find(effect => effect.id === '17');
  assert.equal(animation?.targetShapeId, '2');
  assert.ok(slides[4].elements.some(shape => shape.id === animation.targetShapeId));
  assert.deepEqual(['st', 'end'].map(name => attr(element('charRg'), name)), ['1', '4']);
  assert.deepEqual(['st', 'end'].map(name => attr(element('pRg'), name)), ['0', '0']);
});

test('PPTX-P216 PPTX-P219 reads chart or diagram build units and separate paragraph template order', () => {
  const build = element('bldLst');
  assert.equal(attr(named(build, 'bldDgm'), 'bld'), 'whole');
  assert.equal(attr(named(build, 'bldOleChart'), 'bld'), 'category');
  const category = element('chart', node => node.kind === 'a:CT_AnimationChartElement');
  assert.equal(attr(category, 'bldStep'), 'category');
  assert.equal(slides[4].elements.find(shape => shape.id === '97').type, 'chart');
  const chartBuild = element('bldChart', node => node.kind === 'a:CT_AnimationChartBuildProperties');
  assert.equal(attr(chartBuild, 'bld'), 'category');
  const paragraphs = named(build, 'bldP');
  assert.equal(attr(paragraphs, 'build'), 'p');
  assert.deepEqual(named(paragraphs, 'tmplLst').children.map(node => attr(node, 'lvl')), ['0', '1']);
});

test('PPTX-P217 PPTX-P218 PPTX-P220 reads entrance, emphasis, exit, motion coordinates and a conditioned playback call', () => {
  const effects = slides[4].animations;
  assert.deepEqual(effects.map(({ presetClass, presetId }) => [presetClass, presetId]), [['entr', 10], ['emph', 1], ['exit', 10]]);
  const motion = element('animMotion');
  assert.deepEqual(['origin', 'path', 'pathEditMode'].map(key => attr(motion, key)), ['layout', 'M 0 0 L 0.25 0.25 E', 'relative']);
  assert.deepEqual(['x', 'y'].map(key => attr(named(motion, 'rCtr'), key)), ['50000', '50000']);
  const command = element('cmd');
  assert.deepEqual(['type', 'cmd'].map(key => attr(command, key)), ['call', 'play']);
  const scope = named(named(command, 'cBhvr'), 'cTn');
  const condition = named(named(scope, 'stCondLst'), 'cond');
  assert.deepEqual([attr(condition, 'evt'), attr(condition, 'delay'), attr(named(condition, 'tn'), 'val')], ['onBegin', '120', '14']);
});

test('all 97 clause witnesses survive schema validation, a native transition edit and re-opening from disk', async () => {
  const gallery = slides[4];
  assert.equal(slides.length, 25);
  assert.equal((await session.validateSchema({})).invalidParts, 0);
  const sourceRows = compareLiveTiming(session, entries);
  const before = readPptxTimingAst(entries, gallery.partPath).find(node => node.kind === 'CT_SlideTiming');
  assert.ok(before);
  assert.equal(gallery.elements.find(shape => shape.id === '99').resourceId, 'ppt/media/harbor-timing-clip.mp4');
  const result = session.apply({
    kind: 'presentation.setSlideTransition', slideId: gallery.id,
    patch: true, transition: { speed: 'slow', durationMs: 1_250, advanceOnClick: false, advanceAfterMs: 1_850 },
  });
  assert.equal(result.changed, true);
  const view = session.preview({ view: 'presentation-timing-structure', slideId: gallery.id, query: 'CT_OrientationTransition' });
  assert.equal(view.total, 1);
  assert.equal(view.rows[0].name.localName, 'blinds');
  mkdirSync(output, { recursive: true });
  const path = join(output, 'pptx-48-timing-contexts-saved-reopened.pptx');
  writeFileSync(path, session.serialize());
  const reopened = createPptxDocumentSession(path, readFileSync(path));
  try {
    assert.equal(reopened.ast().presentation.slides[4].transition.durationMs, 1_250);
    assert.equal(reopened.ast().presentation.slides[4].transition.speed, 'slow');
    assert.equal(reopened.ast().presentation.slides[4].transition.advanceOnClick, false);
    assert.equal(reopened.ast().presentation.slides[4].transition.advanceAfterMs, 1_850);
    assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    const last = reopened.entries();
    const reopenedRows = compareLiveTiming(reopened, last);
    for (const [name, type, parent] of timingClauses) {
      const original = clauseNode(sourceRows, name, type, parent);
      assert.ok(original);
      assert.deepEqual(clauseNode(reopenedRows, name, type, parent), original, name + ' as ' + type);
    }
    assert.deepEqual(readPptxTimingAst(last, gallery.partPath).find(node => node.kind === 'CT_SlideTiming'), before);
    for (const [part, bytes] of entries) if (part !== gallery.partPath) assert.deepEqual(last.get(part), bytes, part);
    const records = reopened.preview({ view: 'presentation-timing-structure', slideId: gallery.id, offset: 50 });
    assert.ok(records.total > records.pageSize);
    assert.equal(records.offset, 50);
    assert.equal(records.rows[0].partPath, gallery.partPath);
  } finally { reopened.close() }
});

test('current timing inspector and Agent read the same staged animation revision, including after undo and cold reopen', async () => {
  const document = createPptxDocumentSession(source, readFileSync(source));
  const { id: slideId, partPath: galleryPart } = document.ast().presentation.slides[4];
  const query = 'CT_TLCommonTimeNodeData';
  const attributes = row => Object.fromEntries(row.attributes.map(item => [item.name.localName, item.value]));
  const effectRow = rows => rows.find(row => row.kind === query && attributes(row).id === '17');
  const verify = (current, delayMs) => {
    const inspector = current.preview({ view: 'presentation-timing-structure', slideId, query });
    const agent = current.preview({ view: 'pptx-agent-ast', selector: { scope: 'timing', slideId, query, limit: 100 } });
    const preview = current.preview();
    const page = preview.presentation.slides[4];
    assert.equal(inspector.revision, agent.revision);
    assert.equal(inspector.revision, preview.revision);
    assert.equal(Object.hasOwn(page, 'activeTiming'), false);
    assert.equal(Object.hasOwn(page, 'timing'), false);
    assert.deepEqual(effectRow(inspector.rows), effectRow(agent.pptx.nodes.items));
    const path = effectRow(inspector.rows).path;
    const condition = agent.pptx.nodes.items.find(row => row.name.localName === 'stCondLst' && row.path.startsWith(path + '/'));
    if (delayMs !== undefined) {
      assert.ok(condition);
      const conditions = current.preview({ view: 'presentation-timing-structure', slideId, query: condition.path });
      const value = conditions.rows.find(row => row.name.localName === 'cond');
      assert.equal(attributes(value).delay, String(delayMs));
    } else assert.equal(condition, undefined);
    assert.equal(page.animations.find(item => item.id === '17').delayMs, delayMs);
  };
  try {
    verify(document, undefined);
    const change = document.apply({ kind: 'presentation.updateAnimation', slideId, animationId: '17', delayMs: 135 });
    assert.equal(change.changed, true);
    verify(document, 135);
    assert.equal(document.undo(), true);
    verify(document, undefined);
    assert.equal(document.redo(), true);
    verify(document, 135);
    mkdirSync(output, { recursive: true });
    const saved = join(output, 'pptx-48-edited-native-timing-cold.pptx');
    writeFileSync(saved, document.serialize());
    const cold = createPptxDocumentSession(saved, readFileSync(saved));
    try {
      verify(cold, 135);
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
      const parts = cold.entries();
      for (const [part, bytes] of entries) if (part !== galleryPart) assert.deepEqual(parts.get(part), bytes, part);
    } finally { cold.close() }
  } finally { document.close() }
});
