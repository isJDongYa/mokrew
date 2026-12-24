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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { after, test } from 'node:test';
import { createCanvas } from '@napi-rs/canvas';
import { installed } from '../document-check.mjs';
import { sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session } from './support/deck.mjs';
import { changeChartPoint, slideSamples } from './support/slide-samples.mjs';

const { build, read, output } = decks('page-dependencies');
const { createPptxDocumentSession:open } = await session();
const { createPptxPageCache } = await installed('growth.document.pptx/dist/engine/pptxRuntime/render/pageCache.js');
const observations = [];
after(() => writeFileSync(join(output, 'report.json'), JSON.stringify({build, observations}, null, 2) + '\n'));

function inspect(t, code) {
  const file = slideSamples[code], input = read(file), doc = open(file, input);
  const record = {code, source:sha256(input), frames:[]};
  observations.push(record);
  const page = number => doc.ast().presentation.slides[number-1];
  const objects = number => page(number).elements.flatMap(function visit(shape) {
    return [shape, ...(shape.children?.flatMap(visit) ?? [])];
  });
  const shape = (number, id) => objects(number).find(item => item.id === id);
  const query = selector => {
    const view = 'pptx-agent-ast';
    const {snapshot} = doc.preview({view, selector:{scope:'overview'}});
    return doc.preview({view, selector:{...selector, snapshot}}).pptx;
  };
  const edit = command => {
    const before = doc.ast().presentation.slides;
    assert.ok(doc.apply(command).changed);
    return doc.ast().presentation.slides.flatMap((slide, i) => slide === before[i] ? [] : [i+1]);
  };
  const draw = (number, width = 960, options) => {
    const revision = doc.state().revision, before = doc.pageCacheStats();
    const selector = {page:number, width, ...options};
    const {metadata, bytes} = doc.preview({view:'pptx-agent-page', selector});
    const after = doc.pageCacheStats();
    assert.equal(metadata.slideId, page(number).id);
    assert.equal(metadata.width, width);
    assert.equal(metadata.sha256, sha256(bytes));
    assert.equal(doc.state().revision, revision);
    const result = {number, width, revision, sha:metadata.sha256, layout:metadata.layoutHash,
      incomplete:metadata.incomplete, hits:after.hits-before.hits, misses:after.misses-before.misses,
      changedPixels:metadata.comparison?.changedPixels};
    record.frames.push(result);
    return result;
  };
  t.after(() => {
    doc.close();
    assert.ok(Object.values(doc.retainedState()).every(n => n === 0));
    assert.equal(sha256(read(file)), record.source);
  });
  doc.clearPageCache({fonts:true});
  return {doc, page, shape, objects, edit, draw, query, record};
}

test('R-02 P101 | full view and thumbnail share layout but retain separate images', t => {
  const {draw} = inspect(t, 'P101');
  const full = draw(1), hit = draw(1);
  const thumbnail = () => draw(1, 240, {output:'thumbnail'});
  const small = thumbnail(), repeat = thumbnail();
  assert.equal(full.incomplete, false);
  assert.equal(small.incomplete, false);
  assert.equal(full.layout, hit.layout);
  assert.equal(full.layout, small.layout);
  assert.equal(full.sha, hit.sha);
  assert.equal(small.sha, repeat.sha);
  assert.deepEqual([full.misses, hit.hits, small.misses, repeat.hits], [1,1,1,1]);
});

for (const field of ['name', 'text']) test('R-04 P115 | edit page 81 ' + field + ' without redrawing other slides', t => {
  const {doc, draw, page, shape, edit, record} = inspect(t, 'P115');
  const pages = [1,80,81,82,160];
  const original = pages.map(n => draw(n, 240));
  const target = {slideId:page(81).id, shapeId:'2'}, value = 'Middle revision';
  const operation = field === 'name'
    ? {kind:'presentation.setShapeName', name:value}
    : {kind:'presentation.setShapeText', paragraphs:[{runs:[{text:value}]}]};
  record.field = field;
  assert.deepEqual(edit({...operation, ...target}), [81]);
  assert.equal(shape(81, '2')[field], value);
  for (const [i, n] of pages.entries()) {
    const current = draw(n, 240);
    assert.equal(current.sha !== original[i].sha, n === 81 && field === 'text');
    assert.deepEqual([current.hits, current.misses], n === 81 ? [0,1] : [1,0]);
  }
  assert.ok(doc.undo());
  assert.equal(draw(81, 240).sha, original[2].sha);
  assert.ok(doc.redo());
  assert.equal(shape(81, '2')[field], value);
});

for (const code of ['P063', 'P087', 'P120']) test('R-05 ' + code + ' | palette edits leave other masters cached', t => {
  const {doc, page, draw, edit, record} = inspect(t, code);
  const masterPartPath = page(1).master.partPath;
  const before = doc.ast().presentation.slides.map((_, i) => draw(i+1, 240));
  const affected = edit({kind:'presentation.setSlideMasterPalette', masterPartPath, colors:{accent2:'#A24636'}});
  const inherited = [], unrelated = [];
  for (const [i, old] of before.entries()) {
    const n = i+1, current = draw(n, 240);
    if (page(n).master.partPath !== masterPartPath) {
      assert.ok(!affected.includes(n));
      assert.equal(current.sha, old.sha);
      assert.equal(current.hits, 1);
      unrelated.push(n);
    }
    if (page(n).theme.colors.accent2 === '#A24636') inherited.push(n);
  }
  assert.ok(inherited.length && inherited.every(n => affected.includes(n)));
  Object.assign(record, {inherited, unrelated, affected});
});

test('R-05 P076 | one slide identity can have different table theme dependencies', t => {
  const {doc, page, shape, record} = inspect(t, 'P076');
  // Both render inputs share their slide object. Only the derived theme lookup differs.
  const source = {ast:doc.ast(), entries:doc.entries(), snapshot:'table-a'};
  const deck = source.ast.presentation, key = page(1).tableStyleThemeKey, {styleId} = shape(1, '6');
  const styles = deck.tableStyles.themes[key];
  const alternate = Object.keys(styles).find(id => id !== styleId);
  assert.ok(alternate);
  const themes = {...deck.tableStyles.themes, [key]:{...styles, [styleId]:styles[alternate]}};
  const presentation = {...deck, tableStyles:{...deck.tableStyles, themes}};
  const changed = {...source, snapshot:'table-b', ast:{...source.ast, presentation}};
  const cache = createPptxPageCache();
  const paint = input => {
    const {metadata, bytes} = cache.render(input, source, {page:1, width:240});
    assert.equal(sha256(bytes), metadata.sha256);
    return metadata.sha256;
  };
  const normal = paint(source), modified = paint(changed);
  assert.notEqual(normal, modified);
  assert.equal(cache.stats().misses, 2);
  assert.equal(paint(changed), modified);
  assert.equal(cache.stats().hits, 1);
  assert.equal(paint(source), normal);
  const {hits, misses} = cache.stats();
  assert.deepEqual([hits, misses], [2,2]);
  assert.equal(sha256(doc.serialize()), record.source);
  Object.assign(record, {styleId, alternate, normal, modified, hits, misses});
});

for (const code of ['P092','P093','P096']) test('R-06 ' + code + ' | the rendered baseline follows the edited text', t => {
  const {shape, page, draw, edit, query, record} = inspect(t, code);
  const before = draw(1), title = shape(1,'4');
  const target = {slideId:page(1).id, shapeId:title.id};
  const slot = {paragraph:0, equation:0, address:'0.0.1.0.2'};
  if (code === 'P092') {
    edit({kind:'presentation.setShapeTransform', ...target, bounds:{...title.bounds, width:Math.floor(title.bounds.width*.72)}});
  } else if (code === 'P093') {
    const range = {start:0, end:title.textBody.paragraphs[0].runs[0].text.length};
    edit({kind:'presentation.formatTextRange', ...target, range, style:{fontFamily:'Verdana'}});
  } else edit({kind:'presentation.setMathSlot', ...target, ...slot, expected:'4', text:'19'});
  assert.notEqual(draw(1).sha, before.sha);
  const layout = query({scope:'layout', ...target, detail:true, limit:100});
  const box = layout.boxes.items.at(-1), line = box.lines.at(-1);
  assert.ok(layout.lineCount > 0 && line && box.lastBaseline.length === 2);
  record.baseline = box.lastBaseline;
  if (code === 'P096') {
    const glyphs = line.equations[0].glyphs;
    assert.ok(glyphs.length > 1 && glyphs.every(g => g.polygon.length === 4));
    assert.equal(query({scope:'math', ...target, ...slot}).node.text, '19');
  }
});

for (const code of ['P130','P131']) test('R-07 ' + code + ' | nested moves keep connector targets and hit paths', t => {
  const {doc, objects, shape, draw, edit, query} = inspect(t, code);
  const order = () => objects(3).map(s => s.id);
  const ids = order(), before = draw(3);
  const bounds = shape(3,'79').bounds;
  edit({kind:'presentation.setShapeTransform', slideId:'258', shapeId:'79', bounds:{...bounds, x:bounds.x+800000}});
  const moved = draw(3);
  assert.notEqual(moved.sha, before.sha);
  edit({kind:'presentation.setShapeTransform', slideId:'258', shapeId:'71', bounds:shape(3,'71').bounds, rotation:27});
  assert.notEqual(draw(3).sha, moved.sha);
  assert.deepEqual(order(), ids);
  const lines = objects(3).filter(s => s.type === 'connector').map(s => [s.id,s.startConnection.shapeId,s.endConnection.shapeId]);
  assert.deepEqual(lines, [['73','71','72'],['77','72','75']]);
  assert.ok(draw(3,960,{compareSaved:true}).changedPixels > 0);
  const hit = query({scope:'region', page:3, region:{x:0,y:0,...doc.ast().presentation.slideSize}});
  assert.deepEqual(hit.hits.items.find(item => item.shapeId === '71').groupPath, ['79','78']);
});

for (const [code,id,sibling] of [['P070','5','6'],['P073','6','9'],['P082','4','5']]) {
  test('R-08 ' + code + ' | cropping one placement keeps its sibling and source pixels intact', t => {
    const {doc, shape, edit, draw, record} = inspect(t, code);
    const {resourceId, crop} = shape(1,sibling);
    assert.equal(shape(1,id).resourceId, resourceId);
    const media = () => sha256(doc.readPreviewResource(resourceId).bytes);
    const before = draw(1);
    assert.equal(draw(1).sha, before.sha);
    record.media = media();
    edit({kind:'presentation.setImageCrop', slideId:'256', shapeId:id, crop:{left:25,right:8,top:5,bottom:7}});
    assert.notEqual(draw(1).sha, before.sha);
    assert.deepEqual(shape(1,sibling).crop, crop);
    assert.equal(shape(1,id).crop.left, 25);
    assert.equal(media(), record.media);
  });
}

for (const [code,n,id] of [['P076',1,'6'],['P078',2,'6'],['P124',3,'5']]) {
  test('R-09 ' + code + ' | table width or chart point agrees with the new rendering', t => {
    const {doc, page, shape, edit, draw, query} = inspect(t, code);
    const target = {slideId:page(n).id, shapeId:id}, before = draw(n);
    if (code === 'P076') {
      edit({kind:'presentation.setTableColumnWidth', ...target, columnId:'6:column:0', width:1580000});
      const table = query({scope:'table', ...target});
      assert.equal(table.columns, 6);
      assert.equal(shape(n,id).columns[0].width, 1580000);
      assert.equal(table.cells.total, 30);
    } else {
      edit(changeChartPoint(doc.ast().presentation, target));
      const {chart} = query({scope:'chart', ...target, seriesIndex:0, pointIndex:1});
      assert.equal(chart.series.selectedPoint.value, 71);
      assert.equal(chart.pointSource.value, 71);
      assert.ok(chart.pointSource.matchesCache);
    }
    assert.notEqual(draw(n).sha, before.sha);
  });
}

for (const code of ['P110','P111']) test('R-10 ' + code + ' | diagram labels and shared picture fills stay independent', t => {
  const {doc, page, shape, edit, draw, record} = inspect(t, code);
  const n = code === 'P110' ? 2 : 1, figure = () => shape(n,'31').diagram;
  const target = {slideId:page(n).id, shapeId:'31'};
  if (code === 'P111') edit({kind:'presentation.duplicateSlide', slideId:target.slideId, position:1, name:'Resource witness'});
  const initial = figure(), title = n === 1 ? 'Compare sensors' : 'Gauge audit';
  const node = initial.nodes.find(v => v.editable && v.text === title);
  const before = draw(n), text = 'Revised meter';
  edit({kind:'presentation.setDiagramNodeText', ...target, nodeId:node.id, text});
  assert.notEqual(draw(n).sha, before.sha);
  assert.equal(figure().nodes.filter(v => v.text === text).length, 1);
  if (code !== 'P111') return;
  const image = initial.drawing.find(o => o.fill?.resourceId).fill.resourceId;
  const digest = () => sha256(doc.readPreviewResource(image).bytes);
  record.shared = digest();
  const sibling = draw(2);
  edit({kind:'presentation.splitDiagramShapes', ...target});
  const group = shape(n,'31');
  assert.equal(group.type, 'group');
  assert.ok(!group.diagram);
  const picture = group.children.find(o => o.fill?.resourceId === image), split = draw(n);
  const canvas = createCanvas(100,100), ctx = canvas.getContext('2d');
  ctx.fillStyle = '#c77d1d';
  ctx.fillRect(0,0,100,100);
  const fill = {mode:'stretch', mimeType:'image/png', dataBase64:canvas.toBuffer('image/png').toString('base64')};
  edit({kind:'presentation.setShapePictureFill', slideId:target.slideId, shapeId:picture.id, fill});
  assert.notEqual(draw(n).sha, split.sha);
  assert.equal(digest(), record.shared);
  assert.equal(draw(2).sha, sibling.sha);
});
