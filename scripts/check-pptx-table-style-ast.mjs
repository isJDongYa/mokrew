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
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const test1 = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const fixtures = join(test1, 'regressions/table-style-audit');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-table-style-ast');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const base = 'table-regions-and-fill-cases.pptx';
const matrix = 'table-fill-matrix-and-fonts.pptx';
const manifest = JSON.parse(readFileSync(join(fixtures,'table-fill-matrix-and-fonts.json'),'utf8'));
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const open = (name, bytes = readFileSync(join(fixtures,name))) => createPptxDocumentSession(join(fixtures,name),bytes);
const track = (slide, id) => slide.elements.find(shape => shape.type === 'table' && shape.id === id);
const palette = (deck, slide) => deck.tableStyles.themes[slide.tableStyleThemeKey ?? slide.theme.partPath];
const readAgent = (session, slideId, shapeId, limits = {}) => session.preview({
  view:'pptx-agent-ast', selector:{ scope:'table', slideId, shapeId,
    ...(limits.offset ? { snapshot: session.preview({ view: 'pptx-agent-ast' }).snapshot } : {}), ...limits },
});
const model = session => session.ast().presentation;

async function roundTrip(name, shapeId, check) {
  const original = readFileSync(join(fixtures,name));
  const session = open(name, original);
  try {
    const initial = model(session);
    const first = initial.slides[0];
    const table = track(first,shapeId);
    const source = await session.validateSchema({});
    assert.equal(source.invalidParts,0,JSON.stringify(source.issues));
    const before = check(session);
    const cellId = table.rows.at(-1).cells.at(-1).id;
    const edit = session.apply({
      kind:'presentation.setTableCellText', slideId:first.id, shapeId, cellId, paragraphs:[{runs:[{text:'Native fill audit save'}]}],
    });
    assert.ok(edit.changed);
    assert.equal(model(session).slides[1],initial.slides[1]);
    const observation = readAgent(session,first.id,shapeId,{ offset:table.rows.flatMap(row=>row.cells).length-1,limit:1 });
    assert.equal(observation.revision,edit.revision);
    assert.equal(observation.pptx.cells.items[0].text,'Native fill audit save');
    assert.deepEqual(observation.pptx.appearance.fill,table.tableFill);
    assert.deepEqual(check(session),before);
    const saved = session.serialize();
    const originalParts = unzipSync(original), compiledParts = unzipSync(saved);
    assert.deepEqual(Object.keys(originalParts).sort(),Object.keys(compiledParts).sort());
    const changedParts = Object.keys(originalParts).filter(part => !Buffer.from(originalParts[part]).equals(compiledParts[part]));
    assert.deepEqual(changedParts,[first.partPath]);
    const reopened = open(name,saved);
    try {
      const schema = await reopened.validateSchema({});
      assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
      assert.deepEqual(check(reopened),before);
      assert.deepEqual(reopened.serialize(),saved);
      const savedFile = basename(name,'.pptx') + '-native-reopened.pptx';
      mkdirSync(output,{ recursive:true });
      writeFileSync(join(output,savedFile),saved);
      writeFileSync(join(output,basename(name,'.pptx') + '-native-proof.json'),JSON.stringify({
        source:name, sourceSha256:hash(original), savedFile, savedSha256:hash(saved), changedParts,
        sourceSchema:source.checkedParts, savedSchema:schema.checkedParts,
        agentRevision:observation.revision, observed:before,
      },null,2)+'\n');
    } finally { reopened.close() }
  } finally { session.close() }
}

test('PPTX P180/P181 native inline regions and direct cell fills read and round-trip', async () => {
  await roundTrip(base,'6',session => {
    const slide = model(session).slides[0];
    const table = track(slide,'6');
    assert.equal(table.rightToLeft,true);
    assert.equal(Object.keys(table.inlineTableStyle).filter(key=>key !== 'tblBg').length,13);
    assert.deepEqual(table.tableFill,{ kind:'solid',color:'#D8B7A6' });
    const { tblBg, nwCell, band1V, wholeTbl } = table.inlineTableStyle;
    assert.deepEqual(tblBg.fill,{ kind:'solid',color:'#7D3142' });
    assert.equal(nwCell.fillReference.index,1);
    assert.equal(nwCell.fillReference.scheme,'accent1');
    assert.equal(nwCell.fill.color,slide.theme.colors.accent1);
    assert.equal(nwCell.fill.scheme,'phClr');
    assert.equal(wholeTbl.borders.left.color,'#114477');
    assert.equal(wholeTbl.borders.top.lineReference.index,1);
    assert.equal(wholeTbl.borders.top.lineReference.color,slide.theme.colors.accent2);
    assert.ok(wholeTbl.borders.top.width>0);
    assert.ok(wholeTbl.borders.top.colorSource.children.some(item=>item.kind==='satMod'));
    const direct = [...table.rows[0].cells.map(cell=>cell.fill),table.rows[1].cells[0].fill];
    assert.deepEqual(direct.map(fill=>fill.kind), ['none','solid','gradient','image','pattern','group']);
    assert.equal(direct[2].stops[0].colorSource.kind,'srgbClr');
    assert.equal(direct[4].preset,'ltUpDiag');
    assert.equal(direct[3].resourceId,band1V.fill.resourceId);
    assert.equal(direct[3].resourceId,manifest.inlinePicture);
    assert.equal(session.readPreviewResource(direct[3].resourceId).mimeType,'image/png');
    const agent = readAgent(session,slide.id,table.id,{ offset:3,limit:1 }).pptx;
    assert.deepEqual(agent.cells.items[0].fill,direct[3]);
    assert.deepEqual(agent.appearance.style,table.inlineTableStyle);
    return { tableFill:table.tableFill, style:table.inlineTableStyle, direct };
  });
});

test('PPTX P180/P181 catalog matrix resolves per-slide palettes, body paints and native font branches', async () => {
  await roundTrip(matrix,'60',session => {
    const deck = model(session);
    const [slide,override] = deck.slides;
    const direct = Object.fromEntries(Object.entries(manifest.expectedDirectFillIds).map(([kind,id])=>[kind,track(slide,id).tableFill]));
    assert.deepEqual(Object.values(direct).map(fill=>fill.kind),Object.keys(direct));
    const { gradient,image } = direct;
    assert.equal(gradient.flip,'xy');
    assert.equal(gradient.rotateWithShape,false);
    assert.deepEqual(gradient.tileBounds,{ l:10,t:0,r:5,b:5 });
    assert.deepEqual(gradient.path,{ type:'rect',bounds:{ l:25,t:35,r:20,b:15 } });
    assert.deepEqual(gradient.stops.map(stop=>stop.position),[0,37.5,100]);
    assert.deepEqual(gradient.stops[0].colorSource.children.map(item=>item.kind),['alpha','alphaMod','alphaOff']);
    assert.deepEqual(gradient.stops.map(stop=>stop.transparency),[50,undefined,10]);
    assert.equal(gradient.stops[1].scheme,'accent3');
    assert.equal(gradient.stops[2].colorSource.kind,'hslClr');
    assert.equal(image.resourceId,manifest.inlinePicture);
    assert.equal(image.mode,'tile');
    assert.equal(image.dpi,144);
    assert.deepEqual(image.sourceBounds,{ l:5,t:3,r:7,b:2 });
    assert.deepEqual(image.tile,{ scaleX:80,scaleY:110,offsetX:12700,offsetY:25400,alignment:'ctr',flip:'x' });
    assert.equal(image.blipEffects[0].kind,'alphaModFix');
    const normal = palette(deck,slide)[manifest.styleId];
    const overridden = palette(deck,override)[manifest.styleId];
    assert.equal(normal.tblBg.fillReference.index,1001);
    assert.equal(normal.tblBg.fill.color,slide.theme.colors.accent5);
    assert.equal(overridden.tblBg.fill.color,override.theme.colors.accent6);
    assert.notEqual(overridden.tblBg.fill.color,normal.tblBg.fill.color);
    assert.deepEqual(normal.band1H.fill,{ kind:'none' });
    assert.equal(normal.band1H.fillReference.index,1000);
    assert.deepEqual(normal.band2H.fill,{ kind:'none' });
    assert.equal(normal.band2H.fillReference.index,0);
    assert.equal(normal.wholeTbl.fillReference.index,3);
    assert.equal(normal.wholeTbl.fill.relationshipId,image.relationshipId);
    assert.equal(normal.wholeTbl.fill.resourceId,manifest.themePicture);
    assert.notEqual(normal.wholeTbl.fill.resourceId,image.resourceId);
    assert.deepEqual(normal.wholeTbl.fill.stretchBounds,{ l:10,t:20,r:0,b:0 });
    for (const id of [image.resourceId,normal.wholeTbl.fill.resourceId]) {
      assert.equal(session.readPreviewResource(id).mimeType,'image/png');
    }
    assert.equal(normal.firstRow.text.fontReference.index,'major');
    assert.equal(normal.firstRow.text.fontFamily,slide.theme.fonts.majorLatin);
    assert.equal(normal.firstRow.text.color,normal.firstRow.text.fontReference.color);
    assert.equal(normal.firstRow.text.colorSource.children[0].kind,'tint');
    assert.deepEqual([normal.lastRow.text.fontFamily,normal.lastRow.text.eastAsianFont,normal.lastRow.text.complexScriptFont],
      ['Arial','Hiragino Sans','Geeza Pro']);
    assert.equal(normal.neCell.text.fontReference.index,'minor');
    assert.equal(normal.neCell.text.color,'#213B64');
    const agent = readAgent(session,override.id,'6',{ limit:1 }).pptx;
    assert.equal(agent.appearance.style.tblBg.fill.color,overridden.tblBg.fill.color);
    return { direct, normal, overridden };
  });
});
