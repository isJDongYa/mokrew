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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const name = 'docx-92-basin-shape-guides.docx';
export const wordShapeGuideFixtures = [name];
const first = '.document-body .office-page[data-document-page="1"]';
const shape = id => first + ' [data-word-native-shape="' + id + '"]';
const path = id => shape(id) + ' svg path';
const zoom = '.document-reading-controls:not([hidden]) input[data-zoom]';
const selected = first + ' [data-paragraph="word:para:00009205"] .word-run';
const added = 'Geometry source parts were preserved.';

export async function checkDocxShapeGuides({ openOffice, reopenSavedOffice, saveDocument, activeDocument, evaluate, until, hit, click,
  shot, passed, resize, toggleMax, mouseClick, project, savedChecklistSamples, host, ui, waitForForm, valueOf }) {
  const fixture = join(project,name);
  const original = unzipSync(readFileSync(fixture));
  const word = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.word;
  async function checkModels() {
    const sheet = await word();
    const figures = sheet.blocks.flatMap(block => (block.runs ?? []).map(run => run.image)).filter(Boolean);
    const arrow = figures.find(image=>image.drawingId==='920').geometryDetail;
    assert.equal(arrow.preset,'rightArrow');
    assert.deepEqual(arrow.adjustments,[{name:'adj1',formula:'val 68000'},{name:'adj2',formula:'val 40000'}]);
    assert.equal(arrow.handles.length,2);
    assert.deepEqual(arrow.handles.flatMap(handle=>Object.entries(handle.limits).filter(([key])=>key.startsWith('gdRef')).map(([,value])=>value)).sort(),
      ['adj1','adj2']);
    assert.ok(arrow.paths[0].d.includes('1539240') && arrow.paths[0].d.includes('146304'));
    const custom = figures.find(image=>image.drawingId==='921').geometryDetail;
    assert.equal(custom.kind,'custom');
    assert.deepEqual(custom.adjustments,[{name:'neck',formula:'val 42000'},{name:'clock',formula:'val 1800000'}]);
    assert.deepEqual(custom.guides,[{name:'gateX',formula:'*/ w neck 100000'}]);
    assert.deepEqual(custom.handles,[
      {kind:'xy',position:{x:'gateX',y:'vc'},limits:{gdRefX:'neck',minX:'5000',maxX:'99500'},x:853440,y:571500},
      {kind:'polar',position:{x:'w',y:'vc'},limits:{gdRefAng:'clock',minAng:'0',maxAng:'21600000'},x:2032000,y:571500},
    ]);
    assert.match(custom.paths[0].d,/^M 0 0 L 853440 0 Q 2032000 0 2032000 571500 L 2032000 1143000 C .* Z$/u);
    assert.match(custom.paths[1].d,/^M 1016000 571500 A 508000 285750 0 0 1 /u);
    assert.equal(custom.paths[1].fill,'none');
    const line=figures.find(image=>image.drawingId==='922').geometryDetail;
    assert.equal(line.preset,'line');
    assert.match(line.paths[0].d,/^M 0 0 L 1778000 533400$/u);
    assert.deepEqual(line.handles,[]);
    const painted = await evaluate(`[${ui(path('920'))},${ui(path('921'))},${ui(path('922'))}].map(node=>[node.getAttribute('d'),getComputedStyle(node).fill,getComputedStyle(node).stroke])`);
    assert.deepEqual(painted.map(node=>node[0]),[arrow.paths[0].d,custom.paths[0].d,line.paths[0].d]);
    assert.deepEqual(painted.map(node=>node[2]),['rgb(36, 84, 67)','rgb(117, 73, 37)','rgb(104, 71, 145)']);
    assert.equal(painted[2][1],'none');
  }

  async function paperMetrics(percent) {
    await valueOf(zoom,percent+'%');
    await until(()=>evaluate('Math.abs('+ui(first)+'.getBoundingClientRect().width/parseFloat('+ui(first)+'.style.inlineSize)-'+percent/100+') < .0001'),
      'paint the complete Word page at '+percent+'%');
    return evaluate(`(() => {
      const page = ${ui(first)}.getBoundingClientRect();
      const line = ${ui(path('922'))};
      const curve = ${ui(path('921'))};
      const selected = ${ui(selected)};
      const live = getSelection();
      live.setBaseAndExtent(selected.firstChild,9,selected.firstChild,19);
      const range = live.getRangeAt(0).getBoundingClientRect();
      const normalized = ({ x,y }) => [(x-page.x)/page.width,(y-page.y)/page.width];
      const from = (outline, offset) => {
        const point = outline.getPointAtLength(outline.getTotalLength()*offset);
        return normalized(new DOMPoint(point.x,point.y).matrixTransform(outline.getScreenCTM()));
      };
      return {
        width: page.width,
        selection: live.toString(),
        positions: [...from(line,0),...from(line,1),...from(curve,.4),...normalized(range),range.width/page.width,range.height/page.width],
      };
    })()`);
  }
  const originalSheetXml = strFromU8(original['word/document.xml']);
  const geometry = xml => Array.from(xml.matchAll(/<a:(prstGeom|custGeom)[^>]*>[\s\S]*?<\/a:\1>/gu), entry=>entry[0]);

  await resize(1560,960);
  await openOffice(name,first);
  await until(()=>evaluate('Boolean('+ui(path('922'))+')'),'paint all native DrawingML paths');
  await checkModels();
  const at100 = await paperMetrics(100);
  for (const percent of [75,135]) {
    const scaled = await paperMetrics(percent);
    assert.ok(Math.abs(scaled.width/at100.width-percent/100)<.003);
    assert.equal(scaled.selection,'ruler supp');
    assert.equal(scaled.selection,at100.selection);
    for (const [index,value] of scaled.positions.entries()) {
      assert.ok(Math.abs(value-at100.positions[index])<.0025,'page-relative position '+index+' is shared at '+percent+'%');
    }
  }
  await shot('docx-92-page-zoom-line-shape-selection');
  await valueOf(zoom,'100%');
  await hit('open Word editing for the page selection frame','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate(ui(shape('921'))+'?.tabIndex===0'),'the native shape can be selected at its painted position');
  await evaluate(ui(shape('921'))+'.scrollIntoView({block:"center"})');
  await mouseClick(shape('921'));
  await until(()=>evaluate('document.activeElement==='+ui(shape('921'))+' && getComputedStyle('+ui(shape('921'))+').outlineStyle === "solid"'),
    'click focuses the native vector outline itself');
  await evaluate(ui(shape('922')) + '.focus({preventScroll:true})');
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  await hit('open native Insert ribbon','[role=tab][aria-label="插入"]');
  await hit('insert a nearby native paragraph','.document-ribbon button[aria-label="插入段落"]');
  await until(()=>evaluate('Boolean('+ui('.form-popover textarea')+')'),'the native paragraph form is visible');
  await valueOf('.form-popover textarea',added);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  await saveDocument();
  const archive = unzipSync(readFileSync(fixture));
  assert.deepEqual(geometry(strFromU8(archive['word/document.xml'])),geometry(originalSheetXml));
  assert.match(strFromU8(archive['word/document.xml']),/Geometry source parts were preserved/u);
  await reopenSavedOffice(name,first);
  await until(()=>evaluate('Boolean('+ui(path('922'))+')'),'all native shape outlines paint after reopening');
  await checkModels();
  const reopenedMetrics = await paperMetrics(135);
  assert.equal(reopenedMetrics.selection,at100.selection);
  for (const [index,value] of reopenedMetrics.positions.entries()) {
    assert.ok(Math.abs(value-at100.positions[index])<.0025);
  }
  await shot('docx-92-native-guides-reopened');
  if (savedChecklistSamples) copyFileSync(fixture,join(savedChecklistSamples,'docx-shape-guides-saved.docx'));
  passed('DOCX-P247','DOCX-R055');
  await toggleMax(false);
  await resize(1280,900);
}
