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
import { createHash } from 'node:crypto';
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { documentCheck, installed } from './document-check.mjs';
import { withAgentWorkspace, invokeDocumentTool, invokeInTurn } from './document-agent-fixture.mjs';
import { registerPptxAgentMediaCases } from './pptx-agent-media-cases.mjs';
import { registerPptxAgentArrangementCases } from './pptx-agent-arrangement-cases.mjs';
import { registerPptxAgentPaintCases } from './pptx-agent-paint-cases.mjs';
import { registerPptxAgentDrawingCases } from './pptx-agent-drawing-cases.mjs';
import { registerPptxAgentChartCases } from './pptx-agent-chart-cases.mjs';
import { registerPptxAgentTextCases } from './pptx-agent-text-cases.mjs';
import { registerPptxAgentTimingCases } from './pptx-agent-timing-cases.mjs';
import { registerPptxHandoffCases } from './pptx-agent-handoff-cases.mjs';
import { registerPptxAgentDiagramCases } from './pptx-agent-diagram-cases.mjs';
import { registerPptxAgentMasterCases } from './pptx-agent-master-cases.mjs';
import { registerPptxAgentCommandCases } from './pptx-agent-command-cases.mjs';
import { unzipSync, zipSync } from 'fflate';
import { checkPptxRouteEquivalence } from './pptx-agent-route-equivalence.mjs';

import { nestedCenter } from './pptx-checks/support/nested-center.mjs';
import { changeChartPoint, slideSamples } from './pptx-checks/support/slide-samples.mjs';
import { registerPptxAgentQueryCases } from './pptx-agent-query-cases.mjs';

const { fixtures, output } = documentCheck('pptx', 'agent-history');
const { readOfficeFileAttachment } = await installed('document/dist/opc/ooxml/embeddedFile.js');
const { createPptxDocumentSession: openNative } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const file = n => slideSamples[n] ? slideSamples[n] : n === 'shared223' ? 'regressions/xsd-shared-properties/pptx-transitional-shared-property-owners.pptx'
  : n === 'e518' ? 'regressions/timing-deletion/e518-delete-target-and-keep-independent-cues.pptx'
  : n === 'missing154' ? 'regressions/parser-source/pptx-46-unsupported-font.pptx'
  : n === 'shared-part' ? 'regressions/chart-ownership/pptx-07-shared-chart-part.pptx'
  : n === 'shared-workbook' ? 'regressions/chart-ownership/pptx-07-shared-chart-workbook.pptx'
  : n === 'rtl76' ? 'regressions/table-styles/pptx-76-rtl-table-style-layers.pptx'
  : n === '98' ? 'regressions/pptx-98-native-chart-series-sources.pptx'
  : n === 'design196' ? 'regressions/xsd-comment-extensions/pptx-vendor-design-revision-owners.pptx'
  : readdirSync(fixtures).find(name => name.startsWith('pptx-' + n + '-') && name.endsWith('.pptx'));
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const cmd = (kind, fields) => ({kind:'presentation.' + kind,...fields});
const batch = (...commands) => ({ kind:'document.batch', commands });
const text = value => [{ runs:[{ text:value }] }];
const target = { slideId:'256', shapeId:'2' };
const image = { slideId:'256', shapeId:'5' };
const rename = name => cmd('setShapeName',{ ...target,name });
const scenarios = [];
function scenario(ids,n,command,inspect,changeSource = bytes => bytes, options) {
  scenarios.push({ids,n,command,inspect,changeSource,...options});
}

scenario('RQ-01 RQ-14','07',cmd('deleteSlide',{ slideId:'258' }),async ({read,changed}) => {
  const overview = await read();
  assert.deepEqual(overview,await read({scope:'overview'}));
  assert.equal(overview.slides.total,changed ? 2 : 3);
  assert.deepEqual(overview.slideSize,{ width:12192000,height:6858000 });
  const slide = await read({scope:'slide',page:2});
  assert.deepEqual(await read(undefined,2),slide);
  assert.deepEqual(await read({page:2}),slide);
  assert.deepEqual(await read({slideId:'257'}),slide);
  await assert.rejects(() => read({slideId:'gone'}));
  if (changed) await assert.rejects(() => read({slideId:'258'}));
  return overview.slides.items.map(row => row.slideId);
});

scenario('RQ-03','25',cmd('setShapeLocks',{ ...image,locks:{noSelect:true} }), async ({read,changed,d}) => {
  const value = (await read({scope:'capabilities',...image})).capabilities;
  const crop = cmd('setImageCrop',{ ...image,crop:{left:7,right:4,top:0,bottom:2} });
  if (changed) {
    assert.equal(value.reason,'noSelect');
    assert.ok(value.operations.every(item => item.status === 'blocked'));
    assert.throws(() => d.preflight(crop));
  } else {
    assert.equal(value.operations.find(item => item.command === crop.kind).status,'candidate');
    assert.equal(d.preflight(crop).changed,true);
  }
  return value.operations;
});

scenario('RQ-15','17',rename('Template input'),async ({read,changed,snapshot}) => {
  const shape = (await read({scope:'shape',...target})).shape;
  assert.equal(shape.name === 'Template input',changed);
  const options = {scope:'plan',action:'fill-template',page:1,snapshot};
  const plan = await read({...options,pages:[{bindings:[{shapeId:'2',text:'Title from template'}]}]});
  assert.equal(plan.wouldChange,true);
  assert.equal(plan.requiresConfirmation,true);
  assert.equal(plan.ids.length,1);
  assert.ok(plan.affectedSlideIds.includes(plan.ids[0]));
  await assert.rejects(() => read({...options,pages:[{bindings:[{slotIndex:95,text:'missing'}]}]}));
  return [shape.nodeId,shape.name,plan.affectedSlideIds];
});

scenario('RQ-21 RQ-22','14',batch(
  cmd('setSlideHidden',{slideId:'256',hidden:true}),cmd('setSlideHidden',{slideId:'257',hidden:true}),
  cmd('moveSlide',{slideId:'257',position:4})),async ({read,changed,snapshot}) => {
  const options = {scope:'slides',detail:true,snapshot};
  const roster = await read(options);
  const order = roster.slides.items.map(item => item.slideId);
  const expected = changed ? ['256','258','259','260','257'] : ['256','257','258','259','260'];
  assert.deepEqual(order,expected);
  assert.deepEqual(roster.slides.items.filter(item => item.hidden).map(item => item.slideId),
    changed ? ['256','258','257'] : ['258']);
  const paged = [];
  for (let offset = 0; offset < order.length; offset += 2) {
    const result = await read({...options,offset,limit:2});
    paged.push(...result.slides.items);
  }
  assert.deepEqual(paged,roster.slides.items);
  const slide = await read({scope:'slide',slideId:'257'});
  assert.equal(slide.slide.page,changed ? 5 : 2);
  assert.ok(slide.shapes.items.every(item => item.slideId === '257'));
  assert.ok(slide.shapes.items.some(item => item.text?.startsWith('Compare the gate')));
  const member = roster.showOrder.items.find(item => item.slideId === '257');
  if (member) assert.equal(member.sectionId,roster.sections.items[changed ? 1 : 0].id);
  return [order,...roster.sections.items.map(section => section.count)];
});

scenario('RQ-28','07',cmd('setShapeText',{...target,paragraphs:text('Revision 07')}),async ({render,read,changed}) => {
  const result = await render({page:1,width:320});
  assert.equal(result.slideId,'256');
  assert.equal(result.width,320);
  assert.equal(result.height,180);
  assert.equal(result.page,1);
  assert.equal(result.review.visualFidelityVerified,false);
  assert.equal((await read({scope:'shape',...target})).shape.text === 'Revision 07',changed);
  return result.sha256;
});

scenario('RQ-18 RQ-29','23',original => {
  const bytes = unzipSync(original)['ppt/media/image5.png'];
  return cmd('replaceImage',{...image,mimeType:'image/png',dataBase64:Buffer.from(bytes).toString('base64')});
},async ({read,changed,render,original,first,tool}) => {
  const shape = async shapeId => (await read({scope:'shape',slideId:'256',shapeId})).shape;
  const [one,other] = await Promise.all([shape('5'),shape('6')]);
  assert.equal(one.resourceId !== other.resourceId,changed);
  assert.equal(other.resourceId,'ppt/media/image.png');
  assert.equal((await shape('8')).resourceId,other.resourceId);
  if (changed) await assert.rejects(() => tool('document_render',{resource:other.resourceId,snapshot:first.snapshot}),/快照|版本/u);
  const resources = (await read({scope:'resources'})).resources.items;
  const parts = unzipSync(original);
  for (const [resource,source] of [[one.resourceId,changed ? 'ppt/media/image5.png' : other.resourceId],
    [other.resourceId,other.resourceId]]) {
    assert.equal(resources.find(entry => entry.partPath === resource).mimeType,'image/png');
    const imageBytes = await render({resource});
    assert.deepEqual(imageBytes,Buffer.from(parts[source]));
  }
  await assert.rejects(() => render({resource:'ppt/presentation.xml'}));
  await assert.rejects(() => render({resource:'ppt/media/ghost.png'}));
  return [one.nodeId,other.nodeId,digest(await render({resource:one.resourceId}))];
},undefined,{repeat:true,scoped:true});

scenario('RQ-19','02',batch(
  cmd('setShapeText',{slideId:'258',shapeId:'2',paragraphs:text('search-19 title')}),
  cmd('setShapeText',{slideId:'258',shapeId:'5',paragraphs:text('search-19 nested')}),
  cmd('setNotesText',{slideId:'258',paragraphs:text('search-19 notes')})),async ({read,changed,snapshot}) => {
  const options = {scope:'search',query:'search-19',snapshot};
  const matches = (await read(options)).matches.items;
  assert.deepEqual(matches.map(item => item.target),changed ? ['shape','shape','notes'] : []);
  assert.deepEqual(matches,(await read({...options,page:3})).matches.items);
  assert.deepEqual((await read({...options,page:2})).matches.items,[]);
  if (changed) {
    assert.deepEqual(matches.map(item => item.shape),['2','5','']);
    assert.equal((await read({scope:'shape',slideId:'258',shapeId:'5'})).shape.parentShapeId,'8');
  }
  return matches.map(item => item.nodeId);
});

scenario('RQ-06','07',batch(
  cmd('setShapeTransform',{...target,bounds:{x:1000000,y:1200000,width:6800000,height:700000}}),
  cmd('setShapeText',{...target,paragraphs:text('Changed heading')}),
  cmd('deleteShape',{slideId:'256',shapeId:'3'})),async ({read,changed,baseline,id,tool}) => {
  const compare = (against) => ({scope:'comparison',slideId:'256',against,limit:100});
  const result = await read(compare({path:baseline}));
  const reverse = JSON.parse((await tool('document_read',{id:undefined,path:baseline,pptx:compare({id})})).text).content.pptx;
  assert.equal(result.baseline.snapshot,reverse.current.snapshot);
  assert.equal(result.current.snapshot,reverse.baseline.snapshot);
  if (changed) {
    assert.equal(result.counts['shape-deleted'],1);
    assert.equal(reverse.counts['shape-added'],1);
    for (const kind of ['transform','text']) {
      const item = result.differences.items.find(item => item.kind === kind && item.shapeId === '2');
      const opposite = reverse.differences.items.find(item => item.kind === kind && item.shapeId === '2');
      assert.ok(item && opposite);
      assert.deepEqual(item.before,opposite.after);
      assert.deepEqual(item.after,opposite.before);
    }
  } else assert.equal(result.differences.total,0);
  return [result.counts['shape-deleted'],result.counts.text,result.counts.transform];
});

scenario('RQ-07','06',() => {
  const bytes = unzipSync(readFileSync(join(fixtures,file('06'))))['ppt/media/image.png'];
  return cmd('replaceImage',{...image,mimeType:'image/png',dataBase64:Buffer.from(bytes).toString('base64')});
},async ({read,changed}) => {
  const query = page => read({scope:'delivery',page,issueKind:'unavailable-image'});
  const first = await query(1);
  assert.equal(first.status,changed ? 'review-required' : 'blocked');
  assert.equal(first.issues.total,changed ? 0 : 1);
  if (!changed) assert.equal(first.issues.items[0].shapeId,'5');
  assert.equal((await query(2)).issues.total,0);
  return first.status;
}, bytes => {
  const parts = unzipSync(bytes);
  delete parts['ppt/media/image.png'];
  return Buffer.from(zipSync(parts));
});

scenario('RQ-17','85',cmd('setShapeTransform',{slideId:'258',shapeId:'79',
  bounds:{x:2600000,y:1800000,width:3900000,height:2200000},rotation:32,flipHorizontal:true}),
async ({read,changed,d,snapshot}) => {
  const slide = d.ast().presentation.slides[2];
  const root = slide.elements.find(e => e.id === '79');
  if (changed) assert.equal(root.rotation,32);
  const center = nestedCenter(slide);
  const query = (width,height) => read({scope:'region',snapshot,slideId:'258',
    region:{x:center.x-1,y:center.y-1,width,height}});
  await assert.rejects(() => query(-2,2));
  const hits = (await query(2,2)).hits.items;
  const hit = hits.find(item => item.shapeId === '71');
  assert.deepEqual(hit.groupPath,['79','78']);
  assert.equal(hit.intersection.length,4);
  for (const point of hit.intersection) {
    assert.ok(Math.abs(point.x-center.x)<1.001);
    assert.ok(Math.abs(point.y-center.y)<1.001);
  }
  return [hit.nodeId,hit.groupPath,hit.layer,hit.polygon.map(p => [Math.round(p.x),Math.round(p.y)])];
});

scenario('RQ-20','07',rename('Renamed object'),async ({read,changed,d}) => {
  const projected = (await read({scope:'shape',...target})).shape;
  const original = d.ast().presentation.slides[0].elements.find(item => item.id === target.shapeId);
  assert.equal(projected.name === 'Renamed object',changed);
  assert.deepEqual(projected.bounds,original.bounds);
  assert.deepEqual(projected.locks,original.locks);
  assert.deepEqual(projected.clickAction,original.clickAction);
  assert.deepEqual(projected.hoverAction,original.hoverAction);
  assert.equal(projected.rotation,original.rotation);
  return [projected.nodeId,projected.name,projected.bounds];
});

scenario('RQ-20-delete','07',cmd('deleteShape',target),async ({read,changed}) => {
  const lookup = () => read({scope:'shape',...target});
  if (changed) await assert.rejects(lookup,/失效/u);
  else assert.equal((await lookup()).shape.nodeId,'pptx:shape:256:2');
  return (await read({scope:'slide',page:1})).shapes.items.map(item => item.nodeId);
});

scenario('PC-144','14',cmd('moveSlide',{slideId:'257',position:4}),async ({read,changed}) => {
  const roster = await read({scope:'slides',detail:true});
  assert.deepEqual(roster.slides.items.map(item => item.slideId),changed ?
    ['256','258','259','260','257'] : ['256','257','258','259','260']);
  const slide = await read({scope:'slide',slideId:'257'});
  const member = roster.showOrder.items.find(item => item.slideId === '257');
  assert.equal(member.sectionId,roster.sections.items[changed ? 1 : 0].id);
  assert.equal(slide.slide.page,changed ? 5 : 2);
  return [slide.slide.page,slide.slide.nodeId,member.sectionId];
});

scenario('PC-150','14',cmd('setSlideHidden',{slideId:'257',hidden:true}),async ({read,changed}) => {
  const roster = await read({scope:'slides',detail:true});
  const member = roster.showOrder.items.find(item => item.slideId === '257');
  assert.equal((await read({scope:'slide',slideId:'257'})).slide.hidden,changed);
  assert.equal(member?.hidden ?? true,changed);
  assert.equal((await read({scope:'slide',slideId:'259'})).slide.hidden,false);
  return roster.slides.items.map(item => [item.nodeId,item.hidden]);
});

const prepare = (n, command) => bytes => {
  const input = openNative(file(n),bytes);
  try {
    input.apply(command);
    return input.serialize();
  } finally { input.close(); }
};

const masterPartPath = 'ppt/handoutMasters/handoutMaster1.xml';
scenario('RQ-02 PC-039','42',cmd('setAuxiliaryMasterPlaceholder',{ masterPartPath,shapeId:'2',
  bounds:{x:1016000,y:250000,width:1920000,height:400000} }), async ({read,changed}) => {
  const master = (masterPartPath,shapeId) => read({scope:'auxiliary-master',masterPartPath,shapeId});
  const handout = (await master(masterPartPath,'2')).shape;
  const notes = (await master('ppt/notesMasters/notesMaster1.xml','2')).shape;
  assert.equal(handout.placeholder.type,'hdr');
  assert.equal(handout.bounds.x,changed ? 1016000 : 635000);
  assert.equal(handout.text,'Harbor inspection');
  assert.equal(notes.text,'Inspection reference');
  assert.equal(handout.sourceAnchor.locator,masterPartPath + '#shape=2');
  assert.notEqual(notes.nodeId,handout.nodeId);
  return [handout.bounds,notes.bounds,notes.nodeId];
},undefined,{repeat:true});

const address = '0.0.1.0.2.0.2.0.2';
const equation = {slideId:'256',shapeId:'4',paragraph:0,equation:0};
scenario('RQ-11','49',cmd('setMathSlot',{...equation,address,expected:'4',text:'19'}),
  async ({read,changed}) => {
    const slot = address => read({scope:'math',...equation,address});
    const result = await slot(address);
    assert.equal(result.node.expected,changed ? '19' : '4');
    assert.equal(result.formula.paragraph,0);
    assert.equal(result.formula.equation,0);
    assert.equal((await slot('0.0.1.0')).node.name,'rad');
    assert.equal((await slot('0.0.1.0.2.0')).node.name,'rad');
    assert.equal((await slot('0.0.0')).node.expected,'x^2');
    return [result.formula.id,result.node.address,result.node.expected];
  },bytes => {
    const archive = unzipSync(bytes), part = 'ppt/slides/slide1.xml';
    const root = source => '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>' + source + '</m:e></m:rad>';
    archive[part] = Buffer.from(Buffer.from(archive[part]).toString().replace(/<m:den>(.*?)<\/m:den>/su,
      (_,source) => '<m:den>' + root(root(source)) + '</m:den>'));
    return Buffer.from(zipSync(archive));
  });

scenario('RQ-13 PC-063','05',cmd('setNotesText',{slideId:'256',paragraphs:[...text('First note'),...text('Second note')]}),
  async ({read,changed,d}) => {
    const slide = d.ast().presentation.slides[0];
    const result = await read({scope:'notes',slideId:'256'});
    assert.equal(result.slide.slideId,'256');
    const lines = result.notes.lines.items.map(item => item.text);
    assert.deepEqual(lines,changed ? ['First note','Second note'] : ['Speaker note 1 / Section A opening / full text retained.']);
    const others = slide.notes.elements.filter(element => element.placeholder?.type !== 'body').map(
      element => [element.id,element.placeholder?.type,element.text]);
    assert.deepEqual(others.map(item => item[1]),['sldImg','sldNum','dt']);
    assert.equal(others[2][2],'2026-12-16');
    return [result.notes.sourcePart,lines,others];
  },bytes => {
    const parts = unzipSync(bytes), path = 'ppt/notesSlides/notesSlide1.xml';
    const extra = '<p:sp><p:nvSpPr><p:cNvPr id="8" name="Date"/><p:cNvSpPr/>'
      + '<p:nvPr><p:ph type="dt" idx="2"/></p:nvPr></p:nvSpPr><p:spPr/>'
      + '<p:txBody xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
      + '<a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>2026-12-16</a:t></a:r></a:p></p:txBody></p:sp>';
    parts[path] = Buffer.from(Buffer.from(parts[path]).toString().replace('</p:spTree>',extra + '</p:spTree>'));
    return Buffer.from(zipSync(parts));
  });

const onPage = {x:781050,y:2466975,width:4429125,height:2343150};
scenario('RQ-16','23',cmd('setShapeTransform',{...image,bounds:onPage}),async ({read,changed}) => {
  const report = await read({scope:'quality',slideId:'256',issueKind:'outside'});
  const issues = report.issues.items.filter(item => item.shapeId === '5');
  assert.equal(issues.length,changed ? 0 : 1);
  const shape = (await read({scope:'shape',...image})).shape;
  assert.equal(shape.bounds.x,changed ? onPage.x : -7800000);
  return [shape.nodeId,shape.bounds.x,issues.length];
},prepare('23',cmd('setShapeTransform',{...image,bounds:{...onPage,x:-7800000}})));

const merge = cmd('mergeTableCells',{...image,startCellId:'5:cell:1:0',endCellId:'5:cell:1:1'});
const split = cmd('splitTableCell',{...image,cellId:'5:cell:1:0'});
for (const splitting of [false,true]) scenario(splitting ? 'RQ-24-split' : 'RQ-24-merge','07',splitting ? split : merge,
  async ({read,changed}) => {
    const merged = splitting !== changed;
    const cell = async column => (await read({scope:'table',...image,cellId:'5:cell:1:' + column})).cell;
    const [owner,covered,neighbor] = await Promise.all([cell(0),cell(1),cell(2)]);
    assert.equal(owner.columnSpan,merged ? 2 : 1);
    assert.equal(covered.covered,merged);
    assert.equal(covered.ownerCellId,merged ? owner.id : covered.id);
    if (merged) assert.equal(covered.text,undefined);
    else assert.equal(typeof covered.text,'string');
    return [owner.text,owner.columnSpan,covered.text,covered.ownerCellId,neighbor.text];
  },splitting ? prepare('07',merge) : undefined);

scenario('PC-083','34',cmd('processPictures',{slideId:'256',shapeIds:['4','5'],mode:'sharpen',amount:100}),
  async ({read,changed,original,render}) => {
    const parts = unzipSync(original);
    const picture = async (page,shapeId) => (await read({scope:'shape',page,shapeId})).shape;
    const pixels = async (page,shapeId) => digest(await render({resource:(await picture(page,shapeId)).resourceId}));
    const [a,b,c,d] = await Promise.all([pixels(1,'4'),pixels(1,'5'),pixels(1,'6'),pixels(2,'4')]);
    assert.equal(c,digest(parts['ppt/media/image1.png']));
    assert.equal(d,c);
    assert.equal(a !== c,changed);
    assert.equal(b !== digest(parts['ppt/media/image2.jpg']),changed);
    return [a,b,c,d];
  });

scenario('PC-022','32',cmd('setChartStyle',{slideId:'257',shapeId:'6',style:47}),async ({read,changed,original,d,phase}) => {
  const previous = openNative(file('32'),original);
  const expected = previous.ast().presentation.slides[1].elements.find(item => item.id === '6');
  const actual = d.ast().presentation.slides[1].elements.find(item => item.id === '6');
  const {chart} = await read({scope:'chart',slideId:'257',shapeId:'6'});
  assert.equal(chart.appearance.style,changed ? 47 : expected.chartAppearance.style);
  assert.deepEqual(actual.chartAppearance,{...expected.chartAppearance,style:chart.appearance.style});
  assert.deepEqual(actual.axes,expected.axes);
  assert.deepEqual(actual.sourceWorkbook,expected.sourceWorkbook);
  if (phase === 'reopen') {
    const path = 'ppt/charts/_rels/chart1.xml.rels';
    assert.deepEqual(Buffer.from(d.readPart(path)),Buffer.from(unzipSync(original)[path]));
  }
  previous.close();
  return [chart.appearance.style,chart.series.points.items];
});

const gauge = {slideId:'257',shapeId:'31',nodeId:'{EF3BFE3A-5852-4155-9CEF-04A7F37CD8D8}'};
const promote = cmd('changeDiagramNodeLevel',{...gauge,direction:'promote'});
for (const demote of [false,true]) scenario(demote ? 'RQ-08-demote' : 'RQ-08-promote','65',
  demote ? cmd('changeDiagramNodeLevel',{...gauge,direction:'demote'}) : promote,
  async ({read,changed}) => {
    const view = await read({scope:'diagram',page:2,shapeId:'31',detail:true,limit:100});
    const node = view.nodes.items.find(item => item.id === gauge.nodeId);
    const parent = view.nodes.items.find(item => item.id === node.hierarchy.parentId);
    assert.equal(parent.text,demote !== changed ? 'Shift lead' : 'Intake');
    assert.equal(node.hierarchy.depth,parent.hierarchy.depth+1);
    assert.ok(view.connections.items.some(edge => edge.sourceId === parent.id && edge.destinationId === node.id));
    assert.equal(view.nodes.items.find(item => item.text === 'Gauge audit').hierarchy.parentId,node.id);
    assert.notEqual(view.sourceParts.data,view.sourceParts.drawing);
    assert.match(view.sourceParts.data,/data2\.xml$/u);
    return [node.id,parent.id,node.hierarchy.depth];
  },demote ? prepare('65',promote) : undefined);

scenario('RQ-09','07',cmd('setTextBoxProperties',{...target,properties:{leftInset:48}}),
  async ({read,changed,snapshot}) => {
    const result = await read({scope:'layout',snapshot,...target});
    const box = result.boxes.items[0];
    const b = box.lines[0].bounds;
    assert.equal(b.x,changed ? 647700 + 48*12700 : 647700);
    assert.equal(box.overflow.x,0);
    const region = {x:b.x+50,y:b.y+50,width:100,height:100};
    const selection = await read({scope:'region',snapshot,page:1,detail:true,region});
    assert.ok(selection.hits.items.some(hit => hit.shapeId === target.shapeId));
    return [b.x,b.y,box.lineCount,box.overflow];
  });

const localBackground = cmd('setSlideBackground',{slideId:'256',background:{color:'#ADCF17'}});
for (const reset of [false,true]) scenario(reset ? 'RQ-10-clear' : 'RQ-10-override','40',reset ?
  cmd('setSlideBackground',{slideId:'256',background:null}) : localBackground,async ({read,changed}) => {
    const slide = (await read({scope:'slide',page:1})).slide;
    const layout = await read({scope:'master',layoutPartPath:slide.layout.partPath,detail:true});
    const master = await read({scope:'master',masterPartPath:slide.master.partPath,detail:true});
    assert.equal(slide.backgroundOrigin,reset !== changed ? 'slide' : 'layout');
    assert.equal(slide.background.fill.color,reset !== changed ? '#ADCF17' : '#CBE9F2');
    assert.equal(layout.layout.background.fill.color,'#CBE9F2');
    assert.equal(layout.layout.masterPartPath,master.master.partPath);
    assert.ok(layout.referencedBy.items.some(item => item.slideId === slide.slideId));
    return [slide.backgroundOrigin,slide.background.fill.color,layout.layout.nodeId,master.master.nodeId];
  },reset ? prepare('40',localBackground) : undefined);

scenario('RQ-25','17',cmd('deleteShape',target),async ({read,changed}) => {
  const result = await read({scope:'template',slideId:'256'});
  const title = result.slots.items.find(item => item.type === 'title');
  assert.equal(title.status,changed ? 'empty' : 'bound');
  assert.equal(title.shapeId,changed ? undefined : '2');
  assert.equal(title.binding.layoutPartPath,result.layoutPartPath);
  const shape = (await read({scope:'shape',slideId:'256',shapeId:'4'})).shape;
  assert.ok(shape.text);
  assert.ok(result.slots.items.every(item => item.shapeId !== '4'));
  return [title.status,title.binding.layoutShapeId,shape.nodeId,shape.text];
});

scenario('RQ-26','13',cmd('replaceTextMatch',{slideId:'256',shapeId:'3',paragraph:0,offset:7,length:11,
  search:'Calibration',replacement:'e\u0301gal'}),async ({read,changed}) => {
    const scope = {scope:'text',slideId:'256',shapeId:'3',paragraph:0};
    const value = await read(scope);
    const expected = changed ? 'e\u0301gal' : 'Calibration';
    assert.equal(value.text,'Before ' + expected + ' / Calibration after\nCalibration cached field');
    assert.equal(value.offsets.unit,'utf16');
    const selected = await read({...scope,paragraph:undefined,range:{start:7,end:7+expected.length}});
    assert.equal(selected.text,expected);
    if (changed) await assert.rejects(() => read({...scope,paragraph:undefined,range:{start:7,end:8}}));
    const linked = value.runs.items.find(item => item.hyperlink);
    assert.equal(linked.hyperlink.target,'https://reports.example.invalid/citations');
    assert.equal(linked.range.end,7+expected.length+3);
    return [value.text,linked.range,value.runs.items.find(item => item.text === '\n').range];
  });

function fromOriginal(n, inspect) {
  return source => {
    const input = openNative(file(n),source);
    try { return inspect(input.ast().presentation); } finally { input.close(); }
  };
}

const nativeChart = {slideId:'257',shapeId:'6'};
for (const filter of [true,false]) scenario(filter ? 'RQ-04' : 'Q-04','31',fromOriginal('31',deck => {
  const command = changeChartPoint(deck,nativeChart);
  return filter ? batch(command,cmd('setChartSeriesFilter',{...nativeChart,hiddenSeries:[0]})) : command;
}),async ({read,changed}) => {
  const selector = {scope:'chart',...nativeChart,seriesIndex:0};
  const {chart} = await read({...selector,pointIndex:1});
  assert.equal(chart.series.hidden,filter && changed);
  assert.equal(chart.series.valueFormula,"'Review Data'!$B$2:$B$4");
  assert.equal(chart.source.kind,'embedded');
  assert.equal(chart.series.selectedPoint.index,1);
  assert.equal(chart.series.selectedPoint.value,changed ? 71 : 39);
  assert.equal(chart.pointSource.reference,'B3');
  assert.equal(chart.pointSource.matchesCache,true);
  const all = (await read(selector)).chart.series;
  assert.deepEqual(all.points.items.map(point => point.index),[0,1,2]);
  assert.deepEqual(all.points.items.map(point => point.value),[42,changed ? 71 : 39,52]);
  const embedded = await read({scope:'chart',...nativeChart,detail:true});
  assert.equal(embedded.chart.source.kind,'embedded');
  return [all.valueFormula,all.hidden,all.points.items];
}, undefined, {repeat:!filter});

const thread = {slideId:'256',commentId:'{67D18DC0-BD0A-4EF5-9E89-41A2410AA182}'};
const author = {authorName:'Erin Lock',authorInitials:'EL',authorProviderId:'fictional-local',
  authorUserId:'erin-lock',createdAt:'2026-03-18T10:30:00.000Z'};
scenario('RQ-05','52',fromOriginal('52',deck => cmd('addModernCommentReaction',{...thread,...author,
  replyId:deck.slides[0].modernComments[0].replies[0].id,reactionType:'like'})),async ({read,changed}) => {
  const roster = (await read({scope:'comments',page:1,detail:true})).comments.items;
  assert.equal(roster.filter(item => item.kind === 'legacy').length,2);
  const root = roster.find(item => item.commentId === thread.commentId);
  assert.equal(root.kind,'modern');
  const reply = root.replies.items[0];
  const selected = await read({scope:'comments',page:1,commentId:reply.nodeId});
  assert.equal(selected.comment.parentNodeId,root.nodeId);
  assert.equal(selected.comment.reactionCount,changed ? 1 : 0);
  assert.equal(selected.comment.text,'Target reply');
  return [roster.map(item => [item.nodeId,item.reactionCount]),reply.commentId,reply.reactionCount];
},prepare('52',cmd('replyModernComment',{...thread,...author,text:'Target reply'})));

scenario('RQ-12','81',cmd('setImageCrop',{slideId:'256',shapeId:'87',crop:{left:6,right:5,top:2,bottom:1}}),
  async ({read,changed,render}) => {
  const model = (await read({scope:'model3d',page:1,shapeId:'87'})).models.items[0];
  assert.equal(model.resourceId,undefined);
  assert.equal(model.sources.embedded.validRelationship,false);
  assert.equal(model.preview,'fallback-picture');
  assert.equal(model.fallback.shapeId,'87');
  assert.equal(model.fallback.resourceId,model.raster.resourceId);
  const check = digest(await render({resource:model.fallback.resourceId}));
  assert.equal(model.fallback.editsAffectModelData,false);
  assert.equal(model.fallback.crop?.left === 6,changed);
  return [model.drawingId,model.fallback.resourceId,check,model.fallback.crop?.left];
},bytes => {
  const parts = unzipSync(bytes);
  const path = 'ppt/slides/slide1.xml';
  parts[path] = Buffer.from(Buffer.from(parts[path]).toString().replace('rIdEmbeddedPrism','rIdMissingPrism'));
  return Buffer.from(zipSync(parts));
});

scenario('RQ-23 PC-045','40',cmd('setSlideMasterPalette',{masterPartPath:'ppt/slideMasters/slideMaster1.xml',colors:{accent2:'#A24636'}}),
  async ({read,changed,d}) => {
    const view = await read({scope:'styles',page:1});
    const title = view.runs.items.find(item => item.shapeId === '2');
    const literal = view.runs.items.find(item => item.shapeId === '4');
    assert.equal(literal.effective.color,'#203C50');
    const theme = d.ast().presentation.slides[0].theme;
    assert.equal(theme.colorMap.accent1,'accent2');
    assert.equal(title.effective.color,theme.colors.accent2);
    assert.equal(title.effective.color === '#A24636',changed);
    const run = (await read({scope:'text',detail:true,...target})).paragraphs.items[0].runs.items[0];
    assert.equal(run.effective.color,title.effective.color);
    assert.equal(run.effective.textPaint.scheme,'accent1');
    return [title.effective.color,literal.effective.color,run.effective.textPaint.scheme];
  },bytes => {
    const parts = unzipSync(bytes), path = 'ppt/slides/slide1.xml';
    parts[path] = Buffer.from(Buffer.from(parts[path]).toString().replace('<a:srgbClr val="15364E"/>','<a:schemeClr val="accent1"/>'));
    return Buffer.from(zipSync(parts));
  });

const bookmark = {mediaShapeId:'90',bookmarkName:'Start'};
const initialAnimation = batch(
  cmd('setMediaBookmarks',{slideId:'256',shapeId:'90',bookmarks:[{name:'Start',timeMs:800}]}),
  cmd('addAnimation',{...target,preset:'fade',trigger:'onClick',delayMs:120}));
scenario('RQ-27','55',fromOriginal('55',deck => cmd('updateAnimation',{slideId:'256',
  animationId:deck.slides[0].animations[0].id,trigger:'mediaBookmark',...bookmark})),async ({read,changed}) => {
  const timing = await read({scope:'timing',page:1,detail:true});
  const effect = timing.animations.items[0];
  assert.equal(effect.trigger,changed ? 'mediaBookmark' : 'onClick');
  assert.equal(effect.targetShapeId,'2');
  assert.equal(effect.delayMs,120);
  if (changed) assert.deepEqual(effect.mediaBookmarkTrigger,bookmark);
  assert.equal(timing.transition.type,'fade');
  assert.equal(timing.transition.advanceOnClick,true);
  const media = (await read({scope:'shape',page:1,shapeId:'90'})).shape.media;
  assert.equal(media.bookmarks.items[0].timeMs,800);
  return [effect.id,effect.trigger,effect.delayMs,timing.transition];
},prepare('55',initialAnimation));

registerPptxAgentQueryCases({scenario,cmd,text,thread,author,fromOriginal});
registerPptxAgentCommandCases({scenario,cmd,batch,prepare,fromOriginal,text,thread,author});
registerPptxAgentMasterCases({scenario,cmd,batch,prepare,fromOriginal});
registerPptxAgentDiagramCases({scenario,cmd,batch,prepare,fromOriginal,text});
registerPptxHandoffCases({scenario,cmd,batch,prepare,fromOriginal,fixtures,file,openNative});
registerPptxAgentTimingCases({scenario,cmd,batch,prepare,fromOriginal});
registerPptxAgentTextCases({scenario,cmd,batch,prepare,fromOriginal,text});
registerPptxAgentChartCases({scenario,cmd,batch,prepare,fromOriginal});
registerPptxAgentArrangementCases({scenario,cmd,batch,prepare,fromOriginal});
registerPptxAgentPaintCases({scenario,cmd,batch,prepare,fromOriginal});
registerPptxAgentDrawingCases({scenario,cmd,batch,prepare,fromOriginal,text,fixtures,openNative});
registerPptxAgentMediaCases({scenario,cmd,batch,prepare,fixtures,fromOriginal,readOfficeFileAttachment});

async function run(engine,workspace,area,entry,route,name,original) {
  const key = entry.ids.replaceAll(' ','-') + '-' + route;
  const path = join(area,key + '.pptx');
  writeFileSync(path,original);
  const baseline = join(area,key + '-baseline.pptx');
  writeFileSync(baseline,original);
  let command;
  const owner = entry.scoped ? {session:(await engine.dispatch('session.new',{workspace,name:key})).id} : {};
  let id, d, first, reference;
  const call = (action, fields = {}) => engine.dispatch('document.' + action,{id,...owner,...fields});
  const tool = (name, args = {}) => invokeDocumentTool(engine, workspace, name, { id, ...args }, owner.session);
  const open = async () => {
    ({id} = await engine.dispatch('document.open',{workspace,path,...owner}));
    // Independent test oracle only. The Agent reads through the public document tool below.
    d = engine.tree.startById('mokrew.document.pptx').get(id).native;
    await call('mode',{edit:true});
  };
  const inspect = async (phase,changed) => {
    const state = d.state(), before = d.ast();
    const {revision} = await call('status');
    const current = JSON.parse((await tool('document_read')).text);
    const snapshot = current.content.snapshot;
    const read = async (pptx,page) => {
      const data = JSON.parse((await tool('document_read',{pptx,page})).text);
      assert.equal(data.document.revision,revision);
      assert.equal(data.content.revision,state.revision);
      assert.equal(data.content.snapshot,snapshot);
      assert.equal(data.document.readSource,'live');
      return data.content.pptx;
    };
    const render = async fields => {
      const result = await tool('document_render',{...fields,snapshot});
      const token = result.resources[0];
      const bytes = engine.resources.bytes(token);
      if (owner.session) {
        const registration = engine.resources.get(token,{sessionId:owner.session,workspaceId:workspace});
        const stream = engine.resources.stream(token,new AbortController().signal);
        const chunks = [];
        for await (const chunk of stream.body) chunks.push(chunk);
        assert.ok(stream.size > 0 && stream.size === bytes.length);
        assert.equal(registration.file,digest(bytes));
        assert.equal(stream.asset.file,registration.file);
        assert.deepEqual(Buffer.concat(chunks),bytes);
      }
      if (fields.resource) return bytes;
      const data = JSON.parse(result.text);
      assert.equal(data.snapshot,snapshot);
      assert.equal(data.revision,state.revision);
      assert.equal(data.sha256,digest(bytes));
      return data;
    };
    const reject = async (invalid,expected) => {
      const args = {revision,command:invalid};
      const invoke = () => route === 'command' ? call('command',args) : tool('document_edit',args);
      await assert.rejects(invoke,expected);
      assert.equal((await call('status')).revision,revision);
      assert.equal(d.ast(),before);
      assert.deepEqual(d.state(),state);
    };
    const saved = phase === 'reopen' ? readFileSync(path) : undefined;
    const resource = async (resource,mime) => {
      assert.ok(owner.session);
      const asset = await call('resource',{workspace,resource,revision});
      assert.equal(asset.mime,mime);
      const bytes = Buffer.from(asset.base64,'base64');
      assert.ok(bytes.length);
      assert.deepEqual(bytes,Buffer.from(d.readPreviewResource(resource).bytes));
      await assert.rejects(() => call('resource',{workspace,resource,revision:revision+1}),/版本/u);
      return [bytes.length,digest(bytes)];
    };
    const context = {phase,changed,d,original,read,render,snapshot,tool,call,baseline,id,
      command,reject,saved,first,reference,resource,revision};
    const projected = await entry.inspect(context);
    if (entry.repeat && ['before','changed','reopen'].includes(phase)) {
      assert.deepEqual(await entry.inspect(context),projected);
    }
    assert.equal(d.ast(),before);
    assert.deepEqual(d.state(),state);
    if (phase !== 'reopen') assert.deepEqual(readFileSync(path),original);
    return {projected,revision,snapshot};
  };
  await open();
  try {
    command = typeof entry.command === 'function' ? await entry.command(original,call) : entry.command;
    if (entry.compare) reference = (await call('open',{workspace,path:baseline})).id;
    const inverse = entry.inverse?.(d.ast().presentation);
    const before = await inspect('before',false);
    first = before;
    const perform = (revision,edit = command) => route === 'command' ? call('command',{command:edit,revision})
      : tool('document_edit',{command:edit,revision});
    await perform(before.revision);
    let changed = await inspect('changed',true);
    assert.notDeepEqual(changed.projected,before.projected);
    assert.equal(changed.revision,before.revision + 1);
    assert.notEqual(changed.snapshot,before.snapshot);
    await assert.rejects(() => perform(before.revision));
    await assert.rejects(() => tool('document_read',{pptx:{scope:'slides',limit:1,offset:1,snapshot:before.snapshot}}),/快照/u);
    if (inverse) {
      await perform(changed.revision,inverse);
      const restored = await inspect('restored',false);
      assert.deepEqual(restored.projected,before.projected);
      await call('command',{direction:'undo',revision:restored.revision});
      const recovered = await inspect('recovered',true);
      assert.deepEqual(recovered.projected,changed.projected);
      changed = recovered;
    }
    await call('command',{direction:'undo',revision:changed.revision});
    const undo = await inspect('undo',false);
    assert.deepEqual(undo.projected,before.projected);
    await assert.rejects(() => tool('document_render',{page:1,width:320,snapshot:changed.snapshot}),/快照/u);
    await call('command',{direction:'redo',revision:undo.revision});
    const redo = await inspect('redo',true);
    assert.deepEqual(redo.projected,changed.projected);
    await call('save',{revision:redo.revision});
    const saved = readFileSync(path);
    assert.notDeepEqual(saved,original);
    const left = unzipSync(original), right = unzipSync(saved);
    const changedParts = [...new Set([...Object.keys(left),...Object.keys(right)])].filter(
      part => !left[part] || !right[part] || digest(left[part]) !== digest(right[part]));
    assert.ok(changedParts.length);
    await call('discard');
    await open();
    const reopened = await inspect('reopen',true);
    assert.notEqual(reopened.snapshot,redo.snapshot);
    assert.deepEqual(reopened.projected,changed.projected);
    // Keep the actual exchanged file for the independent desktop/External handoff.
    if (entry.ids.startsWith('AB-04-')) writeFileSync(join(output,key + '.pptx'),saved);
    writeFileSync(join(output,key + '.json'),JSON.stringify({ids:entry.ids,name,route,command:command.kind,
      revisions:[before,changed,undo,redo,reopened].map(v => v.revision), before:before.projected,
      changed:changed.projected, changedParts, input:digest(original), output:digest(saved)},null,2) + '\n');
    return saved;
  } finally {
    await call('discard');
    if (reference) await call('discard',{id:reference});
  }
}

test('PPTX Agent validates nested drawing paths in the current authorized snapshot', () =>
  withAgentWorkspace(output, async (dir, runtime) => {
    const { id: workspace } = await runtime.dispatch('workspace.add', { path: dir });
    const session = async name => (await runtime.dispatch('session.new', { workspace, name })).id;
    const owner = await session('Editor'), other = await session('Reviewer');
    const context = id => runtime.tree.startById('mokrew.documents').context({ workspace, session: id }, new AbortController().signal);
    const editor = context(owner), reviewer = context(other);
    const bytes = readFileSync(join(fixtures, file('85')));
    const open = async (name, source) => {
      const path = join(dir, name + '.pptx');
      writeFileSync(path, source);
      return (await runtime.dispatch('document.open', { workspace, path, session: owner })).id;
    };
    const id = await open('groups', bytes);
    await runtime.dispatch('document.mode', { id, session: owner, edit: true });
    let calls = 0;
    const read = async (pptx, documentId = id, ctx = editor) => {
      const turn = { ...ctx, turnId: 'read-groups', callId: 'query-' + ++calls };
      return JSON.parse((await invokeInTurn(runtime, turn, 'document_read', { id: documentId, pptx })).text);
    };
    const page = { scope: 'slide', slideId: '258' };
    const { content, document } = await read(page);
    const query = shapeId => ({ scope: 'shape', slideId: page.slideId, snapshot: content.snapshot, shapeId, detail: true,
      groupPath: content.pptx.shapes.items.find(s => s.shapeId === shapeId).groupPath });
    const child = query('71');
    const { groupPath: expectedPath, ...byId } = child;
    assert.deepEqual(expectedPath, ['79', '78']);
    const { shape } = (await read(child)).content.pptx;
    assert.equal(shape.name, 'Blueprint intake');
    assert.deepEqual(shape.groupPath, expectedPath);
    assert.deepEqual((await read(byId)).content.pptx.shape, shape);
    assert.deepEqual((await read(query('75'))).content.pptx.shape.groupPath, []);
    await assert.rejects(read(child, id, reviewer), /不属于当前会话/u);
    await assert.rejects(read({ ...child, groupPath: '79/78' }), /pptx\.groupPath/u);
    for (const groupPath of [[], ['78'], ['78', '79'], ['79', '78', '71'], ['79', 78]]) {
      await assert.rejects(read({ ...child, groupPath }), /组合路径/u);
    }
    await assert.rejects(read({ ...child, shapeId: 'missing' }), /不存在/u);
    await runtime.dispatch('document.command', { id, session: owner, revision: document.revision,
      command: cmd('setShapeName', { slideId: page.slideId, shapeId: child.shapeId, name: 'Revised intake' }) });
    await assert.rejects(read(child), /快照/u);
    const { snapshot } = (await read(page)).content;
    assert.equal((await read({ ...child, snapshot })).content.pptx.shape.name, 'Revised intake');

    // A group path is a precondition. It must never select one of two objects with the same ID.
    const parts = unzipSync(bytes), part = 'ppt/slides/slide3.xml';
    const xml = Buffer.from(parts[part]).toString('utf8').replace('<p:cNvPr id="73"', '<p:cNvPr id="76"');
    parts[part] = Buffer.from(xml);
    const duplicate = await open('duplicate', zipSync(parts));
    const conflict = (await read(page, duplicate)).content;
    assert.equal(conflict.pptx.shapes.items.filter(s => s.shapeId === '76').length, 2);
    await assert.rejects(read({ ...query('76'), snapshot: conflict.snapshot }, duplicate), /形状 ID 重复/u);
  }));

test('PPTX live Agent reads after document.command and document_edit', async t => {
  await withAgentWorkspace(output, async (area, engine) => {
    const { id:workspace } = await engine.dispatch('workspace.add',{path:area});
    for (const entry of scenarios) {
      // Fixture mutations may generate IDs and ZIP timestamps. Compare both routes on identical bytes.
      let name, original, reference;
      for (const route of ['command','tool']) {
        await t.test(entry.ids + ' ' + route,async () => {
          name ??= file(entry.n);
          original ??= entry.changeSource(readFileSync(join(fixtures,name)));
          const saved = await run(engine,workspace,area,entry,route,name,Buffer.from(original));
          if (route === 'command') reference = saved;
          else if (reference && digest(reference) !== digest(saved)) {
            const path = join(output,entry.ids.replaceAll(' ','-'));
            writeFileSync(path + '-command.pptx',reference);
            writeFileSync(path + '-tool.pptx',saved);
            const comparison=checkPptxRouteEquivalence(original,reference,saved);
            const folder=join(output,'comparisons');
            mkdirSync(folder,{recursive:true});
            writeFileSync(join(folder,entry.ids.replaceAll(' ','-')+'.json'),JSON.stringify(comparison,null,2)+'\n');
          }
        });
      }
    }
  });
});
