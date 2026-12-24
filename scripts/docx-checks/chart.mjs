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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import {trackingInputs,trackingCase,trackingTarget} from '../docx-chart-tracking-fixture.mjs';
import {styledChart,style,theme,colors,relations,pointPaletteChart} from '../docx-chart-style-fixture.mjs';

const checkFiles = documentCheck('docx', 'chart');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readChartWorkbookValues } = await installed('document/dist/drawing/chartWorkbook.js');
const { OOXML_NAMESPACE, findOoxmlElements, getOoxmlAttribute } = await installed('document/dist/opc/ooxml/index.js');

const samples = checkFiles.root;
const output = checkFiles.output;
const name = 'docx-45-pressure-trends-during-drawdown.docx';
const input = readFileSync(join(samples, '__echoink_document_fixtures__', 'docx', name));
const chartPart = 'word/charts/inspection-pressure.xml';
const workbookPart = 'word/embeddings/Microsoft_Excel_Sheet1.xlsx';
const oldRange = "'Review Data'!$B$2:$B$4";
const range = "'Review Data'!$D$2:$D$4";
const original = () => open(name, input);
const chartDrawings = word => word.blocks.flatMap(block =>
  (block.runs ?? []).map(run => run.image).filter(image => image?.drawingKind === 'chart'));
const drawings = session => chartDrawings(session.ast().word);
const plot = session => drawings(session)[0].chart.plots[0];
const series = session => plot(session).series[0];
const update = changes => ({ kind: 'word.updateChart', drawingId: '11', ...changes });
const editSeries = changes => update({ embeddedSeries: { plotIndex: 0, seriesIndex: 0, ...changes } });
const nativeText = (session, part) => Buffer.from(session.readPart(part)).toString();
const xmlPart = (snapshot, path) => snapshot.xmlParts.find(part => part.path === path);
const insert = (title, chartType = 'pie') => ({
  kind: 'word.insertChart', title, chartType,
  series: [{ name: 'Stage totals', categories: ['Pump', 'Return', 'Reserve'], values: [12, 7, 5] }],
});
const nativeBatch = commands => ({ kind: 'document.batch', commands });

function save(name, buffer) {

  writeFileSync(join(output, name + '.docx'), buffer);
}

test('DOCX-P254 reads the independent name, category and value source ranges', () => {
  const session = original();
  assert.equal(series(session).nameFormula, "'Review Data'!$B$1");
  assert.equal(series(session).categoryFormula, "'Review Data'!$A$2:$A$4");
  assert.equal(series(session).valueFormula, oldRange);
  assert.equal(plot(session).series[1].valueFormula, "'Review Data'!$C$2:$C$4");
  assert.equal(drawings(session)[0].partPath, chartPart);
  assert.equal(drawings(session)[0].placement, 'inline');
});
test('DOCX-P255 retains original cached series and chart axes', () => {
  const session = original();
  assert.deepEqual(series(session).categories, ['Batch 31', 'Batch 32', 'Batch 33']);
  assert.deepEqual(plot(session).series.map(item => item.values), [[42, 39, 52], [35, 35, 35]]);
  assert.equal(drawings(session)[0].chart.axes.length, 2);
  assert.deepEqual(session.serialize(), input);
});
test('DOCX-P256 resolves the chart workbook relative to its chart part', () => {
  const session = original();
  assert.deepEqual(drawings(session)[0].chart.workbook,
    { kind: 'embedded', relationshipId: 'rId1', partPath: workbookPart });
  assert.deepEqual(readChartWorkbookValues(session.readPart(workbookPart), oldRange, 3), [42, 39, 52]);
});

function trip(id, description, command, verify) {
  test(id + ' ' + description, () => {
    const session = original();
    const before = session.ast();
    const operation = command(session);
    const change = session.apply(operation);
    assert.ok(change.changed && change.changedNodeIds.length);
    const after = session.ast();
    if (operation.kind === 'word.insertChart') {
      assert.equal(xmlPart(after, drawings(session)[1].partPath).modified, true);
      assert.strictEqual(xmlPart(after, chartPart).tree, xmlPart(before, chartPart).tree);
      assert.equal(xmlPart(after, '[Content_Types].xml').modified, true);
    } else {
      assert.strictEqual(after.mainPart, before.mainPart);
      assert.equal(xmlPart(after, chartPart).modified, true);
      assert.notStrictEqual(xmlPart(after, chartPart).tree, xmlPart(before, chartPart).tree);
    }
    verify(session);
    const saved = session.serialize();
    assert.ok(session.undo());
    assert.deepEqual(session.serialize(), input);
    assert.ok(session.redo());
    assert.deepEqual(session.serialize(), saved);
    verify(open(name, saved));
    save(id.toLowerCase(), saved);
  });
}

trip('DOCX-E185', 'inserts a classic chart part and an editable workbook', session => ({
  kind: 'word.insertChart', title: 'Valve staging', chartType: 'pie', series: [
    { name: 'Stage totals', categories: ['Pump', 'Return', 'Reserve'], values: [12, 7, 5] },
  ], afterParagraphId: session.ast().word.blocks.find(block => block.text?.startsWith('Batch 33')).id,
}), session => {
  const [old, added] = drawings(session);
  assert.equal(old.partPath, chartPart);
  assert.deepEqual(session.readPart(chartPart), original().readPart(chartPart));
  assert.notEqual(old.drawingId, added.drawingId);
  assert.equal(added.chart.title, 'Valve staging');
  assert.equal(added.chart.plots[0].type, 'pie');
  assert.deepEqual(added.chart.plots[0].series[0].values, [12, 7, 5]);
  assert.equal((nativeText(session, added.partPath).match(/<c:dPt>/gu) ?? []).length, 3);
  assert.match(nativeText(session, added.partPath), /<c:legend>.*<c:legendPos val="r"/su);
  const reference = added.chart.plots[0].series[0].valueFormula;
  assert.deepEqual(readChartWorkbookValues(session.readPart(added.chart.workbook.partPath), reference, 3), [12, 7, 5]);
  assert.ok(nativeText(session, '[Content_Types].xml').includes('PartName="/' + added.chart.workbook.partPath + '"'));
});

trip('DOCX-E186', 'repoints a real series to another range on the same sheet', () =>
  editSeries({ valueFormula: range }), session => {
    assert.equal(series(session).valueFormula, range);
    assert.deepEqual(series(session).values, [46, 47, 58]);
    assert.deepEqual(plot(session).series[1].values, [35, 35, 35]);
    assert.deepEqual(session.readPart(workbookPart), original().readPart(workbookPart));
    assert.ok(nativeText(session, chartPart).includes(range));
  });

trip('DOCX-E187', 'converts a column plot to native line without changing axes or workbook', () =>
  update({ chartType: 'line' }), session => {
    assert.equal(plot(session).type, 'line');
    assert.equal(plot(session).grouping, 'standard');
    assert.deepEqual(plot(session).axisIds, plot(original()).axisIds);
    assert.deepEqual(series(session).values, [42, 39, 52]);
    assert.deepEqual(session.readPart(workbookPart), original().readPart(workbookPart));
    assert.match(nativeText(session, chartPart), /<c:lineChart>/u);
    assert.doesNotMatch(nativeText(session, chartPart), /<c:barDir/u);
    assert.equal((nativeText(session, chartPart).match(/<a:ln w="25400">/gu) ?? []).length, 2);
  });

trip('DOCX-E188', 'updates the native rich title independently of the axis title', () =>
  update({ title: 'Pressure verification' }), session => {
    assert.equal(drawings(session)[0].chart.title, 'Pressure verification');
    assert.ok(drawings(session)[0].chart.axes.some(axis => axis.title === 'Pressure (kPa)'));
    assert.match(nativeText(session, chartPart), /<a:t>Pressure verification<\/a:t>/u);
  });

trip('DOCX-E189', 'updates the numeric workbook cells and matching cache in one native write', () =>
  editSeries({ values: [40, 44, 57] }), session => {
    assert.deepEqual(series(session).values, [40, 44, 57]);
    const before = original().readPart(workbookPart);
    const after = session.readPart(workbookPart);
    assert.deepEqual(readChartWorkbookValues(after, oldRange, 3), [40, 44, 57]);
    assert.deepEqual(readChartWorkbookValues(after, range, 3), [46, 47, 58]);
    const prior = unzipSync(before);
    const saved = unzipSync(after);
    assert.deepEqual(Object.keys(prior).sort(), Object.keys(saved).sort());
    const changes = Object.keys(prior).filter(path => !Buffer.from(prior[path]).equals(saved[path]));
    assert.ok(changes.includes('xl/worksheets/sheet1.xml'));
    assert.ok(changes.every(path => ['xl/workbook.xml', 'xl/worksheets/sheet1.xml'].includes(path)));
  });

test('DOCX-K-171 newly staged chart cells survive repeated updates, history and cold reopen', () => {
  const session = original();
  session.apply(insert('Data in progress'));
  const added = drawings(session).find(item => item.chart.title === 'Data in progress');
  const path = added.chart.workbook.partPath;
  const target = added.drawingId;
  const values = current => drawings(current).find(item => item.drawingId === target).chart.plots[0].series[0].values;
  const change = row => ({ ...editSeries({values:row}), drawingId:target });
  const initial = session.ast();
  assert.ok(initial.embeddedWorkbooks.find(item => item.path === path)?.seed);
  session.apply(change([2, 4, 6]));
  session.apply(change([3, 6, 9]));
  const staged = session.ast().embeddedWorkbooks.find(item => item.path === path);
  assert.ok(Object.isFrozen(staged.changes));
  assert.deepEqual(values(session), [3, 6, 9]);
  assert.ok(session.undo());
  assert.deepEqual(values(session), [2, 4, 6]);
  assert.ok(session.undo());
  assert.deepEqual(values(session), [12, 7, 5]);
  assert.ok(session.redo() && session.redo());
  const verify = (current, wanted) => {
    const saved = current.serialize();
    const reopened = open(name, saved);
    const ref = added.chart.plots[0].series[0].valueFormula;
    assert.deepEqual(values(reopened), wanted);
    assert.deepEqual(readChartWorkbookValues(unzipSync(saved)[path], ref, 3), wanted);
    assert.deepEqual(unzipSync(saved)[workbookPart], unzipSync(input)[workbookPart]);
    return reopened;
  };
  const current = verify(session, [3, 6, 9]);
  current.apply(change([5, 10, 15]));
  verify(current, [5, 10, 15]);
});

test('external or mismatched chart references and writes overlapping another series leave the original bytes intact', () => {
  const session = original();
  assert.throws(() => session.apply(editSeries({ valueFormula: "'[outside.xlsx]Sheet1'!A2:A4" })), /local cell range/u);
  assert.throws(() => session.apply(editSeries({ valueFormula: "'Review Data'!D2:D3" })), /category count/u);
  assert.deepEqual(session.serialize(), input);
  session.apply(editSeries({ valueFormula: "'Review Data'!$C$2:$C$4" }));
  const saved = session.serialize();
  assert.throws(() => session.apply(editSeries({ values: [40, 44, 57] })), /share these cells/u);
  assert.deepEqual(session.serialize(), saved);
});

test('chart drawing, plot and OPC relationship drafts compile together and roll back as a group', async () => {
  const session = original();
  const before = session.ast();
  const edits = [
    editSeries({ valueFormula: range }),
    editSeries({ values: [49, 55, 61] }),
    update({ title: 'Pressure verification', chartType: 'line' }),
    insert('Valve staging'),
    insert('Valve pressure totals', 'bar'),
  ];
  const invalid = update({ drawingId: '99999', title: 'Invalid chart' });
  assert.throws(() => session.apply(nativeBatch([...edits, invalid])), /drawing was not found: 99999/u);
  assert.strictEqual(session.ast(), before);
  assert.deepEqual(session.serialize(), input);

  const receipt = session.apply(nativeBatch(edits));
  assert.ok(receipt.changed);
  assert.equal(session.state().revision, 1);
  const after = session.ast();
  const charts = chartDrawings(after.word);
  const [existing, pie, bar] = charts;
  assert.deepEqual(charts.map(item => item.chart.title), ['Pressure verification', 'Valve staging', 'Valve pressure totals']);
  assert.deepEqual(charts.map(item => item.chart.plots[0].type), ['line', 'pie', 'bar']);
  assert.deepEqual(existing.chart.plots[0].series[0].values, [49, 55, 61]);
  assert.equal(new Set(charts.map(item => item.partPath)).size, 3);
  assert.equal(new Set(charts.map(item => item.chart.workbook.partPath)).size, 3);
  assert.deepEqual(chartDrawings(session.preview().word), charts);
  const nativeTree = xmlPart(after, existing.partPath).tree;
  assert.equal(findOoxmlElements(nativeTree, OOXML_NAMESPACE.chart, 'lineChart').length, 1);
  assert.equal(findOoxmlElements(nativeTree, OOXML_NAMESPACE.chart, 'barChart').length, 0);
  const relationships = xmlPart(after, 'word/_rels/document.xml.rels');
  assert.equal(relationships.modified, true);
  for (const chart of [pie, bar]) {
    const name = chart.partPath.split('/').at(-1);
    const chartRelPart = xmlPart(after, `word/charts/_rels/${name}.rels`);
    assert.equal(chartRelPart.modified, true);
  }

  const binaryResources = new Map(Object.entries(unzipSync(input)));
  for (const { chart } of charts) {
    const path = chart.workbook.partPath;
    binaryResources.set(path, session.readPart(path));
  }
  const detached = compileDocxArchive(after, binaryResources);
  assert.deepEqual(unzipSync(detached), unzipSync(session.serialize()));
  const reopened = open(name, detached);
  assert.deepEqual(drawings(reopened), charts);
  const beforeSchema = await original().validateSchema();
  const afterSchema = await reopened.validateSchema();
  const diagnostic = ({ part, detail, xpath }) => ({ part, detail, xpath: xpath?.replace('/c:barChart/', '/c:lineChart/') });
  assert.equal(afterSchema.checkedParts, beforeSchema.checkedParts + 2);
  assert.deepEqual(afterSchema.issues.map(diagnostic), beforeSchema.issues.map(diagnostic));
  assert.deepEqual(readChartWorkbookValues(binaryResources.get(workbookPart), range, 3), [49, 55, 61]);
  assert.ok(session.undo());
  assert.strictEqual(session.ast(), before);
  assert.ok(session.redo());
  assert.strictEqual(session.ast(), after);
  save('docx-45-chart-ast-combination', detached);
});

test('Strict DOCX creates Strict chart and worksheet parts without adding new schema diagnostics', async () => {
  const fixture = 'docx-37-canal-service-notice-strict.docx';
  const input = readFileSync(join(samples, '__echoink_document_fixtures__', 'docx', fixture));
  const session = open(fixture, input);
  assert.equal(session.ast().word.documentFamily, 'strict');
  session.apply(insert('Canal service totals', 'line'));
  const snapshot = session.ast();
  const chart = drawings(session).find(drawing => drawing.chart.title === 'Canal service totals');
  assert.ok(chart);
  const rootNamespace = OOXML_NAMESPACE.strictChart;
  const nativePart = xmlPart(snapshot, chart.partPath);
  const [plotNode] = findOoxmlElements(nativePart.tree, rootNamespace, 'lineChart');
  assert.ok(plotNode && nativePart.modified);
  const [workbookRef] = findOoxmlElements(nativePart.tree, rootNamespace, 'externalData');
  assert.equal(getOoxmlAttribute(workbookRef, OOXML_NAMESPACE.strictRelationshipAttributes, 'id'), chart.chart.workbook.relationshipId);
  const workbook = chart.chart.workbook.partPath;
  const values = chart.chart.plots[0].series[0].valueFormula;
  assert.deepEqual(readChartWorkbookValues(session.readPart(workbook), values, 3), [12, 7, 5]);
  const saved = session.serialize();
  const reopened = open(fixture, saved);
  assert.deepEqual(drawings(reopened), drawings(session));
  const schema = await reopened.validateSchema(undefined, chart.partPath);
  assert.deepEqual([schema.family, schema.checkedParts, schema.invalidParts, schema.issueCount], ['strict', 1, 0, 0], JSON.stringify(schema));
  save('docx-37-strict-chart-reopen', saved);
});

test('DOCX-K-169 cancelling workbook and relationship transactions never publishes a partial chart',async()=>{
  const {channel}=await import('node:diagnostics_channel');
  const engine=channel('mokrew.docx.engine'),evidence=[];
  const add={kind:'word.insertChart',title:'Independent report',chartType:'pie',
    series:[{name:'Amounts',categories:['West','East'],values:[3,8]}],
    afterParagraphId:original().ast().word.blocks.find(block=>block.text?.startsWith('Batch 33')).id};
  for(const [stage,command] of [['project-document',editSeries({values:[40,44,57]})],
    ['project-document',add],['command-changed',add]]){
    const controller=new AbortController(),s=original();
    const before=s.ast(), state=s.state(),events=[];
    const listen=e=>{events.push(e.stage);if(e.stage===stage)controller.abort()};
    engine.subscribe(listen);
    try {
      assert.throws(()=>s.apply(command,{signal:controller.signal}),{name:'AbortError'});
    } finally {engine.unsubscribe(listen)}
    assert.ok(events.includes(stage)&&!events.includes('publish'));
    assert.strictEqual(s.ast(),before);
    assert.deepEqual(s.state(),state);
    assert.deepEqual(s.serialize(),input);
    const receipt=s.apply(command);
    assert.ok(receipt.changed);
    const changed=s.ast();
    assert.ok(s.undo());assert.strictEqual(s.ast(),before);
    assert.ok(s.redo());assert.strictEqual(s.ast(),changed);
    const bytes=s.save();
    s.close();
    const cold=open(name,bytes);
    if(command===add){
      const fresh=drawings(cold).find(d=>d.chart.title===add.title);
      assert.ok(fresh);
      assert.deepEqual(fresh.chart.plots[0].series[0].values,[3,8]);
      assert.ok(cold.readPart(fresh.partPath).length);
      const workbook=fresh.chart.workbook.partPath;
      assert.notEqual(workbook,workbookPart);
      assert.deepEqual(readChartWorkbookValues(cold.readPart(workbook),fresh.chart.plots[0].series[0].valueFormula,2),[3,8]);
    } else {
      assert.deepEqual(series(cold).values,[40,44,57]);
      assert.deepEqual(readChartWorkbookValues(cold.readPart(workbookPart),oldRange,3),[40,44,57]);
    }
    cold.close();
    evidence.push({stage,command:command.kind,events,parts:receipt.changedParts});
  }
  writeFileSync(join(output,'cancellation.json'),JSON.stringify(evidence,null,2))
});

test('inserting a chart between paragraphs with positional IDs preserves every existing address', () => {
  const fixture = 'docx-01-operations-handbook.docx';
  const source = readFileSync(join(samples, '__echoink_document_fixtures__', 'docx', fixture));
  const session = open(fixture, source);
  const paragraphs = doc => doc.ast().word.blocks.filter(block => block.type === 'paragraph').map(p => p.id);
  const before = paragraphs(session);
  assert.ok(before.length > 2);
  session.apply({ ...insert('Pressure'), afterParagraphId: before[0] });
  const withChart = paragraphs(session);
  assert.equal(withChart.length, before.length + 1);
  assert.equal(new Set(withChart).size, withChart.length);
  assert.deepEqual([withChart[0], ...withChart.slice(2)], before);
  assert.ok(session.undo());
  assert.deepEqual(paragraphs(session), before);
  assert.ok(session.redo());
  assert.deepEqual(paragraphs(open(fixture, session.serialize())), withChart);
});

for(const flag of [undefined,'false','1','off'])test('chart references follow '+(flag??'implicit true')+' on the settings relationship',()=>{
  const original=trackingCase(...trackingInputs.map(file=>readFileSync(join(samples,'__echoink_document_fixtures__','docx',file))),flag);
  const enabled=flag===undefined||flag==='1';
  const session=open(name,original);
  assert.equal(session.ast().word.settings.officeSettings.chartTrackingRefBased,enabled);
  const initial=series(session);
  assert.deepEqual(initial.pointColors,{0:'#AB1479',1:'#139157'});
  const check=doc=>{
    const s=series(doc);
    assert.deepEqual(s.values,[39,52,68]);
    assert.deepEqual(s.pointColors,enabled?{0:'#139157'}:initial.pointColors);
    assert.deepEqual(s.dataLabels.points.map(p=>[p.index,p.textSource.value]),enabled?[[0,'From B3']]:[[0,'From B2'],[1,'From B3']]);
    assert.deepEqual(plot(doc).series[1].values,[35,35,35]);
  };
  session.apply(editSeries({valueFormula:trackingTarget}));check(session);
  assert.ok(session.undo());assert.deepEqual(session.serialize(),Buffer.from(original));
  assert.ok(session.redo());check(open(name,session.serialize()));
  session.apply(editSeries({valueFormula:range}));
  assert.deepEqual(series(session).pointColors,enabled?undefined:initial.pointColors);
  assert.deepEqual(series(session).dataLabels.points,enabled?undefined:initial.dataLabels.points);
});

test('Word chart roles bind theme colors, repeat variations, and retain separate style parts',async()=>{
  const source=styledChart(input);
  const session=open(name,source);
  const read=doc=>doc.read({scope:'drawings',id:'11'}).word.item.chart;
  const original=read(session);
  assert.equal(original.stylePart.partPath,style);
  assert.equal(original.stylePart.id,'574');
  assert.equal(original.stylePart.roles.dataPointLine.line,'#9B5E26');
  assert.equal(original.stylePart.roles.dataLabel.text,'#AB135B');
  assert.equal(original.stylePart.roles.categoryAxis.text,'#14589D');
  assert.equal(original.stylePart.roles.valueAxis.text,'#5B2777');
  assert.equal(original.colorStyle.partPath,colors);
  assert.deepEqual(original.colorStyle.cycle,['#3CA474','#1E523A']);
  assert.deepEqual(original.colorStyle.colors,[{kind:'schemeClr',value:'accent1',resolved:'#3CA474'}]);
  assert.equal(original.plots[0].series[2].valueFormula,range);
  session.apply(update({chartType:'line'}));
  assert.ok(session.undo());assert.deepEqual(session.serialize(),Buffer.from(source));assert.ok(session.redo());
  assert.equal((await session.validateSchema(undefined,chartPart)).issueCount,6);
  session.apply(update({repairAxisIds:true}));
  const saved=session.serialize(),reopened=open(name,saved);
  const chart=read(reopened);
  assert.equal(chart.plots[0].type,'line');
  assert.deepEqual(chart.stylePart,original.stylePart);
  assert.deepEqual(chart.colorStyle,original.colorStyle);
  for(const part of [theme,style,colors,relations,workbookPart])assert.deepEqual(unzipSync(saved)[part],unzipSync(source)[part]);
  const check=await reopened.validateSchema(undefined,chartPart);
  assert.equal(check.issueCount,0,JSON.stringify(check).slice(0,740));
});

for(const key of ['badMime','external','duplicate'])test('ignore unsupported chart styles without consuming the palette or workbook '+key,()=>{
  const source=styledChart(input,{[key]:true});
  const session=open(name,source),chart=drawings(session)[0].chart;
  assert.equal(chart.stylePart,undefined);
  assert.deepEqual(chart.colorStyle.cycle,['#3CA474','#1E523A']);
  assert.deepEqual(series(session).values,[42,39,52]);
  assert.deepEqual(session.serialize(),Buffer.from(source));
});

for(const [label,options,expected,vary] of [
  ['all chart style color variations',{},['#3CA474','#1E523A']],
  ['theme override without a color part',{flag:'<c:varyColors/>',cycle:false},['#3CA474',...Array(5).fill('#585858')]],
  ['absent switch',{flag:''}],
  ['explicit false',{flag:'<c:varyColors val="0"/>'},undefined,false],
  ['schema spaces around true',{flag:'<c:varyColors val="  true&#xA;"/>'},['#3CA474','#1E523A'],true],
  ['schema spaces around false',{flag:'<c:varyColors val="&#x9;false "/>'},undefined,false],
  ['Word-only on',{flag:'<c:varyColors val="on"/>'},undefined,null],
  ['Word-only off',{flag:'<c:varyColors val="off"/>'},undefined,null],
  ['multiple series',{multiple:true}],
  ['foreign switch',{flag:'<a:varyColors val="1"/>'}],
  ['unknown value',{flag:'<c:varyColors val="invalid"/>'}],
  ['conflicting switches',{flag:'<c:varyColors val="0"/><c:varyColors val="1"/>'}],
])test('Word chart point colors preserve authored overrides and '+label,()=>{
  const source=pointPaletteChart(input,options),doc=open(name,source);
  const check=(session,title)=>{
    const chart=session.read({scope:'drawings',id:'11'}).word.item.chart;
    assert.equal(chart.title,title);
    assert.deepEqual(chart.pointPalette,expected);
    if(vary!==undefined)assert.equal(chart.plots[0].varyColors,vary??undefined);
    assert.equal(chart.plots[0].series.length,options.multiple?3:1);
    assert.deepEqual(chart.plots[0].series[0].pointColors,{0:'#9D269A'});
    assert.deepEqual(chart.plots[0].series[0].values,[42,39,52]);
  };
  const originalTitle=drawings(doc)[0].chart.title;
  check(doc,originalTitle);
  doc.apply(update({title:'After reading the point palette'}));
  check(doc,'After reading the point palette');
  assert.ok(doc.undo());check(doc,originalTitle);
  assert.deepEqual(doc.serialize(),Buffer.from(source));
  assert.ok(doc.redo());
  const bytes=doc.serialize(),prior=unzipSync(source),after=unzipSync(bytes);
  check(open(name,bytes),'After reading the point palette');
  for(const part of Object.keys(prior))if(part!==chartPart)assert.deepEqual(after[part],prior[part]);
  const xml=parts=>Buffer.from(parts[chartPart]).toString().match(/<c:barChart>[\s\S]*?<\/c:barChart>/u)?.[0];
  assert.ok(xml(prior));assert.equal(xml(after),xml(prior));
});
