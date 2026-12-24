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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-chart-ownership');
const load = (pkg, member) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', member)));
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { readChartWorkbookValues } = await load('document', 'drawing/chartWorkbook.js');
const { parseOoxmlPackageModel, ooxmlContentTypeForPart } = await load('document', 'opc/ooxml/packageModel.js');
const { readOoxmlArchive } = await load('document', 'opc/opc/package.js');
const original = 'pptx-07-tables-and-charts.pptx';
const primary = '257';
const neighbor = '258';
const chart = (doc, id) => doc.ast().presentation.slides.find(slide => slide.id === id).elements.find(item => item.type === 'chart');
const read = name => readFileSync(join(fixtures, name));
const open = (name, bytes = read(name)) => createPptxDocumentSession(name.split('/').at(-1), bytes);

function update(doc, slideId, first) {
  const selected = chart(doc, slideId);
  const series = selected.series.map((item, position) => ({
    index: item.index,
    values: position ? item.values : [first, ...item.values.slice(1)],
  }));
  assert.equal(doc.apply({ kind: 'presentation.setChartData', slideId, shapeId: selected.id, series }).changed, true);
}

function verifyWorkbook(entries, item, value) {
  const { partPath } = item.sourceWorkbook;
  const series = item.series[0];
  assert.equal(series.values[0], value);
  assert.deepEqual(readChartWorkbookValues(entries.get(partPath), series.valueFormula, series.values.length), series.values);
}

function save(name, bytes) {
  mkdirSync(artifacts, { recursive: true });
  writeFileSync(join(artifacts, name), bytes);
}

test('PPTX-E046/E245/E246 preserves the chart and workbook snapshot when a source and its copy are edited independently', async () => {
  const doc = open(original);
  const source = doc.ast().source;
  try {
    const untouched = doc.ast().presentation.slides.find(slide => slide.id === neighbor);
    update(doc, primary, 71);
    const copy = doc.apply({ kind: 'presentation.duplicateSlide', slideId: primary, name: 'Independent data copy' });
    const copyId = copy.structuralChanges.find(change => change.kind === 'insert').nodeId.split(':').at(-1);
    assert.equal(chart(doc, copyId).series[0].values[0], 71);
    update(doc, primary, 124);
    assert.equal(chart(doc, copyId).series[0].values[0], 71);
    const intermediate = doc.serialize();
    const snapshot = open(original, intermediate);
    try {
      const parts = readOoxmlArchive(intermediate);
      verifyWorkbook(parts, chart(snapshot, primary), 124);
      verifyWorkbook(parts, chart(snapshot, copyId), 71);
    } finally { snapshot.close(); }
    update(doc, copyId, 98);
    assert.equal(doc.ast().source, source);
    assert.equal(doc.ast().presentation.slides.find(slide => slide.id === neighbor), untouched);
    const view = doc.preview({ view: 'pptx-agent-ast', selector: { scope: 'chart', slideId: copyId, shapeId: chart(doc, copyId).id } });
    assert.equal(view.revision, doc.preview().revision);
    assert.equal(view.pptx.chart.series.points.items[0].value, 98);
    const bytes = doc.save();
    const entries = readOoxmlArchive(bytes);
    const reopened = open(original, bytes);
    try {
      const a = chart(reopened, primary);
      const b = chart(reopened, copyId);
      assert.notEqual(a.partPath, b.partPath);
      assert.notEqual(a.sourceWorkbook.partPath, b.sourceWorkbook.partPath);
      verifyWorkbook(entries, a, 124);
      verifyWorkbook(entries, b, 98);
      assert.deepEqual(chart(reopened, neighbor).series, chart(doc, neighbor).series);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    save('pptx-07-duplicated-chart-and-workbook-reopened.pptx', bytes);
  } finally { doc.close(); }
});

for (const [name, sharedChart] of [['part', true], ['workbook', false]]) {
  test('PPTX chart data write isolates an originally shared ' + name + ' without altering the other slide', async () => {
    const fixture = 'regressions/chart-ownership/pptx-07-shared-chart-' + name + '.pptx';
    const doc = open(fixture);
    try {
      const initial = readOoxmlArchive(read(fixture));
      const previous = chart(doc, neighbor);
      const first = chart(doc, primary);
      assert.equal(first.partPath === previous.partPath, sharedChart);
      assert.equal(first.sourceWorkbook.partPath, previous.sourceWorkbook.partPath);
      update(doc, primary, 131);
      assert.equal(chart(doc, neighbor), previous);
      const bytes = doc.save();
      const reopened = open(fixture, bytes);
      try {
        const current = chart(reopened, primary);
        const unaffected = chart(reopened, neighbor);
        const after = readOoxmlArchive(bytes);
        assert.notEqual(current.partPath, unaffected.partPath);
        assert.notEqual(current.sourceWorkbook.partPath, unaffected.sourceWorkbook.partPath);
        assert.equal(unaffected.partPath, previous.partPath);
        assert.equal(unaffected.sourceWorkbook.partPath, previous.sourceWorkbook.partPath);
        assert.deepEqual(unaffected.series, previous.series);
        assert.deepEqual(after.get(previous.partPath), initial.get(previous.partPath));
        assert.deepEqual(after.get(previous.sourceWorkbook.partPath), initial.get(previous.sourceWorkbook.partPath));
        verifyWorkbook(after, current, 131);
        assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      } finally { reopened.close(); }
      save('pptx-07-isolated-chart-' + name + '-reopened.pptx', bytes);
    } finally { doc.close(); }
  });
}

test('Deleting copied charts reclaims their parts and never removes a workbook used by another chart', async () => {
  const fixture = 'regressions/chart-ownership/pptx-07-shared-chart-workbook.pptx';
  const doc = open(fixture);
  try {
    const copied = doc.apply({ kind: 'presentation.duplicateSlide', slideId: primary });
    const copyId = copied.structuralChanges[0].nodeId.split(':').at(-1);
    const pair = doc.save();
    const reopened = open(fixture, pair);
    try {
      const copy = chart(reopened, copyId);
      const originalChart = chart(reopened, primary);
      const survivor = chart(reopened, neighbor);
      assert.notEqual(copy.sourceWorkbook.partPath, survivor.sourceWorkbook.partPath);
      assert.equal(originalChart.sourceWorkbook.partPath, survivor.sourceWorkbook.partPath);
      assert.equal(reopened.apply({ kind: 'presentation.deleteShape', slideId: copyId, shapeId: copy.id }).changed, true);
      assert.equal(reopened.apply({ kind: 'presentation.deleteSlide', slideId: primary }).changed, true);
      const saved = reopened.save();
      const entries = readOoxmlArchive(saved);
      assert.ok(!entries.has(copy.partPath) && !entries.has(copy.sourceWorkbook.partPath));
      assert.ok(!entries.has(originalChart.partPath));
      const cold = open(fixture, saved);
      try {
        assert.deepEqual(chart(cold, neighbor).series, survivor.series);
        assert.ok(entries.has(survivor.sourceWorkbook.partPath));
        assert.equal((await cold.validateSchema({})).invalidParts, 0);
      } finally { cold.close(); }
      save('pptx-07-chart-owned-resources-after-deletion.pptx', saved);
    } finally { reopened.close(); }
  } finally { doc.close(); }
});

test('PPTX-C024/V010 preserves ChartEx and appearance relationships within their proper owner scope', async () => {
  const fixture = 'pptx-79-chart-compatibility-and-secondary-axis.pptx';
  const doc = open(fixture);
  try {
    const before = readOoxmlArchive(read(fixture));
    const model = parseOoxmlPackageModel(before);
    const originalSlide = doc.ast().presentation.slides.find(slide => slide.id === neighbor);
    const changed = doc.apply({ kind: 'presentation.duplicateSlide', slideId: neighbor });
    const copyId = changed.structuralChanges.find(item => item.kind === 'insert').nodeId.split(':').at(-1);
    const bytes = doc.save();
    const after = readOoxmlArchive(bytes);
    const reopened = open(fixture, bytes);
    try {
      const owned = reopened.ast().presentation.slides.find(slide => slide.id === copyId);
      const saved = parseOoxmlPackageModel(after);
      const links = (graph, source) => graph.relationshipSets.find(item => item.sourcePart === source)?.relationships ?? [];
      const chartLinks = (graph, source) => links(graph, source).filter(rel => /\/(chart|chartEx)$/u.test(rel.type));
      const previous = chartLinks(model, originalSlide.partPath);
      assert.equal(previous.length, 2);
      for (const relation of chartLinks(saved, owned.partPath)) {
        const initial = previous.find(item => item.id === relation.id);
        assert.ok(initial);
        assert.notEqual(relation.resolvedTarget, initial.resolvedTarget);
        assert.deepEqual(after.get(relation.resolvedTarget), before.get(initial.resolvedTarget));
        assert.equal(ooxmlContentTypeForPart(saved.contentTypes, relation.resolvedTarget),
          ooxmlContentTypeForPart(model.contentTypes, initial.resolvedTarget));
        const sourceLinks = links(model, initial.resolvedTarget);
        const copiedLinks = links(saved, relation.resolvedTarget);
        assert.equal(copiedLinks.length, sourceLinks.length);
        for (const edge of copiedLinks) {
          const originalEdge = sourceLinks.find(item => item.id === edge.id);
          assert.equal(edge.type, originalEdge.type);
          if (edge.targetMode === 'Internal' && edge.type.endsWith('/package')) {
            assert.notEqual(edge.resolvedTarget, originalEdge.resolvedTarget);
            assert.deepEqual(after.get(edge.resolvedTarget), before.get(originalEdge.resolvedTarget));
          } else {
            assert.equal(edge.targetMode, originalEdge.targetMode);
            assert.equal(edge.resolvedTarget, originalEdge.resolvedTarget);
          }
        }
      }
      assert.equal(chartLinks(saved, owned.partPath).length, previous.length);
      assert.deepEqual(chart(reopened, copyId).series, chart(reopened, neighbor).series);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    save('pptx-79-owned-chartex-and-compatibility-reopened.pptx', bytes);
  } finally { doc.close(); }
});

for (const [mode, count] of [['part', 1], ['workbook', 2]]) {
  test('AB-04 edits the actual shared ' + mode + ' without changing unrelated owners', async () => {
    const fixture = 'regressions/chart-ownership/pptx-07-shared-chart-' + mode + '.pptx';
    const source = read(fixture);
    const entries = readOoxmlArchive(source);
    const doc = open(fixture);
    const watch = (session, page) => session.preview({view:'pptx-agent-ast',
      selector:{scope:'chart',page,shapeId:'5',detail:true}}).pptx.chart;
    const { createHash } = await import('node:crypto');
    const hash = data => createHash('sha256').update(data).digest('hex');
    const trace = { fixture, sha256:hash(source), build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(), edits:[] };
    const sourceCell = (value,expected=42) => ({kind:'presentation.setEmbeddedWorkbookCells',slideId:primary,shapeId:'5',
      dataScope:'shared',changes:[{sheet:'Chart Data',cell:'B2',expected,value}]});
    const data = (name, value, dataScope) => ({kind:'presentation.setChartData',slideId:primary,shapeId:'5',dataScope,
      series:[{index:0,values:[value,38,50],name},{index:1,values:[40,35,46]}]});
    try {
      const baseline = doc.ast();
      for (const page of [2,3]) {
        assert.deepEqual(watch(doc,page).sharedData,{ references:2,charts:count,defaultScope:'selection',sharedScope:'shared' });
      }
      assert.throws(() => doc.apply(data('wrong scope',45,'all')), /scope/);
      assert.throws(() => doc.apply(sourceCell(67,31)), /Stale/);
      assert.throws(() => doc.apply({kind:'document.batch',commands:[sourceCell(61),sourceCell(62)]}),/Stale/);
      assert.strictEqual(doc.ast(),baseline);
      const book = chart(doc,primary).sourceWorkbook.partPath;
      const chartParts = new Set([primary,neighbor].map(id=>chart(doc,id).partPath));
      assert.equal(chartParts.size,count);
      for (const [step,cmd,expectedFirst,expectedSecond] of [
        ['name',data('Joint series',42,'shared'),42,42],
        ['cell',sourceCell(97),97,97],
        ['local',data('Joint series',74,'selection'),74,97],
      ]) {
        const before = doc.ast();
        doc.preflight(cmd);
        assert.strictEqual(doc.ast(),before);
        const applied = doc.apply(cmd);
        assert.ok(applied.changed);
        const after = doc.ast();
        const check = session => {
          for (const [id,wanted,page] of [[primary,expectedFirst,2],[neighbor,expectedSecond,3]]) {
            const object = chart(session,id);
            assert.equal(object.series[0].name,'Joint series');
            assert.deepEqual(object.series[0].values,[wanted,38,50]);
            assert.deepEqual(object.series[1].values,[40,35,46]);
            assert.equal(object.workbookAst.sheets[0].cells.B2.value,wanted);
            assert.equal(object.workbookAst.sheets[0].cells.B1.value,'Joint series');
            assert.equal(watch(session,page).series.points.items[0].value,wanted);
            assert.equal(watch(session,page).sharedData?.references,step==='local'?undefined:2);
          }
        };
        check(doc);
        assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
        assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
        const row = {step,command:cmd,changed:applied.changedNodeIds,outputs:[]};
        for (const archiveMode of ['incremental','full']) {
          const file = mode + '-' + step + '-' + archiveMode + '.pptx';
          save(file,doc.serialize({archiveMode}));
          const bytes = readFileSync(join(artifacts,file));
          const saved = readOoxmlArchive(bytes), cold = open(fixture,bytes);
          try {
            check(cold);
            const left = chart(cold,primary), right = chart(cold,neighbor);
            assert.equal(left.partPath===right.partPath,step!=='local' && count===1);
            assert.equal(left.sourceWorkbook.partPath===right.sourceWorkbook.partPath,step!=='local');
            verifyWorkbook(saved,left,expectedFirst);
            verifyWorkbook(saved,right,expectedSecond);
            const changed = [...saved.keys()].filter(key=>!entries.get(key)||hash(entries.get(key))!==hash(saved.get(key)));
            if (step!=='local') assert.deepEqual(changed.sort(),[book,...chartParts].sort());
            assert.equal((await cold.validateSchema({})).invalidParts,0);
            row.outputs.push({archiveMode,file,hash:hash(bytes),changed,paths:[left,right].map(c=>
              ({chart:c.partPath,workbook:c.sourceWorkbook.partPath,name:c.series[0].name,value:c.series[0].values[0]}))});
          } finally { cold.close(); }
        }
        trace.edits.push(row);
      }
      assert.throws(()=>doc.apply(sourceCell(20,74)),/shared chart workbook/);
      assert.deepEqual(read(fixture),source);
      save(mode+'-shared.json',JSON.stringify(trace,null,2)+'\n');
    } finally { doc.close(); }
  });
}

test('AB-04 only overlapping worksheet addresses invalidate another chart cache', async () => {
  const { unzipSync, zipSync } = await import('fflate');
  const { createHash } = await import('node:crypto');
  const sha = data => createHash('sha256').update(data).digest('hex');
  const fixture = 'regressions/chart-ownership/pptx-07-shared-chart-workbook.pptx';
  const source = read(fixture);
  const parts = unzipSync(source);
  const path = 'ppt/slides/charts/chart2.xml';
  // Both charts use the same worksheet, but the second has two data rows
  // and starts at row 3. Rebuild its source ranges and caches together.
  parts[path] = Buffer.from(Buffer.from(parts[path]).toString().replace(/<c:(cat|val)>[\s\S]*?<\/c:\1>/gu,
    section => section.replace('$2:', '$3:').replace('ptCount val="3"', 'ptCount val="2"')
      .replace(/<c:pt idx="0">[\s\S]*?<\/c:pt>/u, '').replace('pt idx="1"', 'pt idx="0"').replace('pt idx="2"', 'pt idx="1"')));
  const input = zipSync(parts);
  save('narrow-input.pptx',input);
  const doc = open(fixture,input);
  const evidence = { fixture,source:sha(source),derived:sha(input),outputs:[] };
  const check = (d, value) => {
    assert.deepEqual(chart(d,neighbor).series[0].values,[value,50]);
    assert.deepEqual(chart(d,neighbor).series[1].values,[35,46]);
    assert.deepEqual(chart(d,primary).series[0].values,[97,value,50]);
    for (const id of [primary,neighbor]) {
      const cells = chart(d,id).workbookAst.sheets[0].cells;
      assert.equal(cells.B2.value,97); assert.equal(cells.B3.value,value);
    }
  };
  try {
    assert.deepEqual(chart(doc,neighbor).series[0].values,[38,50]);
    for (const [cell,expected,value] of [['B2',42,97],['B3',38,66]]) {
      const command = {kind:'presentation.setEmbeddedWorkbookCells',slideId:primary,shapeId:'5',dataScope:'shared',
        changes:[{sheet:'Chart Data',cell,expected,value}]};
      const before=doc.ast();
      doc.preflight(command);assert.strictEqual(doc.ast(),before);
      assert.ok(doc.apply(command).changed);
      const after=doc.ast(), wanted=cell==='B2'?38:66;
      check(doc,wanted);
      assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
      assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
      for (const archiveMode of ['incremental','full']) {
        const file='narrow-'+cell+'-'+archiveMode+'.pptx';
        save(file,doc.serialize({archiveMode}));
        const bytes=readFileSync(join(artifacts,file));
        const updated=unzipSync(bytes);
        assert.equal(sha(updated[path])===sha(parts[path]),cell==='B2');
        const cold=open(fixture,bytes);
        try {
          check(cold,wanted);
          assert.equal((await cold.validateSchema({})).invalidParts,0);
          evidence.outputs.push({cell,archiveMode,file,sha256:sha(bytes),peerChanged:sha(updated[path])!==sha(parts[path]),
            views:[primary,neighbor].map(id=>chart(cold,id).series[0].values)});
        } finally { cold.close(); }
      }
    }
  } finally { doc.close(); }
  save('narrow-shared.json',JSON.stringify(evidence,null,2)+'\n');
});

test('AB-04 shared workbook edits survive removal, subset copies and later independent edits', async () => {
  const { createHash } = await import('node:crypto');
  const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
  const evidence={build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),cases:[]};
  for(const mode of ['part','workbook']) for(const operation of ['deleteSlide','deleteShape','duplicateBefore','duplicateAfter','duplicatePeer']){
    const fixture='regressions/chart-ownership/pptx-07-shared-chart-'+mode+'.pptx';
    const source=read(fixture),doc=open(fixture,source);
    const row={fixture,operation,sha256:sha(source),commands:[],outputs:[]};
    const apply=cmd=>{
      const before=doc.ast();
      assert.ok(doc.preflight(cmd).changed);assert.strictEqual(doc.ast(),before);
      const result=doc.apply(cmd);
      const after=doc.ast();
      assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
      assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
      row.commands.push(cmd);
      return result;
    };
    const shared=(expected,value)=>apply({kind:'presentation.setEmbeddedWorkbookCells',slideId:primary,shapeId:'5',
      dataScope:'shared',changes:[{sheet:'Chart Data',cell:'B2',expected,value}]});
    let copyId;
    const duplicate=()=>{
      const slideId=operation==='duplicatePeer'?neighbor:primary;
      const result=apply({kind:'presentation.duplicateSlide',slideId,name:'Independent data snapshot'});
      copyId=result.structuralChanges.find(change=>change.kind==='insert').nodeId.split(':').at(-1);
    };
    try {
      if(operation==='duplicateBefore')duplicate();
      shared(42,97);
      if(operation.startsWith('delete'))apply({kind:'presentation.'+operation,slideId:primary,
        ...(operation==='deleteShape'?{shapeId:'5'}:{})});
      else {
        if(!copyId)duplicate();
        shared(97,84);
      }
      const expected=copyId?[[primary,84],[neighbor,84],[copyId,operation==='duplicateBefore'?42:97]]:[[neighbor,97]];
      const verify=session=>{
        for(const [slideId,value] of expected){
          const obj=chart(session,slideId);
          assert.equal(obj.series[0].values[0],value);
          assert.equal(obj.workbookAst.sheets[0].cells.B2.value,value);
          const view=session.preview({view:'pptx-agent-ast',selector:{scope:'chart',slideId,shapeId:obj.id,detail:true}});
          assert.equal(view.pptx.chart.series.points.items[0].value,value);
          assert.equal(view.pptx.chart.sharedData?.references,copyId&&slideId!==copyId?2:undefined);
        }
      };
      verify(doc);
      for(const archiveMode of ['incremental','full']){
        const path='owner-'+mode+'-'+operation+'-'+archiveMode+'.pptx';
        save(path,doc.serialize({archiveMode}));
        const bytes=readFileSync(join(artifacts,path)),cold=open(path,bytes);
        try {
          verify(cold);
          const parts=readOoxmlArchive(bytes);
          for(const [id,value] of expected)verifyWorkbook(parts,chart(cold,id),value);
          if(copyId)assert.notEqual(chart(cold,copyId).sourceWorkbook.partPath,chart(cold,primary).sourceWorkbook.partPath);
          row.outputs.push({path,archiveMode,sha256:sha(bytes),expected});
        } finally {cold.close();}
      }
    } finally {doc.close();}
    evidence.cases.push(row);
  }
  save('shared-lifecycle.json',JSON.stringify(evidence,null,2)+'\n');
});
