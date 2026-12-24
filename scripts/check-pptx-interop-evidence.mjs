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
// Pair committed core edits with closed native files. The supplied external
// rounds have their own provenance; they do not inherit the current build.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { buildId, documentCheck, installed } from './document-check.mjs';
import { sha256 as hash } from './pptx-external-agent-roundtrip.mjs';
import { verifyVendorRounds, vendorCoverage } from './pptx-vendor-rounds.mjs';
import { open } from './pptx-checks/support/declaration-imports.mjs';

import { applyWithHistory } from './pptx-checks/support/native-edits.mjs';

const base = resolve(process.argv[2]);
const folder = resolve(process.argv[3]);
const manifest = join(folder,'rounds/rounds.json');
const { output:path } = documentCheck('pptx','interop-evidence');
const read = (...parts) => readFileSync(join(...parts));
const json = (...parts) => JSON.parse(read(...parts));
const report = json(base,'report.json');
const build = buildId();
assert.equal(report.build,build);
for (const key of ['failures','violations','missing','untraced','unregistered']) assert.deepEqual(report[key],[]);
const retry = hash(read(base,'core-ast/V13-retry.pptx'));
const specimens = [
  ['text','core-ast/heading-document.command.pptx',1,'setShapeTextCharacters','K229 K230',s=>s.elements.find(e=>e.text==='Station report')],
  ['shape','shape-appearance/pptx-73-native-shape-effects-reopened.pptx',1,'setShapeEffect','PPTX-E181',s=>s.elements.find(e=>e.type==='shape' && e.effects?.length)],
  ['picture','core-ast/shared-picture-document_edit.pptx',1,'replaceImage','K229 K230',s=>s.elements.find(e=>e.type==='image'&&e.id==='4'&&e.resourceId)],
  ['table','core-ast/ordinary-cell-document_edit.pptx',1,'setTableCellCharacters','K229 K230',s=>s.elements.find(e=>e.type==='table' && e.rows[1].cells[0].text==='New pier')],
  ['chart','core-ast/point-document.command.pptx',2,'setChartData','K229 K230',s=>s.elements.find(e=>e.type==='chart' && e.editableData && e.workbookAst && e.series[0].values[1]===45)],
  ['equation','office-math/pptx-49-office-math-native-reopened.pptx',1,'setMathSlot','PPTX-E129',s=>s.elements.find(e=>e.textBody?.paragraphs.some(p=>p.runs.some(r=>r.math?.ast)))],
  ['diagram','diagram-structure/pptx-65-native-inserted-node-reopened.pptx',1,'insertDiagramNode','PPTX-E214',s=>s.elements.find(e=>e.type==='diagram' && e.diagram?.nodes.length)],
  ['animation','animation-edit/pptx-58-animation-native-reopened.pptx',1,'addAnimation','PPTX-E281',s=>s.elements.find(e=>s.animations.some(a=>a.targetShapeId===e.id))],
  ['media','media/pptx-55-trim-only-reopened.pptx',1,'setMediaTrim','PPTX-E521',s=>s.elements.find(e=>e.type==='video' && e.resourceId)],
];

function inspect(bytes,visit) {
  const session=open('sample.pptx',bytes);
  try { return visit(session.ast().presentation,session) }
  finally { session.close() }
}

function nativeSample([kind,file,page,command,label,find]) {
  const suite=file.split('/')[0];
  assert.ok(report.suites.includes(suite));
  const lines=read(base,suite+'.log').toString().split('\n');
  const line=lines.findIndex(s=>s.startsWith('✔ '+label));
  assert.ok(line>=0,kind+' needs a passing specimen');
  const trace=read(base,suite+'.jsonl').toString().trim().split('\n')
    .flatMap(row=>JSON.parse(row).traces).find(step=>step?.kind==='presentation.'+command && step.changed);
  assert.ok(trace,kind+' needs a committed native change');
  const bytes=read(base,file);
  return inspect(bytes,(p,session)=>{
    const slide=p.slides[page-1], node=find(slide);
    assert.ok(node,kind+' became a fallback after saving');
    const {bytes:raster,metadata}=session.preview({view:'pptx-agent-page',selector:{page,width:960}});
    assert.deepEqual(metadata.failures,[]);
    const limitations=metadata.limitations ?? [];
    writeFileSync(join(path,kind+'.png'),raster);
    const render={page,sha256:hash(raster),limitations,
      status:limitations.length?'limited':kind==='animation'?'static-frame':'page-rendered'};
    return {kind,parse:{slideId:slide.id,shapeId:node.id,native:true},render,
      edit:{command:trace.kind,case:suite+'.log#L'+(line+1),result:lines[line]},
      write:{file,sha256:hash(bytes),nativeAfterReopen:true}};
  });
}

function readRound(folder, type, application) {
  const folderPath = join(folder,'history',type);
  const meta = json(folderPath,'report.json');
  assert.equal(meta.application,application);
  assert.equal(meta.snapshots.length,3);
  assert.equal(new Set(meta.snapshots.map(x => x.sha256)).size,3);
  const steps = meta.snapshots.map((proof,i) => {
    const bytes = read(folderPath,'step-' + i + '.pptx');
    assert.equal(hash(bytes),proof.sha256);
    assert.equal(bytes.length,proof.bytes);
    return inspect(bytes, deck => {
      const slide = deck.slides.find(s => s.id === proof.slideId);
      const key = { file:proof.sha256, slideId:slide.id };
      if (type === 'text') {
        const shape = slide.elements.find(e => e.id === proof.shapeId);
        assert.equal(shape.text,proof.text);
        assert.equal(slide.notes?.text ?? '',proof.notes);
        return { ...key, text:shape.text, notes:proof.notes };
      }
      const table = slide.elements.find(s => s.type === 'table');
      const rows = table.rows.map(r => r.cells.map(c => c.text));
      const fade = slide.animations.find(e => e.preset === 'fade')?.durationMs ?? null;
      if (type === 'table') assert.deepEqual(rows,proof.rows);
      else {
        assert.equal(fade,proof.effect.durationMs);
        assert.equal(rows[1][1],proof.value);
      }
      return { ...key, rows, fade };
    });
  });
  const [a,b,c] = steps;
  const findings = [];
  if (type === 'text') {
    for (const key of ['text','notes']) {
      assert.notEqual(a[key],b[key]);
      assert.notEqual(b[key],c[key]);
    }
  } else if (type === 'table') {
    assert.notEqual(a.rows[1][1],b.rows[1][1]);
    assert.equal(c.rows[1][1],b.rows[1][1]);
    assert.equal(b.rows.length,a.rows.length+1);
    assert.notEqual(b.rows.at(-1)[1],c.rows.at(-1)[1]);
    if (a.fade !== b.fade) findings.push('coexisting fade changed on save');
  } else {
    assert.equal(a.fade,b.fade);
    assert.notEqual(a.fade,c.fade);
    assert.notEqual(a.rows[1][1],b.rows[1][1]);
    findings.push('table edited, fade preserved only');
  }
  return { type, sourceBuild:meta.inputBuild ?? meta.build, application, steps, findings };
}

async function chartSpacing(folder) {
  const { parseChartWorkbookAst } = await installed('document/dist/drawing/chartWorkbook.js');
  const proof = json(folder,'spacing.json');
  const sheet = read(folder,'cell-edit.xlsx');
  assert.equal(hash(sheet),proof.sheet);
  const cells = parseChartWorkbookAst(sheet).sheets[0].cells;
  assert.deepEqual([cells.B3.value,cells.C3.value],[83,67]);
  const chartState = (deck, gap, b4) => {
    const slide = deck.slides[1];
    const chart = slide.elements.find(s => s.type === 'chart');
    assert.ok(chart.editableData && chart.sourceWorkbook?.partPath);
    assert.equal(chart.compatibility.values.find(v => v.path.endsWith('/gapWidth')).percentage, gap);
    const values = chart.series.map(s => s.values);
    assert.deepEqual(values,[[137,83,b4],[40,35,46]]);
    for (const [i,row] of values.entries()) {
      const source = chart.workbookAst.sheets[0].cells;
      for (const [j,value] of row.entries()) assert.equal(source['BC'[i]+(j+2)].value,value);
    }
    return { slideId:slide.id, shapeId:chart.id };
  };
  const saved = read(folder,'reference/saved.pptx');
  assert.equal(hash(saved),proof.saved);
  inspect(saved,deck => chartState(deck,150,50));
  const spacing = read(folder,'spacing.pptx');
  assert.equal(hash(spacing),proof.spacing);
  const bytes = inspect(spacing,(deck,doc) => {
    const where = chartState(deck,260,50);
    const series = [{index:0,values:[137,83,65]}, {index:1,values:[40,35,46]}];
    applyWithHistory(doc,{kind:'presentation.setChartData', ...where, series});
    return doc.serialize({archiveMode:'full'});
  });
  writeFileSync(join(path,'spacing-return.pptx'),bytes);
  const closed = read(path,'spacing-return.pptx');
  inspect(closed,deck => chartState(deck,260,65));
  return { ...proof, returned:hash(closed), limitations:['standalone workbook edit only','inline data entry unverified'] };
}

const capabilities=specimens.map(nativeSample);

const rounds = verifyVendorRounds(manifest, path, open).map(record => {
  const { kind, generations } = record;
  assert.ok([3,4].includes(generations.length));
  assert.equal(new Set(generations.map(g => g.sha256)).size, generations.length);
  if (kind === 'chart') assert.equal(generations[0].sha256, retry);
  return { ...record, status:'edited-and-reopened' };
});
assert.ok(rounds.length);
const coverage = vendorCoverage(rounds, true);
const { application, hashes } = json(folder,'reference/record.json');
assert.equal(retry,hashes[0]);
assert.ok(application?.trim());
const history = ['text','table','timing'].map(type => readRound(folder,type,application));
const spacing = await chartSpacing(folder);
assert.equal(spacing.saved,hashes[1]);
const matrix = { build, capabilities, history, spacing, manifest:hash(read(manifest)), rounds, ...coverage };
writeFileSync(join(path,'matrix.json'), JSON.stringify(matrix,null,2));
console.log(capabilities.length, 'closed native objects,', rounds.length, 'recorded rounds,', coverage.pending.length, 'unverified pairs');
