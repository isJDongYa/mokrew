// Run against a successful check:pptx-core directory, optionally followed by
// a directory of historical External reports, External chart generations and an Impress run.
// Only assess the specific native samples here. A preview image cannot stand
// in for a recovered native object, and a re-save is not an external edit.
import { verifyVendorRounds, vendorCoverage } from './pptx-vendor-rounds.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const [base,history,reference,impressArg] = process.argv.slice(2).map(v=>resolve(v));
const impress=impressArg ?? process.env.MOKREW_PPTX_IMPRESS_EVIDENCE;
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = (pkg,file) => import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',file)));
const {createPptxDocumentSession:open} = await load('growth.document.pptx','engine/pptxRuntime/session.js');
const {parseChartWorkbookAst} = await load('document','drawing/chartWorkbook.js');
const hash = bytes=>createHash('sha256').update(bytes).digest('hex');
const read = (...parts)=>readFileSync(join(...parts));
const json = (...parts)=>JSON.parse(read(...parts).toString());
const report = json(base,'report.json');
const build = read(tree,'tree-lock.sha256').toString().trim();
assert.equal(report.build,build);
for(const key of ['failures','violations','missing','untraced','unregistered']) assert.deepEqual(report[key],[]);
const path = resolve(process.env.MOKREW_PPTX_INTEROP_EVIDENCE ?? join(base,'interop'));
mkdirSync(path,{recursive:true});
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

const capabilities=specimens.map(nativeSample);
const vendors=['External','PowerPoint','Impress'];
const kinds=[...capabilities.map(c=>c.kind),'notes','master'];
const rounds=[];
function record(vendor,kind,application,status,generations,limitations=[],originalBuild=build){
  assert.ok(vendors.includes(vendor)&&kinds.includes(kind)&&application);
  assert.ok([3,4].includes(generations.length));
  assert.equal(new Set(generations.map(x=>x.sha256)).size,generations.length);
  rounds.push({vendor,kind,application,originalBuild,verifiedBy:build,status,generations,limitations});
}

// Reopen every generation with the current parser, including earlier runs.
// Accept only fields that the named application actually changed.
if(history) for(const name of readdirSync(history)){
  const tag=/^\d{8}-(text|table|timing)$/u.exec(name)?.[1];
  if(!tag) continue;
  const meta=json(history,name,'report.json');
  assert.ok(process.env.MOKREW_REFERENCE_APPLICATION?.trim());
  assert.equal(meta.application,process.env.MOKREW_REFERENCE_APPLICATION);
  const steps=meta.snapshots.map((snapshot,i)=>{
    const bytes=read(history,name,'step-'+i+'.pptx');
    assert.equal(hash(bytes),snapshot.sha256);
    return inspect(bytes,p=>{
      const slide=p.slides.find(s=>s.id===snapshot.slideId);
      const shape=slide.elements.find(e=>e.id===snapshot.shapeId);
      const result={sha256:snapshot.sha256,slideId:slide.id};
      if(tag==='text') {
        assert.equal(shape.text,snapshot.text);
        assert.equal(slide.notes?.text??'',snapshot.notes);
        return {...result,text:shape.text,notes:snapshot.notes};
      }
      const table=slide.elements.find(e=>e.type==='table');
      const rows=table.rows.map(r=>r.cells.map(c=>c.text));
      const duration=slide.animations.find(a=>a.preset==='fade')?.durationMs??null;
      if(tag==='table')assert.deepEqual(rows,snapshot.rows);
      else {
        assert.equal(duration,snapshot.effect.durationMs);
        assert.equal(rows[1][1],snapshot.value);
      }
      return {...result,rows,duration};
    });
  });
  const [a,b,c]=steps;
  if(tag==='text') for(const field of ['text','notes']){
    assert.notEqual(a[field],b[field]);
    assert.notEqual(b[field],c[field]);
    record('External',field,meta.application,'edited-and-reopened',steps,[],meta.build);
  }
  if(tag==='table'){
    assert.notEqual(a.rows[1][1],b.rows[1][1]);
    assert.equal(c.rows[1][1],b.rows[1][1]);
    assert.equal(b.rows.length,a.rows.length+1);
    assert.notEqual(b.rows.at(-1)[1],c.rows.at(-1)[1]);
    record('External','table',meta.application,'edited-and-reopened',steps,
      a.duration!==b.duration?['coexisting-fade-changed-by-vendor']:[],meta.build);
  }
  if(tag==='timing'){
    assert.equal(a.duration,b.duration);
    assert.notEqual(b.duration,c.duration);
    record('External','animation',meta.application,'preserved-only',steps,
      ['external-edit-was-to-a-table'],meta.inputBuild);
  }
}

function chart(bytes) {
  return inspect(bytes,p=>{
    const slide=p.slides[1], e=slide.elements.find(e=>e.type==='chart');
    assert.ok(e?.editableData);
    const values=e.series.map(s=>s.values);
    const cells=e.workbookAst?.sheets[0].cells;
    if(cells)for(const [col,series] of [['B',0],['C',1]]) for(const [i,v] of values[series].entries())
      assert.equal(cells[col+(i+2)].value,v);
    return {sha256:hash(bytes),slideId:slide.id,shapeId:e.id,values,source:e.sourceWorkbook?.partPath??null,
      gap:e.compatibility?.values.find(v=>v.path.endsWith('/gapWidth'))?.percentage};
  });
}
const input=read(base,'core-ast/V13-retry.pptx');
if(impress){
  const data=json(impress,'chart.json');
  assert.equal(data.build,build);
  assert.match(data.application,/^LibreOffice/u);
  const steps=[input,read(impress,'V13-Impress.pptx'),read(impress,'V13-Mokrew.pptx')].map(chart);
  assert.deepEqual(steps.map(s=>s.sha256),data.generations.map(s=>s.sha256));
  assert.deepEqual(steps.map(s=>s.values),[[[137,83,50],[40,35,46]],[[137,83,50],[40,67,46]],[[137,83,65],[40,67,46]]]);
  record('Impress','chart',data.application,'edited-and-reopened',steps,data.limitations);
}
let workbook;
if(reference){
  const ref=json(reference,'vendor.json');
  assert.equal(ref.build,build);
  const original=chart(input);
  assert.equal(original.sha256,ref.chart.generations[0].sha256);
  const edited=read(base,'office/V13-normalized.pptx');
  const saved=chart(edited);
  assert.ok(saved.source);
  assert.deepEqual(original.values,saved.values);
  const initialSave=chart(read(base,'office/V13-external-before-style.pptx'));
  assert.equal(initialSave.sha256,ref.chart.generations[1].sha256);
  assert.deepEqual(initialSave.values,original.values);
  assert.deepEqual([initialSave.gap,saved.gap],[150,260]);
  const book=read(base,'office/V13-source.xlsx');
  const cells=parseChartWorkbookAst(book).sheets[0].cells;
  assert.deepEqual([cells.B3.value,cells.C3.value],[83,67]);
  workbook={application:ref.application,sha256:hash(book),B3:cells.B3.value,C3:cells.C3.value,
    scope:'standalone-source-workbook-only'};
  const bytes=inspect(edited,(_,session)=>{
    session.apply({kind:'presentation.setChartData',slideId:saved.slideId,shapeId:saved.shapeId,
      series:[{index:0,values:[137,83,65]},{index:1,values:[40,35,46]}]});
    return session.serialize({archiveMode:'full'});
  });
  writeFileSync(join(path,'External-chart-return.pptx'),bytes);
  const back=chart(bytes);
  assert.equal(back.gap,saved.gap);
  assert.equal(back.values[0][2],65);
  assert.ok(back.source);
  record('External','chart',ref.application,'style-edited-data-unverified',[original,saved,back],
    ['no-edit-through-native-chart-data-window']);
  rounds.at(-1).intermediateSave=initialSave;
}
const manifest = process.env.MOKREW_PPTX_VENDOR_EDITS;
if (manifest) for (const round of verifyVendorRounds(resolve(manifest),path,open)) {
  const {vendor,kind,application,generations,limitations,...details}=round;
  if (kind==='chart') assert.equal(generations[0].sha256,hash(input),'Use this build’s V13 output');
  record(vendor,kind,application,'edited-and-reopened',generations,limitations,null);
  Object.assign(rounds.at(-1),details);
}
for(const row of capabilities) {
  row.externalEdit=Object.fromEntries(vendors.map(app=>{
    const evidence=rounds.filter(r=>r.vendor===app&&r.kind===row.kind);
    const successful=evidence.some(r=>r.status==='edited-and-reopened');
    return [app,successful?'edited-and-reopened':evidence.at(-1)?.status??'unverified'];
  }));
}
const coverage=vendorCoverage(rounds,process.env.MOKREW_PPTX_INCLUDE_POWERPOINT==='1');
const {pending}=coverage;
const evidence={build,capabilities,rounds,workbook,...coverage};
writeFileSync(join(path,'matrix.json'),JSON.stringify(evidence,null,2)+'\n');
console.log(capabilities.length,'object types,',rounds.length,'recorded round trips,',pending.length,'unverified vendor/object pairs');
