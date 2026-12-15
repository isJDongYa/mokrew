// Optional real external edit after a child writer fault. Run after check:pptx-core.
// MOKREW_UNO_JAR=/path/to/libreoffice.jar node scripts/check-pptx-external-chart.mjs COVERAGE
// Requires soffice and a JDK 17+. MOKREW_UNO_CLASSES may point to a precompiled
// PptxChartRoundtrip.class directory for a JRE-only test environment.
import assert from 'node:assert/strict';
import { spawn, execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { once } from 'node:events';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import { delimiter, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const env = process.env;
const java = env.MOKREW_JAVA || 'java';
const office = env.MOKREW_SOFFICE || 'soffice';
const jar = resolve(env.MOKREW_UNO_JAR);
const tree = resolve(env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession: open } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const build = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
const dir = resolve(process.argv[2]);
const run = JSON.parse(readFileSync(join(dir, 'report.json'), 'utf8'));
assert.equal(build, run.build);
assert.deepEqual(run.failures, []);
const log = readFileSync(join(dir, 'core-ast.log'), 'utf8');
assert.match(log, /^✔ K161 31 injected child writer failure/mu);
assert.match(log, /^✔ K154 K161 V13 changing only B3/mu);
const source = join(dir, 'core-ast/V13-retry.pptx');
const output = mkdtempSync(join(dir, 'impress-'));
const saved = join(output, 'V13-Impress.pptx');
const next = join(output, 'V13-Mokrew.pptx');
const application = execFileSync(office, ['--version'], {encoding:'utf8',timeout:15000}).trim();
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const values = (b4,c3) => [[137,83,b4],[40,c3,46]];
function check(path, b4, c3, edit = false) {
  const bytes = readFileSync(path);
  const d = open('V13.pptx', bytes);
  try {
    const slide = d.ast().presentation.slides[1];
    const chart = slide.elements.find(e=>e.type==='chart');
    const target = {slideId:slide.id, shapeId:chart.id};
    assert.equal(chart.editableData, true);
    assert.deepEqual(chart.series.map(s=>s.values), values(b4,c3));
    if (path === source) assert.equal(chart.workbookAst.sheets[0].cells.B3.value,83);
    const inspect = () => d.preview({ view:'pptx-agent-ast', selector:{
      ...target, scope:'chart', seriesIndex:1, pointIndex:1 } }).pptx.chart.series.selectedPoint.value;
    assert.equal(inspect(),c3);
    if (edit) {
      const before = d.ast();
      d.apply({ kind:'presentation.setChartData', ...target, series:values(65,c3).map((values,index)=>({index,values})) });
      assert.equal(inspect(),c3);
      d.undo();
      assert.equal(d.ast(),before);
      d.redo();
      writeFileSync(next,d.serialize({archiveMode:'full'}),{flag:'wx'});
    }
    return {...target, sha256:digest(bytes), chart:chart.partPath,
      source:chart.sourceWorkbook?.partPath ?? null, series:chart.series.map(s=>s.values)};
  } finally { d.close() }
}

const before = check(source,50,35);
const profile = mkdtempSync(join(tmpdir(),'mokrew-impress-'));
const probe = createServer().listen(0,'127.0.0.1');
await once(probe,'listening');
const {port} = probe.address();
await new Promise(resolve=>probe.close(resolve));
const socket = 'socket,host=127.0.0.1,port=' + port + ';urp;StarOffice.ComponentContext';
const worker = spawn(office,['-env:UserInstallation='+pathToFileURL(profile).href,'--headless',
  '--norestore','--nodefault','--nofirststartwizard','--accept='+socket],{stdio:'ignore'});
let transcript;
try {
  await once(worker,'spawn');
  const client = env.MOKREW_UNO_CLASSES
    ? ['-cp',resolve(env.MOKREW_UNO_CLASSES)+delimiter+jar,'PptxChartRoundtrip']
    : ['-cp',jar,fileURLToPath(new URL('PptxChartRoundtrip.java',import.meta.url))];
  const raw = execFileSync(java,[...client,String(port),source,saved],{timeout:120000,encoding:'utf8'});
  transcript = raw.trim().split(/\r?\n/u).map(line=>JSON.parse(line));
  assert.deepEqual(transcript, [35,67,67].map(c3=>[[137,40],[83,c3],[50,46]]));
} finally {
  if (worker.pid && worker.exitCode === null && worker.signalCode === null) {
    const stopped = once(worker,'exit');
    worker.kill();
    const limit = setTimeout(()=>worker.kill('SIGKILL'),5000);
    try { await stopped } finally { clearTimeout(limit) }
  }
  rmSync(profile,{recursive:true,force:true});
}
assert.equal(before.sha256,digest(readFileSync(source)));
const external = check(saved,50,67,true);
const returned = check(next,65,67);
const limitations = external.source === null ? ['external-writer-removed-embedded-workbook'] : [];
const report = {build,application,interface:'Impress XChartDataArray (headless)',transcript,
  generations:[before,external,returned],limitations};
writeFileSync(join(output,'chart.json'),JSON.stringify(report,null,2)+'\n');
console.log(output, limitations);
