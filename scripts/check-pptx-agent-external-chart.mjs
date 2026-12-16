// Run on a copy, away from the open document. Set MOKREW_PPTX_EXTERNAL_TABLE=1 for the Mokrew-first handoff.
// node scripts/check-pptx-agent-external-chart.mjs input.pptx output.pptx
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { dualChart, dualValues, readDualHandoff, inspectDualFiles } from './pptx-external-dual-chart.mjs';

import { timingCase, readTimedHandoff, timedCommand, inspectTimedParts } from './pptx-external-timed-handoff.mjs';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const { RunningTree } = await load('tree/dist/startup.js');
const { createXlsxDocumentSession } = await load('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const [input,output] = process.argv.slice(2).map(name => resolve(name));
assert.ok(input && output && input !== output,'Specify different source and destination paths');
const original = readFileSync(input);
const tableFirst = process.env.MOKREW_PPTX_EXTERNAL_TABLE==='1';
const again = tableFirst && process.env.MOKREW_PPTX_EXTERNAL_REOPEN==='1';
const originalValue=tableFirst?(again?43:42):38;
const nextValue=originalValue+1;
const workbookPart=tableFirst&&!again?'ppt/embeddings/fixture-chart-1.xlsx':'ppt/embeddings/Workbook1.xlsx';
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const area = mkdtempSync(join(dirname(output),dualChart?'p052-tool-':'p046-tool-'));
const saveAs = process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS === '1';
let path = join(area,'work.pptx');
writeFileSync(path,original);
const home = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area,'home');
const engine = new RunningTree(join(area,'state'));
const stages = [];
try {
  const { id:workspace } = await engine.dispatch('workspace.add',{path:area});
  const open = async () => (await engine.dispatch('document.open',{workspace,path})).id;
  let id = await open();
  const tool = async (name,input) => {
    let reply = await engine.dispatch('tool.invoke',{ workspace,name,input:{id,...input} });
    if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
    assert.equal(reply.ok,true,reply.text);
    return JSON.parse(reply.text);
  };
  const read = pptx => tool('document_read',{pptx});
  const check = async (phase,value) => {
    const slide = await read({scope:'slide',page:timingCase?5:dualChart?2:4});
    const { snapshot,pptx } = slide.content;
    const target = {slideId:pptx.slide.slideId,shapeId:pptx.shapes.items.find(item => item.type === 'chart').shapeId};
    const inspect = async selector => {
      const reply = await read({...selector,snapshot});
      assert.equal(reply.content.snapshot,snapshot);
      assert.equal(reply.document.revision,slide.document.revision);
      return reply.content.pptx;
    };
    if(timingCase){
      const state=await readTimedHandoff(inspect,value===nextValue);
      const revision=slide.document.revision;
      stages.push({phase,revision,...state});
      return {...state,revision,snapshot};
    }
    if (dualChart) {
      const state=await readDualHandoff(inspect,dualValues(value===nextValue));
      const revision=slide.document.revision;
      stages.push({phase,revision,...state});
      return {...state,...state.charts[0],revision,snapshot};
    }
    const series = [];
    const expectedChartValue = tableFirst ? (again ? 39 : 38) : value;
    let source;
    for (const [seriesIndex,values] of [[0,[42,expectedChartValue,50]],[1,[40,35,46]]]) {
      const {chart} = await inspect({scope:'chart',...target,seriesIndex,pointIndex:1});
      source = chart.source;
      assert.equal(source.kind,'embedded');
      assert.equal(source.partPath,workbookPart);
      assert.equal(chart.pointSource.sheet,'Chart Data');
      assert.equal(chart.pointSource.reference,seriesIndex === 0 ? 'B3' : 'C3');
      assert.equal(chart.pointSource.matchesCache,true);
      assert.equal(chart.pointSource.value,values[1]);
      assert.equal(chart.series.selectedPoint.value,values[1]);
      assert.equal(chart.series.selectedPoint.category,'Outer Bay');
      const full = (await inspect({scope:'chart',...target,seriesIndex})).chart.series;
      assert.deepEqual(full.points.items.map(item => item.value),values);
      series.push({index:full.index,values:full.points.items.map(item => item.value)});
    }
    const tables = [];
    let tableTarget;
    if (tableFirst) {
      const first = await inspect({scope:'slide',page:3});
      tableTarget = {slideId:first.slide.slideId,shapeId:first.shapes.items.find(item=>item.type==='table').shapeId,cellId:'5:cell:1:1'};
    }
    for (const [page,expected] of [[3,tableFirst?String(value):'43'],[7,'42']]) {
      const table = await inspect({scope:'table',page,shapeId:'5',cellId:'5:cell:1:1'});
      assert.equal(table.cell.text,expected);
      tables.push({page,cellId:table.cell.id,text:table.cell.text});
    }
    const revision = slide.document.revision;
    stages.push({phase,revision,target,series,tables,source});
    return {target,tableTarget,revision,series,snapshot};
  };
  const before = await check('before',originalValue);
  const series = structuredClone(before.series);
  if(!timingCase)series[0].values[dualChart?0:1] = dualChart?45:39;
  await tool('document_edit',{enterEdit:true,revision:before.revision,
    command:timingCase?timedCommand(before):dualChart&&again ? {kind:'presentation.formatTextRange',...before.tableTarget,range:{start:0,end:2},style:{bold:true}}
      : tableFirst ? {kind:'presentation.setTableCellCharacters',...before.tableTarget,
      replacements:[{paragraphIndex:0,runIndex:0,expected:String(originalValue),text:dualChart?'44':String(nextValue)}]}
      : {kind:'presentation.setChartData',...before.target,series}});
  const live = await check('live',nextValue);
  assert.notEqual(live.snapshot,before.snapshot);
  assert.deepEqual(readFileSync(path),original);
  await engine.dispatch('document.command',{id,direction:'undo',revision:live.revision});
  const undo = await check('undo',originalValue);
  await engine.dispatch('document.command',{id,direction:'redo',revision:undo.revision});
  const redo = await check('redo',nextValue);
  const copy = join(area,'saved.pptx');
  await tool('document_save',{revision:redo.revision,...(saveAs?{path:copy}:{})});
  if(saveAs){ assert.deepEqual(readFileSync(path),original); path=copy }
  await engine.dispatch('document.discard',{id});
  id = await open();
  const reopened=await check('reopen',nextValue);
  const saved = readFileSync(path);
  const oldParts = unzipSync(original), newParts = unzipSync(saved);
  const changes = [...new Set([...Object.keys(oldParts),...Object.keys(newParts)])].filter(
    part => !oldParts[part] || !newParts[part] || digest(oldParts[part]) !== digest(newParts[part])).sort();
  // External emits zero-length ZIP directory entries. They are not OPC parts.
  const directoryEntries = changes.filter(part => part.endsWith('/'));
  for (const dir of directoryEntries) assert.equal((oldParts[dir] ?? newParts[dir]).length,0);
  const parts = changes.filter(part => !part.endsWith('/'));
  let data;
  if(timingCase) {
    const first=inspectTimedParts(original,before);
    const last=inspectTimedParts(saved,reopened,first);
    assert.deepEqual(last.changed,parts);
    data={source:first.counts,saved:last.counts,missingEffects:reopened.missingEffects};
  } else if (dualChart) {
    const report = (source,state,previous) => inspectDualFiles(source,{tableTarget:state.tableTarget,rows:state.rows,
      bold:state.bold,charts:state.charts},previous);
    const from=report(original,before);
    const to=report(saved,reopened,from);
    assert.deepEqual(to.changed,parts);
    for(const entry of to.books){
      const workbook=createXlsxDocumentSession('Workbook.xlsx',newParts[entry.partPath]);
      try {
        const sheet=workbook.ast().workbook.sheets.find(item=>item.name==='Chart Data');
        const cells=workbook.ast().worksheets.get(sheet.id).cells;
        for(const [ref,v] of Object.entries(entry.cells))assert.equal(cells.find(item=>item.reference===ref).content.value,v);
      } finally {workbook.close()}
    }
    data={before:from.books,after:to.books};
  } else {
  assert.deepEqual(parts,tableFirst ? ['ppt/slides/slide3.xml'] : ['ppt/charts/chart1.xml',workbookPart]);
  const workbook = createXlsxDocumentSession('Workbook1.xlsx',newParts[workbookPart]);
  const sheet = workbook.ast().workbook.sheets.find(item => item.name === 'Chart Data');
  const cells = workbook.ast().worksheets.get(sheet.id).cells;
  data = Object.fromEntries(['B2','B3','B4','C2','C3','C4'].map(ref =>
    [ref,cells.find(item => item.reference === ref).content.value]));
  assert.deepEqual(data,{B2:42,B3:tableFirst&&!again?38:39,B4:50,C2:40,C3:35,C4:46});
  workbook.close();
  }
  assert.deepEqual(readFileSync(input),original);
  const proof = {tree:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),
    input:digest(original),output:digest(saved),saveAs,parts,directoryEntries,data,stages};
  writeFileSync(output,saved,{flag:'wx'});
  writeFileSync(output + '.json',JSON.stringify(proof,null,2) + '\n',{flag:'wx'});
  console.log({parts,data,sha256:proof.output});
} finally {
  await engine.close();
  if (home === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = home;
  rmSync(area,{recursive:true,force:true});
}
