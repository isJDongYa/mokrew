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
import { hasWorkbookEditor } from './pptx-checks/support/chart-sources.mjs';
// Local chart round trips. Export with:
// node scripts/pptx-chart-workbook.mjs input.pptx slideId shapeId new.xlsx
// Edit the chart's source in a spreadsheet editor, then copy the actual chart
// back into the presentation in External. A changed workbook alone is not a pass.
// node scripts/pptx-chart-workbook.mjs import saved.pptx slideId originalId pastedId saved.xlsx new.pptx
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { basename, resolve, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const load=(pkg,file)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',file)));
const xlsx=hasWorkbookEditor(tree)?await load('growth.document.xlsx','engine/xlsxRuntime/session.js'):undefined;
const {parseChartWorkbookAst}=await load('document','drawing/chartWorkbook.js');
const {sheetSeriesCell,sheetRange}=await load('document','sheet-layout.js');
const {parseOoxmlXml,serializeOoxmlXml}=await load('document','opc/ooxml/xmlAst.js');

function openPlottedWorkbook(bytes) {
  assert.ok(xlsx,'Worksheet plot exchange requires an installation with XLSX');
  return xlsx.createXlsxDocumentSession('Chart.xlsx',bytes);
}

export function seriesData(series) {
  return series.map(({name,nameFormula,categoryFormula,valueFormula,categories,values})=>
    ({name,nameFormula,categoryFormula,valueFormula,categories,values}));
}

export function chartData(chart) {
  return {title:chart.title,chartType:chart.chartType,series:seriesData(chart.series)};
}

// Accept only the newly pasted native External plot paired with the workbook
// explicitly supplied by the caller. Never dereference an external target.
// Refuse stale sources, mixed books, shifted cells and changes to the
// original's categories or series. Keep its id, bounds, styling and actions.
export function reconcilePlottedWorkbook(session,slideId,originalId,pastedId,filename,bytes) {
  const slide=session.ast().presentation.slides.find(s=>s.id===slideId);
  const chart=id=>slide?.elements.find(e=>e.type==='chart' && e.id===id);
  const original=chart(originalId),pasted=chart(pastedId);
  assert.ok(original?.editableData && original.sourceWorkbook?.kind==='embedded');
  assert.equal(pasted?.sourceWorkbook?.kind,'external','A native linked chart is required');
  const file=basename(filename);
  assert.ok(file.endsWith('.xlsx') && !/[\[\]']/u.test(file));
  assert.equal(basename(pasted.sourceWorkbook.target),file,'Unexpected external chart workbook');
  const native=readPlottedWorkbook(bytes);
  const expected=chartData(original);
  assert.equal(expected.series.length,native.series.length);
  const updates=native.series.map(({values},index)=>({index,values:[...values]}));
  for (const {index,values} of updates) {
    assert.equal(values.length,expected.series[index].values.length);
    assert.ok(values.every(Number.isFinite));
    expected.series[index].values=values;
  }
  assert.deepEqual(native,expected,'Worksheet plot does not match the original chart');
  const linked=chartData(pasted);
  for(const [i,s] of linked.series.entries()) {
    for(const key of ['categoryFormula','valueFormula','nameFormula']){
      if(!s[key])continue;
      assert.ok(s[key].startsWith("'["+file+"]"),'Each series must reference the same workbook');
      s[key]=s[key].replace('['+file+']','');
    }
    const cache=pasted.series[i].sources?.values?.cache;
    assert.equal(cache?.count,s.values.length);
    assert.deepEqual(cache.levels[0].map(p=>[p.index,Number(p.value)]),s.values.map((v,j)=>[j,v]));
  }
  assert.deepEqual(linked,native,'The External presentation and worksheet disagree');
  assert.notDeepEqual(native,chartData(original),'No data was changed');
  const result=session.apply({kind:'document.batch',commands:[
    {kind:'presentation.setChartData',slideId,shapeId:originalId,series:updates},
    {kind:'presentation.deleteShape',slideId,shapeId:pastedId},
  ]});
  assert.equal(result.changed,true);
  return native;
}

// Independently check both the native plot and the worksheet it references.
export function readPlottedWorkbook(bytes) {
  const book=openPlottedWorkbook(bytes);
  try {
    const sheets=book.readWorkbookView({view:'workbench'}).workbook.sheets;
    const drawings=sheets.flatMap(s=>s.drawings.filter(d=>d.chart));
    assert.equal(drawings.length,1,'Expected one native worksheet chart');
    const {title,plots}=drawings[0].chart;
    assert.equal(plots.length,1);
    const series=seriesData(plots[0].series);
    assert.ok(series.length);
    const source=parseChartWorkbookAst(bytes);
    function verify(formula,values) {
      const area=sheetRange(formula);
      assert.ok(values.length && !sheetSeriesCell(area,values.length));
      for (const [i,value] of values.entries()) {
        const cell=sheetSeriesCell(area,i);
        assert.ok(cell,'Missing or external chart reference');
        const sheet=source.sheets.find(s=>s.name===cell.sheet);
        assert.ok(sheet?.cells[cell.reference]);
        assert.equal(sheet.cells[cell.reference].value,value,'Plot mismatch at '+cell.reference);
      }
    }
    // The XLSX engine resolves live cell references even when a stale
    // drawing cache is present. Check the cache separately on the XML AST.
    const parts=unzipSync(bytes);
    const charts=Object.keys(parts).filter(p=>/^xl\/charts\/chart\d+\.xml$/u.test(p));
    assert.equal(charts.length,1);
    const xml=parseOoxmlXml(Buffer.from(parts[charts[0]]).toString());
    const find=(node,name)=>node.name?.localName===name?[node]:
      (node.children??[]).flatMap(child=>find(child,name));
    const text=node=>node.children.filter(c=>c.kind==='text').map(c=>c.value).join('');
    const plotsXml=find(xml,'ser');
    assert.equal(plotsXml.length,series.length);
    for (const [i,s] of series.entries()) {
      assert.equal(s.values.length,s.categories.length);
      verify(s.valueFormula,s.values);
      verify(s.categoryFormula,s.categories);
      if (s.nameFormula) verify(s.nameFormula,[s.name]);
      const [ref]=find(plotsXml[i],'val');
      assert.equal(text(find(ref,'f')[0]),s.valueFormula);
      const points=find(ref,'pt');
      const cache=[];
      for (const p of points) {
        const index=Number(p.attributes.find(attr=>attr.name.localName==='idx')?.value);
        assert.ok(Number.isInteger(index)&&index>=0&&index<s.values.length&&cache[index]===undefined);
        cache[index]=Number(text(find(p,'v')[0]));
      }
      assert.equal(points.length,s.values.length);
      verify(s.valueFormula,cache);
    }
    return {title,chartType:plots[0].type,series};
  } finally {book.close()}
}

export function exportPlottedWorkbook(session,slideId,shapeId) {
  const slide=session.ast().presentation.slides.find(s=>s.id===slideId);
  const chart=slide?.elements.find(el=>el.type==='chart' && el.id===shapeId);
  assert.ok(chart?.editableData && chart.sourceWorkbook?.kind==='embedded','Expected a native embedded chart');
  const [first]=chart.series;
  const target=sheetRange(first.valueFormula)?.sheet;
  assert.ok(target);
  // Explicit export boundary. Read the parts from this generation only,
  // including any edits that have not yet been saved to disk.
  const parts=unzipSync(session.serialize({archiveMode:'full'}));
  const book=openPlottedWorkbook(parts[chart.sourceWorkbook.partPath]);
  try {
    const sheet=book.ast().workbook.sheets.find(s=>s.name===target);
    assert.ok(sheet);
    book.apply({kind:'sheet.addChart',sheetId:sheet.id,name:chart.name,title:chart.title,
      chartType:chart.chartType,categoriesFormula:first.categoryFormula,valuesFormula:first.valueFormula,
      seriesName:first.name,legend:true,anchor:{kind:'oneCell',from:{row:6,column:1},width:520,height:255}});
    const output=unzipSync(book.save());
    const charts=Object.keys(output).filter(p=>/^xl\/charts\/chart\d+\.xml$/u.test(p));
    assert.equal(charts.length,1,'Cannot replace a pre-existing workbook chart');
    // Use the XLSX compiler's drawing, anchor and relationships. Preserve the
    // complete compiled plot, removing only the link to its now local source.
    const xml=parseOoxmlXml(Buffer.from(parts[chart.partPath]).toString('utf8'));
    const space=xml.children.find(n=>n.kind==='element');
    assert.equal(space.name.localName,'chartSpace');
    const external=space.children.filter(n=>n.name?.localName==='externalData');
    assert.equal(external.length,1);
    space.children=space.children.filter(n=>n!==external[0]);
    const chartXml=serializeOoxmlXml(xml);
    assert.doesNotMatch(chartXml,/\s[\w.-]+:(?:id|link|embed)\s*=/u,'Unresolved chart relationship');
    output[charts[0]]=Buffer.from(chartXml);
    const result=zipSync(output,{level:6});
    assert.deepEqual(readPlottedWorkbook(result),chartData(chart));
    return result;
  } finally {book.close()}
}

if (process.argv[1] && import.meta.url===pathToFileURL(process.argv[1]).href) {
  const importing=process.argv[2]==='import';
  const [input,slideId,shapeId,next,book,dest]=process.argv.slice(importing?3:2);
  assert.ok(input && slideId && shapeId && (importing?next && book && dest?.endsWith('.pptx'):next?.endsWith('.xlsx')),
    'Expected input.pptx slideId shapeId new.xlsx or import saved.pptx slideId originalId pastedId saved.xlsx new.pptx');
  const {createPptxDocumentSession}=await load('growth.document.pptx','engine/pptxRuntime/session.js');
  const session=createPptxDocumentSession(input,readFileSync(input));
  try {
    if(importing){
      reconcilePlottedWorkbook(session,slideId,shapeId,next,book,readFileSync(book));
      writeFileSync(dest,session.serialize({archiveMode:'full'}),{flag:'wx'});
    }else writeFileSync(next,exportPlottedWorkbook(session,slideId,shapeId),{flag:'wx'});
  } finally {session.close()}
}
