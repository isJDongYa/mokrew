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
import { unzipSync } from 'fflate';

export const dualChart = process.env.MOKREW_PPTX_EXTERNAL_CASE === 'P052';
export const dualTable = process.env.MOKREW_PPTX_EXTERNAL_TABLE === '1';
export const dualReopen = process.env.MOKREW_PPTX_EXTERNAL_REOPEN === '1';
export const dualSource = 'pptx-07-tables-and-charts.pptx';

export function dualValues(changed) {
  return {
    cell:dualTable&&!dualReopen&&!changed?42:44,
    point:dualReopen||(!dualTable&&changed)?45:42,
    bold:dualReopen&&(!dualTable||changed),
  };
}

const hash = source => createHash('sha256').update(source).digest('hex');
const categories = ['North Pier','Outer Bay','Tide Beacon'];
const reference = (series,index)=>String.fromCharCode(66+series)+(index+2);
function numbers(page,point) {return [[page===2?point:42,38,50],[40,35,46]]}

export async function readDualHandoff(read,{cell,point,bold}) {
  const slide = await read({scope:'slide',page:1});
  assert.equal(slide.shapes.items.filter(item=>item.type==='table').length,1);
  const tableTarget = {slideId:slide.slide.slideId,shapeId:slide.shapes.items.find(item=>item.type==='table').shapeId};
  const rows = [
    ['Station','Readings','Alarms','Disposition'],['North Pier',String(cell),'2','Verified'],
    ['Outer Bay','38','4','Follow-up'],['Tide Beacon','50','1','Closed'],['Total','130','7','Reviewed'],
  ];
  const table = await read({scope:'table',...tableTarget,limit:50});
  assert.deepEqual(table.cells.items.map(item=>item.text),rows.flat());
  tableTarget.cellId=table.cells.items.find(item=>item.row===1&&item.column===1).id;
  const text = await read({scope:'text',...tableTarget,detail:true});
  const run = text.paragraphs.items[0].runs;
  assert.equal(run.total,1);
  assert.equal(run.items[0].text,String(cell));
  assert.equal(Boolean(run.items[0].bold),bold);
  const charts=[];
  for(const page of [2,3]){
    const {slide,shapes}=await read({scope:'slide',page});
    assert.equal(shapes.items.filter(item=>item.type==='chart').length,1);
    const target={slideId:slide.slideId,shapeId:shapes.items.find(item=>item.type==='chart').shapeId};
    const series=[];
    let source;
    for(const [seriesIndex,values] of numbers(page,point).entries()){
      for(const [pointIndex,value] of values.entries()){
        const {chart}=await read({scope:'chart',...target,seriesIndex,pointIndex});
        source??=chart.source;
        assert.equal(source.kind,'embedded');
        assert.deepEqual(chart.source,source);
        assert.equal(chart.pointSource.sheet,'Chart Data');
        assert.equal(chart.pointSource.reference,reference(seriesIndex,pointIndex));
        assert.equal(chart.pointSource.matchesCache,true);
        assert.equal(chart.pointSource.writable,true);
        assert.equal(chart.pointSource.value,value);
        assert.equal(chart.series.selectedPoint.value,value);
        assert.equal(chart.series.selectedPoint.category,categories[pointIndex]);
      }
      const full=(await read({scope:'chart',...target,seriesIndex})).chart.series;
      assert.deepEqual(full.points.items.map(p=>p.value),values);
      assert.equal(full.name,seriesIndex?'Prior period':'Readings');
      series.push({index:full.index,values});
    }
    charts.push({page,target,source,series});
  }
  assert.notEqual(charts[0].source.partPath,charts[1].source.partPath);
  return {tableTarget,rows,bold,charts};
}

// Inspect the saved OPC parts separately from the live Agent model. The
// relationship IDs and workbook names can be reassigned by the other editor.
export function inspectDualFiles(source,proof,previous) {
  const parts=unzipSync(source);
  const sha256=hash(source);
  const real=Object.keys(parts).filter(p=>!p.endsWith('/'));
  assert.equal(real.filter(p=>p.endsWith('.xlsx')).length,2);
  assert.equal(real.filter(p=>/^ppt\/(?:slides\/)?charts\/chart\d+\.xml$/u.test(p)).length,2);
  const books=[];
  for(const {page,source:{partPath},series} of proof.charts){
    const workbook=parts[partPath];
    const sheet=Buffer.from(unzipSync(workbook)['xl/worksheets/sheet1.xml']).toString('utf8');
    const cells=Object.fromEntries([...sheet.matchAll(/<(?:\w+:)?c\b[^>]* r="([BC][2-4])"[^>]*>\s*<(?:\w+:)?v>([\d.]+)</gu)]
      .map(([,key,v])=>[key,Number(v)]));
    const chart=real.find(p=>p.endsWith("/charts/chart"+(page-1)+".xml"));
    const markup=Buffer.from(parts[chart]).toString('utf8');
    const cached=[...markup.matchAll(/<c:v>([\d.]+)<\/c:v>/gu)].map(([,v])=>Number(v));
    assert.deepEqual(cached,series.flatMap(s=>s.values));
    for(const {index,values} of series)for(const [i,v] of values.entries())assert.equal(cells[reference(index,i)],v);
    books.push({partPath,chart,cells,cached,workbook:hash(workbook),chartHash:hash(parts[chart])});
  }
  const hashes=Object.fromEntries(real.map(p=>[p,hash(parts[p])]));
  const changed=previous&&[...new Set([...Object.keys(previous.hashes),...real])].filter(p=>hashes[p]!==previous.hashes[p]).sort();
  if(changed)assert.deepEqual(changed,dualTable?['ppt/slides/slide1.xml']:dualReopen?[]:[books[0].chart,books[0].partPath].sort());
  return {sha256,proof,books,hashes,changed};
}
