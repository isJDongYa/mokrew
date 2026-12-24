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
import {unzipSync} from 'fflate';

export const basicCases={
  P046:'pptx-01-operations-briefing.pptx',
  P050:'pptx-05-hidden-slides-and-notes.pptx',
  P052:'pptx-07-tables-and-charts.pptx',
};
const categories=['North Pier','Outer Bay','Tide Beacon'];
const rows=value=>[['Station','Readings','Alarms','Disposition'],['North Pier',String(value),'2','Verified'],
  ['Outer Bay','38','4','Follow-up'],['Tide Beacon','50','1','Closed'],['Total','130','7','Reviewed']];
const note='Speaker note 3 / Hidden verification slide / full text retained.';
const title='Hidden verification slide';
const object=(deck,id,key='5')=>deck.slides.find(s=>s.id===id).elements.find(e=>e.id===key);
export function observeBasic(code,deck){
  const order=deck.slides.map(s=>s.id);
  if(code==='P050')return {order,shown:deck.slides.filter(s=>!s.hidden).map(s=>s.id),
    titles:deck.slides.map(s=>s.elements.find(e=>e.id==='2')?.text),
    notes:deck.slides.map(s=>s.notes.text),shows:deck.customShows.map(s=>[s.name,s.slideIds])};
  const tables=[],charts=[];
  for(const slide of deck.slides)for(const item of slide.elements){
    if(item.type==='table'){
      const cell=item.rows[1].cells[1];
      tables.push({slideId:slide.id,id:item.id,cellId:cell.id,
        runs:cell.textBody.paragraphs[0].runs.map(r=>[r.text,r.bold===true]),
        grid:item.rows.map(r=>r.cells.map(c=>c.text))});
    }
    if(item.type==='chart')charts.push({slideId:slide.id,id:item.id,chart:item.partPath,book:item.sourceWorkbook.partPath,
      series:item.series.map(s=>({name:s.name,index:s.index,categories:s.categories,values:s.values,
        formula:[s.nameFormula,s.valueFormula,s.categoryFormula]}))});
  }
  return {order,tables,charts};
}

export function registerBasicControls({scenario,at,address}){
  for(const [code,fixture] of Object.entries(basicCases))scenario(code,fixture,deck=>{
    const origin=observeBasic(code,deck);
    if(code==='P050'){
      const slideId='258',changed=note+' 501216',nextTitle=title+' 5012163';
      return {actions:[
        ()=>at({slideId},'setSlideHidden',{hidden:false}),
        ()=>at({slideId},'setNotesText',{expectedParagraphTexts:[note],paragraphTexts:[changed]}),
        ()=>at(address(258,2),'setShapeTextCharacters',{replacements:[{paragraphIndex:0,runIndex:0,expected:title,text:nextTitle}]}),
      ],observe(d,n,read){
        const result=observeBasic(code,d);
        assert.deepEqual(result.order,['256','257','258','259','260']);
        assert.deepEqual(result.shown,n?result.order:['256','257','259','260']);
        assert.deepEqual(result.shows,[['Short briefing',['256','259','260']]]);
        const notes=origin.notes.slice(),titles=origin.titles.slice();
        notes[2]=n>=2?changed:note;titles[2]=n===3?nextTitle:title;
        assert.deepEqual([result.notes,result.titles],[notes,titles]);
        assert.deepEqual(read({scope:'notes',slideId}).notes.lines.items.map(v=>v.text),[notes[2]]);
        assert.equal(object(d,slideId,'2').text,titles[2]);
        return result;
      }};
    }
    const one=code==='P046',value=one?'43':'44',target=one?1:0,point=one?39:45;
    const cell={...address(one?258:256,5),cellId:'5:cell:1:1'};
    const chart=address(one?259:257,5);
    return {actions:[
      ()=>at(cell,'setTableCellCharacters',{replacements:[{paragraphIndex:0,runIndex:0,expected:'42',text:value}]}),
      d=>at(chart,'setChartData',{series:object(d,chart.slideId).series.map(({index,values})=>(
        {index,values:values.map((v,i)=>index===0&&i===target?point:v)}))}),
      ()=>at(cell,'formatTextRange',{range:{start:0,end:2},style:{bold:true}}),
    ],observe(d,n,read){
      const state=observeBasic(code,d);
      assert.deepEqual(state.order,origin.order);assert.equal(state.order.length,one?12:3);
      assert.deepEqual(state.tables.map(t=>t.slideId),one?['258','262']:['256']);
      assert.deepEqual(state.charts.map(t=>t.slideId),one?['259']:['257','258']);
      for(const [index,t] of state.tables.entries()){
        const expected=!index&&n?value:'42';
        assert.deepEqual(t.grid,rows(expected));
        assert.deepEqual(t.runs,[[expected,!index&&n===3]]);
        const table=read({scope:'table',slideId:t.slideId,shapeId:t.id,limit:50});
        assert.deepEqual(table.cells.items.map(c=>c.text),t.grid.flat());
      }
      assert.equal(new Set(state.charts.map(c=>c.book)).size,state.charts.length);
      for(const [j,c] of state.charts.entries()){
        const expected=[[42,38,50],[40,35,46]];
        if(!j&&n>=2)expected[0][target]=point;
        assert.deepEqual(c.series.map(s=>s.name),['Readings','Prior period']);
        assert.deepEqual(c.series.map(s=>s.formula),origin.charts[j].series.map(s=>s.formula));
        for(const [seriesIndex,s] of c.series.entries()){
          assert.deepEqual(s.values,expected[seriesIndex]);assert.deepEqual(s.categories,categories);
          for(const [pointIndex,v] of s.values.entries()){
            const {chart}=read({scope:'chart',shapeId:c.id,slideId:c.slideId,seriesIndex,pointIndex});
            assert.equal(chart.source.partPath,c.book);assert.equal(chart.series.selectedPoint.value,v);
            assert.equal(chart.pointSource.reference,(seriesIndex?'C':'B')+(pointIndex+2));
            assert.equal(chart.pointSource.value,v);assert.equal(chart.pointSource.matchesCache,true);
            assert.equal(chart.pointSource.writable,true);
          }
        }
      }
      return state;
    }};
  });
}

export function inspectBasic(code,i,observed,parts,bytes,sha){
  if(code==='P050'){
    assert.deepEqual(parts,[i===1?'ppt/notesSlides/notesSlide3.xml':'ppt/slides/slide3.xml']);
    return {shown:observed.shown,shows:observed.shows};
  }
  const zip=unzipSync(bytes),books=[];
  assert.deepEqual(parts,i===1?[observed.charts[0].chart,observed.charts[0].book].sort():
    ['ppt/slides/slide'+(code==='P046'?3:1)+'.xml']);
  for(const c of observed.charts){
    const source=zip[c.book],xml=zip[c.chart],sheet=unzipSync(source)['xl/worksheets/sheet1.xml'];
    const cells=Object.fromEntries([...Buffer.from(sheet).toString().matchAll(/<(?:\w+:)?c\b[^>]* r="([BC][2-4])"[^>]*>\s*<(?:\w+:)?v>([\d.]+)</gu)]
      .map(([,ref,value])=>[ref,Number(value)]));
    const values=[...Buffer.from(xml).toString().matchAll(/<c:v>([\d.]+)<\/c:v>/gu)].map(([,v])=>Number(v));
    assert.deepEqual(values,c.series.flatMap(s=>s.values));
    for(const s of c.series)for(const [j,v] of s.values.entries())assert.equal(cells[(s.index?'C':'B')+(j+2)],v);
    books.push({sheet:sha(sheet),book:sha(source),chart:sha(xml),cells,values});
  }
  return books;
}
