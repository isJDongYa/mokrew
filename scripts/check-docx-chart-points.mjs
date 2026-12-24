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
import {select,clean,xmlPart,open} from './docx-session-command.mjs';
import {chartPart as part} from './docx-chart-axis-cases.mjs';
import {pointCase} from './docx-chart-point-cases.mjs';
const chart=w=>w.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId==='11').image.chart;
const series=s=>clean({index:s.index,order:s.order,caption:s.name,values:s.values,categories:s.categories,
   valueIndexes:s.valueIndexes,categoryIndexes:s.categoryIndexes,formula:s.valueFormula,category:s.categoryFormula});
const state=c=>clean({visible:c.plots[0].series.map(series),hidden:c.plots[0].filteredSeries?.map(series)??[],ext:c.extensions??[]});
const read=async({w,ui,query})=>{
  const view=state(chart(w));assert.deepEqual(state(chart(ui)),view);
  const byAgent=(await query('charts',{id:'11',limit:50})).chart;
  assert.deepEqual(byAgent.extensions?.items??[],view.ext);
  assert.equal(byAgent.filteredSeries?.total??0,view.hidden.length);
  return view;
};
const remove=item=>({kind:'word.updateChart',drawingId:'11',removeExtension:{key:item.key,signature:item.signature}});
const restore=slot=>({kind:'word.updateChart',drawingId:'11',restoreFilter:slot?{kind:'point',key:slot.key,signature:slot.signature}:{kind:'series',index:0,plotIndex:0}});
const inspect=async bytes=>{
  const doc=open('after.docx',bytes);
  try{
    const xml=xmlPart(bytes,part);
    assert.match(xml,/urn:example:extra/u);assert.match(xml,/916673/u);
    const report=await doc.validateSchema(undefined,part);
    assert.equal(report.issueCount,0,JSON.stringify(report.issues.slice(0,2)));
    return {fallback:'916673',untouched:'urn:example:extra',schema:report.issueCount};
  }finally{doc.close()}
};
const sample=(label,kind,version,mode,plan)=>select('point-edit','D069',label,(_s,w)=>({parts:[part],archive:true,read,inspect,
  full:(ast,expected)=>assert.deepEqual(state(chart(ast.word)),expected),
  ...plan(state(chart(w)))}),source=>pointCase(source,kind,version,mode));
for(const version of ['c15','c16'])sample(version+'-filter','bar',version,'normal',source=>{
  const slot=source.ext.find(s=>s.name==='categoryFilterExceptions');
  assert.ok(slot);assert.equal(slot.source,version==='c15'?'2012':'2014');
  if(version==='c15')assert.equal(slot.cell,"'Review Data'!$B$3");else assert.equal(slot.index,1);
  const command=restore(slot);
  return {command,invalid:[restore({...slot,signature:'stale'}),restore(source.ext.find(f=>f.name==='spPr'))],
    verify(a,b){
      const first=a.value.visible[0],next=b.value.visible[0];
      assert.deepEqual(first.values,[42,52]);assert.deepEqual(first.valueIndexes,[0,2]);
      assert.deepEqual(next.values,[42,39,52]);assert.deepEqual(next.categories,['Batch 31','Batch 32','Batch 33']);
      assert.equal(first.formula,next.formula);assert.equal(first.category,next.category);
      assert.deepEqual(a.value.visible[1],b.value.visible[1]);
      assert.ok(!b.value.ext.some(f=>f.name==='categoryFilterExceptions'));return {before:first,after:next,slot};
    }};
});
sample('pie-filter','pie','c15','pie-series',()=>({command:restore(),invalid:[{...restore(),restoreFilter:{kind:'series',plotIndex:0,index:1}}],
  verify(a,b){
    const [control]=a.value.visible,[hidden]=a.value.hidden;
    assert.equal(a.value.visible.length,1);assert.equal(hidden.index,0);assert.equal(control.index,1);
    assert.deepEqual(hidden.values,[42,39,52]);assert.equal(hidden.formula,"'Review Data'!$B$2:$B$4");
    assert.deepEqual(b.value.visible,[hidden,control]);assert.deepEqual(b.value.hidden,[]);return b.value.visible;
  }}));
for(const [name,kind,want,format] of [['bubble3D','bubble','1'],['marker','line','square/9'],['explosion','pie','22'],
    ['spPr','bar','367998'],['dLbl','bar','1'],['invertIfNegative','bar','0'],['datapointuniqueidmap','bar',undefined],
    ['formatcode2','bar','[$-409]0.0&A','element'],['formatcode2','bar','[$-804]0.00&_x0041_','attribute'],['dataDisplayOptions16','bar','dispNaAsBlank=1']]){
  sample('remove-'+(format??name),kind,'c16',format||name==='dataDisplayOptions16'?'codes':'normal',source=>{
    const map=name==='datapointuniqueidmap';
    const pick=source.ext.find(n=>n.name===name&&(!map||n.index===2)&&(!format||n.format===format));
    assert.ok(pick,name);
    if(format){
      assert.equal(pick.host,format==='element'?'numCache':'numFmt');assert.equal(pick.decoded,want);
      assert.ok(pick.value.includes('&_x'));
    } else if(name==='dataDisplayOptions16')assert.equal(pick.host,'chart');
    else {
      assert.equal(pick.index,map?2:1);assert.ok(pick.uid.endsWith((map?'2':'1')+'}'));assert.equal(pick.value,want);
    }
    const invalid=[remove({...pick,signature:'stale'}),remove({...pick,key:pick.key+'-bad'})];
    if(map)invalid.push(remove(source.ext.find(n=>n.name===name&&n.index===1)));
    return {command:remove(pick),invalid,
      verify(a,b){
        assert.deepEqual(b.value.visible,a.value.visible);assert.deepEqual(b.value.hidden,a.value.hidden);
        const omit=slots=>slots.map(({signature,...n})=>n);
        assert.deepEqual(omit(b.value.ext),omit(a.value.ext.filter(s=>s.key!==pick.key)));
        assert.deepEqual(a.value.visible.map(s=>s.index),[0,1]);return {removed:pick,retained:omit(b.value.ext)};
      }};
  });
}
sample('levels','bar','c16','levels',source=>{
  const item=source.ext.find(n=>n.name==='multiLvlStrLit');
  assert.equal(item.value,'2');
  return {command:remove(item),invalid:[remove({...item,signature:'stale'})],verify(a,b){
    const expected=clean(a.value.visible);
    assert.deepEqual(expected[0].categories,['Batch 31 / North','Batch 33 / South']);
    assert.deepEqual(expected[0].categoryIndexes,[0,2]);
    expected[0].categories=['Batch 31','Batch 33'];
    assert.deepEqual(b.value.visible,expected);assert.deepEqual(b.value.ext,a.value.ext.filter(n=>n.name!=='multiLvlStrLit'));
    return {before:a.value.visible[0],after:b.value.visible[0]};
  }};
});
