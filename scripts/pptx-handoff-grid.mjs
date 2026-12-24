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
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync} from 'fflate';

export const gridCases={
  P076:'pptx-29-native-table-selection-and-margins.pptx',
  P077:'pptx-30-native-table-borders-fills-and-style-presets.pptx',
  P079:'pptx-32-native-chart-layout-style-and-labels.pptx',
  P091:'pptx-44-native-table-conflicting-borders.pptx',
  P091Reset:'pptx-44-native-table-conflicting-borders.pptx',
  P142:'regressions/group-transforms/pptx-07-table-group-shear.pptx',
};
const chartTarget={slideId:'257',shapeId:'6'};
const cell=(table,r,c)=>table.rows[r].cells[c];
const object=(d,index,id)=>d.slides[index].elements.find(e=>e.id===id);
const chart=d=>object(d,1,'6');
const table=(d,code)=>code==='P142'?object(d,0,'7').children.find(o=>o.id==='5'):object(d,0,'6');
const chartCommand=(kind,values)=>({kind:'presentation.'+kind,...chartTarget,...values});
const label=values=>chartCommand('setChartPointLabel',{seriesIndex:0,pointIndex:1,...values});
const legend=y=>chartCommand('setChartElementPosition',{element:{kind:'legend'},position:{x:.53,y}});
const f=doc=>chart(doc.ast().presentation);
const point=d=>d.chartAppearance.series[0].points.find(p=>p.index===1);
const editedCell=(command,target,id,expected,next)=>command(target,'setTableCellCharacters',{cellId:id,
  replacements:[{paragraphIndex:0,runIndex:0,expected,text:next}]});
const edge=(color,width)=>({target:'right',line:{kind:'solid',color,width}});
export function observeGrid(code,d){
  if(code==='P079'){
    const item=chart(d);
    return {title:item.title,legend:item.chartAppearance.legend,series:item.series.map(s=>[s.name,s.values,s.valueFormula]),
      point:point(item),globalLabels:item.chartAppearance.labels,styles:item.chartAppearance.series.map(s=>[s.fillColor,s.fillPaint])};
  }
  const item=table(d,code);
  const picture=code==='P142'?object(d,0,'7'):item;
  return {bounds:picture.bounds,style:item.styleId,header:item.firstRow,bands:item.bandedRows,columns:item.columns,
    rows:item.rows.map(row=>row.cells.map(c=>({id:c.id,text:c.text,fill:c.fill,alignment:c.verticalAlignment,
      marginLeft:c.marginLeft,marginTop:c.marginTop,borders:c.borders,colSpan:c.columnSpan,rowSpan:c.rowSpan})))};
}
export function registerGridControls({scenario,at,address,test,base,open,output,build,tree,sha256,changedParts}){
  for(const [code,fixture] of Object.entries(gridCases))scenario(code,fixture,first=>{
    const initial=observeGrid(code,first);
    if(code==='P079')return {
      actions:[()=>legend(.68),()=>label({numberFormat:'0.00'}),()=>legend(.72)],
      observe(d,n,read){
        const seen=observeGrid(code,d);
        const view=read({scope:'chart',...chartTarget,seriesIndex:0,pointIndex:1}).chart;
        assert.deepEqual(seen.legend.layout,n?{xMode:'edge',yMode:'edge',x:.53,y:n===3?.72:.68}:undefined);
        assert.equal(seen.legend.position,initial.legend.position);
        assert.deepEqual(seen.point?.numberFormat,n>=2?{code:'0.00',sourceLinked:false}:undefined);
        assert.equal(seen.point?.text,undefined);
        assert.deepEqual(view.series.selectedPoint.label?.numberFormat,seen.point?.numberFormat);
        assert.equal(view.series.selectedPoint.value,39);
        for(const key of ['series','title','styles','globalLabels'])assert.deepEqual(seen[key],initial[key]);
        return seen;
      },extra({parts}){assert.deepEqual(parts,[chart(first).partPath])},
    };
    const t=table(first,code);
    const source=address(256,t.id);
    const atCell=(name,r,c,fields)=>at(source,name,{cellId:cell(t,r,c).id,...fields});
    const styles=(r,c,fields)=>()=>atCell('setTableCellStyle',r,c,fields);
    const paint=(r,c,fields)=>()=>atCell('setTableCellPaint',r,c,fields);
    const group=(key,by)=>d=>{
      const box=object(d,0,'7').bounds;
      return at(address(256,7),'setShapeTransform',{bounds:{...box,[key]:box[key]+by}});
    };
    const write=(r,c)=>d=>{
      const entry=cell(table(d,code),r,c), prior=entry.textBody.paragraphs[0].runs[0].text;
      return editedCell(at,source,entry.id,prior,prior+' M-'+code+'-B');
    };
    const actions={
      P076:[styles(1,1,{marginLeft:15}),styles(1,2,{verticalAlignment:'bottom'}),styles(1,1,{marginTop:7.2})],
      P077:[()=>at(source,'setTableStyle',{firstRow:false}),paint(1,1,{fill:{color:'#AFD9F7'}}),()=>at(source,'setTableStyle',{bandedRows:!initial.bands})],
      P091Reset:[paint(3,0,{border:edge('#932582',4)}),paint(3,0,{border:{target:'right',line:null}}),
        paint(3,1,{border:{target:'left',line:null}})],
      P091:[paint(3,0,{border:edge('#932582',2)}),write(3,2),paint(3,0,{border:edge('#932582',3)})],
      P142:[group('width',254000),write(1,0),group('height',127000)],
    }[code];
    return {actions,observe(d,n,read){
      const seen=observeGrid(code,d), now=table(d,code), late=n>=2, last=n===3;
      const sel=read({scope:'table',...source,cellId:cell(t,1,1).id}).cell;
      assert.equal(sel.text,cell(now,1,1).text);
      assert.equal(seen.style,initial.style);
      assert.deepEqual(seen.columns,initial.columns);
      if(code==='P076'){
        assert.equal(seen.rows[1][1].marginLeft,n?15:initial.rows[1][1].marginLeft);
        assert.equal(seen.rows[1][1].marginTop,last?7.2:initial.rows[1][1].marginTop);
        assert.equal(seen.rows[1][2].alignment,late?'bottom':'middle');
      }
      if(code==='P077'){
        assert.equal(seen.header,n?false:true);
        assert.equal(seen.bands,last?!initial.bands:initial.bands);
        assert.equal(seen.rows[1][1].fill?.color,late?'#AFD9F7':initial.rows[1][1].fill?.color);
      }
      if(code==='P091Reset'){
        const left=seen.rows[3][0].borders?.right,right=seen.rows[3][1].borders?.left;
        if(n===1){assert.equal(left.color,'#932582');assert.equal(left.width,4)}
        if(late)assert.equal(left,undefined);
        assert.deepEqual(right,last?undefined:initial.rows[3][1].borders.left);
      }
      if(code==='P091'&&n){
        assert.equal(seen.rows[3][0].borders.right.color,'#932582');
        assert.equal(seen.rows[3][0].borders.right.width,last?3:2);
        assert.deepEqual(seen.rows[3][1],initial.rows[3][1]);
      }
      if(code==='P142'){
        assert.equal(seen.bounds.width,initial.bounds.width+(n?254000:0));
        assert.equal(seen.bounds.height,initial.bounds.height+(last?127000:0));
      }
      seen.rows.forEach((row,r)=>row.forEach((c,col)=>{
        const before=initial.rows[r][col];
        const selected=late&&((code==='P091'&&r===3&&col===2)||(code==='P142'&&r===1&&col===0));
        assert.equal(c.text,selected?before.text+' M-'+code+'-B':before.text);
        assert.deepEqual([c.id,c.colSpan,c.rowSpan],[before.id,before.colSpan,before.rowSpan]);
      }));
      return seen;
    },extra({parts}){assert.deepEqual(parts,['ppt/slides/slide1.xml'])}};
  });

  test('P079 dynamically formatted point follows the embedded cell and cache after reopening',async()=>{
    const file=join(base,gridCases.P079);
    const {paintPptxChart}=await import(pathToFileURL(join(build,'node_modules/@mokrew/document/dist/drawing/pptx-chart-rendering.js')));
    const {createCanvas}=await import('@napi-rs/canvas');
    const check=(doc,value)=>{
      const draw=f(doc);
      const view=doc.preview({view:'pptx-agent-ast',selector:{scope:'chart',...chartTarget,seriesIndex:0,pointIndex:1}}).pptx.chart;
      const scene=[];
      const series=draw.series.map((s,i)=>({index:s.index,paletteIndex:i,label:s.name,labels:s.categories,values:s.values}));
      const canvas=createCanvas(1000,540);
      paintPptxChart(canvas.getContext('2d'),1000,540,series,draw.chartAppearance,{},['#256977','#993650'],scene);
      const labels=scene.filter(r=>r.target.kind==='label'&&r.target.seriesIndex===0).map(r=>r.label);
      assert.deepEqual(labels,['42',value.toFixed(2),'52']);
      assert.equal(view.series.selectedPoint.value,value);
      assert.equal(view.pointSource.value,value);
      assert.equal(view.pointSource.matchesCache,true);
      assert.equal(view.series.selectedPoint.label.numberFormat.code,'0.00');
      assert.equal(view.series.selectedPoint.label.text,undefined);
      return {labels,value,point:view.series.selectedPoint,source:view.pointSource,canvas:sha256(canvas.toBuffer('image/png'))};
    };
    const dir=join(output,'point-refresh');
    mkdirSync(dir,{recursive:true});
    const original=readFileSync(file);
    const initial=open(file,original);
    const command=label({numberFormat:'0.00'});
    for(const bad of [{text:'fixed',numberFormat:'0.00'},{numberFormat:'bad'},{pointIndex:99,numberFormat:'0'}])
      assert.throws(()=>initial.apply(label(bad)));
    initial.apply(label({text:'fixed'}));
    assert.throws(()=>initial.apply(command),/literal/u);
    assert.equal(initial.undo(),true);
    initial.apply(command);
    assert.equal(initial.apply(command).changed,false);
    const live=check(initial,39);
    const first=join(dir,'label.pptx');
    writeFileSync(first,initial.serialize());
    initial.close();
    const bytes=readFileSync(first);
    const doc=open(first,bytes);
    const owner=f(doc);
    assert.deepEqual(check(doc,39),live);
    const xml=Buffer.from(unzipSync(bytes)[owner.partPath]).toString();
    assert.match(xml,/<c:dLbl>\s*<c:idx val="1"\/><c:numFmt formatCode="0.00" sourceLinked="0"\/><c:showVal val="1"\/><\/c:dLbl>/u);
    const refresh=chartCommand('setEmbeddedWorkbookCells',{changes:[{sheet:'Review Data',cell:'B3',expected:39,value:47}]});
    doc.apply(refresh);
    const newValue=check(doc,47);
    assert.equal(doc.undo(),true);assert.deepEqual(check(doc,39),live);
    assert.equal(doc.redo(),true);assert.deepEqual(check(doc,47),newValue);
    const last=join(dir,'updated.pptx');
    writeFileSync(last,doc.serialize());
    doc.close();
    const updated=readFileSync(last);
    const parts=changedParts(bytes,updated);
    assert.deepEqual(parts,[owner.partPath,owner.sourceWorkbook.partPath].sort());
    const reopened=open(last,updated);
    assert.deepEqual(check(reopened,47),newValue);
    reopened.close();
    assert.deepEqual(readFileSync(file),original);
    writeFileSync(join(dir,'report.json'),JSON.stringify({tree,fixture:gridCases.P079,records:[
      {sha:sha256(bytes),parts:changedParts(original,bytes),...live},
      {sha:sha256(updated),parts,...newValue},
    ]},null,2)+'\n');
  });
}
