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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {open,first,second,file,options,sample,drawing,chart,series,query,set,command,edit,area,add,
  reject,round,setup,axes,profile,withChartAgent} from './xlsx-chart-test-helpers.mjs';
const { renderOfficeChart } = await installed('growth.document.xlsx/dist/ui/sheet-chart-render.js');
const { sheetChartScale } = await installed('document/dist/ui/sheet-chart-scale.js');

const combo='xlsx-88-chart-axes-and-elements.xlsx',dates='xlsx-84-specialized-charts-and-axes.xlsx';
const change=(s,...args)=>s.apply(profile(command(s,...args)));
const fail=(s,kind,args,reason)=>reject(s,command(s,kind,args),reason);
const source=c=>c.plots.flatMap(plot=>plot.series.map(s=>[s.index,s.name,s.categoryFormula,s.valueFormula,s.categories,s.values]));
function verifyBindings(c){
  const axes=new Map(c.axes.map(a=>[a.id,a]));
  assert.equal(axes.size,c.axes.length);
  const used=new Set();
  for(const p of c.plots){
    assert.equal(p.axisIds.length,2);
    for(const [i,id] of p.axisIds.entries()){
      assert.equal(axes.get(id).crossesAxisId,p.axisIds[1-i]);
      used.add(id);
    }
  }
  assert.deepEqual(used,new Set(axes.keys()));
}
for(const strict of [false,true]){
  const mode=strict?'Strict':'Transitional';
  test('C-101 '+mode+' styles, labels, display, chart, series and point targets stay independent',()=>{
    const s=setup(strict);
    try{
      s.apply({...add,extraSeries:[{name:'Next',valuesFormula:area('C')}]});
      s.apply({...add,name:'Unrelated',title:'Other chart',anchor:{...add.anchor,from:{row:25,column:5}}});
      const other=s.ast().worksheets.get(first).drawings[1],snapshot=unzipSync(s.serialize())[other.chartPartPath];
      const prior=source(chart(s));
      fail(s,'setChartType',{chartType:'pie'},/one data series/u);
      fail(s,'setChartType',{chartType:'scatter'},/数值区域/u);
      change(s,'setChartType',{chartType:'line'});
      change(s,'setChartTitle',{title:'Revenue & costs'});
      change(s,'setChartLegend',{position:'none'});assert.equal(chart(s).legend,undefined);
      change(s,'setChartLegend',{position:'t'});
      change(s,'setChartDataLabels',{seriesIndex:1,position:'t',showValue:true,showCategory:true});
      change(s,'setChartDisplay',{visibleOnly:false,blanks:'span'});
      change(s,'setChartElements',{builtInStyle:48});
      edit(s,'setChartElements',{horizontalTitle:'Quarter',verticalTitle:'Units',horizontalGrid:false,verticalGrid:true,
        horizontal:true,vertical:true,dropLines:true,hiLowLines:true,upDownBars:true,dataTable:true});
      for(const [element,color] of [['chart','#112233'],['plot','#102030'],['title','#234567'],['legend','#ABCD01']])
        change(s,'setChartAppearance',{element,color});
      change(s,'setChartAppearance',{seriesIndex:1,color:'#314159'});
      change(s,'setChartAppearance',{seriesIndex:1,pointIndex:3,color:'#882266'});
      edit(s,'setChartSelection',{series:[0],categories:[0],seriesOrder:[1,0]});
      round(s,mode+' line details',(doc,parts)=>{
        const c=chart(doc), [p]=c.plots, [target,untouched]=p.series;
        assert.equal(p.type,'line');assert.equal(c.title,'Revenue & costs');assert.equal(c.legend.position,'top');
        assert.equal(c.plotVisibleOnly,false);assert.equal(c.displayBlanksAs,'span');
        assert.equal(c.builtInStyle,48);assert.equal(c.dataTable,true);
        for(const key of ['hiLowLines','dropLines','upDownBars'])assert.equal(p[key],true,key);
        assert.deepEqual(c.axes.map(a=>[a.title,a.majorGridlines]),[['Quarter',false],['Units',true]]);
        assert.deepEqual(c.hiddenSeries,[0]);assert.deepEqual(c.hiddenCategories,[0]);
        assert.deepEqual(p.series.map(t=>[t.index,t.order]),[[1,0],[0,1]]);
        assert.deepEqual(source(c),[prior[1],prior[0]]);
        assert.equal(target.dataLabels.showCategory,true);assert.equal(target.dataLabels.showValue,true);
        assert.equal(target.fillColor,'#314159');assert.equal(target.pointColors[3].fillColor,'#882266');
        assert.equal(untouched.dataLabels,undefined);assert.equal(untouched.fillColor,undefined);
        assert.deepEqual(Object.values(c.elementAppearance).map(e=>e.fillColor),['#112233','#102030','#234567','#ABCD01']);
        assert.deepEqual(parts[other.chartPartPath],snapshot);
        const agent=query(doc);
        assert.equal(agent.chart.builtInStyle,48);assert.equal(agent.chart.plots[0].hiLowLines,true);
        assert.equal(agent.items[0].pointColors[3].fillColor,'#882266');
        assert.deepEqual(agent.chart.hiddenCategories,[0]);assert.deepEqual(agent.chart.hiddenSeries,[0]);
      });
      edit(s,'setChartAppearance',{seriesIndex:1,pointIndex:3,reset:true});
      edit(s,'setChartSelection',{series:[],categories:[]});
      edit(s,'setChartElements',{dropLines:false,hiLowLines:false,upDownBars:false,dataTable:false,vertical:false});
      change(s,'setChartTitle',{title:''});
      round(s,mode+' reset',doc=>{
        const c=chart(doc);
        assert.equal(c.plots[0].series[0].pointColors[3]?.fillColor,undefined);
        assert.equal(c.plots[0].series[0].fillColor,'#314159');
        assert.equal(c.axes[1].hidden,true);assert.equal(c.title,undefined);assert.equal(c.hiddenCategories,undefined);
        assert.equal(c.hiddenSeries,undefined);assert.equal(c.dataTable,undefined);assert.equal(c.plots[0].upDownBars,undefined);
      });
    }finally{s.close()}
  });

  test('C-102 '+mode+' fixture 88 dual scale, analytical features, value references and reversible bindings',()=>{
    const s=open(combo,sample(combo),options);
    try{
      if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
      const snapshot=unzipSync(s.serialize()),other=drawing(s,second).chartPartPath;
      const prior=source(chart(s));
      assert.deepEqual(prior.map(line=>line.slice(0,2)),[[0,'Output'],[1,'Demand']]);
      change(s,'setChartSecondaryAxis',{seriesIndex:1,secondary:true});
      verifyBindings(chart(s));
      edit(s,'setChartElements',{horizontal:true,vertical:true,horizontalTitle:'Quarter',verticalTitle:'Units'});
      const axisId=chart(s).axes.find(axis=>axis.position==='right').id;
      change(s,'setChartAxisScale',{axisId:'100002',minimum:2,maximum:14});
      change(s,'setChartAxisScale',{axisId,minimum:1,maximum:100,logarithmicBase:10});
      change(s,'setChartTrendline',{seriesIndex:1,displayEquation:false});
      change(s,'setChartTrendline',{seriesIndex:1,displayEquation:true});
      change(s,'setChartErrorBars',{seriesIndex:1,amount:2,endCaps:true});
      change(s,'setChartErrorBars',{seriesIndex:1,amount:3,endCaps:false});
      change(s,'setChartAppearance',{seriesIndex:1,color:'#ABCDEF'});
      const verify=doc=>{
        const c=chart(doc);
        verifyBindings(c);assert.deepEqual(source(c),prior);
        assert.deepEqual(c.axes.map(a=>a.title),['Quarter','Units',undefined,undefined]);
        assert.equal(c.axes.find(a=>a.id===c.plots[1].axisIds[0]).hidden,true);
        assert.deepEqual(c.axes.filter(a=>a.type==='value').map(a=>[a.position,a.minimum,a.maximum,a.logarithmicBase]),
          [['left',2,14,undefined],['right',1,100,10]]);
        assert.equal(c.plots[1].axisIds[1],axisId);
        const {items,chart:agent}=query(doc);
        assert.equal(agent.axes.find(a=>a.id===axisId).logarithmicBase,10);
        assert.equal(items[0].errorBars,undefined);assert.equal(items[0].trendlines,undefined);
        assert.equal(items[1].fillColor,'#ABCDEF');
        assert.deepEqual(items[1].errorBars,[{direction:'y',sign:'both',type:'fixedVal',amount:3,endCaps:false}]);
        assert.deepEqual(items[1].trendlines.map(t=>[t.type,t.displayEquation]),[['linear',true]]);
      };
      round(s,mode+' dual log',(doc,parts,xml)=>{
        verify(doc);assert.deepEqual(parts[other],snapshot[other]);
        assert.match(xml,/<c:logBase val="10"\/><c:orientation val="minMax"\/><c:max val="100"\/><c:min val="1"\/>/u);
      });
      change(s,'setChartSecondaryAxis',{seriesIndex:1,secondary:false});
      assert.equal(chart(s).axes.length,2);
      s.undo();verify(s);s.redo();
      change(s,'setChartElements',{seriesIndex:1,remove:'errBars'});
      change(s,'setChartElements',{seriesIndex:1,remove:'trendline'});
      round(s,mode+' restored primary',doc=>{
        const c=chart(doc);assert.equal(c.axes.length,2);verifyBindings(c);assert.deepEqual(source(c),prior);
        assert.deepEqual(c.plots[0].axisIds,c.plots[1].axisIds);
        assert.equal(c.plots[1].series[0].trendlines,undefined);assert.equal(c.plots[1].series[0].errorBars,undefined);
        assert.equal(c.plots[1].series[0].fillColor,'#ABCDEF');
      });
    }finally{s.close()}
  });

  test('C-102 '+mode+' fixture 84 date/category references survive both directions',()=>{
    const s=open(dates,sample(dates),options);
    try{
      if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
      const host=s.ast().workbook.sheets.find(sheet=>sheet.name==='Date-axis case').id;
      const initial=series(s,host);
      for(const categoryAxis of ['date','category']){
        change(s,'setChartCategoryAxis',{categoryAxis},host);
        round(s,mode+' '+categoryAxis+' axis',(doc,_,xml)=>{
          const current=series(doc,host);
          verifyBindings(chart(doc,host));
          assert.equal(chart(doc,host).axes[0].type,categoryAxis);
          assert.deepEqual(current.categories.map(Number),initial.categories.map(Number));
          assert.equal(current.categoryFormula,initial.categoryFormula);
          assert.equal(current.valueFormula,initial.valueFormula);
          assert.match(xml,categoryAxis==='date'?/<c:cat><c:numRef>/u:/<c:cat><c:strRef>/u);
        },host);
      }
    }finally{s.close()}
  });
}

test('C-101/C-102 reject unrepresentable edits without changing the AST, audit or compiled bytes',()=>{
  const s=setup(false);
  try{
    s.apply({...add,chartType:'pie'});
    for(const [kind,input,reason] of [
      ['setChartSelection',{series:[],categories:[199]},/类别/u],
      ['setChartSelection',{series:[],categories:[0,1,2,3]},/类别/u],
      ['setChartSelection',{series:[],categories:[3,3]},/类别/u],
      ['setChartSelection',{series:[0],categories:[]},/系列/u],
      ['setChartAppearance',{element:'legend',pointIndex:1,color:'#112233'},/元素/u],
      ['setChartAppearance',{seriesIndex:0,pointIndex:4,color:'#112233'},/数据点/u],
      ['setChartAppearance',{seriesIndex:8,color:'#112233'},/系列/u],
      ['setChartTrendline',{seriesIndex:0,displayEquation:false},/compatible/u],
      ['setChartErrorBars',{seriesIndex:0,amount:2},/compatible/u],
      ['setChartSecondaryAxis',{seriesIndex:0,secondary:true},/compatible/u],
      ['setChartAxisScale',{axisId:'100002',logarithmicBase:10},/not found/u],
      ['setChartElements',{horizontalTitle:'No axis'},/坐标轴/u],
      ['setChartElements',{verticalGrid:true},/坐标轴/u],
      ['setChartElements',{dropLines:true},/折线图/u],
      ['setChartElements',{builtInStyle:49},/样式/u],
      ['setChartElements',{remove:'chart',seriesIndex:0},/趋势线/u],
      ['setChartLegend',{position:'unknown'},/legend/u],
      ['setChartDisplay',{visibleOnly:true,blanks:'skip'},/display/u],
      ['setChartDataLabels',{seriesIndex:0,showValue:true,showCategory:false,position:'bad'},/label/u],
    ])fail(s,kind,input,reason);
    change(s,'setChartType',{chartType:'line'});
    fail(s,'setChartElements',{hiLowLines:true},/系列/u);
    fail(s,'setChartCategoryAxis',{categoryAxis:'date'},/numeric/u);
    s.apply(set('A2',45001));
    fail(s,'setChartCategoryAxis',{categoryAxis:'date'},/numeric/u);
    fail(s,'setChartTrendline',{seriesIndex:0,displayEquation:'true'},/equation/u);
    fail(s,'setChartErrorBars',{seriesIndex:0,amount:1,endCaps:1},/caps/u);
    fail(s,'setChartErrorBars',{seriesIndex:0,amount:-1},/nonnegative/u);
    change(s,'setChartTrendline',{seriesIndex:0,displayEquation:true});
    fail(s,'setChartType',{chartType:'pie'},/趋势线/u);
    change(s,'setChartErrorBars',{seriesIndex:0,amount:2,endCaps:true});
    fail(s,'setChartType',{chartType:'radar'},/误差线/u);
    edit(s,'setChartType',{chartType:'bar'});
    change(s,'setChartDataLabels',{position:'inBase',showValue:true,showCategory:true,seriesIndex:0});
    assert.equal(series(s).dataLabels.position,'inBase');
    axes(chart(s),'bar');
    assert.equal(series(s).trendlines[0].displayEquation,true);
    assert.equal(series(s).errorBars[0].amount,2);
  }finally{s.close()}
});

test('C-102 logarithmic bounds, implicit one-sided limits, reset and all argument profiles',()=>{
  const s=setup(false),axisId='100002';
  try{
    s.apply(add);
    for(const [args,reason] of [
      [{},/requires a bound/u],[{axisId:'100001',logarithmicBase:10},/not found/u],
      [{minimum:1,maximum:1},/greater/u],[{minimum:0,logarithmicBase:2},/positive/u],
      [{maximum:-1,logarithmicBase:10},/positive/u],
      ...[1.999,1000.1,'10'].map(logarithmicBase=>[{logarithmicBase},/base/u])
    ]) fail(s,'setChartAxisScale',{axisId,...args},reason);
    for(const logarithmicBase of [2,2.5,1000,null]){
      change(s,'setChartAxisScale',{axisId,logarithmicBase});
      assert.equal(chart(s).axes[1].logarithmicBase,logarithmicBase??undefined);
    }
    change(s,'setChartAxisScale',{axisId,minimum:-3,maximum:10});
    fail(s,'setChartAxisScale',{axisId,logarithmicBase:10},/positive/u);
    for(const logarithmicBase of [10,null])for(const minimum of [1,null])for(const maximum of [100,null]){
      change(s,'setChartAxisScale',{axisId,minimum,maximum,logarithmicBase});
      const axis=chart(s).axes[1];
      assert.deepEqual([axis.minimum,axis.maximum,axis.logarithmicBase],[minimum??undefined,maximum??undefined,logarithmicBase??undefined]);
      if(logarithmicBase)fail(s,'setChartAxisScale',{axisId,minimum:-1},/positive/u);
    }
    round(s,'automatic linear bounds',(doc,_,xml)=>{
      assert.equal(chart(doc).axes[1].logarithmicBase,undefined);
      assert.doesNotMatch(xml,/<c:(logBase|min|max) /u);
    });
  }finally{s.close()}
});

test('C-102 moving a split line plot back restores one series group and preserves date axis bindings',()=>{
  const s=setup(false);
  try{
    s.apply({...add,chartType:'line',categoriesFormula:area('C'),extraSeries:[{name:'Next',valuesFormula:area('D')}]});
    change(s,'setChartCategoryAxis',{categoryAxis:'date'});
    const prior=source(chart(s));
    change(s,'setChartSecondaryAxis',{seriesIndex:0,secondary:true});
    verifyBindings(chart(s));
    assert.equal(chart(s).axes.filter(axis=>axis.type==='date').length,2);
    const saved=open(file,s.serialize(),options);
    try{
      change(saved,'setChartSecondaryAxis',{seriesIndex:0,secondary:false});
      round(saved,'rejoined line plot',doc=>{
        const c=chart(doc);verifyBindings(c);
        assert.equal(c.plots.length,1);assert.deepEqual(source(c),prior);
        assert.equal(c.axes.length,2);assert.equal(c.axes[0].type,'date');
      });
    }finally{saved.close()}
  }finally{s.close()}
});

test('C-102 custom error-bar references and ambiguous axis crossings cannot be overwritten implicitly',()=>{
  const s=setup(false);
  try{
    s.apply(add);
    change(s,'setChartErrorBars',{seriesIndex:0,amount:3,endCaps:false});
    const part=drawing(s).chartPartPath,all=unzipSync(s.serialize()),xml=strFromU8(all[part]);
    const ref=xml.match(/<c:val>(<c:numRef>.*?<\/c:numRef>)<\/c:val>/u)[1];
    const variant=xml.replace('errValType val="fixedVal"','errValType val="cust"')
      .replace('<c:val val="3"/>','<c:plus>'+ref+'</c:plus><c:minus>'+ref+'</c:minus>')
      .replace('<c:crossAx val="100001"/>','<c:crossAx val="999999"/>');
    const copy=open(file,zipSync({...all,[part]:strToU8(variant)}),options);
    try{
      fail(copy,'setChartErrorBars',{seriesIndex:0,amount:2,endCaps:true},/custom/u);
      fail(copy,'setChartSecondaryAxis',{seriesIndex:0,secondary:true},/crossing/u);
    }finally{copy.close()}
  }finally{s.close()}
});

test('C-101 Strict authoring uses the correct units for overlap, hole size, second pie and shadow alpha',()=>{
  for(const [settings,xml] of [
    [{grouping:'stacked'},/<c:overlap val="100%"/u],
    [{chartType:'pie',pieVariant:'ring'},/<c:holeSize val="52%"/u],
    [{chartType:'pie',pieVariant:'pie'},/<c:secondPieSize val="65%"/u],
  ]){
    const s=setup(true);
    try{
      s.apply({...add,...settings});
      edit(s,'setChartAppearance',{element:'chart',shadow:true});
      round(s,'strict '+(settings.grouping??settings.pieVariant),(doc,_,output)=>{
        assert.match(output,xml);assert.match(output,/<a:alpha val="32%"/u);
        assert.equal(chart(doc).elementAppearance.chart.shadow,true);
      });
    }finally{s.close()}
  }
});

test('C-101 series shape precedes its marker and leaves the marker and point style intact',()=>{
  const s=setup(true);
  try{
    s.apply({...add,chartType:'line',markers:true});
    change(s,'setChartAppearance',{seriesIndex:0,color:'#DECAFE'});
    change(s,'setChartAppearance',{seriesIndex:0,pointIndex:0,color:'#112233'});
    edit(s,'setChartAppearance',{seriesIndex:0,shadow:true});
    round(s,'series with marker',(doc,_,output)=>{
      assert.match(output,/<\/c:spPr><c:marker><c:symbol val="circle"/u);
      assert.equal(series(doc).fillColor,'#DECAFE');
      assert.equal(series(doc).pointColors[0].fillColor,'#112233');
      assert.equal(query(doc).items[0].shadow,true);
    });
  }finally{s.close()}
});

test('C-101/C-102 Agent reads styles, references, axis bounds, error bars and trendlines through undo and save',async()=>{
  await withChartAgent(async({apply,locate,object,save})=>{
    await apply(profile({...add,manualLayout:{x:0,y:0,w:1,h:1}}));
    const drawingId=await locate();
    const update=(key,options)=>apply(profile({kind:'sheet.setChart'+key,sheetId:first,drawingId,...options}));
    await update('Elements',{builtInStyle:17});
    await update('Appearance',{seriesIndex:0,pointIndex:3,color:'#112233'});
    await update('Trendline',{seriesIndex:0,displayEquation:true});
    await update('ErrorBars',{seriesIndex:0,amount:2,endCaps:false});
    await update('AxisScale',{axisId:'100002',minimum:1,maximum:100,logarithmicBase:10});
    const check=async()=>{
      const {chart:c,items:[row]}=await object();
      assert.deepEqual([c.axes[1].minimum,c.axes[1].maximum,c.axes[1].logarithmicBase],[1,100,10]);
      assert.equal(c.builtInStyle,17);assert.equal(row.pointColors[3].fillColor,'#112233');
      assert.equal(row.trendlines[0].displayEquation,true);assert.equal(row.errorBars[0].endCaps,false);
      assert.equal(row.valueFormula,area('B'));assert.deepEqual(row.values,[2,-1,null,20]);
    };
    await check();await apply(null,'undo');assert.equal((await object()).chart.axes[1].logarithmicBase,undefined);
    await apply(null,'redo');await check();await save();await check();
  });
});

test('S-45 forecast endpoints stay inside the plot and the fitted equation appears once',()=>{
  const previous=globalThis.document,labels=[],paths=[];
  let active=[];
  const context=new Proxy({
    measureText:text=>({width:text.length*7}),
    fillText:text=>labels.push(text),
    beginPath(){active=[]},
    moveTo(x,y){active.push([x,y])},
    lineTo(x,y){active.push([x,y])},
    stroke(){if(this.strokeStyle==='#865363' && active.length===2)paths.push(active)}
  },{get:(obj,key)=>obj[key]??(()=>{})});
  globalThis.document={createElement:()=>({getContext:()=>context,dataset:{},
    setAttribute(key,value){this[key]=value},getAttribute(key){return this[key]}})};
  const file='xlsx-91-drawing-sources.xlsx',book=open(file,sample(file));
  try{
    const draw=book.readWorkbookView({view:'workbench'}).workbook.sheets[1].drawings[0];
    const hits=[],canvas=renderOfficeChart(draw.chart,{},hits);
    assert.equal(canvas.dataset.secondaryAxisBounds,'0:24');
    assert.deepEqual(labels.filter(t=>t==='y = 4x + 0'),['y = 4x + 0']);
    const [left,top,width,height]=hits.find(h=>h.kind==='plot').box;
    const step=width/7;
    const close=(value,expected)=>assert.ok(Math.abs(value-expected)<1e-8,JSON.stringify({value,expected}));
    const path=paths.find(([[,y],[,end]])=>y===top+height&&end===top);
    assert.ok(path,JSON.stringify(paths));
    close(path[0][0],left+step/2);close(path[1][0],left+width-step/2);
    const points=hits.filter(h=>h.kind==='point'&&h.seriesIndex===1);
    assert.equal(points.length,4);
    const right=[7,11,9,16];
    for(const {pointIndex,box:[x,y,w,h]}of points){
      close(x+w/2,left+(1.5+pointIndex)*step);
      close(y+h/2,top+height*(1-right[pointIndex]/24));
    }
    const custom=structuredClone(draw.chart);
    custom.plots[1].series[0].trendlines=[{type:'exp',displayEquation:true,equationLabel:'Authored fit'}];
    labels.length=0;
    renderOfficeChart(custom);
    assert.deepEqual(labels.filter(t=>t==='Authored fit'),['Authored fit']);
  }finally{
    book.close();
    if(previous===undefined)delete globalThis.document;
    else globalThis.document=previous;
  }
});
test('C-102 workbook projection plots logarithmic midpoint and omits nonpositive data in canvas hit targets',()=>{
  const previous=globalThis.document;
  // Only record renderer geometry. No browser or desktop is required for this test.
  const context=new Proxy({measureText:text=>({width:text.length*7})},{get:(obj,key)=>obj[key]??(()=>{})});
  globalThis.document={createElement:()=>({getContext:()=>context,dataset:{},
    setAttribute(key,value){this[key]=value},getAttribute(key){return this[key]}})};
  try{
    for(const chartType of ['line','horizontalBar','scatter']){
      const s=setup(false,true);
      try{
        s.apply({kind:'sheet.setRange',sheet:second,startCell:'A2',values:[[1,1],[10,10],[100,100],[-1,-1]]});
        s.apply({...add,chartType});
        for(const axis of chart(s).axes.filter(a=>a.type==='value'))
          change(s,'setChartAxisScale',{axisId:axis.id,minimum:1,maximum:100,logarithmicBase:10});
        const workbook=s.readWorkbookView({view:'workbench'}).workbook;
        const c=workbook.sheets[0].drawings[0].chart,hits=[];
        assert.ok(c.workbookDateSystem);
        renderOfficeChart(c,{},hits);
        const [left,top,width,height]=hits.find(h=>h.kind==='plot').box;
        const points=hits.filter(h=>h.kind==='point');
        assert.deepEqual(points.map(p=>p.pointIndex),[0,1,2]);
        const [x,y,w,h]=points[1].box;
        if(chartType==='horizontalBar')assert.equal(w,width/2);
        else assert.equal(y+h/2,top+height/2);
        if(chartType==='scatter')assert.equal(x+w/2,left+width/2);
        round(s,'logarithmic '+chartType,doc=>{
          const axes=chart(doc).axes.filter(a=>a.type==='value');
          assert.equal(axes.length,chartType==='scatter'?2:1);
          assert.ok(axes.every(axis=>axis.logarithmicBase===10));
          assert.deepEqual(chartType==='scatter'?series(doc).yValues:series(doc).values,[1,10,100,-1]);
        });
      }finally{s.close()}
    }
    const scale=sheetChartScale({logarithmicBase:2,reversed:true},[-1,0,1,3,16],100,0,0,16);
    assert.deepEqual([scale.minimum,scale.maximum,scale.tick(.5),scale.number(4),scale.number(1)],[1,16,4,50,0]);
    const zero=sheetChartScale({logarithmicBase:10},[-2,-1,0],12,92,0,1);
    assert.deepEqual([zero.minimum,zero.maximum,zero.number(0)],[1,10,12]);
    assert.equal(sheetChartScale(undefined,[10],0,100,0,50),undefined);
  }finally{
    if(previous===undefined)delete globalThis.document;
    else globalThis.document=previous;
  }
});
