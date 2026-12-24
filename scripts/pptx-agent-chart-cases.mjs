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
import { unzipSync,zipSync } from 'fflate';

export function registerPptxAgentChartCases({scenario,cmd,batch,prepare,fromOriginal}) {
  const target = {slideId:'257',shapeId:'6'};
  const select = deck => deck.slides[1].elements.find(shape => shape.id === '6');
  const read = async (ctx,fields) => (await ctx.read({scope:'chart',...target,...fields})).chart;
  const edit = (kind,fields) => cmd(kind,{...target,...fields});

  for (const [source, count] of [['part',1],['workbook',2]]) {
    const target = {slideId:'257',shapeId:'5',dataScope:'shared'};
    const mutation = count === 1 ? cmd('setChartData',{...target, series:[
      {index:0,name:'Shared Readings',values:[97,38,50]}, {index:1,values:[40,35,46]},
    ]}) : cmd('setEmbeddedWorkbookCells',{...target,changes:[{sheet:'Chart Data',cell:'B2',expected:42,value:97}]});
    scenario('AB-04-' + source,'shared-'+source,mutation,async ctx => {
      const values = [];
      for (const page of [2,3]) {
        const {chart} = await ctx.read({scope:'chart',page,shapeId:'5',pointIndex:0});
        assert.equal(chart.pointSource.value,ctx.changed?97:42);
        assert.equal(chart.pointSource.matchesCache,true);
        assert.equal(chart.series.selectedPoint.value,chart.pointSource.value);
        assert.equal(chart.sharedData.references,2);
        assert.equal(chart.sharedData.charts,count);
        if (count === 1) assert.equal(chart.series.name,ctx.changed?'Shared Readings':'Readings');
        values.push([chart.source.partPath, chart.series.name, chart.pointSource.value, chart.sharedData]);
      }
      assert.deepEqual(values[0],values[1]);
      return values;
    });
  }

  scenario('PC-185','31',edit('repairChartAxisIds',{}),async ctx=>{
    const chart=await read(ctx);
    const source=fromOriginal('31',select)(ctx.original);
    assert.equal(chart.axisIds.repairable,!ctx.changed);
    assert.equal(chart.axisIds.invalid.length,ctx.changed?0:2);
    assert.deepEqual(chart.axisIds.dangling,[]);
    const use=new Set(chart.axes.map(axis=>axis.id));
    assert.equal(use.size,2);
    assert.equal(chart.axes.every(a=>use.has(a.crossAxisId)&&a.id!==a.crossAxisId),true);
    assert.equal(chart.plotAxisIds.every(id=>use.has(id)),true);
    assert.deepEqual(select(ctx.d.ast().presentation).series,source.series);
    if (ctx.changed) assert.equal(chart.axes.every(a=>Number.isInteger(+a.id)&&+a.id>=0&&+a.id<=4294967295),true);
    await ctx.reject(edit('setChartMinorGridlines',{axisId:'-1',visible:true}),/unsigned 32-bit/u);
    if(ctx.saved) {
      const original=unzipSync(ctx.original), saved=unzipSync(ctx.saved);
      assert.deepEqual(Object.keys(saved).filter(k=>!Buffer.from(original[k]).equals(saved[k])),['ppt/charts/chart1.xml']);
    }
    return [chart.axes.map(a=>[a.id,a.crossAxisId]),chart.plotAxisIds,chart.axisIds];
  });
  const data = chart => chart.series.map(row => [row.index,row.order,row.name,row.valueFormula,row.categoryFormula,
    row.categories,row.values]);
  const unchanged = async ctx => {
    const original = fromOriginal('98',select)(ctx.original);
    const current = select(ctx.d.ast().presentation);
    assert.deepEqual(data(current),data(original));
    const view = await read(ctx);
    assert.equal(view.seriesCount,2);
    assert.deepEqual(view.series.points.items.map(point => point.value),[42,39,52]);
    const other = await read(ctx,{seriesIndex:1});
    assert.deepEqual(other.series.points.items.map(point => point.value),[35,35,35]);
    assert.deepEqual(view.axes.map(axis => axis.id),original.axes.map(axis => axis.id));
    return view;
  };
  const plot = {slideId:'256',shapeId:'99',title:'Warehouse fit checks',chartType:'bar',name:'Fit checks',
    bounds:{x:1500000,y:1200000,width:5400000,height:3000000},
    series:[{name:'Minutes',categories:['Bay A','Bay B','Bay C'],values:[32,27,41]}]};
  scenario('PC-006','07',cmd('addChart',plot),async ctx => {
    const query = () => ctx.read({scope:'chart',slideId:plot.slideId,shapeId:plot.shapeId,pointIndex:1});
    if (!ctx.changed) {
      await assert.rejects(query);
      return null;
    }
    const {chart} = await query();
    const page = ctx.d.ast().presentation.slides[0];
    const live = page.elements.find(e => e.id === plot.shapeId);
    assert.equal(live.type,'chart');
    assert.equal(live.name,plot.name);
    assert.equal(chart.title,plot.title);
    assert.equal(chart.source.kind,'embedded');
    assert.equal(chart.source.partPath,live.sourceWorkbook.partPath);
    assert.equal(chart.series.selectedPoint.value,27);
    assert.equal(chart.pointSource.value,27);
    if (ctx.saved) {
      const parts = unzipSync(ctx.saved);
      const book = chart.source.partPath;
      const chartRels = live.partPath.replace('charts/','charts/_rels/')+'.rels';
      assert.ok(parts[live.partPath] && parts[book]);
      assert.ok(Buffer.from(parts[chartRels]).toString().includes(book.split('/').at(-1)));
      assert.ok(Buffer.from(parts['ppt/slides/_rels/slide1.xml.rels']).toString().includes(live.partPath.split('/').at(-1)));
      const report = await ctx.d.validateSchema({part:live.partPath});
      assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
    }
    return [live.id,live.partPath,chart.source.partPath,chart.pointSource.value];
  });

  const extra = edit('addChartSeries',{nameRange:"'Review Data'!$D$1",sourceRange:"'Review Data'!$D$2:$D$4"});
  scenario('PC-007','98',extra,async ctx => {
    const initial = fromOriginal('98',select)(ctx.original);
    const live = select(ctx.d.ast().presentation);
    assert.deepEqual(data(live).slice(0,2),data(initial));
    assert.deepEqual(live.chartAppearance.series.slice(0,2).map(item => item.fillColor),
      initial.chartAppearance.series.map(item => item.fillColor));
    await ctx.reject({...extra,nameRange:"'Review Data'!$D$2"},/saved text name/u);
    if (!ctx.changed) return null;
    const {series} = await read(ctx,{seriesIndex:2});
    const added = live.series[2];
    assert.deepEqual([added.index,added.order,added.name],[2,2,'Corrected']);
    assert.equal(added.valueFormula,extra.sourceRange);
    assert.equal(added.nameFormula,extra.nameRange);
    assert.equal(added.categoryFormula,initial.series[0].categoryFormula);
    assert.deepEqual(series.points.items.map(row => row.value),[46,47,58]);
    assert.equal(series.sources.values.cache.count,3);
    const paint = live.chartAppearance.series.find(row => row.index === 2);
    assert.equal(paint.fillColor,undefined);
    if (ctx.saved) {
      const parts = unzipSync(ctx.saved);
      assert.deepEqual(parts[live.sourceWorkbook.partPath],unzipSync(ctx.original)[live.sourceWorkbook.partPath]);
    }
    return [added.name,added.order,added.valueFormula,series.points.items,paint.fillColor];
  });

  const scale = edit('setChartLogScale',{base:10,bounds:{minimum:1}});
  scenario('PC-015','98',scale,async ctx => {
    const view = await unchanged(ctx);
    for (const base of [0,1,1001]) await ctx.reject({...scale,base},/base/u);
    for (const value of [0,-1]) {
      const invalid = edit('setChartData',{series:[{index:0,values:[42,value,52]},{index:1,values:[35,35,35]}]});
      await ctx.reject(ctx.changed ? invalid : batch(invalid,scale),/positive/u);
    }
    assert.equal(view.appearance.scale.logBase,ctx.changed ? 10 : undefined);
    assert.equal(view.appearance.scale.min,ctx.changed ? 1 : 0);
    return view.appearance.scale;
  });

  const minor = edit('setChartMinorGridlines',{visible:true});
  scenario('PC-017','98',minor,async ctx => {
    const {appearance,axes} = await unchanged(ctx);
    const old = fromOriginal('98',select)(ctx.original);
    const category = axes.find(axis => axis.type === 'category');
    await ctx.reject({...minor,axisId:category.id},/value axis/u);
    assert.deepEqual(select(ctx.d.ast().presentation).axes,old.axes);
    assert.equal(!!appearance.minorGridlines,ctx.changed);
    if (ctx.saved) {
      const xml = bytes => Buffer.from(unzipSync(bytes)[old.partPath]).toString();
      const fragment = (bytes,pattern) => xml(bytes).match(pattern)?.[0];
      for (const pattern of [/<c:catAx>.*?<\/c:catAx>/su,/<c:majorGridlines[^>]*>/u]) {
        assert.ok(fragment(ctx.original,pattern));
        assert.equal(fragment(ctx.saved,pattern),fragment(ctx.original,pattern));
      }
    }
    return [category.id,appearance.scale,appearance.minorGridlines];
  });

  const line = edit('setChartType',{chartType:'line'});
  scenario('PC-024','98',line,async ctx => {
    const view = await unchanged(ctx);
    assert.equal(view.type,ctx.changed ? 'line' : 'bar');
    assert.equal(view.appearance.plot,ctx.changed ? 'line' : 'column');
    assert.deepEqual(view.plotAxisIds,fromOriginal('98',select)(ctx.original).plotAxisIds);
    if (ctx.changed) {
      await ctx.reject(batch(edit('setChartMarker',{seriesIndex:0,symbol:'diamond',size:7}),
        edit('setChartType',{chartType:'bar'})),/cannot be safely converted/u);
    }
    return [view.type,view.plotAxisIds,view.series.points.items];
  });

  const combo = {slideId:'257',shapeId:'5'};
  const literal = (index,values)=>cmd('setChartData',{...combo,plotIndex:1,series:[{index,values}]});
  scenario('PC-009-literal','79',literal(9,[20,44,62,85]),async ctx=>{
    const details = async plotIndex => (await ctx.read({scope:'chart',...combo,plotIndex,pointIndex:1})).chart;
    const secondary = await details(1);
    assert.deepEqual(secondary.plots.map(p=>p.type),['bar','line']);
    assert.equal(secondary.plots[1].editableValues,true);
    assert.equal(secondary.series.selectedPoint.value,ctx.changed?44:42);
    assert.equal(secondary.pointSource,undefined);
    assert.equal((await details(0)).series.selectedPoint.value,38);
    const action = async plotIndex => (await ctx.read({scope:'capabilities',...combo,plotIndex})).capabilities
      .operations.find(op=>op.command==='presentation.setChartData');
    assert.equal((await action(0)).reason,'multiple-plots');
    assert.equal((await action(1)).status,'candidate');
    assert.deepEqual((await action(1)).target,{plotIndex:1,seriesIndex:9,valuesOnly:true});
    await ctx.reject({...ctx.command,plotIndex:0},/literal values/u);
    await ctx.reject({...ctx.command,plotIndex:2},/literal values/u);
    await ctx.reject({...ctx.command,title:'Should fail'},/only series/u);
    await ctx.reject(literal(0,[1,2,3,4]),/series index/u);
    await ctx.reject(literal(9,[20,42,62]),/point count/u);
    await ctx.reject(literal(9,[20,null,62,85]),/existing points/u);
    if(ctx.saved){
      const before=unzipSync(ctx.original), after=unzipSync(ctx.saved);
      const owner=ctx.d.ast().presentation.slides[1].elements.find(s=>s.id==='5').partPath;
      for(const [part,bytes] of Object.entries(before))if(part!==owner && !part.endsWith('/'))assert.deepEqual(after[part],bytes);
      const xml=Buffer.from(after[owner]).toString();
      assert.match(xml,/<c:lineChart>.*?<c:numLit>.*?<c:pt idx="1"><c:v>44<\/c:v>/su);
    }
    return [secondary.plots,secondary.series.selectedPoint];
  });

  const categories = ['AA','BB','CC'];
  const change = edit('setChartData',{series:[
    {index:0,categories,values:[50,null,52]},
    {index:1,categories,values:[35,35,35]},
  ]});
  scenario('PC-009','98',change,async ctx => {
    const first = await read(ctx);
    const last = await read(ctx,{seriesIndex:1});
    const names = ctx.changed ? categories : ['Batch 31','Batch 32','Batch 33'];
    const expected = ctx.changed ? [50,'',52] : [42,39,52];
    assert.deepEqual(first.series.points.items.map(p => p.index),[0,1,2]);
    assert.deepEqual(first.series.points.items.map(p => p.value),expected);
    assert.deepEqual(last.series.points.items.map(p => p.value),[35,35,35]);
    for (const series of [first.series,last.series]) {
      assert.deepEqual(series.points.items.map(p => p.category),names);
      assert.equal(series.categoryFormula,"'Review Data'!$A$2:$A$4");
    }
    assert.equal(first.series.valueFormula,"'Review Data'!$B$2:$B$4");
    assert.equal(last.series.valueFormula,"'Review Data'!$C$2:$C$4");
    const cache = first.series.sources.values.cache;
    assert.equal(cache.count,3);
    assert.deepEqual(cache.points.items.map(point => point.index),ctx.changed ? [0,2] : [0,1,2]);
    for (const [pointIndex,value] of expected.entries()) {
      const selected = await read(ctx,{pointIndex});
      assert.equal(selected.series.selectedPoint.index,pointIndex);
      assert.equal(selected.series.selectedPoint.value,value);
      assert.equal(selected.series.selectedPoint.category,names[pointIndex]);
      assert.equal(selected.pointSource.reference,'B' + (pointIndex+2));
      // The chart pads a gap with an empty label, while the worksheet
      // clears the numeric cell and keeps no string value in its place.
      assert.equal(selected.pointSource.value,value === '' ? undefined : value);
      assert.equal(selected.pointSource.matchesCache,true);
    }
    await assert.rejects(() => read(ctx,{pointIndex:3}));
    if (ctx.saved) {
      const chart = select(ctx.d.ast().presentation);
      const parts = unzipSync(ctx.saved);
      const xml = Buffer.from(parts[chart.partPath]).toString();
      const cache = xml.match(/<c:val>.*?<c:numCache>(.*?)<\/c:numCache>/su)[1];
      assert.match(cache,/<c:pt idx="0"><c:v>50<\/c:v>/u);
      assert.match(cache,/<c:pt idx="2"><c:v>52<\/c:v>/u);
      assert.doesNotMatch(cache,/<c:pt idx="1"/u);
      const sheet = Buffer.from(unzipSync(parts[chart.sourceWorkbook.partPath])['xl/worksheets/sheet1.xml']).toString();
      for (const [index,name] of names.entries()) {
        assert.ok(sheet.includes('<c r="A' + (index + 2) + '" t="inlineStr"><is><t>' + name + '</t>'));
      }
      assert.match(sheet,/<c r="B2" t="n"><v>50<\/v>/u);
      assert.match(sheet,/<c r="B3"\s*(?:\/>|><\/c>)/u);
      assert.match(sheet,/<c r="B4" t="n"><v>52<\/v>/u);
      assert.match(sheet,/<c r="C3" t="n"><v>35<\/v>/u);
    }
    return [first.series.points.items,cache.points.items];
  });

  const book = 'ppt/embeddings/Microsoft_Excel_Sheet1.xlsx';
  const second = 'xl/worksheets/sheet2.xml';
  const direct = changes => edit('setEmbeddedWorkbookCells',{changes});
  const value = {sheet:'Review Data',cell:'B3',expected:39,value:47};
  const category = {sheet:'Review Data',cell:'A3',expected:'Batch 32',value:'Retest'};
  scenario('PC-088-chart','98',direct([value,category]),async ctx => {
    const original = unzipSync(ctx.original);
    const current = select(ctx.d.ast().presentation);
    const point = await read(ctx,{pointIndex:1});
    const other = await read(ctx,{seriesIndex:1,pointIndex:1});
    const expected = ctx.changed ? 47 : 39;
    const label = ctx.changed ? 'Retest' : 'Batch 32';
    assert.deepEqual((await read(ctx)).series.points.items.map(p => p.value),[42,expected,52]);
    assert.deepEqual((await read(ctx,{seriesIndex:1})).series.points.items.map(p => p.value),[35,35,35]);
    for (const series of [point,other]) {
      assert.equal(series.series.selectedPoint.category,label);
      assert.equal(series.pointSource.matchesCache,true);
    }
    assert.equal(point.pointSource.reference,'B3');
    assert.equal(point.pointSource.value,expected);
    assert.equal(current.workbookAst.sheets[1].cells.B3.value,918);
    assert.equal(current.workbookAst.sheets[0].cells.A3.value,label);
    const capability = (await ctx.read({scope:'capabilities',...target})).capabilities;
    assert.equal(capability.operations.find(row => row.command === ctx.command.kind).status,'candidate');
    await ctx.reject(direct([{...value,expected:-10}]),/Stale/u);
    await ctx.reject(direct([{...value,expected},{...value,expected}]),/duplicate/u);
    await ctx.reject(direct([{...value,expected,value:'not a number'}]),/not writable/u);
    await ctx.reject(direct([{...value,sheet:'Other',expected:918}]),/outside the editable chart/u);
    if (!ctx.changed) {
      const parts = ctx.d.preflight(ctx.command).changedParts;
      assert.deepEqual([...parts].sort(),[book,current.partPath].sort());
    }
    if (ctx.saved) {
      const written = unzipSync(ctx.saved);
      const output = unzipSync(written[book]);
      assert.deepEqual(written['ppt/embeddings/Microsoft_Excel_Sheet2.xlsx'],original['ppt/embeddings/Microsoft_Excel_Sheet2.xlsx']);
      assert.deepEqual(output[second],unzipSync(original[book])[second]);
      const sheet = Buffer.from(output['xl/worksheets/sheet1.xml']).toString();
      assert.match(sheet,/<c r="B3" t="n"><v>47<\/v>/u);
      assert.match(sheet,/<c r="A3" t="inlineStr"><is><t>Retest<\/t>/u);
      const xml = Buffer.from(written[current.partPath]).toString();
      assert.equal(xml.split('<c:v>Retest</c:v>').length-1,2);
      assert.equal(xml.split('<c:v>47</c:v>').length-1,1);
      assert.equal((await ctx.d.validateSchema({part:current.partPath})).invalidParts,0);
    }
    return [expected,label,current.workbookAst.sheets[1].cells.B3.value];
  },bytes => {
    const parts = unzipSync(bytes), sheets = unzipSync(parts[book]);
    const insert = (path,tag,value) => {
      sheets[path] = Buffer.from(Buffer.from(sheets[path]).toString().replace('</'+tag+'>',value+'</'+tag+'>'));
    };
    const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    insert('xl/workbook.xml','sheets','<sheet xmlns:r="'+office+'" name="Other" sheetId="2" r:id="rIdOther"/>');
    insert('xl/_rels/workbook.xml.rels','Relationships','<Relationship Type="'+office+'/worksheet" Target="worksheets/sheet2.xml" Id="rIdOther"/>');
    insert('[Content_Types].xml','Types','<Override PartName="/'+second+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
    sheets[second] = Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
      + '<sheetData><row r="3"><c r="B3" t="n"><v>918</v></c></row></sheetData></worksheet>');
    parts[book] = zipSync(sheets);
    return Buffer.from(zipSync(parts));
  });

  scenario('PC-088-object','51',cmd('setEmbeddedWorkbookCells',{slideId:'256',shapeId:'4',
    changes:[{sheet:'Review',cell:'C4',expected:17,value:28}]}),async ctx => {
    const data = (await ctx.read({scope:'shape',slideId:'256',shapeId:'4',detail:true,limit:64})).shape.embeddedObject;
    const original = unzipSync(ctx.original);
    const poster = 'ppt/media/ole-workbook.png';
    const cell = data.workbook.cells.items.find(row => row.sheet === 'Review' && row.cell === 'C4');
    assert.equal(cell.value,ctx.changed ? 28 : 17);
    assert.equal(data.fallback.resourceId !== poster,ctx.changed);
    assert.deepEqual(await ctx.render({resource:poster}),Buffer.from(original[poster]));
    const bytes = await ctx.render({resource:data.fallback.resourceId});
    assert.equal(bytes.equals(Buffer.from(original[poster])),!ctx.changed);
    if (ctx.saved) {
      const saved = unzipSync(ctx.saved);
      const sheet = Buffer.from(unzipSync(saved['ppt/embeddings/valve-workbook.xlsx'])['xl/worksheets/sheet1.xml']).toString();
      assert.match(sheet,/r="C4"[^>]*><x:v>28<\/x:v>/u);
      assert.deepEqual(saved[poster],original[poster]);
    }
    return [cell.value,data.fallback.resourceId];
  });

  const numericLabel = edit('setChartPointLabel',{seriesIndex:0,pointIndex:1,numberFormat:'0.00'});
  scenario('PC-018-number','32',numericLabel,async ctx=>{
    const {chart}=await ctx.read({scope:'chart',...target,seriesIndex:0,pointIndex:1});
    const {selectedPoint}=chart.series;
    assert.equal(selectedPoint.value,39);
    assert.equal(chart.pointSource.matchesCache,true);
    assert.equal(selectedPoint.label?.text,undefined);
    assert.deepEqual(selectedPoint.label?.numberFormat,ctx.changed?{code:'0.00',sourceLinked:false}:undefined);
    if(!ctx.changed)await ctx.reject({...numericLabel,numberFormat:'invalid'},/format/u);
    return [selectedPoint,chart.pointSource];
  });

  const label = edit('setChartPointLabel',{seriesIndex:0,pointIndex:2,text:'Local override'});
  const labels = showSeries => edit('setChartDataLabels',{seriesIndex:0,showValue:true,showSeries,
    showCategory:false,position:'outEnd',separator:' · '});
  const filter = hiddenSeries => edit('setChartSeriesFilter',{hiddenSeries});
  scenario('PC-010','98',labels(true),async ctx => {
    await unchanged(ctx);
    const {series} = await read(ctx,{pointIndex:2});
    assert.equal(series.labels.showSeries,ctx.changed);
    assert.equal(series.selectedPoint.label.text,'Local override');
    assert.equal(series.selectedPoint.label.showSeries,false);
    assert.equal((await read(ctx,{pointIndex:1})).series.selectedPoint.label,undefined);
    return [series.labels.showSeries,series.selectedPoint.label.text];
  },prepare('98',batch(labels(false),label)));

  const table = overrides => edit('setChartDataTable',{visible:true,...overrides});
  scenario('PC-011-show','98',table({vertical:false,keys:false}),async ctx => {
    const {appearance} = await unchanged(ctx);
    const value = appearance.dataTable;
    assert.deepEqual(value,ctx.changed ? {horizontal:true,vertical:false,outline:true,keys:false} : undefined);
    await ctx.reject(table({horizontal:'true'}),/flags/u);
    return value ?? null;
  });
  scenario('PC-011-hide','98',table({visible:false}),async ctx => {
    const {appearance} = await unchanged(ctx);
    assert.deepEqual(appearance.dataTable,ctx.changed ? undefined : {horizontal:true,vertical:false,outline:true,keys:false});
    if (ctx.saved) {
      const parts = unzipSync(ctx.saved);
      const part = select(ctx.d.ast().presentation).partPath;
      assert.doesNotMatch(Buffer.from(parts[part]).toString(),/<c:dTable/u);
    }
    return appearance.dataTable ?? null;
  },prepare('98',table({vertical:false,keys:false})));

  for (const override of [false,true]) {
    const show = prepare('98',table({vertical:false,keys:false}));
    const hide = prepare('98',table({visible:false}));
    scenario(override ? 'PC-011-override' : 'PC-011-restore','98',table(override ? {outline:false} : {}),async ctx => {
      const {appearance} = await unchanged(ctx);
      const original = {horizontal:true,vertical:false,outline:true,keys:false};
      const expected = {...original,outline:!override};
      assert.deepEqual(appearance.dataTable,ctx.changed ? expected : undefined);
      const retained = select(ctx.d.ast().presentation).chartAppearance.hiddenDataTable;
      assert.deepEqual(retained,ctx.changed ? undefined : original);
      if (ctx.saved) {
        const parts = unzipSync(ctx.saved);
        const path = select(ctx.d.ast().presentation).partPath;
        const xml = Buffer.from(parts[path]).toString();
        assert.equal((xml.match(/<c:dTable\b/gu) ?? []).length,1);
        assert.doesNotMatch(xml,/hiddenTable/u);
        assert.deepEqual(parts[book],unzipSync(ctx.original)[book]);
        const report = await ctx.d.validateSchema({part:path});
        assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
      }
      return [appearance.dataTable,retained];
    },bytes => hide(show(bytes)));
  }

  scenario('PC-013','98',edit('setChartLayout',{mode:'compact'}),async ctx => {
    const value = await unchanged(ctx);
    const current = select(ctx.d.ast().presentation);
    assert.deepEqual(current.plotAxisIds,fromOriginal('98',select)(ctx.original).plotAxisIds);
    assert.equal(value.appearance.layout?.width,ctx.changed ? 0.65 : undefined);
    assert.equal((await read(ctx,{pointIndex:2})).series.selectedPoint.label.text,'Local override');
    return [value.appearance.layout,value.axes.map(axis => axis.id)];
  },prepare('98',label));

  const removeLegend = edit('setChartLegend',{position:null});
  for (const hide of [true,false]) {
    scenario(hide ? 'PC-014-hide' : 'PC-014-restore','98',hide ? removeLegend : edit('setChartLegend',{position:'r'}),
      async ctx => {
        const {appearance} = await unchanged(ctx);
        assert.deepEqual(appearance.legend,ctx.changed === hide ? undefined : {position:hide ? 'b' : 'r',overlay:false});
        return appearance.legend ?? null;
      },hide ? undefined : prepare('98',removeLegend));
  }

  scenario('PC-018','98',batch(label,filter([0])),async ctx => {
    await unchanged(ctx);
    const {series} = await read(ctx,{pointIndex:2});
    assert.equal(series.hidden,ctx.changed);
    assert.equal(series.selectedPoint.label?.text,ctx.changed ? 'Local override' : undefined);
    assert.equal(series.selectedPoint.value,52);
    assert.equal(series.selectedPoint.category,'Batch 33');
    assert.equal((await read(ctx,{pointIndex:1})).series.selectedPoint.label,undefined);
    return [series.hidden,series.selectedPoint.label?.text];
  });

  scenario('PC-019','98',filter([]),async ctx => {
    const {series} = await unchanged(ctx);
    const second = (await read(ctx,{seriesIndex:1})).series;
    assert.equal(series.hidden,!ctx.changed);
    assert.equal(second.hidden,false);
    assert.equal((await read(ctx,{pointIndex:2})).series.selectedPoint.label.text,'Local override');
    await ctx.reject(filter([0,1]),/at least one/u);
    return [series.hidden,series.order,second.hidden,second.order];
  },prepare('98',batch(label,filter([0]))));

  for(const [axisId,other,kind] of [['48672768','901','primary'],['901','48672768','secondary']]) {
    const title=(id,text)=>cmd('setChartAxisTitle',{slideId:'257',shapeId:'5',axis:'value',axisId:id,text});
    scenario('PC-008-'+kind,'79',title(axisId,'Pressure (kPa)'),async ctx=>{
      const get=async plotIndex=>(await ctx.read({scope:'chart',slideId:'257',shapeId:'5',plotIndex})).chart;
      const first=await get(0),second=await get(1);
      assert.deepEqual(first.axes,second.axes);
      assert.deepEqual(first.plots.map(p=>p.axisIds),[['48650112','48672768'],['900','901']]);
      assert.equal(first.axes.find(a=>a.id===axisId).title,ctx.changed?'Pressure (kPa)':undefined);
      assert.equal(first.axes.find(a=>a.id===other).title,'Independent');
      await ctx.reject(title('900','Wrong axis'),/axis was not found/u);
      if(ctx.saved) {
        const axis=bytes=>Buffer.from(unzipSync(bytes)['ppt/slides/charts/chart1.xml']).toString()
          .match(/<c:valAx>.*?<\/c:valAx>/gsu).find(part=>part.includes('<c:axId val="'+other+'"'));
        assert.ok(axis(ctx.saved));
        assert.equal(axis(ctx.saved),axis(ctx.original));
      }
      return [first.axes,first.series.points.items,second.series.points.items];
    },prepare('79',title(other,'Independent')));
  }

  const position=(kind,position)=>edit('setChartElementPosition',{element:{kind},position});
  const titlePos={x:.15,y:.07}, legendPos={x:.53,y:.71};
  const custom=batch(position('title',titlePos),position('legend',legendPos));
  for(const automatic of [false,true]) {
    const change=automatic?batch(position('title',null),position('legend',null)):custom;
    scenario('PC-012-'+(automatic?'auto':'move'),'98',change,async ctx=>{
      const {appearance,title}=await unchanged(ctx);
      const moved=ctx.changed!==automatic;
      assert.deepEqual(appearance.titleLayout,moved?{xMode:'edge',yMode:'edge',...titlePos}:undefined);
      assert.deepEqual(appearance.legend.layout,moved?{xMode:'edge',yMode:'edge',...legendPos}:undefined);
      assert.equal(appearance.legend.position,'b');
      assert.equal(title,'Valve pressure by batch');
      await ctx.reject(position('title',{x:-.2,y:.1}),/coordinates/u);
      return [title,appearance.titleLayout,appearance.legend];
    },automatic?prepare('98',custom):undefined);
  }

  const marker=(symbol,size,pointIndex)=>edit('setChartMarker',{seriesIndex:0,symbol,size,...(pointIndex===undefined?{}:{pointIndex})});
  scenario('PC-016','98',batch(marker('square',11,1),marker('diamond',7)),async ctx=>{
    await unchanged(ctx);
    const values=[];
    for(const index of [0,1,2]) {
      const {series}=await read(ctx,{pointIndex:index});
      const direct=ctx.changed&&index===1;
      const inherited=ctx.changed?{symbol:'diamond',size:7}:{symbol:'circle',size:5};
      assert.deepEqual(series.marker,inherited);
      assert.deepEqual(series.selectedPoint.marker,direct?{symbol:'square',size:11}:inherited);
      assert.equal(series.selectedPoint.markerSource,direct?'point':'series');
      values.push(series.selectedPoint);
    }
    await ctx.reject(marker('diamond',9,19),/point was not found/u);
    await ctx.reject(marker('square',1,1),/marker/u);
    if(ctx.saved) {
      const report=await ctx.d.validateSchema({part:select(ctx.d.ast().presentation).partPath});
      assert.equal(report.invalidParts,0,JSON.stringify(report.issues));
    }
    return values;
  },prepare('98',batch(line,marker('circle',5))));

  const amendChart=rewrite=>bytes=>{
    const entries=unzipSync(bytes), key='ppt/charts/chart1.xml';
    const source=Buffer.from(entries[key]).toString();
    const changed=rewrite(source);
    assert.notEqual(source,changed);
    entries[key]=Buffer.from(changed);
    return Buffer.from(zipSync(entries));
  };
  const displayId='c16r3:dataDisplayOptions16:chart';
  const display=(id=displayId)=>edit('setChartExtension',{fieldId:id,action:'remove'});
  scenario('PC-195','98',display(),async ctx=>{
    const result=await read(ctx);
    const fields=result.chartFields?.items ?? [];
    assert.equal(fields.some(field=>field.id===displayId),!ctx.changed);
    if(!ctx.changed) assert.equal(fields.find(field=>field.id===displayId).flags.dispNaAsBlank,true);
    await ctx.reject(display('unrelated'),/chart.*extension/i);
    if(ctx.saved) {
      const original=unzipSync(ctx.original),saved=unzipSync(ctx.saved);
      assert.deepEqual(Object.keys(saved).filter(name=>Buffer.compare(saved[name],original[name])),['ppt/charts/chart1.xml']);
    }
    return [fields,result.series.points];
  },amendChart(xml=>xml.replace('</c:chart>',
    '<c:extLst><c:ext uri="{56B9EC1D-385E-4148-901F-78D8002777C0}"><c16r3:dataDisplayOptions16 xmlns:c16r3="http://schemas.microsoft.com/office/drawing/2017/03/chart">'+
    '<c16r3:dispNaAsBlank val="1"/></c16r3:dataDisplayOptions16></c:ext></c:extLst></c:chart>')));
  for(const linked of [false,true]) {
    const source=amendChart(xml=>linked?xml.replace(/<c:rich>.*?<\/c:rich>/su,
      "<c:strRef><c:f>'Review Data'!$B$1</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>Measured</c:v></c:pt></c:strCache></c:strRef>"):
      xml.replace('Valve pressure by batch','Valve</a:t></a:r><a:r><a:rPr b="1"/><a:t> pressure'));
    const title=edit('setChartTitle',{text:'Release review',replaceTitle:true});
    scenario('PC-023-'+(linked?'link':'rich'),'98',title,async ctx=>{
      const chart=await unchanged(ctx);
      assert.equal(chart.title,ctx.changed?'Release review':linked?'Measured':'Valve pressure');
      assert.equal(chart.titleFormula,linked&&!ctx.changed?"'Review Data'!$B$1":undefined);
      assert.equal(chart.appearance.titleEditable,ctx.changed);
      if(!ctx.changed)await ctx.reject(edit('setChartTitle',{text:'Overwritten'}),/complex or linked/u);
      if(ctx.saved) {
        const previous=unzipSync(ctx.original),saved=unzipSync(ctx.saved);
        const path=select(ctx.d.ast().presentation).partPath;
        assert.deepEqual(Object.keys(saved).filter(k=>Buffer.compare(saved[k],previous[k])),[path]);
        const xml=Buffer.from(saved[path]).toString();
        assert.match(xml,/<c:title>.*?<a:t>Release review<\/a:t>.*?<c:overlay val="0"\/>.*?<\/c:title>/su);
      }
      return [chart.title,chart.titleFormula,chart.appearance.titleEditable];
    },source);
  }

  for(const directPlot of [false,true]) {
    const direct={color:'#7A343C'}, theme={scheme:'accent3'};
    const color=target=>edit('setChartElementFill',target);
    const paint=batch(color({area:'plot',...(directPlot?direct:theme)}),
      color({seriesIndex:0,...(directPlot?theme:direct)}),color({seriesIndex:0,pointIndex:2,scheme:'accent5'}));
    scenario('PC-021-'+(directPlot?'direct':'theme'),'98',paint,async ctx=>{
      const {appearance}=await unchanged(ctx);
      const page=ctx.d.ast().presentation.slides[1];
      const {series}=await read(ctx,{pointIndex:1});
      const local=await read(ctx,{pointIndex:2});
      const peer=await read(ctx,{seriesIndex:1,pointIndex:1});
      assert.equal(peer.series.selectedPoint.color,undefined);
      assert.equal(appearance.plotColor,ctx.changed&&directPlot?direct.color:undefined);
      assert.equal(appearance.plotPaint?.scheme,ctx.changed&&!directPlot?'accent3':undefined);
      assert.equal(series.paint?.scheme,ctx.changed&&directPlot?'accent3':undefined);
      assert.equal(appearance.areaColor,undefined);
      assert.equal(appearance.areaPaint,undefined);
      assert.equal(local.series.selectedPoint.paint?.scheme,ctx.changed?'accent5':undefined);
      if(ctx.changed) {
        assert.equal(series.selectedPoint.color,directPlot?page.theme.colors.accent3:direct.color);
        assert.equal(local.series.selectedPoint.color,page.theme.colors.accent5);
        if(!directPlot)assert.equal(appearance.plotPaint.color,page.theme.colors.accent3);
      }
      await ctx.reject(color({area:'plot',...direct,...theme}),/theme color/u);
      if(ctx.saved) {
        const xml=Buffer.from(unzipSync(ctx.saved)[select(ctx.d.ast().presentation).partPath]).toString();
        for(const value of ['schemeClr val="accent3"','schemeClr val="accent5"','srgbClr val="7A343C"'])assert.ok(xml.includes(value));
      }
      return [appearance.plotColor,appearance.plotPaint,series.selectedPoint,local.series.selectedPoint];
    });
  }
}
