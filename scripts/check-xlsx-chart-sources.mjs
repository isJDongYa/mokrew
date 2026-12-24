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
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {open,first,second,file,options,sample,drawing,chart,series,query,set,command,edit,area,add,
  reject,round,setup,axes,profile,withChartAgent} from './xlsx-chart-test-helpers.mjs';
const native='xlsx-94-offline-formulas.xlsx',stale='xlsx-102-sparklines-and-native-chart-caches.xlsx';
for(const strict of [false,true]){
  const mode=strict?'Strict':'Transitional';
  test('S-45 '+mode+' chartSpace relationship and user drawing survive an edit',()=>{
    const s=open(native,sample(native),options);
    try{
      if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
      const shape=chart(s,second).userShapes;
      assert.equal(shape.relationshipId,'rChartCallouts');
      assert.equal(shape.part,'xl/drawings/charts/chart-callouts.xml');
      assert.equal(shape.items.length,1);
      const [{id,name,kind,from,to,tree}]=shape.items;
      assert.deepEqual([id,name,kind,from,to,tree.shape,tree.fill],
        [1,'Peak sounding range','relSizeAnchor',{x:.15,y:.10},{x:.4,y:.18},'rect','#59838A']);
      const source=unzipSync(s.serialize());
      edit(s,'setChartLegend',{position:'r'},second);
      const check=doc=>{
        const c=chart(doc,second);
        axes(c,'line');assert.equal(c.legend.position,'right');assert.deepEqual(c.userShapes,shape);
        assert.deepEqual(c.plots[0].series.map(a=>[a.index,a.order]),[[0,0],[1,1]]);
        assert.equal(series(doc,second).valueFormula,"'Trend'!$B$4:$B$15");
        assert.equal(query(doc,second).chart.userShapes.items[0].name,name);
      };
      check(s);round(s,'local callout',(doc,parts)=>{
        check(doc);assert.deepEqual(parts[shape.part],source[shape.part]);
        const rel='xl/drawings/charts/_rels/chart1.xml.rels';
        assert.deepEqual(parts[rel],source[rel]);
      },second);
      assert.ok(s.undo());assert.equal(chart(s,second).legend.position,'bottom');
    }finally{s.close()}
  });
  test('S-45 '+mode+' layout bounds, labels and series order in both compilers',()=>{
    const s=setup(strict);
    try{
      const layout={layoutTarget:'inner',xMode:'factor',yMode:'edge',x:-1,y:1,w:0,h:1};
      reject(s,{...add,manualLayout:{x:-1.01}},/手工布局/u);
      s.apply(profile({...add,manualLayout:layout}));
      const check=(doc,expected)=>{
        const c=chart(doc);
        axes(c,'bar');assert.deepEqual(c.manualLayout,expected);assert.equal(c.legend.position,'bottom');
        assert.deepEqual(query(doc).chart.manualLayout,expected);
        assert.deepEqual([series(doc).index,series(doc).order,series(doc).name],[0,0,'Amount']);
      };
      check(s,layout);round(s,'bounds',doc=>check(doc,layout));
      for(const change of [{x:1.01},{y:-1.01},{y:1.01},{w:-.01},{h:-.01},{h:1.01},{w:1.01},{xMode:'pixel'},{w:'1'}])
        reject(s,command(s,'setChartElements',{manualLayout:change}),/手工布局/u);
      s.apply(profile(command(s,'setChartElements',{manualLayout:{x:1,y:-1,w:1,h:0}})));
      const other={...layout,x:1,y:-1,w:1,h:0};
      round(s,'opposite bounds',doc=>check(doc,other));
      edit(s,'setChartDataLabels',{seriesIndex:0,position:'ctr',showCategory:true,showValue:true});
      edit(s,'setChartElements',{manualLayout:{x:0,y:.5,w:.25,h:.75}});
      round(s,'midpoints',doc=>{
        check(doc,{...layout,x:0,y:.5,w:.25,h:.75});
        const labels=series(doc).dataLabels;
        assert.equal(labels.position,'ctr');assert.equal(labels.showCategory,true);assert.equal(labels.showValue,true);
      });
      const source=unzipSync(s.serialize()),part=drawing(s).chartPartPath;
      const xml=strFromU8(source[part]).replace('<c:w val="0.25"','<c:w val="1.01"');
      source[part]=strToU8(xml);
      const legacy=open(file,zipSync(source),options);
      try{
        edit(legacy,'setChartLegend',{position:'l'});
        round(legacy,'old double retained',d=>assert.deepEqual(chart(d).manualLayout.invalid,['w']),first,true);
        edit(legacy,'setChartElements',{manualLayout:{w:.75}});
        round(legacy,'explicit repair',d=>assert.equal(chart(d).manualLayout.w,.75));
      }finally{legacy.close()}
      s.apply(profile(command(s,'setChartElements',{manualLayout:null})));
      assert.equal(chart(s).manualLayout,undefined);
    }finally{s.close()}
  });
  test('S-45 '+mode+' layout double lexicals survive unrelated edits and targeted repair',()=>{
    const base=setup(strict);
    try {
      base.apply(profile({...add,manualLayout:{x:0,y:0,w:1,h:1}}));
      const parts=unzipSync(base.serialize()),part=drawing(base).chartPartPath;
      const xml=strFromU8(parts[part]).replace('<c:x val="0"','<c:x val="0x1"')
        .replace('<c:y val="0"','<c:y val="  -.1e+1 "')
        .replace('<c:w val="1"','<c:w val="0b1"')
        .replace('<c:h val="1"','<c:h val="&#160;0.25"');
      const source=open(file,zipSync({...parts,[part]:strToU8(xml)}),options);
      try {
        const original={x:'0x1',y:-1,w:'0b1',h:'\u00a00.25',invalid:['x','w','h']};
        const verify=(session,expected)=>{
          assert.deepEqual(chart(session).manualLayout,expected);
          assert.deepEqual(query(session).chart.manualLayout,expected);
        };
        verify(source,original);
        edit(source,'setChartLegend',{position:'l'});
        for(const mode of ['incremental','full']){
          const bytes=source.compile({mode}).bytes;
          const copy=open(file,bytes,options);
          try {
            verify(copy,original);
            const text=strFromU8(unzipSync(bytes)[part]);
            assert.match(text,/<c:x val="0x1"/u);
            assert.match(text,/<c:w val="0b1"/u);
          }finally{copy.close()}
        }
        reject(source,command(source,'setChartElements',{manualLayout:{w:'0x1'}}),/手工布局/u);
        edit(source,'setChartElements',{manualLayout:{x:0,w:1,h:.25}});
        const repaired={x:0,y:-1,w:1,h:.25};
        verify(source,repaired);
        assert.ok(source.undo());verify(source,original);
        assert.ok(source.redo());verify(source,repaired);
        round(source,'double lexicals repaired',copy=>verify(copy,repaired));
      } finally {source.close()}
    } finally {base.close()}
  });
  test('C-100 '+mode+' scatter, cross-sheet predecessors, formula titles, stale and empty vectors',()=>{
    const s=setup(strict,true);
    try{
      const input={...add,chartType:'scatter',categoriesFormula:area('C'),manualLayout:{x:.1,y:.2,w:.7,h:.6}};
      s.apply(profile(input));
      axes(chart(s),'scatter');
      const op=command(s,'updateChartSeries',{seriesIndex:0,categoriesFormula:area('C'),valuesFormula:area('D'),seriesNameFormula:'Other!D1'});
      s.apply(profile(op));
      assert.deepEqual(series(s).xValues,[3,undefined,9,10]);assert.deepEqual(series(s).yValues,[8,0,12,undefined]);
      assert.equal(series(s).name,'Forecast');
      for(const invalid of [{categoriesFormula:'Missing!C2:C5'},{valuesFormula:'[book]Data!B2:B5'},
        {valuesFormula:area('D',2,4)},{categoriesFormula:'Other!A1:B2'},{seriesNameFormula:'Other!C1:C2'},{seriesName:'Literal'}])
        reject(s,{...op,...invalid},/worksheet|点数|标题单元格/u);
      reject(s,command(s,'updateChartSeries',{seriesIndex:0,valuesFormula:area('D',2,4)}),/点数/u);
      const change=s.apply({kind:'document.batch',commands:[set('C3',0),set('D1','Revised'),
        {kind:'sheet.setCell',sheet:second,cell:'D5',value:null,formula:{kind:'normal',text:'B5*3'}},set('B5',22)]});
      assert.ok(change.changedParts.includes(drawing(s).chartPartPath));
      const check=doc=>{
        const row=series(doc);assert.equal(row.name,'Revised');
        assert.equal(row.nameFormula,'Other!D1');assert.equal(row.xFormula,area('C'));assert.equal(row.yFormula,area('D'));
        assert.deepEqual(row.xValues,[3,0,9,10]);assert.deepEqual(row.yValues,[8,0,12,66]);
        assert.equal(chart(doc).legend.position,'bottom');
      };
      check(s);round(s,'scatter linked',check);
      assert.ok(s.undo());assert.equal(series(s).name,'Forecast');assert.ok(s.redo());
      s.apply(set('B5',5));assert.equal(series(s).yValues[3],15);
      edit(s,'updateChartSeries',{seriesIndex:0,valuesFormula:area('F'),seriesName:'Empty'});
      round(s,'empty vector',(doc,parts,xml)=>{
        assert.equal(series(doc).name,'Empty');assert.equal(series(doc).nameFormula,undefined);
        assert.deepEqual(series(doc).yValues,Array(4).fill(undefined));
        assert.deepEqual(series(doc).sparsePoints.yValues,{count:4,indices:[]});
        assert.match(xml,/<c:yVal>[\s\S]*?<c:ptCount val="4"\s*\/><\/c:numCache>/u);
      });
    }finally{s.close()}
  });
}
test('C-100 explicit refresh, sparse labels and independent cache preservation',()=>{
  for(const refresh of ['refreshChartCaches','refreshWorksheetCharts']){
    const source=sample(stale),s=open(stale,source,options);
    try{
      const part=drawing(s).chartPartPath;
      s.apply(set('Z22',1,first));assert.deepEqual(unzipSync(s.serialize())[part],unzipSync(source)[part]);
      assert.equal(series(s).name,'Obsolete series name');
      const apply=()=>refresh==='refreshChartCaches'?edit(s,refresh):s.apply({kind:'sheet.'+refresh,sheetId:first});
      assert.deepEqual(apply().changedParts,[part]);assert.equal(apply().changed,false);
      const check=doc=>{
        assert.equal(chart(doc).titleSource.value,'Actual survey totals');
        assert.equal(series(doc).name,'Measured load');assert.equal(series(doc).numberFormat,'0.00');
        assert.deepEqual(series(doc).categories,['Before','Transfer','','Final']);
        assert.deepEqual(series(doc).values,[3,-1,undefined,7]);
        assert.deepEqual(series(doc).sparsePoints.values,{count:4,indices:[0,1,3]});
      };
      check(s);round(s,refresh,check);
      edit(s,'updateChartSeries',{seriesIndex:0,valuesFormula:"'Route data'!B11:E11"});
      assert.equal(series(s).numberFormat,'0.00');assert.deepEqual(series(s).values,[4,-3,2,9]);
    }finally{s.close()}
  }
});
test('S-45 absolute chart anchor uses EMU, invalid IDs, roles, content types and markers stay opaque',()=>{
  const parts=unzipSync(sample(native));
  const path='xl/drawings/charts/chart-callouts.xml',rel='xl/drawings/charts/_rels/chart1.xml.rels';
  const callout=strFromU8(parts[path]).replaceAll('relSizeAnchor','absSizeAnchor')
    .replace(/<cdr:to>[\s\S]*?<\/cdr:to>/u,'<cdr:ext cx="952500" cy="123456"/>');
  const s=open(file,zipSync({...parts,[path]:strToU8(callout)}),options);
  try{
    edit(s,'setChartLegend',{position:'t'},second);
    round(s,'absolute callout',doc=>{
      const item=chart(doc,second).userShapes.items[0];
      assert.equal(item.kind,'absSizeAnchor');assert.deepEqual(item.ext,{cx:952500,cy:123456});
    },second);
  }finally{s.close()}
  for(const [part,from,to] of [
    [rel,'chartUserShapes','image'],[rel,'rChartCallouts','rWrong'],
    ['[Content_Types].xml','drawingml.chartshapes+xml','drawingml.chart+xml'],
    [path,'<cdr:x>0.15','<cdr:x>-0.15'],[path,'<cdr:y>0.18','<cdr:y>1.18'],
  ]){
    const replacement=strFromU8(parts[part]).replace(from,to);assert.notEqual(replacement,strFromU8(parts[part]));
    const bytes=zipSync({...parts,[part]:strToU8(replacement)});
    const invalid=open(file,bytes,options);
    try{
      const state=invalid.ast();
      assert.ok(state.parseDiagnostics.some(d=>d.partPath==='xl/worksheets/sheet2.xml'&&/chartUserShapes|chart drawing/u.test(d.message)));
      assert.ok(state.worksheets.get(second).opaqueSource);assert.ok(Buffer.from(invalid.serialize()).equals(bytes));
    }finally{invalid.close()}
  }
});
test('C-100 change source by row or column and retain authored series IDs independently of order',()=>{
  const s=setup(false);
  try{
    s.apply(add);
    reject(s,command(s,'setChartSource',{source:'Missing!A1:C5',rows:false,includesHeader:true}),/工作表/u);
    for(const rows of [true,false]){
      edit(s,'setChartSource',{source:'Other!A1:C5',rows,includesHeader:true});
      round(s,rows?'series rows':'series columns',doc=>{
        const list=chart(doc).plots[0].series;
        assert.equal(list.length,rows?4:2);
        assert.deepEqual(list.map(x=>[x.index,x.order]),list.map((_,i)=>[i,i]));
        assert.deepEqual(list.map(x=>x.name),rows?['One','Two',undefined,'Four']:['Amount','Axis']);
        assert.deepEqual(list[1].values,rows?[-1,undefined]:[3,undefined,9,10]);
        assert.deepEqual(list[1].categories,rows?['Amount','Axis']:['One','Two','','Four']);
      });
    }
    const part=drawing(s).chartPartPath,parts=unzipSync(s.serialize());
    const xml=strFromU8(parts[part]).replace('<c:idx val="0"','<c:idx val="12"')
      .replace('<c:idx val="1"','<c:idx val="3"');
    const reordered=open(file,zipSync({...parts,[part]:strToU8(xml)}),options);
    try{
      edit(reordered,'updateChartSeries',{seriesIndex:3,seriesName:'ID 3'});
      round(reordered,'noncontiguous series',doc=>assert.deepEqual(chart(doc).plots[0].series.map(v=>[v.index,v.order,v.name]),
        [[12,0,'Amount'],[3,1,'ID 3']]));
    }finally{reordered.close()}
  }finally{s.close()}
});
test('C-100 implicit categories and local defined names can be edited without discarding the value source',()=>{
  const s=setup(false);
  try{
    s.apply({kind:'workbook.upsertDefinedName',name:'Numbers',formula:area('D')});
    s.apply({kind:'workbook.upsertDefinedName',name:'Rectangle',formula:'Other!A2:C5'});
    const {categoriesFormula,...implicit}=add;
    reject(s,{...implicit,valuesFormula:'Missing!A2:A5'},/worksheet/u);
    reject(s,{...implicit,valuesFormula:'Rectangle'},/worksheet/u);
    s.apply(implicit);assert.equal(series(s).categoryFormula,undefined);
    edit(s,'updateChartSeries',{seriesIndex:0,valuesFormula:'Numbers'});
    assert.deepEqual(series(s).values,[8,0,12,undefined]);
    edit(s,'updateChartSeries',{seriesIndex:0,categoriesFormula});
    s.apply(set('D4',81));
    round(s,'named series',doc=>{
      const row=series(doc);
      assert.deepEqual(row.values,[8,0,81,undefined]);assert.equal(row.valueFormula,'Numbers');
      assert.equal(row.categoryFormula,area('A'));assert.deepEqual(row.categories,['One','Two','','Four']);
    });
  }finally{s.close()}
});
test('C-100 Agent reads, changes and undoes chart sources, saves and reopens changed cache values',async()=>{
  await withChartAgent(async({apply,locate,object,save})=>{
    await apply(profile({...add,manualLayout:{x:-.75,y:.25,w:.8,h:.6}}));
    const row=async()=>{
      const current=await object();assert.equal(current.chart.manualLayout.x,-.75);
      assert.equal(current.chart.legend.position,'bottom');return current.items[0];
    };
    assert.equal((await row()).name,'Amount');assert.deepEqual((await row()).values,[2,-1,null,20]);
    await apply(profile({kind:'sheet.updateChartSeries',sheetId:first,drawingId:await locate(),seriesIndex:0,
      categoriesFormula:area('A'),valuesFormula:area('D'),seriesNameFormula:'Other!D1'}));
    assert.equal((await row()).name,'Forecast');assert.deepEqual((await row()).values,[8,0,12,null]);
    await apply(set('D2',19));assert.deepEqual((await row()).values,[19,0,12,null]);
    await apply(null,'undo');assert.equal((await row()).values[0],8);
    await apply(null,'redo');assert.equal((await row()).values[0],19);
    await save();
    assert.deepEqual((await row()).values,[19,0,12,null]);assert.equal((await row()).name,'Forecast');
  });
});
