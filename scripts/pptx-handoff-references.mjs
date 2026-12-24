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
import {unzipSync,strFromU8} from 'fflate';

export const referenceCases={
  P055:'pptx-093-embedded-and-linked-chart-data.pptx',
  P075:'pptx-28-native-table-valve-handover.pptx',
  P080:'pptx-33-native-chart-series-axes-and-data-table.pptx',
  P080Table:'pptx-33-native-chart-series-axes-and-data-table.pptx',
  P095:'pptx-48-timing-contexts-and-transition-gallery.pptx',
  P098:'pptx-51-ole-embedded-linked-and-fallback.pptx',
  P137:'regressions/chart-ownership/pptx-07-shared-chart-part.pptx',
  P138:'regressions/chart-ownership/pptx-07-shared-chart-workbook.pptx',
};
const names={P055:'Linked supply forecast · P055 local',P075:'WEST BAY 207501000000012345',P095:'Breakwater cue · blinds 9511',
  P098:'Available, missing and undecodable thumbnails stay attached to their objects. 2098020'};
const at=(deck,page,id)=>deck.slides[page-1].elements.find(e=>e.id===String(id));
const charts=d=>d.slides.flatMap(s=>s.elements.filter(e=>e.type==='chart').map(e=>({
  id:e.id,page:s.id,bounds:e.bounds,part:e.partPath,title:e.title,legend:e.chartAppearance.legend,table:e.chartAppearance.dataTable,
  axes:e.axes?.map(({type,id,crossAxisId,position,minimum,maximum,majorUnit,minorUnit,title})=>
    ({type,id,crossAxisId,position,minimum,maximum,majorUnit,minorUnit,title})),
  series:e.series.map(o=>[o.name,o.values,o.valueFormula,o.categoryFormula]),
  workbook:e.sourceWorkbook?.partPath,external:e.sourceWorkbook?.target,
})));
const tableState=d=>d.slides.flatMap(s=>s.elements.filter(e=>e.type==='table').map(e=>({
  page:s.id,id:e.id,box:e.bounds,columns:e.columns.map(c=>c.width),heights:e.rows.map(r=>r.height),
  cells:e.rows.map(r=>r.cells.map(c=>[c.id,c.text,c.rowSpan,c.columnSpan,c.horizontalMerge,c.verticalMerge])),
})));
const objects=d=>d.slides.flatMap(s=>s.elements.filter(e=>e.type==='embedded-object').map(e=>{
  const o=e.embeddedObject;
  return {id:e.id,page:s.id,bounds:e.bounds,kind:o.kind,name:o.name,program:o.programId,icon:o.showAsIcon,
    source:o.sourcePartPath,external:o.externalTarget,fallback:o.fallback?.resourceId,relationship:o.relationshipId};
}));
export function observeReferences(code,d){
  if(code==='P075')return {tables:tableState(d),groups:d.slides.map(s=>s.elements.filter(e=>e.children).map(e=>[e.id,e.bounds,e.children.map(item=>item.id)])),
    text:at(d,1,6).rows[1].cells[1].textBody.paragraphs.map(p=>p.text)};
  if(code==='P098')return {objects:objects(d),note:at(d,2,3).text};
  if(code==='P095'){
    const t=at(d,5,2);
    return {title:t.text,italic:!!t.textBody.paragraphs[0].runs[0].italic,
      pages:d.slides.map(s=>[s.id,s.transition?.type,s.transition?.advanceAfterMs]),
      objects:d.slides.map(s=>s.elements.map(e=>[e.id,e.type,e.resourceId]))};
  }
  return {charts:charts(d)};
}
const data=(s,n)=>s.series.map((entry,index)=>({index,values:n[index]??entry.values}));
export function registerReferenceControls({scenario,address,command,text}){
  for(const [code,file] of Object.entries(referenceCases))scenario(code,file,first=>{
    const start=observeReferences(code,first);
    const cmd=(kind,p,id,fields)=>()=>command(kind,{...address(first.slides[p-1].id,id),...fields});
    const grow=(p,id,key,delta)=>d=>command('setShapeTransform',{...address(d.slides[p-1].id,id),
      bounds:{...at(d,p,id).bounds,[key]:at(d,p,id).bounds[key]+delta}});
    const sheet=(p,id,name,cell,expected,value,shared=false)=>cmd('setEmbeddedWorkbookCells',p,id,{
      ...(shared?{dataScope:'shared'}:{}),changes:[{sheet:name,cell,expected,value}]});
    const table=target=>d=>command('setTableCellCharacters',{...address(256,6),cellId:'6:cell:1:1',replacements:[
      {paragraphIndex:0,runIndex:0,expected:at(d,1,6).rows[1].cells[1].textBody.paragraphs[0].runs[0].text,text:target}]});
    const axis=majorUnit=>d=>command('setChartLogScale',{...address(257,6),axisId:at(d,2,6).axes.find(a=>a.type==='value').id,
      base:null,bounds:{minimum:10,maximum:80,majorUnit,minorUnit:5}});
    const actions={
      P055:[sheet(1,2,'Sheet1','B3',22,24),cmd('setChartTitle',2,2,{text:names.P055}),sheet(1,2,'Sheet1','B3',24,26)],
      P075:[table(names.P075),cmd('setTableColumnWidth',1,6,{columnId:'6:column:4',width:1620000}),table(names.P075+' 03')],
      P080:[axis(10),d=>command('setChartData',{...address(257,6),series:data(at(d,2,6),[[42,41,52]])}),axis(14)],
      P095:[d=>text(d,305,2,names.P095),()=>command('setSlideTransition',{slideId:first.slides[1].id,patch:true,transition:{advanceAfterMs:4500}}),
        cmd('formatTextRange',5,2,{range:{start:0,end:names.P095.length},style:{italic:true}})],
      P098:[grow(1,4,'x',215265),d=>text(d,257,3,names.P098),grow(1,4,'y',143510)],
      P137:[grow(2,5,'width',-457200),cmd('setChartData',2,5,{dataScope:'shared',
        series:[{index:0,name:'Shared Readings',values:[42,38,50]},{index:1,values:[40,35,46]}]}),grow(2,5,'height',127000)],
      P138:[sheet(2,5,'Chart Data','B2',42,97,true),cmd('setChartLegend',3,5,{position:'r'}),sheet(2,5,'Chart Data','B3',38,83,true)],
    };
    return {actions:actions[code]??actions.P080,observe(d,n,read){
      const obs=observeReferences(code,d),late=n>=2,last=n===3;
      assert.deepEqual(d.slides.map(s=>s.id),first.slides.map(s=>s.id));
      if(code==='P098'){
        const expected=structuredClone(start.objects);
        const firstObject=expected.find(e=>e.page==='256'&&e.id==='4');
        firstObject.bounds={...firstObject.bounds,x:n?965265:750000,y:last?1943510:1800000};
        assert.deepEqual(obs.objects,expected);
        assert.equal(obs.note,late?names.P098:start.note);
        const linked=read({scope:'shape',...address(257,4)}).shape;
        assert.equal(linked.embeddedObject.externalTarget,'https://example.invalid/inspection/linked-valve.xlsx');
        assert.equal(read({scope:'shape',...address(256,4)}).shape.embeddedObject.programId,'Excel.Sheet.12');
      }else if(code==='P095'){
        assert.equal(obs.title,n?names.P095:start.title);
        assert.equal(obs.italic,last);
        assert.equal(obs.pages.length,25);
        assert.deepEqual(obs.objects,start.objects);
        const pages=structuredClone(start.pages);
        if(late)pages[1][2]=4500;
        assert.deepEqual(obs.pages,pages);
        const {timing,animations,transition}=read({scope:'timing',page:5,detail:true,limit:100});
        assert.equal(timing.total,23);
        assert.equal(transition.sound.loop,true);
        assert.deepEqual(animations.items.map(a=>[a.id,a.targetShapeId,a.preset,a.trigger,a.durationMs]),[
          ['17','2','fade','onClick',400],['19','2','change-fill-color','onClick',400],['21','2','fade-out','onClick',400]]);
      }else if(code==='P075'){
        assert.equal(obs.tables.length,3);
        assert.deepEqual(obs.text,[!n?'WEST BAY':names.P075+(last?' 03':''),'Pressure isolated']);
        assert.deepEqual(obs.groups,start.groups);
        assert.deepEqual(obs.tables.slice(1),start.tables.slice(1));
        const [t]=obs.tables;
        assert.deepEqual(t.heights,start.tables[0].heights);
        assert.deepEqual(t.columns,[1676400,1619250,1695450,1285875,late?1620000:1409700]);
        assert.deepEqual(t.box,start.tables[0].box);
        const cells=structuredClone(t.cells);cells[1][1][1]=start.tables[0].cells[1][1][1];
        assert.deepEqual(cells,start.tables[0].cells);
        const paragraphs=read({scope:'text',...address(256,6),cellId:'6:cell:1:1'}).paragraphs;
        assert.deepEqual(paragraphs.items.map(p=>p.text),obs.text);
      }else{
        const [x,y]=obs.charts,[a,b]=start.charts;
        const query=(chart,pointIndex)=>read({scope:'chart',...address(chart.page,chart.id),seriesIndex:0,pointIndex}).chart;
        const source=(item,index,value)=>{
          const point=query(item,index);
          assert.equal(point.series.selectedPoint.value,value);
          assert.equal(point.pointSource.value,value);
          assert.equal(point.pointSource.matchesCache,true);
        };
        if(code==='P055'){
          const value=n?last?26:24:22;
          source(x,1,value);
          assert.deepEqual(x.series[0][1],[14,value,18]);
          assert.equal(x.title,a.title);
          assert.deepEqual(y,{...b,title:late?names.P055:b.title});
          assert.equal(y.external,'source-books/linked-chart-supply.xlsx');
        }else if(code.startsWith('P080')){
          const value=late?41:39;
          source(x,1,value);
          assert.deepEqual(x.series[0][1],[42,value,52]);
          assert.deepEqual(x.series[1],a.series[1]);assert.deepEqual(y,b);
          const [category,axis]=x.axes;
          assert.equal(axis.crossAxisId,category.id);assert.equal(category.crossAxisId,axis.id);
          assert.deepEqual([axis.minimum,axis.maximum,axis.majorUnit,axis.minorUnit],n?[10,80,last?14:10,5]:[0,70,10,5]);
          assert.deepEqual(x.table,a.table);
          assert.equal(!!x.table,code==='P080Table');
        }else{
          assert.equal(x.workbook,y.workbook);
          assert.equal(x.part===y.part,code==='P137');
          assert.deepEqual(y.bounds,b.bounds);
          for(const item of [x,y]){
            assert.deepEqual(item.series[1],a.series[1]);
            const values=code==='P138'?[n?97:42,last?83:38,50]:[42,38,50];
            assert.deepEqual(item.series[0][1],values);
            assert.equal(item.series[0][0],code==='P137'&&late?'Shared Readings':'Readings');
            source(item,0,values[0]);source(item,1,values[1]);
          }
          if(code==='P137'){
            assert.deepEqual(x.bounds,{...a.bounds,width:a.bounds.width-(n?457200:0),height:a.bounds.height+(last?127000:0)});
            assert.deepEqual(y.legend,b.legend);
          }else{
            assert.deepEqual(x.bounds,a.bounds);assert.deepEqual(x.legend,a.legend);
            assert.equal(y.legend.position,late?'r':'b');
          }
        }
      }
      return obs;
    },extra({input,saved,parts,i}){
      const paths=parts.filter(p=>p.includes('embeddings/'));
      if(code==='P098'||code==='P075'||code==='P095'){
        assert.equal(parts.length,1);
        assert.match(parts[0],/^ppt\/slides\/slide\d+\.xml$/u);
      }else{
        assert.equal(paths.length,code==='P137'||code.startsWith('P080')?Number(i===1):Number(i!==1));
        assert.ok(parts.every(p=>!p.endsWith('.rels')));
        if(paths.length){
          const sheet=buf=>strFromU8(unzipSync(unzipSync(buf)[paths[0]])['xl/worksheets/sheet1.xml']);
          assert.notEqual(sheet(input),sheet(saved));
        }
      }
    }};
  },code==='P080Table'?()=>command('setChartDataTable',{...address(257,6),visible:true,
    horizontal:true,vertical:true,outline:true,keys:true}):undefined);
}
