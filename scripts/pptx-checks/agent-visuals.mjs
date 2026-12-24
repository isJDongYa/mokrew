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
import { writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync, zipSync } from 'fflate';
import { installed } from '../document-check.mjs';
import { sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session } from './support/deck.mjs';

const { read, output, build } = decks('agent-visuals');
const { createPptxDocumentSession: open } = await session();
const { resolvePptxTable } = await installed('pptx-shared/dist/pptx-table-style.js');
const results = { build, pages: [] };
const inspect = (d,selector) => d.preview({view:'pptx-agent-ast',selector}).pptx;
async function audit(file,page,check,bytes=read(file)) {
  const doc=open(file,bytes);
  try {
    const deck=doc.ast().presentation, slide=deck.slides[page-1];
    const { snapshot } = doc.preview({view:'pptx-agent-ast',selector:{}});
    const width=1280, selector={page,width,snapshot};
    const preview=doc.preview({view:'pptx-agent-page',selector});
    const {sha256,limitations,resources,height}=preview.metadata;
    assert.equal(sha(preview.bytes),sha256);
    assert.equal(preview.snapshot, snapshot);
    const outputs=[];
    await doc.exportPages({snapshot,width,slideIds:[slide.id]},value=>outputs.push(sha(value.bytes)));
    assert.deepEqual(outputs,[sha256]);
    const image=await loadImage(Buffer.from(preview.bytes));
    assert.deepEqual([image.width,image.height],[width,height]);
    const ctx=createCanvas(width,height).getContext('2d');
    ctx.drawImage(image,0,0);
    const sx=width/deck.slideSize.width,sy=height/deck.slideSize.height;
    const colors=({x,y,width:w,height:h},inset=2)=>{
      const data=ctx.getImageData(Math.round(x*sx)+inset,Math.round(y*sy)+inset,
        Math.max(1,Math.round(w*sx)-2*inset),Math.max(1,Math.round(h*sy)-2*inset)).data;
      const bins=new Map();
      for(let i=0;i<data.length;i+=4) {
        const rgb='#'+Buffer.from(data.buffer,i,3).toString('hex').toUpperCase();
        bins.set(rgb,(bins.get(rgb)??0)+1);
      }
      return [...bins].sort((a,b)=>b[1]-a[1]);
    };
    const detail=await check({doc,deck,slide,colors,limitations,resources});
    results.pages.push({file,source:sha(bytes),page,sha256,output:outputs[0],limitations,...detail});
    writeFileSync(join(output,basename(file)+'-'+page+'.png'),preview.bytes);
    console.log(file,page,detail.code,limitations);
    assert.equal(doc.state().dirty, false);
    assert.equal(doc.ast().presentation, deck);
  } finally { doc.close() }
}

function tables(cells) {
  return ({deck,slide,colors,limitations,resources})=>{
    assert(!limitations.some(s=>s.startsWith('cell-fill:')));
    const table=slide.elements.find(e=>e.id==='6');
    const style=resolvePptxTable(deck,slide,table);
    const {bounds,rows,columns}=table;
    const track=(items,k,i)=>items.slice(0,i).reduce((n,x)=>n+x[k],0);
    const probes=[];
    for (const [r,c,expected] of cells) {
      const fill=style.cellAppearance(r,c).fill;
      const width=columns[c].width,height=rows[r].height;
      const x=track(columns,'width',c),y=track(rows,'height',r);
      const rect={x:bounds.x+(style.rtl?bounds.width-width-x:x),y:bounds.y+y,width,height};
      const palette=colors(rect);
      if (fill.kind==='image') {
        assert.equal(fill.resourceId,expected);
        assert.ok(resources[expected]);
        assert.deepEqual(fill.stretchBounds,{l:10,t:20,r:0,b:0});
        assert.ok(palette.length>12);
        const inside=colors({...rect,x:rect.x+.35*width,y:rect.y+.4*height,width:.6*width,height:.52*height},0);
        assert.notEqual(inside[0][0],style.tableFill.color);
        const outside=colors({...rect,width:width*.08},1);
        assert.equal(outside[0][0],style.tableFill.color);
      } else if (fill.kind==='pattern') {
        assert.equal(fill.preset,expected);
        assert.deepEqual(palette[0][0],fill.background.color);
        const rgb=color=>[1,3,5].map(i=>parseInt(color.slice(i,i+2),16));
        const foreground=rgb(fill.foreground.color);
        assert(palette.some(([color,count])=>count>10&&rgb(color).every((v,i)=>Math.abs(v-foreground[i])<45)),
          JSON.stringify(palette.slice(0,7)));
      } else {
        assert.equal(fill.kind==='none'?style.tableFill.color:fill.color,expected);
        assert.equal(palette[0][0],expected);
      }
      probes.push({r,c,fill:fill.kind,expected,scheme:fill.scheme,colors:palette.slice(0,3)});
    }
    return {code:'TB-08',table:table.id,rtl:style.rtl,probes,resources};
  };
}
for(const file of ['pptx-30-native-table-borders-fills-and-style-presets','pptx-44-native-table-conflicting-borders'])
  await audit(file+'.pptx',3,tables([[0,0,'#236F78'],[1,0,'#DDE9F3'],[1,1,'#F6DCAB'],[2,0,'#FFFFFF'],[3,2,'pct20']]));
await audit('regressions/table-style-audit/table-fill-matrix-and-fonts.pptx',2,tables([
  [0,0,'ppt/media/theme-table-fill.png'],[0,4,'ppt/media/theme-table-fill.png'],[1,0,'#DDE9F3'],[2,3,'#F6DCAB']]));
await audit('regressions/table-style-audit/table-regions-and-fill-cases.pptx',1,tables([[0,4,'ltUpDiag']]));
await audit('regressions/table-styles/pptx-76-rtl-table-style-layers.pptx',1,tables([[1,3,'diagCross']]));

function charts({doc,slide,colors}) {
  const shape = slide.elements.find(e=>e.type==='chart');
  const items = inspect(doc,{scope:'layout',page:2,shapeId:shape.id,detail:true,limit:100}).charts[0].items;
  const xy=item=>[item.polygon[0],item.polygon[2]];
  const [a,b]=xy(items.find(item=>item.kind==='plot'));
  const [bars,line]=shape.plots;
  assert.deepEqual([bars.type,line.type],['bar','line']);
  assert.equal(shape.title,'Readings by station');
  assert(items.some(item=>item.kind==='title'));
  assert.equal(items.some(item=>item.kind==='legend'),Boolean(shape.legend));
  assert.deepEqual(items.filter(item=>item.kind==='series').map(item=>item.seriesIndex),[0,1,9]);
  assert.deepEqual(bars.series.map(s=>s.values),[[42,38,50],[40,35,46]]);
  assert.deepEqual(line.series[0].values,[20,42,62,85]);
  assert.deepEqual(bars.series[0].categories,['North Pier','Outer Bay','Tide Beacon']);
  assert.deepEqual(line.series[0].categories,['P1','P2','P3','P4']);
  const axes=shape.axes.filter(axis=>axis.type==='value');
  assert.deepEqual(axes.map(({minimum,maximum})=>[minimum,maximum]),[[0,75],[10,100]]);
  const points=[];
  for(const plot of shape.plots) {
    const value=axes.find(axis=>plot.axisIds.includes(axis.id));
    assert(value);
    for (const [i] of plot.series[0].values.entries()) {
      const group=[];
      for(const series of plot.series) {
        const item=items.find(x=>x.kind==='point'&&x.seriesIndex===series.index&&x.pointIndex===i);
        const [start,end]=xy(item),cx=(start.x+end.x)/2,cy=(start.y+end.y)/2;
        const expectedY=b.y-(b.y-a.y)*(series.values[i]-value.minimum)/(value.maximum-value.minimum);
        assert.ok(Math.abs((plot===bars?start.y:cy)-expectedY)<2);
        const ink=colors({x:cx-19050,y:cy-19050,width:38100,height:38100},0)[0][0];
        assert.notEqual(ink,'#FFFFFF');
        points.push({series:series.index,i,value:series.values[i],axis:value.id,cx,cy:plot===bars?start.y:cy,ink});
        group.push(cx);
      }
      assert(Math.abs(group.reduce((n,v)=>n+v,0)/group.length-a.x-(i+.5)*(b.x-a.x)/plot.series[0].values.length)<2);
    }
  }
  assert.equal(new Set(points.map(p=>p.ink)).size,3);
  return {code:'CH-07',shape:shape.id,title:shape.title,legend:shape.legend??false,points,axes,plots:shape.plots.map(p=>({
    type:p.type,axes:p.axisIds,series:p.series.map(s=>s.name),labels:p.series[0].categories}))};
}
for(const file of ['comparison-79-chart-source-preserved','pptx-79-chart-compatibility-and-secondary-axis',
  'regressions/relationship-witnesses/pptx-relationships-transitional-chart-style-2011'])await audit(file+'.pptx',2,charts);

function diagrams({doc,slide,colors,limitations}) {
  const shape=slide.elements.find(e=>e.diagram), {bounds,diagram}=shape;
  const {nodes,semanticOrder,connections,layout,viewport,drawing,readOnlyReason}=diagram;
  const order=semanticOrder.map(id=>nodes.find(node=>node.id===id));
  const labels=order.map(node=>node.text);
  const hierarchy=layout.id.endsWith('hierarchy1');
  assert.deepEqual(labels,hierarchy?['Canal dispatch','Shift lead','Intake','Flow check','Gauge log','Gauge audit','Spillway','']:
    ['Intake check','Gate review','Dispatch']);
  assert.equal(connections.length,hierarchy?71:14);
  assert.equal(limitations.includes('diagram:'+shape.id),Boolean(readOnlyReason));
  if(readOnlyReason) {
    assert(!order.some(n=>n.editable));
    assert(!diagram.canInsert&&!diagram.canDelete&&!diagram.canSplit);
    assert.throws(()=>doc.apply({kind:'presentation.setDiagramNodeText',slideId:slide.id,shapeId:shape.id,
      nodeId:order[0].id,text:'Readonly edit rejected'}),/read-only/);
  }
  const visible=[];
  if(drawing.length) for(const node of order) {
    const ids=connections.filter(c=>c.type==='presOf'&&c.sourceId===node.id).map(c=>c.destinationId);
    const item=drawing.find(c=>ids.includes(c.diagramModelId));
    assert(item);
    assert.equal(item.text,node.text);
    if(!readOnlyReason) assert(node.editable&&node.drawingIds.includes(item.diagramModelId));
    if(!node.text) continue;
    const b=item.bounds;
    const rect={x:bounds.x+bounds.width*(b.x-viewport.x)/viewport.width,y:bounds.y+bounds.height*(b.y-viewport.y)/viewport.height,
      width:bounds.width*b.width/viewport.width,height:bounds.height*b.height/viewport.height};
    const palette=colors(rect,3);
    assert(palette.length>8);
    const [primary,pixels]=palette[0];
    assert(hierarchy?Number.parseInt(primary.slice(1,3),16)>220:primary==='#B23E35');
    visible.push({text:node.text,primary,pixels,tones:palette.length});
  }
  return {code:'DG-03',shape:shape.id,layout:layout.id,links:connections.length,labels,visible,readOnlyReason};
}
const picture='comparison-70-composite-geometry-repaired.pptx';
for(const page of [1,2,7]) await audit(picture,page,diagrams);
await audit('regressions/relationship-witnesses/pptx-relationships-strict-drawings.pptx',1,diagrams);
const changed=unzipSync(read(picture));
const part='ppt/diagrams/layout1.xml';
changed[part]=Buffer.from(Buffer.from(changed[part]).toString().replace('urn:microsoft.com/office/officeart/2005/8/layout/hProcess9','urn:test:unsupported-layout'));
await audit('unknown-layout.pptx',1,info=>{
  const result=diagrams(info);
  assert.equal(result.readOnlyReason,'unsupported-diagram-layout');
  assert.equal(result.visible.length,3);
  return result;
},zipSync(changed,{mtime:new Date(2026,0,1)}));
assert.equal(results.pages.length,13);
writeFileSync(join(output,'agent-visuals.json'),JSON.stringify(results,null,2)+'\n');
