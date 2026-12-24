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
// Exercise native DrawingML handles through a live file-tree session. Each
// endpoint receives its own drawing so constrained sibling axes retain their
// original values. Never rewrite the source in the fixture directory.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
const { drawingShapePresets } = await installed('document/dist/drawing/shapePresets.js');
const { drawingShapeHandleAxes,resolveDrawingShapeGeometry } = await installed('document/dist/drawing/shape-geometry-core.js');
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';

export const guides=['docx-92-basin-shape-guides.docx'];
const width=2032000,height=914400;
const chart=Object.entries(drawingShapePresets).flatMap(([preset,definition])=>
  definition.handles.flatMap((_,handle)=>drawingShapeHandleAxes({kind:'preset',preset,adjustments:[]},width,height,handle)
    .map(axis=>({preset,handle,...axis}))));
const slices=Array.from({length:Math.ceil(chart.length/24)},(_,i)=>chart.slice(i*24,(i+1)*24));
const selected=process.env.MOKREW_DOCX_PRESET_SLICE;
const batches=slices.map((axes,i)=>({axes,number:i+1,name:'docx-shape-limits-'+String(i+1).padStart(2,'0')+'.docx'}))
  .filter(({number})=>!selected || selected.split(',').map(Number).includes(number));
const shape=id=>'.document-body .office-page [data-word-native-shape="'+id+'"]';
const sha=value=>createHash('sha256').update(JSON.stringify(value)).digest('hex');
const clean=value=>JSON.parse(JSON.stringify(value));
function gallery(xml,figures){
  const paragraph=xml.match(/<w:p w14:paraId="00009202">[\s\S]*?<\/w:p>/u)?.[0];
  assert.ok(paragraph);
  const copies=figures.map(({preset,id,start},index)=>paragraph
    .replace('00009202',(0x31000000+index).toString(16).toUpperCase())
    .replace('id="920"','id="'+id+'"')
    .replace('prst="rightArrow"','prst="'+preset+'"')
    .replace(/cx="\d+" cy="\d+"/gu,'cx="'+width+'" cy="'+height+'"')
    .replace(/<a:avLst>[\s\S]*?<\/a:avLst>/u,'<a:avLst>'+Object.entries(start??{}).map(([key,value])=>
      '<a:gd name="'+key+'" fmla="val '+value+'"/>').join('')+'</a:avLst>'));
  return xml.replace(paragraph,copies.join(''));
}
function driver(c){
  return pictures({...c,evaluate:expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ? 'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr)});
}
export function prepareAxisCopies(project){
  assert.equal(chart.length,287);
  assert.equal(new Set(chart.map(v=>v.preset)).size,120);
  assert.ok(batches.length);
  for(const {name} of batches)copyFileSync(join(project,guides[0]),join(project,name));
}
async function drawing(t,id){
  const {item}=await t.read({scope:'drawings',id});
  assert.equal(item.drawingKind,'shape');
  return item.geometryDetail;
}
async function verifyDrawing(c,t,figures,label){
  const rows=[];
  const painted=()=>c.evaluate(`Object.fromEntries([...document.querySelectorAll('.document-body .office-page [data-word-native-shape]')]
    .map(n=>[n.dataset.wordNativeShape,[...n.querySelectorAll('svg.word-native-shape-outline > path')].map(p=>p.getAttribute('d'))]))`);
  for(const {id,preset} of figures){
    const model=await drawing(t,id);
    assert.equal(model.preset,preset);
    assert.deepEqual(model.view,{width,height});

    for(const p of model.paths)assert.ok(p.d && !/NaN|undefined|Infinity/u.test(p.d));
    rows.push(model);
  }
  await c.until(async()=>{
    const rendered=await painted();
    return figures.every(({id},i)=>JSON.stringify(rendered[id])===JSON.stringify(rows[i].paths.map(p=>p.d)));
  },'paint current revision of every path '+label);
  return rows;
}
async function roundtrip(c,t,d,file,figures,key,apply,verify){
  const events=[];
  const stage=async label=>{
    await d.idle();
    const {cursor,revision,dirty}=await d.status();
    const rows=await verifyDrawing(c,t,figures,label);
    const paint=key==='components'?await Promise.all(figures.map(async({id})=>{
      const {item}=await t.read({scope:'drawings',id});
      return {stroke:item.stroke,width:item.strokeWidth};
    })):undefined;
    if (paint && events.length){
      const old=label==='撤销';
      if (!old) for(const p of paint)assert.deepEqual(p,{stroke:'#247135',width:38100});
      if (old || events.length>1)assert.deepEqual(paint,events[old?0:1].paint);
      else assert.notDeepEqual(paint,events[0].paint);
    }
    events.push({label,cursor,revision,dirty,paint,hashes:rows.map(sha)});
    t.report(key,{figures,events});
    return rows;
  };
  const original=readFileSync(file);
  const before=await stage('source');
  const cursor=(await d.status()).cursor;
  const wait=n=>c.until(async()=>(await d.status()).cursor===cursor+n,'one geometry transaction');
  await c.shot(key+'-before');
  await apply(before);
  await wait(1);
  const changed=await stage('adjusted');
  await verify(before,changed);
  await c.shot(key+'-adjusted');
  for(const [label,value,inc] of [['撤销',before,0],['重做',changed,1]]){
    await d.history(label);await wait(inc);
    assert.deepEqual((await stage(label)).map(sha),value.map(sha));
    assert.ok(original.equals(readFileSync(file)));
  }
  await t.reopen();
  assert.deepEqual((await stage('reopened')).map(sha),changed.map(sha));
  await c.shot(key+'-reopened');
}
export async function checkPresetAxes(c){
  const d=driver(c);
  for(const {axes,name,number} of batches){
    const key='limits-'+String(number).padStart(2,'0');
    const t=probe(c,name);
    const figures=axes.flatMap((axis,i)=>['min','max'].map((side,k)=>({
      ...axis,id:String(3000+2*i+k),side,
      start:axis[side]===Math.max(axis.min,Math.min(axis.max,axis.current))?{[axis.name]:Math.floor((axis.min+axis.max)/2)}:{},
    })));
    t.prepare(xml=>gallery(xml,figures));
    await t.open();
    await roundtrip(c,t,d,join(c.project,name),figures,key,async originals=>{
      const commands=figures.map(({id,name,handle,side,...axis},index)=>{
        const source=originals[index];
        const parameter=drawingShapeHandleAxes(source,width,height,handle).find(a=>a.name===name);
        assert.equal(parameter[side],axis[side]);
        return {kind:'word.setImageProperties',drawingId:id,shapeAdjustment:{handle,values:{[name]:axis[side]}}};
      });
      await t.edit({kind:'document.batch',commands});
    },(before,after)=>{
      const proof=figures.map(({preset,name,handle,side,...axis},index)=>{
        const prior=before[index],actual=after[index],value=axis[side];
        const want=resolveDrawingShapeGeometry({kind:'preset',preset,adjustments:[{name,formula:'val '+value}]},width,height);
        assert.deepEqual(actual,clean(want),preset+' '+name+' '+side);
        const parameter=drawingShapeHandleAxes(actual,width,height,handle).find(a=>a.name===name);
        assert.equal(parameter.current,value);
        assert.notDeepEqual(actual.paths,prior.paths);
        assert.notDeepEqual(actual.handles,prior.handles);
        return {preset,name,handle,side,value,changed:['handles','paths','textBounds','connections'].filter(k=>
          JSON.stringify(prior[k])!==JSON.stringify(actual[k])),paths:actual.paths.map(p=>p.d),handles:actual.handles,
          text:actual.textBounds,connections:actual.connections};
      });
      t.report(key+'-proof',proof);
    });
    c.passed('shape-handle-'+number);
    if(number!==batches.at(-1).number)await c.toggleMax(false);
  }
}

export async function checkVerticalArrows(c){
  const d=driver(c),name=guides[0],t=probe(c,name);
  const figures=['upArrow','upDownArrow'].map((preset,index)=>({
    id:String(3200+index),preset,start:{adj1:50000,adj2:32000},
  }));
  t.prepare(xml=>gallery(xml,figures));
  await t.open();
  for(const [i,{id,preset}] of figures.entries()){
    const selector=shape(id),key='arrows-'+preset;
    if(i && await d.node('button.document-mode[aria-label="编辑"]','!!n'))await d.click('button.document-mode[aria-label="编辑"]');
    await d.node(selector,'n.scrollIntoView({block:"center",behavior:"instant"})');
    await d.click(selector);
    const grip=selector+'[data-selected] [data-word-shape-adjustment="'+i+'"]';
    await d.observe(grip);
    await roundtrip(c,t,d,join(c.project,name),figures,key,()=>d.drag(grip,i?0:18,i?12:0),async (before,after)=>{
      assert.deepEqual(after[1-i],before[1-i]);
      assert.equal(after[i].preset,preset);
      assert.equal(after[i].handles.length,2);
      assert.notDeepEqual(after[i].paths,before[i].paths);
      assert.notDeepEqual(after[i].adjustments[i],before[i].adjustments[i]);
      assert.deepEqual(after[i].adjustments[1-i],before[i].adjustments[1-i]);
      t.report(key+'-proof',{before:before[i],after:after[i]});
    });
    copyFileSync(join(c.project,name),join(c.savedChecklistSamples,key+'.docx'));
  }
  c.passed('GD-01');
}

async function geometryHits(c,d,t,figures,tag,zoom){
  const slider='.word-zoom-controls input[data-zoom]';
  await c.valueOf(slider,zoom+'%');
  const results={};
  for(const {id,preset} of figures){
    const selector=shape(id);
    await d.node(selector,'n.scrollIntoView({block:"center",inline:"center",behavior:"instant"})');
    await c.until(()=>d.node(selector,`(() => {
      const page=n.closest('.office-page');
      return Math.abs(page.getBoundingClientRect().width/page.offsetWidth-${zoom/100})<.01;
    })()`),'geometry zoom '+zoom);
    await d.idle();
    const sample=await d.node(selector,`(() => {
      const paths=[...n.querySelectorAll('svg.word-native-shape-outline > path')];
      const matrix=paths[0].getScreenCTM();
      const at=(x,y)=>{
        const local=new DOMPoint(x*${width},y*${height}),screen=local.matrixTransform(matrix);
        return {x,y,hit:paths.indexOf(document.elementFromPoint(screen.x,screen.y)),
          fill:paths.map(p=>p.isPointInFill(local)),stroke:paths.map(p=>p.isPointInStroke(local))};
      };
      return {paint:paths.map(p=>[getComputedStyle(p).fill,getComputedStyle(p).stroke]),
        center:at(.5,.5),outer:at(.02,.5),holeEdge:at(.1125,.5),opening:at(.5,.25),
        top:at(.5,.1),side:at(.97,.55),overlap:at(.955,.9),curve:at(.5+.5/Math.SQRT2,.5-.5/Math.SQRT2)};
    })()`);
    results[preset]=sample;
    t.report(tag+'-'+zoom,results);
    const ast=await drawing(t,id);
    assert.equal(sample.paint.length,ast.paths.length);
    for(const [i,p] of ast.paths.entries()){
      assert.equal(sample.paint[i][0]==='none',p.fill==='none');
      assert.equal(sample.paint[i][1]==='none',p.stroke===false);
    }
    if(preset==='donut'){
      assert.equal(sample.center.hit,-1);
      assert.equal(sample.outer.hit,0);
      assert.equal(sample.holeEdge.hit,0);
      assert.ok(sample.holeEdge.stroke[0]);
    }else if(preset==='cube'){
      assert.deepEqual([sample.center.hit,sample.side.hit,sample.top.hit],[0,1,2]);
      assert.equal(new Set(sample.paint.slice(0,3).map(p=>p[0])).size,3);
    }else if(preset==='foldedCorner'){
      assert.ok(sample.overlap.fill[0] && sample.overlap.fill[1]);
      assert.equal(sample.overlap.hit,1);
      assert.notEqual(sample.paint[0][0],sample.paint[1][0]);
    }else if(preset==='arc'){
      assert.ok(!sample.opening.stroke[1]);
      assert.ok(sample.curve.stroke[1]);
      assert.equal(sample.curve.hit,1);
    }else{
      assert.equal(sample.center.hit,0);
      assert.equal(sample.top.hit,1);
      assert.notEqual(sample.paint[0][0],sample.paint[1][0]);
    }
    await c.shot(tag+'-'+zoom+'-'+preset);
  }
}
export async function checkCompositePaths(c){
  const d=driver(c),name=guides[0],t=probe(c,name);
  const figures=['donut','cube','arc','can','foldedCorner'].map((preset,index)=>({id:String(3300+index),preset}));
  t.prepare(xml=>gallery(xml,figures));
  await t.open();
  await geometryHits(c,d,t,figures,'source',100);
  await geometryHits(c,d,t,figures,'scaled',160);
  await roundtrip(c,t,d,join(c.project,name),figures,'components',()=>t.edit({kind:'document.batch',
    commands:figures.map(({id})=>({kind:'word.setImageProperties',drawingId:id,shapeOutline:{width:3,color:'#247135'}}))
  }),async(before,after)=>{
    assert.deepEqual(after,before);
    await geometryHits(c,d,t,figures,'edited',125);
    for(const {id} of figures)assert.equal((await t.read({scope:'drawings',id})).item.stroke,'#247135');
  });
  const edit='button.document-mode[aria-label="编辑"]';
  if(await d.node(edit,'!!n'))await d.click(edit);
  await geometryHits(c,d,t,figures,'reopened',160);
  c.passed('GE-01');
}
