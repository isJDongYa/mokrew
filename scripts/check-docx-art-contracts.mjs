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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {installed} from './document-check.mjs';
import {clean,select,setup,xmlPart,open,source} from './docx-session-command.mjs';

const all=w=>w.blocks.flatMap(b=>b.runs??[]).map(r=>r.image).filter(d=>d?.diagram||d?.ink);
const view=d=>clean({id:d.drawingId,width:d.width,height:d.height,
  ink:d.ink?{partPath:d.ink.partPath,brushes:d.ink.brushes,contexts:d.ink.contexts,traces:d.ink.traces}:undefined,
  diagram:d.diagram?{model:d.diagram.nodes.map(n=>[n.id,n.type,n.text]),edges:d.diagram.connections,
    hierarchy:d.diagram.hierarchy,cache:d.diagram.cachedDrawing.map(c=>[c.modelId,c.label?.text,c.x,c.y,c.width,c.height,c.vectorPaths?.length??0])}:undefined});
const read=async({w,ui,query})=>{
  const visible=all(w).map(view);
  assert.deepEqual(all(ui).map(view),visible);
  const agent=[];
  for(const row of (await query('drawings',{limit:50})).items){
    const item=(await query('drawings',{id:row.id})).item;
    if(!item.diagram&&!item.ink)continue;
    assert.ok(item.operations.includes(item.ink?'word.updateInk':'word.updateDiagram'));
    agent.push(view(item));
  }
  assert.deepEqual(agent,visible);
  return agent;
};
const key='native-ink';
const ink={kind:'word.insertInk',width:170,height:92,brush:{tip:'ellipse',color:'#285686',width:3,height:3},
  traces:[{id:'brush1',points:[{x:0,y:3,pressure:0},{x:32,y:14,pressure:.25},{x:64,y:82,pressure:.75}]},
    {id:'right',brush:{tip:'rectangle',color:'#913B42',width:6,height:4},points:[{x:78,y:68,pressure:1},{x:144,y:4,pressure:.5}]}]};
const part='customXml/itemInk1.xml';
const inkParts=[part,'[Content_Types].xml','word/_rels/document.xml.rels','word/document.xml'];
const inkFixture=source=>{
  const s=open('drawing.docx',source);let zip;
  try{setup(s,ink);zip=unzipSync(s.serialize())}finally{s.close()}
  const main='word/document.xml';
  zip[main]=strToU8(strFromU8(zip[main]).replace(/<w:drawing>.*?<\/w:drawing>/su,inner=>'<mc:AlternateContent><mc:Choice Requires="w14">'+inner+
    '</mc:Choice><mc:Fallback><w:t>Ink drawing fallback</w:t></mc:Fallback></mc:AlternateContent>'));
  return zipSync(zip);
};
select(key,'D139','two-pens',()=>({read,archive:true,parts:inkParts,command:ink,
  invalid:[{...ink,traces:[ink.traces[0],ink.traces[0]]},{...ink,traces:[{points:[{x:1,y:1,pressure:1.1}]}]},
    {...ink,traces:[{points:[{x:1.1e9,y:0}]}]},{...ink,traces:[{points:[]}]}],
  verify(a,b){
    assert.equal(a.value.length,0);
    const [d]=b.value;assert.deepEqual([d.width,d.height],[170,92]);assert.equal(d.ink.partPath,part);
    assert.deepEqual(d.ink.traces.map(p=>p.points),ink.traces.map(p=>p.points));
    assert.deepEqual(d.ink.brushes.map(p=>[p.color.toLowerCase(),p.width,p.height]),[['#285686',3,3],['#913b42',6,4]]);
    assert.equal(d.ink.traces[1].brushRef,'#'+d.ink.brushes[1].id);
    return d;
  },inspect(bytes){
    const xml=xmlPart(bytes,part),ids=[...xml.matchAll(/xml:id="([^"]+)"/gu)].map(m=>m[1]);
    assert.equal(ids.length,new Set(ids).size);assert.match(xml,/<channel name="F" type="decimal" min="0" max="1"/u);
    return {ids};
  },
}));
select(key,'D139','one-pen',()=>{
  const command={kind:'word.updateInk',drawingId:'1',traceId:'right',points:[{x:78,y:68,pressure:.8},{x:114,y:12,pressure:.4},{x:126,y:6,pressure:.1}]};
  return {read,archive:true,command,parts:[part],invalid:[{...command,traceId:'missing'},{...command,brush:ink.brush},
      {...command,points:[{x:2,y:1,pressure:-.01}]}],
    verify(a,b){
      const before=a.value[0].ink,after=b.value[0].ink;
      assert.deepEqual(before.traces[0],after.traces[0]);assert.deepEqual(before.brushes,after.brushes);
      assert.equal(after.traces[1].brushRef,before.traces[1].brushRef);assert.deepEqual(after.traces[1].points,command.points);
      assert.deepEqual([b.value[0].width,b.value[0].height],[a.value[0].width,a.value[0].height]);return after;
    },inspect(bytes,input){
      const main='word/document.xml',xml=xmlPart(bytes,main);
      assert.equal(xml,xmlPart(input,main));assert.match(xml,/<mc:Fallback><w:t>Ink drawing fallback<\/w:t><\/mc:Fallback>/u);
      const rest=b=>xmlPart(b,part).replace(/(<trace xml:id="right"[^>]*>)[^<]*/u,'$1');
      assert.equal(rest(bytes),rest(input));return {changed:'right',fallback:'unchanged'};
    }};
},inkFixture);
test('D139 only authorizes the active native ink edit and preserves fallback dependencies',async()=>{
  const file='docx-93-survey-presentation-and-ink.docx';
  const data=inkFixture(readFileSync(join(source,file)));
  const command={kind:'word.updateInk',drawingId:'1',traceId:'right',points:[{x:3,y:6,pressure:.5}]};
  const {assertTextMarkup}=await installed('growth.document.docx/dist/engine/docxRuntime/ast/textPreservation.js');
  const {compileDocxArchive}=await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
  const {readOoxmlArchive}=await installed('document/dist/opc/opc/package.js');
  const sourceEntries=readOoxmlArchive(data),loss={code:'docx-text-extension-loss',part};
  const s=open(file,data);
  try{
    setup(s,command);
    const saved=s.serialize(),ast=s.ast();
    assert.equal(xmlPart(saved,'word/document.xml'),xmlPart(data,'word/document.xml'));
    assert.notEqual(xmlPart(saved,part),xmlPart(data,part));
    assert.equal(xmlPart(compileDocxArchive(ast,sourceEntries,'full'),part),xmlPart(saved,part));
    const forged={...ast,xmlParts:ast.xmlParts.map(item=>item.path===part?structuredClone(item):item)};
    assert.throws(()=>assertTextMarkup(forged,ast.container,sourceEntries),loss);
    assert.equal(s.undo(),true);
    assert.deepEqual(Buffer.from(s.serialize()),Buffer.from(data));
    assert.equal(s.redo(),true);
    assert.deepEqual(Buffer.from(s.serialize()),Buffer.from(saved));
  }finally{s.close()}
  const input=unzipSync(data),main='word/document.xml',xml=strFromU8(input[main]);
  const id=/<w14:contentPart[^>]* r:id="([^"]+)"/u.exec(xml)?.[1];
  assert.ok(id);
  input[main]=strToU8(xml.replace('<w:t>Ink drawing fallback','<w:t r:id="'+id+'">Ink drawing fallback'));
  const shared=zipSync(input),protectedSession=open(file,shared);
  try{
    assert.throws(()=>protectedSession.apply(command),loss);
    assert.deepEqual(Buffer.from(protectedSession.serialize()),Buffer.from(shared));
  }finally{protectedSession.close()}
});

const root='word/diagrams/',parts=[root+'data1.xml',root+'drawing1.xml'];
const graph=(doc,label,prepare)=>select('native-diagram',doc,label,(s,w)=>({read,archive:true,parts,...prepare(s,w)}));
const getDiagram=w=>all(w)[0].diagram;
const node=(d,text)=>d.nodes.find(p=>p.type==='node'&&p.text===text);
const paint=(d,id)=>d.cachedDrawing.find(p=>p.modelId===d.connections.find(c=>c.sourceId===id&&c.type==='presentation-of')?.destinationId);
const parent=(d,id)=>d.connections.find(c=>c.destinationId===id&&c.type==='parent-of');
graph('D088','label',(_s,w)=>{
  const d=getDiagram(w),id=node(d,'Gate review').id;
  const command={kind:'word.updateDiagram',drawingId:'1',nodes:[{id,text:'Certified at gate'}]};
  return {command,invalid:[{...command,nodes:[{id:'none',text:'stale'}]},{...command,nodes:[...command.nodes,...command.nodes]}],
    verify(a,b){
      const d=getDiagram(b.w);
      assert.equal(node(d,'Certified at gate').id,id);assert.equal(paint(d,id).label.text,'Certified at gate');
      assert.equal(paint(d,id).modelId,paint(getDiagram(a.w),id).modelId);
      assert.deepEqual(d.connections,getDiagram(a.w).connections);
      for(const t of ['Intake check','Dispatch'])assert.deepEqual(paint(d,node(d,t).id),paint(getDiagram(a.w),node(d,t).id));
      return {id,cache:paint(d,id).modelId,label:paint(d,id).label.text};
    }};
});
graph('D088','duplicate',()=>({command:{kind:'word.insertDiagramNode',drawingId:'1',text:'Gate review'},
  invalid:[{kind:'word.insertDiagramNode',drawingId:'nonexistent',text:'Gate review'}],verify(a,b){
    const d=getDiagram(b.w),prior=getDiagram(a.w),existing=node(prior,'Gate review');
    const matches=d.nodes.filter(n=>n.type==='node'&&n.text==='Gate review'),fresh=matches.find(n=>n.id!==existing.id);
    assert.equal(matches.length,2);assert.ok(fresh&& !prior.nodes.some(n=>n.id===fresh.id));
    assert.notEqual(paint(d,existing.id).modelId,paint(d,fresh.id).modelId);
    const edge=parent(d,fresh.id);
    assert.deepEqual([edge.sourceId,edge.sourceOrder],[d.nodes.find(n=>n.type==='document').id,3]);
    assert.equal(edge.sourceId,parent(d,existing.id).sourceId);assert.equal(parent(d,existing.id).sourceOrder,1);
    assert.equal(paint(d,fresh.id).label.text,'Gate review');
    return {names:matches.map(n=>n.text),order:[parent(d,existing.id).sourceOrder,edge.sourceOrder],newIds:true,sameParent:true};
  }}));
const byTitle=(d,title)=>d.hierarchy.find(p=>p.title===title);
for(const promote of [true,false])graph('D140',promote?'up':'down',(s,w)=>{
  const original=getDiagram(w),nodeId=byTitle(original,'Gauge log').id;
  const up={kind:'word.changeDiagramLevel',drawingId:all(w)[0].drawingId,nodeId,direction:'promote'};
  if(!promote)setup(s,up);
  const command={...up,direction:promote?'promote':'demote'};
  return {command,invalid:[{...up,nodeId:byTitle(original,'Canal dispatch').id},{...up,direction:'self'},
    {...up,direction:'demote',nodeId:byTitle(original,'Intake').id}],
    verify(a,b){
      const d=getDiagram(b.w),before=getDiagram(a.w),order=promote?['Intake','Gauge log','Spillway']:['Flow check','Gauge log'];
      const moving=byTitle(d,'Gauge log'),child=byTitle(d,'Gauge audit'),to=byTitle(d,promote?'Shift lead':'Intake');
      assert.deepEqual([moving.id,moving.parentId,moving.depth,child.parentId,child.depth],[nodeId,to.id,to.depth+1,nodeId,to.depth+2]);
      assert.deepEqual(d.hierarchy.map(n=>n.id).sort(),before.hierarchy.map(n=>n.id).sort());
      const ids=order.map(t=>byTitle(d,t).id);
      for(const [i,id] of ids.entries())assert.deepEqual([parent(d,id).sourceId,parent(d,id).sourceOrder],[to.id,i]);
      for(const n of d.hierarchy){
        const path=new Set();let p=n;
        while(p){assert.ok(!path.has(p.id));path.add(p.id);p=d.hierarchy.find(x=>x.id===p.parentId)}
      }
      assert.equal(d.cachedDrawing.filter(p=>p.vectorPaths?.length).length,7);return {order,depth:moving.depth,child:child.depth,nodes:d.hierarchy.length,paths:7};
    }};
});

// A damaged source may already contain a self edge. Reparenting must stop
// without a partial rewrite of the cache. A body edit remains independent.
const makeCycle=source=>{
  const s=open('self.docx',source);let id,parentId;
  try{
    const d=getDiagram(s.ast().word),n=byTitle(d,'Gauge log');id=n.id;parentId=n.parentId;
  }finally{s.close()}
  const zip=unzipSync(source),xml=strFromU8(zip[parts[0]]);
  const result=xml.replaceAll('srcId="'+parentId+'" destId="'+id+'"','srcId="'+id+'" destId="'+id+'"');
  assert.notEqual(result,xml);
  zip[parts[0]]=strToU8(result);return zipSync(zip);
};
select('native-diagram','D140','cycle',(_s,w)=>{
  const d=getDiagram(w),n=node(d,'Gauge log'),para=w.blocks.find(p=>p.type==='paragraph'&&p.text?.length);
  const level={kind:'word.changeDiagramLevel',drawingId:all(w)[0].drawingId,nodeId:n.id};
  assert.equal(parent(d,n.id).sourceId,n.id);
  return {archive:true,command:{kind:'word.setParagraph',paragraphId:para.id,runs:[{text:'Body retained independently'}]},
    invalid:[{...level,direction:'promote'},{...level,direction:'demote'}],
    read:async ctx=>({diagram:await read(ctx),body:(await ctx.query('body',{limit:30})).items.map(p=>p.preview)}),
    verify(a,b){assert.deepEqual(b.value.diagram,a.value.diagram);assert.ok(b.value.body.includes('Body retained independently'));
      return {self:n.id,cacheUnchanged:true}}};
},makeCycle);
