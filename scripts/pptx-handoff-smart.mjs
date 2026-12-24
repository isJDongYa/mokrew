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
export const smartCases={
  P110:'pptx-65-smartart-node-placement-and-levels.pptx',
  P112:'pptx-67-smartart-native-layout-palette-style.pptx',
  P117:'pptx-72-native-list-and-picture-to-smartart.pptx',
};
const target=(code,d)=>d.slides[code==='P110'?1:0].elements.find(o=>o.id===(code==='P117'?'71':'31'));
export function observeSmart(code,d){
  const {bounds,diagram,textBody}=target(code,d);
  const pictures=code==='P117'?d.slides[1].elements.map(o=>[o.id,o.resourceId,o.description,o.bounds]):undefined;
  if(!diagram)return {bounds,pictures,source:textBody.paragraphs.map(p=>[p.level,p.text])};
  const {labels,nodes,connections,drawing,parts,appearance,hierarchy}=diagram;
  const refs=new Map(nodes.map((n,i)=>[n.id,i]));
  assert.equal(refs.size,nodes.length);
  const ref=id=>{assert.ok(refs.has(id));return refs.get(id)};
  for(const name of labels)assert.ok(nodes.some(n=>n.text===name)&&drawing.some(o=>o.text===name),name);
  return {bounds,pictures,labels,parts,appearance,
    hierarchy:hierarchy?.map(n=>[n.title,n.depth,n.parentId?hierarchy.find(p=>p.id===n.parentId).title:null]),
    edges:connections.map(o=>[ref(o.sourceId),ref(o.destinationId),o.sourceOrder,o.destinationOrder]),
    cards:drawing.map(o=>[ref(o.diagramModelId),o.text,o.bounds,o.geometry?.preset])};
}
export function registerSmartControls({scenario,at,address}){
  for(const [code,fixture] of Object.entries(smartCases))scenario(code,fixture,deck=>{
    const addr=address(code==='P110'?257:256,code==='P117'?71:31);
    const nodeOp=(title,kind,options)=>d=>at(addr,kind,
      {nodeId:target(code,d).diagram.nodes.find(n=>n.text===title).id,...options});
    const setLayout=()=>at(addr,'setDiagramLayout',{layout:'vertical',direction:'ltr'});
    const actions={
      P110:[
        nodeOp('Gauge log','changeDiagramNodeLevel',{direction:'demote'}),
        nodeOp('Spillway','changeDiagramNodeLevel',{direction:'earlier'}),
        nodeOp('Gauge log','setDiagramNodeText',{text:'Gauge history'})],
      P112:[setLayout,()=>at(addr,'setDiagramPalette',{palette:'cycle135'}),()=>at(addr,'setDiagramPalette',{quickStyle:'raised'})],
      P117:[()=>at(addr,'convertListToDiagram',{}),nodeOp('Compare the morning log','setDiagramNodeText',{text:'Review the morning log'}),setLayout],
    }[code];
    const start=observeSmart(code,deck);
    return {actions,observe(d,n){
      const current=observeSmart(code,d);
      assert.deepEqual(current.bounds,start.bounds);
      if(code==='P110'&&n){
        const order=current.hierarchy.map(o=>o[0]);
        const name=n===3?'Gauge history':'Gauge log';
        assert.deepEqual(current.hierarchy.find(o=>o[0]===name),[name,5,'Flow check']);
        assert.equal(order.indexOf('Spillway')<order.indexOf('Intake'),n>=2);
        assert.deepEqual(current.hierarchy.find(o=>o[0]==='Gauge audit'),['Gauge audit',6,name]);
      }
      if(code==='P112'){
        assert.deepEqual(current.labels,start.labels);assert.deepEqual(current.edges,start.edges);
        assert.equal(current.appearance.layout,n?'vertical':'horizontal');
        assert.equal(current.appearance.palette,n>=2?'cycle135':'accent1');
        if(n===3)assert.equal(current.appearance.quickStyle,'raised');
      }
      if(code==='P117'){
        assert.deepEqual(current.pictures,start.pictures);
        if(n){
          assert.deepEqual(current.labels,start.source.map(([level,label],i)=>{
            assert.equal(level,0);return n>=2&&i===1?'Review the morning log':label;
          }));
          assert.equal(current.appearance.layout,n===3?'vertical':'horizontal');
        }
      }
      return current;
    }};
  });
}
