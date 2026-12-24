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
import {open,act,roundtrip,edit,main,nodes,at,attr,tree,sha,record,sample} from './fixture.mjs';
const diagram=ast=>ast.word.blocks.flatMap(b=>b.runs?.map(r=>r.image)??[b]).find(d=>d?.diagram);
const ns='http://schemas.microsoft.com/office/drawing/2008/diagram';
function shape(ast){
 const d=diagram(ast).diagram;
 const links=ast.container.relationshipSets.find(s=>s.sourcePart===main).relationships;
 const rid=attr(at(tree(ast,d.parts.data),'dataModelExt',ns),'relId').value;
 const link=links.find(l=>l.id===rid);
 assert.equal(link.resolvedTarget,d.parts.drawing);
 assert.match(link.type,/\/diagramDrawing$/u);
 const file=tree(ast,d.parts.drawing);
 assert.equal(nodes(file,'drawing',ns).length,1);
 const points=d.nodes.filter(t=>t.type==='node').map(n=>{
   const edges=d.connections.filter(e=>e.type==='presentation-of'&&e.sourceId===n.id);assert.equal(edges.length,1);
   const target=edges[0].destinationId;
   const shown=d.nodes.find(point=>point.id===target);
   assert.equal(shown.presentationAssociationId,n.id);
   const images=d.cachedDrawing.filter(i=>i.modelId===target);assert.equal(images.length,1);
   return [n.id,n.text,target,images[0].label?.text??''];
 });
 return {rid,part:d.parts.drawing,points};
}
const rows=[];
for(const [id,name] of [['D088','docx-55-canal-operation-smartart.docx'],['D140','docx-94-canal-shift-smartart-hierarchy.docx']]){
 const input=sample(name);
 const wrong=edit(input,'word/diagrams/data1.xml',root=>{attr(at(root,'dataModelExt',ns),'relId').value='unmatched'});
 const invalid=open('unlinked.docx',wrong);
 try{
   const d=diagram(invalid.ast()).diagram;assert.equal(d.cachedDrawing,undefined);assert.equal(d.parts.drawing,undefined);
   assert.ok(d.nodes.some(n=>n.type==='node'&&n.text));
 }finally{invalid.close()}
 let before;
 rows.push(roundtrip('diagram-'+id,input,s=>{
   const d=diagram(s.ast());
   before=shape(s.ast());
   const differences=before.points.filter(([,text,,label])=>text!==label);
   assert.deepEqual(differences.map(([,text,,label])=>[text,label]),id==='D088'?[['Gate review','Prior review']]:[]);
   if(id==='D088'){
     act(s,{kind:'word.refreshDiagramDrawing',drawingId:d.drawingId});
     assert.ok(shape(s.ast()).points.every(([,text,,label])=>text===label));
   }
   act(s,{kind:'word.updateDiagram',drawingId:d.drawingId,nodes:[{id:before.points[0][0],text:'Updated intake'}]});
   return {before,wrong:sha(wrong)};
 },ast=>{
   const after=shape(ast);
   assert.equal(after.rid,before.rid);
   assert.deepEqual(after.points,before.points.map(([source,text,shown],i)=>[source,i?text:'Updated intake',shown,i?text:'Updated intake']));
   return after;
 }));
}
record('diagrams',rows);
