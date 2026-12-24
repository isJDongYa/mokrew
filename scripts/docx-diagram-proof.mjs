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

// MS-ODRAWXML §2.10, original tests of the diagram shape tree. The base
// Word schema validator has no root for this extension part.
const ns='http://schemas.microsoft.com/office/drawing/2008/diagram';
export function checkDiagramTree(tree,diagram){
  const children=node=>node.children.filter(n=>n.kind==='element');
  const attr=(node,name)=>node.attributes.find(a=>!a.name.namespaceUri&&a.name.localName===name)?.value;
  const cached=diagram.cachedDrawing,shapes=children(tree).slice(2);
  const names=node=>children(node).map(n=>n.name.localName);
  assert.equal(tree.name.namespaceUri,ns);assert.equal(tree.name.localName,'spTree');
  assert.deepEqual(names(tree).slice(0,2),['nvGrpSpPr','grpSpPr']);
  assert.equal(shapes.length,cached.length);
  const points=new Map(diagram.nodes.map(p=>[p.id,p]));
  const links=new Map(diagram.connections.map(e=>[e.id,e]));
  const visible=new Map(cached.map(shape=>[shape.modelId,shape]));
  assert.equal(points.size,diagram.nodes.length);assert.equal(links.size,diagram.connections.length);
  assert.equal(visible.size,cached.length);
  const hierarchy=diagram.connections.filter(e=>e.type==='presentation-parent-of');
  assert.deepEqual(hierarchy.map(e=>e.sourceOrder).sort((a,b)=>a-b),hierarchy.map((_,i)=>i));
  for(const edge of links.values()){
    assert.ok(points.has(edge.sourceId));assert.ok(points.has(edge.destinationId));
    if(edge.type!=='parent-of')continue;
    const par=points.get(edge.parentTransitionId),sib=points.get(edge.siblingTransitionId);
    assert.deepEqual([par.type,par.connectionId],['parent-transition',edge.id]);
    assert.deepEqual([sib.type,sib.connectionId],['sibling-transition',edge.id]);
  }
  const connectors=new Map();
  for(const item of shapes){
    assert.equal(item.name.namespaceUri,ns);assert.equal(item.name.localName,'sp');
    const id=attr(item,'modelId'),shape=visible.get(id),point=points.get(id);
    assert.ok(point&&shape,id);assert.equal(point.type,'presentation');
    assert.deepEqual(names(item),shape.label?['nvSpPr','spPr','txBody']:['nvSpPr','spPr']);
    assert.ok(children(item).every(n=>n.name.namespaceUri===ns));
    assert.equal(hierarchy.filter(e=>e.destinationId===id).length,1);
    const association=points.get(point.presentationAssociationId);
    assert.ok(association);assert.ok(shape.width>0&&shape.height>0);
    if(shape.label){
      assert.deepEqual([association.type,association.text,association.geometry],['node',shape.label.text,shape.geometry]);
    }else{
      const connection=links.get(association.connectionId);assert.ok(connection);
      assert.equal(association.type,diagram.layoutType==='hierarchy'?'parent-transition':'sibling-transition');
      connectors.set(connection.id,(connectors.get(connection.id)??0)+1);
    }
  }
  const labels=cached.filter(s=>s.label);
  assert.equal(labels.length,diagram.nodes.filter(n=>n.type==='node').length);
  assert.equal(connectors.size,labels.length-1);
  const perConnection=diagram.layoutType==='hierarchy'?3:1;
  assert.ok([...connectors.values()].every(n=>n===perConnection));
  return {labels:labels.length,shapes:shapes.length,connectors:connectors.size,perConnection};
}
