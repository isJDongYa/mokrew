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
import { treeLock } from '../document-check.mjs';
// Uses the built PDF AST for all reads. Raw bytes check object file offsets and identity only.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { parse, read, save, sample, engine, compile, sha } from './support/runtime.mjs';
const build=sha(readFileSync(treeLock));
const {pdfContentCacheUsage}=await engine('document/pdfDocumentContentAst');
const {readPdfAstContentStream}=await engine('document/pdfDocumentAst');
const observe=(name,inspect)=>{
  const bytes=sample(name),original=sha(bytes);
  const ast=parse(bytes);
  const get=selector=>read(ast,selector,{readOnly:true});
  const result=inspect(ast,get,bytes);
  assert.equal(ast.revision,0);
  assert.equal(sha(compile(ast)),original);
  assert.equal(sha(sample(name)),original);
  return {build,name,original,...result};
};
save('hybrid',observe('pdf-37-hybrid-reference-and-filter-pipeline.pdf',(ast,get,raw)=>{
  const revisions=ast.model.xref.revisions.map(r=>({start:r.startOffset,sections:r.sections.map(s=>s.kind)}));
  assert.deepEqual(revisions,[{start:2256,sections:['table','stream']},{start:1343,sections:['table']}]);
  const entries=[7,25,26,21].map(objectNumber=>{
    const object=get({scope:'object',objectNumber});
    const entry=ast.model.xref.entries.get(objectNumber+' 0');
    const node=ast.objectNodes.get(objectNumber+' 0');
    assert.equal(node.meta.nodeId,object.nodeId);
    assert.deepEqual(object.source,node.meta.sourceAnchor);
    assert.equal(entry.source.sectionStartOffset,node.source.sectionStartOffset);
    assert.equal(entry.source.sectionKind,node.source.sectionKind);
    if(objectNumber===21){
      assert.equal(entry.kind,'compressed');
      assert.equal(entry.objectStreamNumber,25);assert.equal(entry.objectStreamIndex,0);
      assert.equal(object.source.containerId,'pdf:object:25:0');
      assert.ok(!('offset' in entry)&&!('offset' in node.source));
      assert.equal(node.value.entries.BaseFont.value,'Helvetica');
      const end=raw.indexOf('%%EOF',revisions[1].start)+6;
      const prior=parse(raw.subarray(0,end));
      assert.equal(prior.model.xref.revisions.length,1);
      assert.equal(prior.objectNodes.get('21 0').value.entries.BaseFont.value,'Courier');
    }else{
      assert.equal(entry.kind,'in-use');
      assert.ok(raw.subarray(entry.offset,entry.offset+12).toString('latin1').startsWith(objectNumber+' 0 obj'));
      assert.equal(entry.offset,node.source.offset);
    }
    return {object,entry,source:node.source};
  });
  assert.deepEqual(entries.map(x=>x.entry.source.sectionKind),['table','table','stream','stream']);
  return {revisions,entries,priorFont:'Courier'};
}));
save('sparse',observe('arch07-input-1e6efd8c37eb.pdf',(ast,get,bytes)=>{
  assert.equal(ast.pages.length,720);
  const stats=()=>pdfContentCacheUsage(ast.model),usage=[stats()];
  const encoded=()=>ast.pages.map(p=>{
    const reference=p.dict.entries.Contents;
    const stream=ast.model.resolve(reference);
    return {ref:reference.objectNumber,digest:sha(stream.data)};
  });
  const hashes=encoded();
  assert.equal(new Set(hashes.map(v=>v.ref)).size,720);
  const pages=[1,720].map(page=>{
    const info=get({scope:'page',page});
    assert.equal(info.streams.length,1);
    const {objectNumber}=info.streams[0];
    assert.equal(objectNumber,hashes[page-1].ref);
    const nodes=[];
    let part;
    do{
      part=get({scope:'content-stream',objectNumber,page,offset:nodes.length,limit:100});
      assert.ok(!part.opaque&&part.nodes.length>0);
      nodes.push(...part.nodes);
    }while(!part.complete);
    const program=readPdfAstContentStream(ast,info.streams[0]);
    assert.equal(nodes.length,part.total);assert.equal(nodes.length,program.nodes.length);
    for(const [i,node] of nodes.entries()){
      assert.equal(node.index,i);assert.equal(node.nodeId,program.nodes[i].nodeId);
      assert.equal(node.operator,program.nodes[i].operator);
      assert.deepEqual(node.sourceSpan,program.nodes[i].sourceSpan);
      assert.ok(Array.isArray(node.operands));
      assert.ok(node.sourceSpan.start<node.sourceSpan.end);
    }
    assert.deepEqual(nodes[12].operands,['PAGE '+String(page).padStart(4,'0')+'   A417']);
    usage.push(stats());
    return {page,objectNumber,nodes};
  });
  assert.equal(sha(compile(ast)),sha(bytes));
  assert.deepEqual(encoded(),hashes);
  usage.push(stats());
  assert.deepEqual(usage.map(v=>v.entries),[0,1,2,2]);
  assert.ok(usage.every(v=>v.evicted===0&&v.editedStreams===0));
  return {usage,hashes,pages};
}));
save('calls',observe('pdf-core-mokrew-k132-nested-shared-20261214-4b9f.pdf',(ast,get)=>{
  const all=get({scope:'objects',lastPage:2}).items.filter(v=>v.type==='image');
  const nested=all.filter(v=>v.item.formPath);
  assert.deepEqual(nested.map(v=>v.page),[1,1,2]);
  assert.equal(new Set(nested.map(x=>x.occurrenceId)).size,3);
  const addresses=nested.map(({occurrenceId,page,item:{formPath:{calls,leaf}},rect})=>{
    const chain=[];
    const sources=[ast.pages[page-1].resources,ast.objectNodes.get('9 0').value.dict.entries.Resources,
      ast.objectNodes.get('10 0').value.dict.entries.Resources];
    for(const [i,op] of [...calls,leaf].entries()){
      const source=ast.model.resolve(sources[i]);
      const xobjects=ast.model.resolve(source.entries.XObject);
      const name=op.formName??op.imageName;
      const ref=xobjects.entries[name];
      assert.equal(ref.objectNumber,op.formObjectNumber??op.imageObjectNumber);
      const content=get({scope:'content-stream',objectNumber:op.streamObjectNumber,offset:op.operatorIndex,limit:1});
      const [node]=content.nodes;
      assert.equal(node.nodeId,op.nodeId);assert.equal(node.operator,'Do');
      chain.push({source:op.streamObjectNumber,scope:i===0?'page:'+page:'form:'+op.streamObjectNumber,name,ref,node});
    }
    assert.deepEqual(chain.map(c=>c.ref.objectNumber),[9,10,7]);
    return {occurrenceId,page,calls,leaf,rect,chain};
  });
  assert.equal(new Set(addresses.map(a=>a.leaf.nodeId)).size,1);
  assert.equal(new Set(addresses.map(a=>a.calls[0].nodeId)).size,3);
  return {addresses,control:all.find(v=>!v.item.formPath).occurrenceId};
}));
console.log('Verified hybrid sources, 720 page stream identities and three nested invocations.');
