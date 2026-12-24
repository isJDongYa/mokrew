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
// P111. A blip in the model must resolve against the model, regardless of
// which rId happens to be in use by the cached drawing part.
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync } from 'fflate';
import { decks, session } from './support/deck.mjs';

const { build, read, output } = decks('node-images');
const { createPptxDocumentSession: open } = await session();
const sha = data => createHash('sha256').update(data).digest('hex');
const source = read('pptx-66-smartart-split-picture-relationships.pptx');
const other = read('pptx-23-picture-editing-and-shared-assets.pptx');
const image = Buffer.from(unzipSync(other)['ppt/media/image5.png']);
const report = { source:sha(source), donor:sha(other), lock:build, checks:[] };
const data='ppt/diagrams/data1.xml',modelRel='ppt/diagrams/_rels/data1.xml.rels',drawingRel='ppt/diagrams/_rels/drawing1.xml.rels';
const id='{5EFD4785-EFD9-47C6-BFED-7CD504A4B3E4}';
for(const kind of ['only-drawing','dangling','both','conflict']){
  const entries=unzipSync(source);
  if(kind!=='only-drawing'){
    const point='<dgm:pt modelId="'+id+'"><dgm:prSet phldrT="[Text]"/>';
    const previous=Buffer.from(entries[data]).toString();
    assert(previous.includes(point+'<dgm:spPr/>'));
    const fill='<dgm:spPr><a:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></dgm:spPr>';
    entries[data]=Buffer.from(previous.replace(point+'<dgm:spPr/>',point+fill));
    if(kind==='both'||kind==='conflict')entries[modelRel]=Buffer.from(entries[drawingRel]);
    if(kind==='conflict'){
      entries[modelRel]=Buffer.from(entries[modelRel].toString().replace('diagramIntakeCard.png','alternative.png'));
      entries['ppt/media/alternative.png']=image;
    }
  }
  const bytes=zipSync(entries,{level:1,mtime:new Date(2026,11,16,10,23,14)});
  let doc=open('witness.pptx',bytes);
  const shape=()=>doc.ast().presentation.slides[0].elements.find(s=>s.id==='31');
  const node=()=>shape().diagram.nodes.find(n=>n.id===id);
  const snap=doc.ast(),initial=shape().diagramMarkup.data.syntax;
  const replace=()=>doc.apply({kind:'presentation.replaceImage',slideId:'256',shapeId:'31',nodeId:id,
    dataBase64:image.toString('base64'),mimeType:'image/png'});
  const check={kind,input:sha(bytes),node:id};
  try{
    assert(node().picture?.resourceId);
    if(kind==='conflict'||kind==='dangling'){
      assert.throws(replace,e=>{
        check.refusal=e.message;
        return kind==='conflict'?/conflicting picture sources/.test(e.message):/Unsupported linked or layered/.test(e.message);
      });
      assert.equal(doc.ast(),snap);assert(!doc.state().dirty&&!doc.state().canUndo);
      assert.equal(sha(doc.serialize()),sha(bytes));
    }else{
      assert(replace().changed);
      const file=node().picture.resourceId;
      check.sameModel=shape().diagramMarkup.data.syntax===initial;
      assert.equal(check.sameModel,kind==='only-drawing');
      const verify=()=>{
        assert.equal(sha(doc.readPreviewResource(file).bytes),sha(image));
        for(const key of ['data','drawing']){
          const links=shape().diagramMarkup[key].relationships.filter(r=>r.type.endsWith('/image'));
          assert.equal(links.length,key==='drawing'||kind==='both'?1:0);
          if(links.length)assert.equal(links[0].resolvedTarget,file);
        }
      };
      verify();
      const saved=doc.save();doc.close();
      writeFileSync(join(output,kind+'.pptx'),saved);
      doc=open('reopened.pptx',saved);verify();check.saved=sha(saved);
    }
    report.checks.push(check);
  }finally{doc.close()}
}
// Text and image edits must preserve other frozen branches without changing
// the revision they came from. Exercise both edits on the same snapshot chain.
{
  const doc=open('shared-subtrees.pptx',source);
  const current=()=>doc.ast().presentation.slides[0].elements.find(s=>s.id==='31');
  const all=node=>{
    assert.ok(Object.isFrozen(node));
    if(!node.children)return [node];
    assert.ok(Object.isFrozen(node.children));
    return [node,...node.children.flatMap(all)];
  };
  const stats=(previous,next)=>Object.fromEntries(['data','drawing'].map(key=>{
    const old=new Set(all(previous[key].syntax)),nodes=all(next[key].syntax);
    const shared=nodes.filter(node=>old.has(node)).length;
    assert(shared>0,key+' must preserve untouched branches');
    return [key,{before:old.size,after:nodes.length,shared}];
  }));
  try{
    const first=current().diagramMarkup;
    const firstHash=sha(JSON.stringify(first));
    const command={slideId:'256',shapeId:'31'};
    const label=current().diagram.nodes.find(n=>n.text==='Compare sensors');
    assert(doc.apply({...command,kind:'presentation.setDiagramNodeText',nodeId:label.id,text:'Revised meter'}).changed);
    const second=current().diagramMarkup;
    const secondHash=sha(JSON.stringify(second));
    const renamed=stats(first,second);
    assert(renamed.data.shared<renamed.data.after && renamed.drawing.shared<renamed.drawing.after);
    assert(doc.apply({...command,kind:'presentation.replaceImage',nodeId:id,
      dataBase64:image.toString('base64'),mimeType:'image/png'}).changed);
    const third=current().diagramMarkup;
    const replaced=stats(second,third);
    assert.equal(replaced.data.shared,replaced.data.after);
    assert(replaced.drawing.shared<replaced.drawing.after);
    assert.equal(sha(JSON.stringify(first)),firstHash);
    assert.equal(sha(JSON.stringify(second)),secondHash);
    assert(doc.undo());assert.equal(current().diagramMarkup,second);
    assert(doc.undo());assert.equal(current().diagramMarkup,first);
    assert(doc.redo());assert(doc.redo());assert.equal(current().diagramMarkup,third);
    const bytes=doc.save();
    writeFileSync(join(output,'branches.pptx'),bytes);
    const reopened=open('again.pptx',bytes);
    try{
      const now=reopened.ast().presentation.slides[0].elements.find(s=>s.id==='31').diagram.nodes;
      assert.equal(now.find(n=>n.id===label.id).text,'Revised meter');
      assert.equal(sha(reopened.readPreviewResource(now.find(n=>n.id===id).picture.resourceId).bytes),sha(image));
    }finally{reopened.close()}
    report.frozenBranches={renamed,replaced,firstHash,secondHash,saved:sha(bytes)};
  }finally{doc.close()}
}
writeFileSync(join(output,'images.json'),JSON.stringify(report,null,2)+'\n');
console.log('node-picture checks',report.checks.length);
