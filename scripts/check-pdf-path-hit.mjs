import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,loadImage,Path2D } from '@napi-rs/canvas';
import { pathHitFixture,buildPathHitFixture,width,height,targets } from './pdf-path-hit-fixture.mjs';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-path-hit');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const imported=(pkg,path)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',path)));
const runtime=filename=>imported('growth.document.pdf','engine/pdfRuntime/'+filename);
const { createPdfPreviewDocumentSource }=await runtime('pdfEngine.js');
const { parsePdfDocumentModel }=await runtime('document/pdfDocumentModel.js');
const { parsePdfContentStreamAst }=await runtime('content/pdfContentStream.js');
const { createPdf2DocumentSession }=await runtime('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas }=await imported('document','canvas/pdfCanvasDevice.js');
const { pdfPathAt,pdfPathShapes }=await imported('growth.web','ui/pdf-path-hit.js');
globalThis.Path2D=Path2D;
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});

async function review(file,bytes,phase) {
  const model=parsePdfDocumentModel(bytes);
  const source=createPdfPreviewDocumentSource(file,bytes);
  const view=await source.createPreviewSnapshot(undefined,{textHitGeometry:true});
  const page=view.pages[0];
  assert.equal(page.pathHits.length,3);
  assert.equal((await source.createPreviewSnapshot()).pages[0].pathHits,undefined);
  const echo=createCanvas(width,height);
  await renderPdfPageToCanvas({canvas:echo,page,renderResources:view.renderResources,scale:1,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)}}});
  const outputPng=echo.toBuffer('image/png');
  writeFileSync(join(output,`pdf-71-${phase}-echo.png`),outputPng);
  const independent=join(output,`pdf-71-${phase}-poppler`);
  execFileSync('pdftoppm',['-png','-r','72','-singlefile',file,independent]);
  const reference=createCanvas(width,height);
  reference.getContext('2d').drawImage(await loadImage(independent+'.png'),0,0);
  const hits=[];
  const paths=pdfPathShapes(page.pathHits);
  for(const target of targets){
    for(const canvas of [echo,reference]){
      const item=canvas.getContext('2d').getImageData(target.x,height-target.y,1,1).data;
      assert.ok(item[3]===255 && target.color.every((channel,index)=>Math.abs(channel-item[index])<9),JSON.stringify({target,item:[...item]}));
    }
    const source=pdfPathAt(echo.getContext('2d'),paths,target.x,target.y,1);
    if(!target.operator) { assert.equal(source,undefined,JSON.stringify(target)); continue; }
    const stream=model.resolve(ref(source.streamObjectNumber));
    const ast=parsePdfContentStreamAst(stream.data);
    const start=ast.nodes[source.startOperatorIndex];
    const paint=ast.nodes[source.operatorIndex];
    assert.equal(start.operator,'m');
    assert.equal(paint.operator,target.operator);
    assert.equal(source.start,start.sourceSpan.start);
    assert.equal(source.end,paint.sourceSpan.end);
    hits.push(source);
  }
  assert.deepEqual(hits.map(hit=>hit.streamObjectNumber),[4,4,5]);
  return {model,hits,outputPng,page};
}

test('Native vector path hits distinguish fill holes, dashes and clipping and tag exactly the selected AST range',async()=>{
  mkdirSync(output,{recursive:true});
  const file=join(fixtures,pathHitFixture);
  const bytes=readFileSync(file);
  assert.deepEqual(bytes,buildPathHitFixture());
  const before=await review(file,bytes,'original');
  const session=createPdf2DocumentSession(file,bytes);
  const source=before.hits[0];
  assert.throws(()=>session.apply({kind:'pdf.tagContent',role:'Artifact',pageNumber:1,target:{...source,startOperatorIndex:source.startOperatorIndex-1}}),
    /contiguous, editable path/u);
  assert.equal(session.apply({kind:'pdf.tagContent',role:'Artifact',pageNumber:1,target:source}).changed,true);
  const saved=session.serialize();
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const reopened=join(output,'pdf-71-native-path-source-reopened.pdf');
  writeFileSync(reopened,saved);
  const after=await review(reopened,saved,'reopened');
  assert.deepEqual(after.outputPng,before.outputPng);
  assert.deepEqual(after.model.resolve(ref(5)),before.model.resolve(ref(5)));
  assert.ok(after.page.markedContent.some(item=>item.artifact && item.properties.Type==='/Layout'));
  const nodes=parsePdfContentStreamAst(after.model.resolve(ref(4)).data).nodes;
  assert.equal(nodes[source.startOperatorIndex].operator,'BDC');
  assert.equal(nodes[source.operatorIndex+1].operator,'f*');
  assert.equal(nodes[source.operatorIndex+2].operator,'EMC');
});
