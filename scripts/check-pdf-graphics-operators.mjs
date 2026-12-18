import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { assertGraphicsAtlasPixels, graphicsAtlasBytes, graphicsDiagnosticBytes, graphicsDiagnosticFixture, graphicsFixture, graphicsProbes, atlasHeight, atlasWidth }
  from './pdf-graphics-operator-fixture.mjs';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-graphics-operators');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtimePath = join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const mod = name => import(pathToFileURL(join(runtimePath,name)));
const { readPdfDocumentBuffer } = await mod('pdfEngine.js');
const { parsePdfContentStreamAst, validatePdfContentStreamAst } = await mod('content/pdfContentStream.js');
const { parsePdfDocumentModel } = await mod('document/pdfDocumentModel.js');
const { createPdf2DocumentSession } = await mod('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));

const { flattenPdfCubic } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasPath.js')));

function assertDeviceFlatness(page) {
  const curve=page.renderOps.find(command=>command.type==='curveTo' && command.x1===30 && command.y1===63);
  assert.deepEqual(curve.start,[15,20]);
  const controls=[curve.start,[curve.x1,curve.y1],[curve.x2,curve.y2],[curve.x3,curve.y3]];
  const matrix={a:2.1,b:0.4,c:0.17,d:2.9};
  const transformed=([x,y])=>[matrix.a*x+matrix.c*y,matrix.b*x+matrix.d*y];
  const distance=([x,y],[ax,ay],[bx,by])=>{
    const dx=bx-ax,dy=by-ay;
    const t=dx===0 && dy===0 ? 0 : Math.max(0,Math.min(1,((x-ax)*dx+(y-ay)*dy)/(dx*dx+dy*dy)));
    return Math.hypot(x-ax-t*dx,y-ay-t*dy);
  };
  for(const tolerance of [.05,.1,.4]){
    const endpoints=flattenPdfCubic(controls,matrix,tolerance);
    assert.ok(endpoints.length>4);
    const vertices=[controls[0],...endpoints].map(transformed);
    for(let i=0;i<=512;i++){
      const t=i/512, u=1-t;
      const weights=[u**3,3*t*u*u,3*t*t*u,t**3];
      const point=transformed([0,1].map(axis=>weights.reduce((sum,w,j)=>sum+w*controls[j][axis],0)));
      assert.ok(Math.min(...vertices.slice(1).map((end,j)=>distance(point,vertices[j],end)))<=tolerance,
        'device-space cubic lies within the requested scan conversion tolerance');
    }
  }
}

async function pixelsFor(canvas, snapshot) {
  const page = snapshot.pages[0];
  await renderPdfPageToCanvas({
    canvas,page,renderResources:snapshot.pages[0].renderResources,scale:1,
    browserRuntime:{ document:{createElement:() => createCanvas(1,1)} },
  });
  return canvas.getContext('2d');
}
function assertOperations(snapshot, model) {
  const { operations, renderOps, diagnostics } = snapshot.pages[0];
  assert.deepEqual(diagnostics, []);
  const { data } = model.getPages()[0].contents[0];
  const source = data.toString('latin1');
  const ast = parsePdfContentStreamAst(data);
  assert.ok(ast.nodes.length > 390);
  assert.deepEqual(validatePdfContentStreamAst(ast), []);
  const sourceScopes = operations.filter(item => item.scope.contentReference?.[0]===4);
  assert.deepEqual(sourceScopes.map(item => item.operator),ast.nodes.map(item => item.operator));
  assert.ok(sourceScopes.every((item,index) => index===0 || item.sourceSpan.start >= sourceScopes[index-1].sourceSpan.end));
  const ops = name => operations.filter(item => item.operator===name);
  assert.deepEqual(ops('cm').find(item=>item.operands[0]===2).operands,[2,0,0,1,0,0]);
  assert.ok(ops('w').some(item=>item.operands[0]===12));
  assert.deepEqual([...new Set(ops('J').map(item=>item.operands[0]))], [0,1,2]);
  assert.deepEqual([...new Set(ops('j').map(item=>item.operands[0]))], [0,1]);
  assert.deepEqual(ops('M').map(item=>item.operands),[[10],[1]]);
  assert.deepEqual(ops('d').map(item=>item.operands),[[[12,8],4]]);
  assert.deepEqual(ops('v').map(item=>item.operands),[[76,74,95,20]]);
  assert.deepEqual(ops('y').map(item=>item.operands),[[35,74,95,20]]);
  assert.deepEqual(ops('c').at(-1).operands,[30,63,80,63,95,20]);
  assert.deepEqual(ops('h')[0].operands,[]);
  assert.ok(ops('re').some(item=>item.operands[2]===-50));
  assert.ok(renderOps.some((item,i)=>item.type==='stroke' && renderOps[i+1]?.type==='clip' && renderOps[i+1].rule==='nonzero'));
  assert.ok(renderOps.some((item,i)=>item.type==='clip' && item.rule==='evenodd' && renderOps[i+1].type==='endPath'));
  assert.ok(renderOps.some(m=>m.type==='curveTo' && m.x1===15 && m.y1===20 && m.x2===76 && m.x3===95));
  assert.ok(renderOps.some(m=>m.type==='curveTo' && m.x1===35 && m.x2===95 && m.y2===20 && m.x3===95));
  assert.deepEqual(ops('gs').map(item=>item.operands),[['/Half']]);
  assert.ok(renderOps.some(item=>item.type==='setGraphicsAlpha' && item.fillAlpha===0.5 && item.strokeAlpha===0.7));
  assert.deepEqual(renderOps.filter(item=>item.type==='setFlatnessTolerance').map(item=>item.flatness),[1,18]);
  assert.deepEqual(renderOps.filter(item=>item.type==='setRenderingIntent').map(item=>item.intent),['RelativeColorimetric','AbsoluteColorimetric']);

  for (const [index, bbox,matrix] of [[6,[0,0,39,42],[1,0,0,1,2,4]], [7,[0,0,34,30],[1,0,0,1,0,2]]]) {
    const form = model.resolve({kind:'ref',objectNumber:index,generationNumber:0});
    assert.deepEqual(form.dict.entries.BBox,bbox);
    assert.deepEqual(form.dict.entries.Matrix,matrix);
    assert.equal(form.dict.entries.Resources.kind,'dict');
  }
  assert.deepEqual(ops('Do').filter(item=>item.operands[0]==='/Panel').length,2);
  assert.equal(ops('Do').filter(item=>item.operands[0]==='/Patch' &&
    item.scope.resources[0]?.name==='Panel' && item.scope.resources[0]?.objectNumber===6).length,2);
  assert.equal(ops('f').filter(item=>item.scope.resources.at(-1)?.objectNumber===7).length,2);
  assert.equal(ops('f').filter(item=>item.scope.resources.at(-1)?.objectNumber===8).length,1);
  assert.equal(ops('f').filter(item=>item.scope.resources.at(-1)?.kind==='tiling-pattern').length,2);
  assert.equal(model.resolve({kind:'ref',objectNumber:9,generationNumber:0}).data.toString(),' % native PostScript compatibility payload\n'.trimStart());

  const rawInline = ast.nodes.find(item=>item.inlineImage);
  const { inlineImage } = rawInline;
  assert.deepEqual(Object.keys(inlineImage.dict.entries),['Width','Height','BitsPerComponent','ColorSpace']);
  assert.deepEqual([...inlineImage.data],[20,32,69,73,32,200,220,245]);
  const slice = ({start,end})=>source.slice(start,end);
  assert.equal(slice(rawInline.sourceSpan).slice(0,2),'BI');
  assert.equal(slice(inlineImage.spans.id),'ID');
  assert.equal(slice(inlineImage.spans.ei),'EI');
  assert.equal(slice(inlineImage.spans.data).length,8);
  assert.match(slice(inlineImage.spans.dictionary),/^\/W 8 \/H 1 /u);
  assert.equal(ops('BI')[0].inlineImage.dataLength,8);
  assert.ok(renderOps.some(m=>m.type==='drawInlineImage'));

  const marked = ast.nodes.filter(item=>item.category==='marked-content');
  assert.deepEqual(marked.map(item=>item.operator),['MP','DP','BMC','EMC','BDC','EMC']);
  assert.equal(marked[1].operands[1].value,'Metrics');
  assert.deepEqual(marked[4].operands[1].entries,{MCID:17,Lang:'en'});
  assert.deepEqual(ops('DP')[0].markedContent,{
    tag:'Point',propertyName:'Metrics',properties:{MCID:4,Lang:'en-US'},
    initialStyle:{fillColor:[0,0,0],horizontal:1,vertical:1},
  });
  // The preceding BMC paints blue. EMC ends marked content without restoring graphics state.
  assert.deepEqual(ops('BDC')[0].markedContent,{
    tag:'Span',properties:{MCID:17,Lang:'en'},
    initialStyle:{fillColor:[0.16,0.32,0.72],horizontal:1,vertical:1},
  });
  for (const operation of ops('TidalPaint').concat(ops('FutureNested'),ops('ReportState'))) {
    assert.equal(operation.ignoredInCompatibility,true);
    assert.ok(slice(operation.sourceSpan).endsWith(operation.operator));
  }
  assert.equal(ops('TidalPaint').length,1);
}

test('native graphics atlas matches actual raster witnesses and reopens an incremental AST edit', async () => {
  mkdirSync(output,{recursive:true});
  const path = join(fixtures,graphicsFixture);
  const data = readFileSync(path);
  assert.deepEqual(data,graphicsAtlasBytes());
  const model = parsePdfDocumentModel(data);
  const snapshot = await readPdfDocumentBuffer(path,data);
  assertOperations(snapshot,model);
  assertDeviceFlatness(snapshot.pages[0]);
  const canvas = createCanvas(atlasWidth,atlasHeight);
  const ink = await pixelsFor(canvas,snapshot);
  writeFileSync(join(output,'pdf-39-echo-before.png'),canvas.toBuffer('image/png'));
  assertGraphicsAtlasPixels((x,y)=>[...ink.getImageData(x,y,1,1).data],'mokrew before saving');

  const edit = createPdf2DocumentSession(path,data);
  assert.equal(edit.apply({ kind:'pdf.appendText',pageNumber:1,x:444,y:15,fontSize:9,text:'ATLAS VERIFIED' }).changed,true);
  const saved = edit.serialize();
  assert.deepEqual(Buffer.from(saved.subarray(0,data.length)),data);
  const reopened = join(output,'pdf-39-graphics-operators-native-reopened.pdf');
  writeFileSync(reopened,saved);
  const reopenedModel = parsePdfDocumentModel(readFileSync(reopened));
  for (let objectNumber=4;objectNumber<=12;objectNumber++) {
    const ref = {kind:'ref',objectNumber,generationNumber:0};
    assert.deepEqual(reopenedModel.resolve(ref),model.resolve(ref));
  }
  const reopenedView = await readPdfDocumentBuffer(reopened,readFileSync(reopened));
  assert.match(reopenedView.pages[0].text,/ATLAS VERIFIED/u);
  const savedCanvas = createCanvas(atlasWidth,atlasHeight);
  const after = await pixelsFor(savedCanvas,reopenedView);
  writeFileSync(join(output,'pdf-39-echo-reopened.png'),savedCanvas.toBuffer('image/png'));
  assertGraphicsAtlasPixels((x,y)=>[...after.getImageData(x,y,1,1).data],'mokrew after reopening');

  for (const [name,input] of [['before',path],['reopened',reopened]]) {
    const prefix = join(output,'pdf-39-poppler-' + name);
    execFileSync('pdftoppm',['-r','72','-png','-singlefile',input,prefix]);
    const image = await loadImage(prefix + '.png');
    assert.deepEqual([image.width,image.height],[atlasWidth,atlasHeight]);
    const comparison = createCanvas(image.width,image.height).getContext('2d');
    comparison.drawImage(image,0,0);
    assertGraphicsAtlasPixels((x,y)=>[...comparison.getImageData(x,y,1,1).data],'Poppler ' + name,14);
  }
});

test('PDF-P134 PDF-P135 PDF-P136 malformed operands are diagnosed and cross-stream BX ignores the enclosed unknown operator', async () => {
  const path = join(fixtures,graphicsDiagnosticFixture);
  const bytes = readFileSync(path);
  assert.deepEqual(bytes,graphicsDiagnosticBytes());
  const snap = await readPdfDocumentBuffer(path,bytes);
  const page = snap.pages[0];
  assert.deepEqual(page.diagnostics.map(item=>[item.code,item.operator]),[
    ['pdf-content.operand-type','w'],['pdf-content.operand-count','cm'],['pdf-content.unsupported-operator','KeelOutside'],
  ]);
  const compatible = page.operations.find(item=>item.operator==='KeelCompat');
  assert.equal(compatible.ignoredInCompatibility,true);
  assert.deepEqual(compatible.scope.contentReference,[5,0]);
  const second = parsePdfDocumentModel(bytes).getPages()[0].contents[1].data;
  assert.equal(second.subarray(compatible.sourceSpan.start,compatible.sourceSpan.end).toString(),'41 KeelCompat');
  assert.ok(!page.renderOps.some(item=>item.type==='setLineWidth'));
  const edit = createPdf2DocumentSession(path,bytes);
  assert.equal(edit.apply({kind:'pdf.appendText',pageNumber:1,x:78,y:84,fontSize:9,text:'DIAGNOSTIC VERIFIED'}).changed,true);
  const reopened = edit.serialize();
  assert.deepEqual(Buffer.from(reopened.subarray(0,bytes.length)),bytes);
  const saved = await readPdfDocumentBuffer(path,reopened);
  assert.match(saved.pages[0].text,/DIAGNOSTIC VERIFIED/u);
  assert.deepEqual(saved.pages[0].diagnostics,page.diagnostics);
  assert.deepEqual(saved.pages[0].operations.find(item=>item.operator==='KeelCompat'),compatible);
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,'pdf-39-diagnostic-native-reopened.pdf'),reopened);
});
