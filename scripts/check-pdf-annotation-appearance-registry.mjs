import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const fixture=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-annotation-appearance-registry');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime=resolve(process.env.MOKREW_PDF_RUNTIME ?? join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime'));
const load=path=>import(pathToFileURL(join(runtime,path)).href);
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {inspectPdfAnnotationAppearances}=await load('document/pdfAnnotationAppearanceRegistry.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {readPdfDocumentModel}=await load('pdfEngine.js');
const {renderPdfPageToCanvas}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')).href);
const name='pdf-74-standard-annotation-appearance-atlas.pdf';
const specialized='pdf-68-passive-media-and-print-annotations.pdf';
const color={N:[46,110,184],R:[48,171,94],D:[168,59,140],base:[240,242,247]};
const renderer={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};

async function draw(model,page,stem,options={}) {
  const projected=await readPdfDocumentModel(name,model,{...options,pageOffset:page-1,pageLimit:1});
  const [actual]=projected.pages;
  const canvas=createCanvas(612,792);
  await renderPdfPageToCanvas({canvas,page:actual,renderResources:actual.renderResources ?? projected.renderResources,scale:1,browserRuntime:renderer});
  writeFileSync(join(output,stem+'.png'),canvas.toBuffer('image/png'));
  return canvas;
}
function pixel(canvas,row,expected) {
  const [left,bottom]=row.rect;
  const result=[...canvas.getContext('2d').getImageData(left+73,792-bottom-17,1,1).data];
  assert.equal(result[3],255,row.name);
  assert.ok(expected.every((component,index)=>Math.abs(result[index]-component)<=2),row.name+' color '+JSON.stringify(result));
}

test('PDF-P257 PDF-V004 inventories the 28 standard annotation appearances and preserves authored normal, rollover and down phases',async()=>{
  mkdirSync(output,{recursive:true});
  const path=join(fixture,name);
  const data=readFileSync(path);
  const normal=parsePdfDocumentModel(data);
  const suite=inspectPdfAnnotationAppearances(normal);
  const media=inspectPdfAnnotationAppearances(parsePdfDocumentModel(readFileSync(join(fixture,specialized))));
  const ordered=suite.standard.toSorted();
  const census=new Set([...suite.entries,...media.entries].filter(row=>row.standard).map(row=>row.subtype));
  assert.equal(ordered.length,28);
  assert.deepEqual([...census].sort(),ordered);
  assert.deepEqual(media.entries.filter(row=>row.use==='embedded-poster').map(row=>row.subtype),['Movie','RichMedia']);
  assert.equal(media.entries.find(row=>row.subtype==='TrapNet').appearances.N.state,'Active');
  assert.equal(suite.entries.find(row=>row.subtype==='Popup').use,'interactive-popup');
  const state=suite.entries.find(row=>row.name==='Widget');
  const bad=suite.entries.find(row=>row.name==='Unresolved appearance state');
  assert.equal(bad.use,'none');
  assert.deepEqual(bad.appearances,{});
  assert.equal(state.state,'Yes');
  assert.deepEqual(Object.keys(state.appearances),['N','R','D']);
  assert.equal(new Set(Object.values(state.appearances).map(value=>value.reference)).size,3);

  for(let page=1;page<=2;page++) {
    const canvas=await draw(normal,page,'standard-page-'+page);
    for(const row of suite.entries.filter(row=>row.page===page))
      pixel(canvas,row,row.subtype==='Popup' ? color.base : color.N);
  }
  for(const phase of ['R','D']) {
    const view=await draw(normal,2,'phase-'+phase,{layers:{annotationAppearance:{id:state.id,phase}}});
    pixel(view,state,color[phase]);
    const print=await draw(normal,2,'print-variant-'+phase,{layers:{usage:'Print',annotationAppearance:{id:state.id,phase}}});
    pixel(print,state,color.N);
  }
  const hidden=await draw(normal,3,'screen-controls');
  const print=await draw(normal,3,'print-controls',{layers:{usage:'Print'}});
  for(const row of suite.entries.filter(row=>row.page===3)) {
    pixel(hidden,row,row.view && row.use==='authored' ? color.N : color.base);
    pixel(print,row,row.print && row.use==='authored' ? color.N : color.base);
  }
  const known=suite.entries.find(row=>row.name==='Known Invisible flag');
  const unknown=suite.entries.find(row=>row.name==='Unknown Invisible flag');
  assert.equal(known.view,true);
  assert.equal(unknown.view,false);

  const doc=createPdf2DocumentSession(name,data);
  doc.apply({kind:'pdf.appendText',pageNumber:1,x:48,y:50,fontSize:12,text:'ANNOTATION STATES AST REOPEN WITNESS'});
  const saved=join(output,'annotation-states-reopened.pdf');
  writeFileSync(saved,doc.serialize());
  const reopened=parsePdfDocumentModel(readFileSync(saved));
  assert.deepEqual(inspectPdfAnnotationAppearances(reopened),suite);
  const rendered=await draw(reopened,2,'reopened-widget');
  pixel(rendered,state,color.N);
  for(const [input,stem] of [[path,'before-reference'],[saved,'reopened-reference']])
    execFileSync('pdftoppm',['-r','72','-png',input,join(output,stem)]);
  assert.deepEqual(readFileSync(join(output,'before-reference-2.png')),readFileSync(join(output,'reopened-reference-2.png')));
  assert.deepEqual(readFileSync(path),data);
  writeFileSync(join(output,'subtype-census.json'),JSON.stringify({standard:ordered,base:suite.entries,specialized:media.entries},null,2));
});
