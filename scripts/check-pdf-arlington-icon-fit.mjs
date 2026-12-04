import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const input=resolve(process.argv[2]??'dist/test-results/pdf-arlington-icon-fit/input');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-icon-fit/native');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(root,path)=>import(pathToFileURL(join(root,path)).href);
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {createPdfIncrementalUpdate}=await load(runtime,'document/pdfIncrementalUpdate.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {readPdfDocumentBuffer,createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const options={environmentBonds};
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const ref=num=>({kind:'ref',objectNumber:num,generationNumber:0});
const id=num=>'annot:'+num+':0';
const pixel=(canvas,x,y)=>[...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
const close=(left,right,tolerance=5)=>left.every((value,i)=>Math.abs(value-right[i])<=tolerance);
const colors={normal:[41,140,191],accent:[43,77,140],bg:[227,235,242],border:[33,54,77],
  rollover:[20,158,97],pressed:[158,61,122],explicit:[224,138,46]};

async function echo(file,bytes,page,phase) {
  const source=createPdfPreviewDocumentSource(file,bytes,options);
  const project=await source.createPreviewSnapshot(()=>'',{pageOffset:page-1,pageLimit:1,
    ...(phase ? {layers:{annotationAppearance:phase}} : {})});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:project.pages[0],renderResources:project.renderResources,browserRuntime,scale:1});
  return {canvas,png:canvas.toBuffer('image/png')};
}
async function poppler(file,page) {
  const png=execFileSync('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',file]);
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return {canvas,png};
}
function paint(canvas,x,y,wanted) {
  const actual=pixel(canvas,x,y);
  assert.ok(close(actual,wanted),JSON.stringify({x,y,actual,wanted}));
}
function checkGraph(model,snapshot,widgets) {
  assert.equal(model.getPages().length,2);
  for(const [key,number] of Object.entries(widgets)) {
    const widget=model.resolve(ref(number)).entries;
    const {MK,AP}=widget;
    const projected=snapshot.pages[0].annotations.find(annotation=>annotation.id===id(number));
    assert.deepEqual(projected.appearanceCharacteristics.iconFit,{
      scaleWhen:MK.entries.IF.entries.SW.value,scaleType:MK.entries.IF.entries.S.value,
      alignment:MK.entries.IF.entries.A,fitBounds:MK.entries.IF.entries.FB,
    });
    assert.equal(AP!==undefined,key==='UseAuthoredAppearance');
    for(const phase of ['I','RI','IX']) assert.equal(model.resolve(MK.entries[phase]).dict.entries.Subtype.value,'Form');
  }
}
const probes=[
  [108,174,colors.normal],[108,158,colors.bg],[31,176,colors.border],
  [257,205,colors.normal],[211,205,colors.bg],[260,173,colors.bg],
  [368,183,colors.accent],[372,184,colors.normal],[417,152,colors.normal],
  [65,66,colors.normal],[65,80,colors.bg],
  [263,71,colors.normal],[263,59,colors.bg],
  [418,82,colors.explicit],
];
function checkPixels(canvas,reference) {
  for(const [x,y,expected] of probes) {
    paint(canvas,x,y,expected);
    const sample=pixel(reference,x,y);
    assert.ok(close(sample,pixel(canvas,x,y)),JSON.stringify({x,y,sample,echo:pixel(canvas,x,y)}));
  }
}

mkdirSync(output,{recursive:true});
const manifest=JSON.parse(readFileSync(join(input,'icon-fit-source.json'),'utf8'));
const {filename,widgets,version}=manifest;
const source=join(input,filename);
const original=readFileSync(source);
assert.equal(hash(original),manifest.sha256);
const model=parsePdfDocumentModel(original);
assert.equal(model.header.version,version);
const snapshot=await readPdfDocumentBuffer(source,original,options);
checkGraph(model,snapshot,widgets);
const session=createPdf2DocumentSession(source,original,options);
assert.equal(session.apply({kind:'pdf.setMetadata',values:{Title:'Pushbutton fit verified'}}).changed,true);
assert.equal(session.undo(),true); assert.equal(session.redo(),true);
const saved=Buffer.from(session.save());
session.close();
assert.deepEqual(saved.subarray(0,original.length),original);
const target=join(output,'pdf-icon-fit-button-phases-v17-native-reopened.pdf');
writeFileSync(target,saved);
execFileSync(qpdf,['--check',target]);
const reopened=parsePdfDocumentModel(saved);
assert.equal(reopened.header.version,version);
const reopenedSnapshot=await readPdfDocumentBuffer(target,saved,options);
assert.equal(reopenedSnapshot.documentInfo.Title,'Pushbutton fit verified');
checkGraph(reopened,reopenedSnapshot,widgets);
for(const number of Object.values(widgets)) assert.deepEqual(reopened.resolve(ref(number)),model.resolve(ref(number)));

const sourcePaint=await echo(source,original,1);
const reopenedPaint=await echo(target,saved,1);
const sourceReference=await poppler(source,2);
const reopenedReference=await poppler(target,2);
checkPixels(sourcePaint.canvas,sourceReference.canvas);
checkPixels(reopenedPaint.canvas,reopenedReference.canvas);
assert.deepEqual(sourcePaint.png,reopenedPaint.png);
assert.deepEqual(sourceReference.png,reopenedReference.png);
const echoReference=await echo(target,saved,2);
checkPixels(echoReference.canvas,reopenedReference.canvas);
for(const [phase,color] of [['R',colors.rollover],['D',colors.pressed]]) {
  for(const [prefix,file,bytes] of [['original',source,original],['reopened',target,saved]]) {
    const rendition=await echo(file,bytes,1,{id:id(widgets.ScaleAlways),phase});
    paint(rendition.canvas,108,174,color);
    paint(rendition.canvas,257,205,colors.normal);
    writeFileSync(join(output,`${phase}-${prefix}-echo.png`),rendition.png);
  }
}
const unchanged=await echo(target,saved,1,{id:id(widgets.UseAuthoredAppearance),phase:'R'});
paint(unchanged.canvas,418,82,colors.explicit);

const moveRef=ref(widgets.NeverScale);
const widget=reopened.resolve(moveRef);
const current=widget.entries.MK;
const fit=current.entries.IF;
const edited={...widget,entries:{...widget.entries,MK:{...current,entries:{...current.entries,
  IF:{...fit,entries:{...fit.entries,A:[0,0]}},
}}}};
const rotateRef=ref(widgets.FillBounds);
const turned=reopened.resolve(rotateRef);
const turnAppearance=turned.entries.MK;
const rotated={...turned,entries:{...turned.entries,MK:{...turnAppearance,entries:{...turnAppearance.entries,R:90}}}};
const moved=createPdfIncrementalUpdate(reopened,{objects:[{ref:moveRef,value:edited},{ref:rotateRef,value:rotated}]});
const mutationOutput=join(output,'feature-edit');
mkdirSync(mutationOutput,{recursive:true});
const movedFile=join(mutationOutput,'pdf-icon-fit-alignment-native-edit.pdf');
writeFileSync(movedFile,moved);
execFileSync(qpdf,['--check',movedFile]);
const movedSnapshot=await readPdfDocumentBuffer(movedFile,moved,options);
assert.deepEqual(movedSnapshot.pages[0].annotations.find(x=>x.id===id(widgets.NeverScale)).appearanceCharacteristics.iconFit.alignment,[0,0]);
const movedPaint=await echo(movedFile,moved,1);
paint(movedPaint.canvas,211,163,colors.normal);
paint(movedPaint.canvas,257,205,colors.bg);
paint(movedPaint.canvas,417,151,colors.accent);
paint(movedPaint.canvas,417,174,colors.normal);
writeFileSync(join(mutationOutput,'alignment-changed-echo.png'),movedPaint.png);

for(const [name,raster] of Object.entries({sourcePaint,reopenedPaint,sourceReference,reopenedReference,echoReference})) {
  writeFileSync(join(output,name+'.png'),raster.png);
}
const lock=join(tree,'tree-lock.json');
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
  summary:{treeLock:existsSync(lock)?hash(readFileSync(lock)):undefined,fixtures:1,verified:1},
  results:[{status:'verified',source,sourceSha256:hash(original),reopened:target,reopenedSha256:hash(saved),pages:2,operation:'native-metadata-and-icon-fit'}],
},null,2)+'\n');
console.log('IconFit fallback and native widget alignment edit rendered correctly after reopen.');
