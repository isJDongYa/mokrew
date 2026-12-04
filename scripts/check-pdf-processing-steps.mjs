import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-authored-processing');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-processing-steps');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(location,file)=>import(pathToFileURL(join(location,file)).href);
const {writePdfWithFullCrossReference}=await load(runtime,'document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const qpdfPath=join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const qpdf=process.env.MOKREW_QPDF ?? (existsSync(qpdfPath) ? qpdfPath
  : resolve('release/mokrew.app/Contents/Resources/app/node_modules/@mokrew/sand.process/qpdf/bin/qpdf'));
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const stream=content=>({kind:'stream',dict:dict({}),data:Buffer.from(content,'latin1')});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const fixture=join(fixtures,'pdf20-folding-carton-processing-steps.pdf');
const artwork='/OC /Artwork BDC q 1 g 0 0 480 300 re f .2 .05 0 0 k 96 75 137 132 re f .0 .35 .2 0 k 254 75 131 132 re f '+
  '.8 .32 .08 .12 k 116 130 91 8 re f 116 112 70 5 re f .2 .72 .14 .08 k 282 131 62 8 re f 282 114 83 5 re f Q EMC';

function authoredFixture() {
  const documentId=Buffer.from('52402ea71833d599418ba935f584de15','hex').toString('latin1');
  const groups=[ref(7),ref(8),ref(9),ref(10)];
  const layer=(title,group,type,colorant)=>dict({
    Type:name('OCG'),Name:title,
    ...(group ? {GTS_Metadata:dict({GTS_ProcStepsGroup:name(group),GTS_ProcStepsType:name(type),
      ...(colorant ? {GTS_ProcStepsColorant:name(colorant)} : {})})} : {}),
  });
  const color=ink=>[
    name('Separation'),name(ink[0]),name('DeviceCMYK'),
    dict({FunctionType:2,Domain:[0,1],C0:[0,0,0,0],C1:ink[1],N:1}),
  ];
  const page=source=>dict({
    Type:name('Page'),Parent:ref(2),MediaBox:[0,0,480,300],BleedBox:[65,52,415,235],TrimBox:[70,57,410,230],
    Resources:dict({
      Properties:dict({Artwork:ref(7),Cut:ref(8),Fold:ref(9),PlateCut:ref(10)}),
      ExtGState:dict({Production:ref(11)}),
      ColorSpace:dict({CutInk:color(['ToolCut',[0,1,.6,0]]),FoldInk:color(['ToolFold',[1,.5,0,0]]),
        PlateInk:color(['PlateContour',[0,.9,.65,0]])}),
    }),Contents:source,
  });
  const objects=[
    dict({Type:name('Catalog'),Pages:ref(2),OCProperties:dict({OCGs:groups,D:dict({BaseState:name('ON'),Order:groups,Name:'Production proof'})})}),
    dict({Type:name('Pages'),Count:2,Kids:[ref(3),ref(5)]}),
    page(ref(4)),
    stream(artwork+' /OC /Cut BDC q /Production gs /CutInk CS 1 SCN 4 w 70 57 340 173 re S Q EMC '+
      '/OC /Fold BDC q /Production gs /FoldInk CS 1 SCN 4 w 0 J 242 57 m 242 230 l S Q EMC'),
    page(ref(6)),
    stream(artwork+' /OC /PlateCut BDC q /Production gs /PlateInk CS 1 SCN 4 w 70 57 340 173 re S Q EMC'),
    layer('CMYK production artwork'),
    layer('Carton cutting contour','Structural','Cutting'),
    layer('Carton fold','Structural','Folding'),
    layer('Magenta plate cut','PlateMaking','Cutting','Magenta'),
    dict({Type:name('ExtGState'),OP:true,op:true,OPM:1,CA:1,ca:1,BM:name('Normal')}),
    dict({Title:'Folding carton and magenta plate production proof',CreationDate:'D:20261203000000Z'}),
  ];
  return writePdfWithFullCrossReference(objects.map((value,index)=>({ref:ref(index+1),value})),
    {Root:ref(1),Info:ref(12),ID:[documentId,documentId]},'2.0');
}

if (process.argv.includes('--generate')) {
  mkdirSync(fixtures,{recursive:true});
  const bytes=authoredFixture();
  writeFileSync(fixture,bytes);
  writeFileSync(join(fixtures,'manifest.json'),JSON.stringify({filename:'pdf20-folding-carton-processing-steps.pdf',sha256:sha(bytes),
    standard:'ISO 19593-1:2026',source:'https://www.iso.org/standard/90532.html',
    coverage:['Structural/Cutting','Structural/Folding','PlateMaking/Cutting/Magenta']},null,2)+'\n');
}
mkdirSync(output,{recursive:true});
const original=readFileSync(fixture);
assert.equal(sha(original),JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8')).sha256);

async function render(path,bytes,page,phase) {
  const reader=createPdfPreviewDocumentSource(path,bytes,{environmentBonds});
  const view=await reader.createPreviewSnapshot(id=>id,{pageOffset:page-1,pageLimit:1});
  const rendered=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas:rendered,page:view.pages[0],renderResources:view.renderResources,scale:1,browserRuntime});
  const independent=execFileSync('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',path]);
  const reference=await loadImage(independent);
  const canvas=createCanvas(reference.width,reference.height);
  canvas.getContext('2d').drawImage(reference,0,0);
  const echo=rendered.toBuffer('image/png');
  writeFileSync(join(output,phase+'-echo-'+page+'.png'),echo);
  writeFileSync(join(output,phase+'-poppler-'+page+'.png'),independent);
  return {echo:sha(echo),poppler:sha(independent),canvases:[rendered,canvas]};
}
const pixel=(canvas,x,y)=>[...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
const white=r=>r.every(value=>value>245);
const red=([r,g,b])=>r>160 && r>g+85 && r>b+50;
const blue=([r,g,b])=>b>160 && b>r+95 && b>g+30;
const shot=({echo,poppler})=>({echo,poppler});
const start=[await render(fixture,original,1,'original'),await render(fixture,original,2,'original')];
for (const image of start[0].canvases) {
  assert.ok(red(pixel(image,70,110)),pixel(image,70,110).join(','));
  assert.ok(blue(pixel(image,242,110)),pixel(image,242,110).join(','));
  assert.ok(!white(pixel(image,120,110)));
}
for (const image of start[1].canvases) assert.ok(red(pixel(image,70,110)));

const session=createPdf2DocumentSession(fixture,original);
let proofBytes;
let offBytes;
try {
  session.apply({kind:'pdf.setMetadata',values:{Title:'ISO 19593 production proof saved'}});
  proofBytes=session.save();
  session.apply({kind:'pdf.setOptionalContentGroupVisibility',groupId:'ocg:8:0',visible:false});
  session.apply({kind:'pdf.setOptionalContentGroupVisibility',groupId:'ocg:10:0',visible:false});
  assert.equal(session.undo(),true);
  assert.equal(session.redo(),true);
  offBytes=session.save();
} finally { session.close() }
const reopened=join(output,'native-reopened.pdf');
const hidden=join(output,'native-cut-contours-hidden.pdf');
writeFileSync(reopened,proofBytes);
writeFileSync(hidden,offBytes);
for (const path of [fixture,reopened,hidden]) execFileSync(qpdf,['--check',path],{stdio:'pipe'});
for (const bytes of [proofBytes,offBytes]) {
  assert.deepEqual(bytes.subarray(0,original.length),original);
  const ast=parsePdfDocumentModel(bytes);
  assert.equal(ast.header.version,'2.0');
  for (const id of [7,8,9,10,11]) {
    assert.deepEqual(ast.resolve(ref(id)),parsePdfDocumentModel(original).resolve(ref(id)));
  }
}
for (let page=1;page<=2;page++) {
  const yes=await render(reopened,proofBytes,page,'reopened');
  assert.deepEqual(shot(yes),shot(start[page-1]));
  const no=await render(hidden,offBytes,page,'cut-contours-hidden');
  for (const [index,image] of no.canvases.entries()) {
    assert.ok(white(pixel(image,70,110)));
    assert.deepEqual(pixel(image,120,110),pixel(start[page-1].canvases[index],120,110));
    if (page===1) assert.ok(blue(pixel(image,242,110)));
  }
}
assert.deepEqual(readFileSync(fixture),original);
const lock=join(tree,'tree-lock.sha256');
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
  summary:{treeLock:existsSync(lock)?readFileSync(lock,'utf8').trim():undefined,files:1,verified:1,unverified:0},
  results:[{source:fixture,sourceSha256:sha(original),reopened,reopenedSha256:sha(proofBytes),pages:2,
    sourceRender:start.map(shot),nativeOcgEdit:hidden,nativeOcgEditSha256:sha(offBytes),status:'verified'}],
},null,2)+'\n');
console.log('ISO 19593: two pages, three production layers, exact metadata round trip and independent visibility changes.');
