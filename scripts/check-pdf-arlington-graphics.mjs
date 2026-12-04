import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync,mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { inflateSync } from 'node:zlib';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-graphics-next');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-graphics');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,file)=>import(pathToFileURL(join(base,file)).href);
const {parsePdfDocumentModel}=await load(native,'document/pdfDocumentModel.js');
const {createPdfIncrementalUpdate}=await load(native,'document/pdfIncrementalUpdate.js');
const {createPdf2DocumentSession}=await load(native,'editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource,readPdfDocumentBuffer}=await load(native,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const options={environmentBonds};
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const sample=(canvas,x,y)=>[...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
const visible=rgb=>rgb.every(value=>value>=0 && value<=255);
const close=(arr,wanted,variance=8)=>arr.every((v,i)=>Math.abs(v-wanted[i])<=variance);
const records=JSON.parse(readFileSync(join(fixtures,'graphics-source.json'),'utf8')).records;

function nativeResources(model,pageNumber=1) {
  return model.getPages()[pageNumber-1].resources.entries;
}
function values(model,dictionary) {
  return model.resolve(dictionary).entries;
}
function resource(model,pageNumber,category,resourceName) {
  return model.resolve(values(model,nativeResources(model,pageNumber)[category])[resourceName]);
}
function numberBytes(bytes) {
  return [...bytes];
}

async function paint(file,bytes,number,layers) {
  const reader=createPdfPreviewDocumentSource(file,bytes,options);
  const snapshot=await reader.createPreviewSnapshot(()=>'',{pageOffset:number-1,pageLimit:1,layers});
  const page=snapshot.pages[0];
  assert.equal(page.pageNumber,number);
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page,scale:1,renderResources:snapshot.renderResources,browserRuntime});
  return {canvas,page};
}
async function poppler(file,number) {
  const imageBytes=execFileSync('pdftoppm',['-r','72','-f',String(number),'-l',String(number),'-singlefile','-png',file]);
  const image=await loadImage(imageBytes);
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return {canvas,imageBytes};
}

function assertGradient(canvas) {
  const [left,middle,right]=[80,244,400].map(x=>sample(canvas,x,104));
  assert.ok(left[2]>left[0]+55 && right[0]>right[2]+60,JSON.stringify({left,middle,right}));
  assert.ok(middle[0]>left[0]+50 && middle[0]<right[0]-50,JSON.stringify({left,middle,right}));
}
function assertPatternState(canvas,page,reader) {
  const [margin,left,right,solid]=[103,150,339,433].map(x=>sample(canvas,x,106));
  const pixels=JSON.stringify({margin,left,right,solid});
  assert.ok(close(margin,[235,235,235],5),pixels);
  // Poppler 26.11 paints the pattern geometry with full opacity. Its direct sh/gs reference on page 2
  // independently verifies the composite expected for the embedded opacity.
  const composite=close(left,[117,156,198]) && close(right,[214,150,128]);
  const opaque=close(left,[39,103,173]) && close(right,[200,93,57]);
  assert.ok(composite || (page===1 && reader==='poppler' && opaque),pixels);
  assert.ok(close(solid,[178,36,56],5),pixels);
}

async function movePatternAst(model,source,raster) {
  const ref=values(model,nativeResources(model).Pattern).DockRamp;
  const pattern=model.resolve(ref);
  const matrix=[1,0,0,1,170,0];
  const value={...pattern,entries:{...pattern.entries,Matrix:matrix}};
  const moved=createPdfIncrementalUpdate(model,{objects:[{ref,value}]});
  assert.deepEqual(moved.subarray(0,model.originalBytes.length),model.originalBytes);
  const roundtrip=parsePdfDocumentModel(moved);
  assert.equal(roundtrip.header.version,model.header.version);
  assert.deepEqual(roundtrip.resolve(ref).entries.Matrix,matrix);
  assert.deepEqual(roundtrip.resolve(ref).entries.ExtGState,pattern.entries.ExtGState);
  const folder=output+'-mutations';
  mkdirSync(folder,{recursive:true});
  const changed=join(folder,'pdf-pattern-coordinate-state-native-matrix-edit.pdf');
  writeFileSync(changed,moved);
  execFileSync(qpdf,['--check',changed]);
  const after=await paint(changed,moved,1);
  const reference=await poppler(changed,1);
  const background=[235,235,235];
  assert.ok(!close(sample(raster,150,106),background));
  for(const {canvas} of [after,reference]) {
    assert.ok(close(sample(canvas,150,106),background,5));
    assert.ok(!close(sample(canvas,192,106),background,12));
  }
  writeFileSync(join(folder,'pattern-matrix-moved-echo.png'),after.canvas.toBuffer('image/png'));
  writeFileSync(join(folder,'pattern-matrix-moved-poppler.png'),reference.imageBytes);
  return {operation:'Incremental edit to the parsed pattern Matrix followed by native reopen',
    previousMatrix:pattern.entries.Matrix,currentMatrix:matrix,sha256:sha(moved),sample:source};
}

function assertTiles(canvas) {
  const panel=canvas.getContext('2d').getImageData(53,130,376,44).data;
  let blue=0,white=0;
  for(let i=0;i<panel.length;i+=4) {
    if(panel[i]<80 && panel[i+1]>95 && panel[i+2]>140) blue++;
    if(panel[i]>245 && panel[i+1]>245 && panel[i+2]>245) white++;
  }
  assert.ok(blue>2500 && white>7000,JSON.stringify({blue,white}));
}
function assertTints(canvas) {
  const [cyan,orange,mix]=[90,237,389].map(x=>sample(canvas,x,104));
  assert.ok(cyan[0]<90 && cyan[1]>130 && cyan[2]>180,JSON.stringify({cyan,orange,mix}));
  assert.ok(orange[0]>155 && orange[2]<100 && orange[1]<orange[0]-30,JSON.stringify({cyan,orange,mix}));
  assert.ok(mix[0]<150 && mix[2]<150 && mix[1]<cyan[1]-35,JSON.stringify({cyan,orange,mix}));
}
function assertGray(canvas,page) {
  const gray=sample(canvas,110,108);
  assert.ok(close(gray,page===1?[64,64,64]:[196,196,196],5),JSON.stringify({gray,page}));
}
function assertPressMark(canvas) {
  const chosen=sample(canvas,245,114), beyond=sample(canvas,270,130);
  assert.ok(chosen[1]>chosen[0]+80 && chosen[1]>chosen[2]+45,JSON.stringify({chosen,beyond}));
  assert.ok(beyond[0]>220 && beyond[1]>225,JSON.stringify({chosen,beyond}));
}
function assertOptionalHeader(canvas) {
  const header=sample(canvas,370,135), other=sample(canvas,370,111);
  assert.ok(header[0]<80 && header[2]>150 && other[0]>220,JSON.stringify({header,other}));
}
function assertTones(canvas) {
  const four=[90,192,300,404].map(x=>sample(canvas,x,105));
  assert.ok(four.every((rgb,i)=>visible(rgb) && close(rgb,Array(3).fill([41,87,150,212][i]),5)),JSON.stringify(four));
}

const checks={
  'pdf-pattern-shadings-v13.pdf':{pixel:assertGradient,graph(model,snapshot){
    const {entries}=resource(model,1,'Pattern','DockRamp');
    assert.equal(entries.Type.value,'Pattern'); assert.equal(entries.PatternType,2);
    assert.deepEqual(values(model,entries.Shading).Coords,[56,0,432,0]);
    assert.equal(snapshot.pages[0].renderOps.find(op=>op.type==='setFillShading')?.shading.kind,'axial');
  }},
  'pdf-pattern-coordinate-state-v14.pdf':{pixel:assertPatternState,graph(model,snapshot){
    const {entries}=resource(model,1,'Pattern','DockRamp');
    assert.deepEqual(entries.Matrix,[1,0,0,1,125,0]);
    assert.equal(entries.ExtGState.entries.ca,.6);
    assert.deepEqual(snapshot.pages[0].renderOps.find(op=>op.type==='setFillShading')?.shading.patternPaint,
      {ctm:[1,0,0,1,125,0],alpha:.6});
  },edit:movePatternAst,compare(echo,poppler){
    for(const x of [103,150,339,433]) {
      const actual=sample(echo[0],x,106);
      const expected=sample(poppler[1],x,106);
      assert.ok(close(actual,expected),JSON.stringify({x,actual,expected}));
    }
  }},
  'pdf-tiling-pattern-v12.pdf':{pixel:assertTiles,graph(model,snapshot){
    const {dict}=resource(model,1,'Pattern','SquareTile');
    assert.equal(dict.entries.PatternType,1);
    assert.deepEqual(dict.entries.XUID,[1000000,15,72]);
    assert.deepEqual(dict.entries.Matrix,[1,0,0,1,3,4]);
    assert.equal(snapshot.pages[0].renderOps.find(op=>op.type==='setFillTilingPattern')?.pattern.tilingType,1);
  }},
  'pdf-tiling-pattern-v15.pdf':{pixel:assertTiles,graph(model,snapshot){
    const pattern=resource(model,1,'Pattern','SquareTile');
    const {Filter,DecodeParms,DL,Matrix}=pattern.dict.entries;
    assert.equal(Filter.value,'FlateDecode');
    assert.equal(DecodeParms.entries.Predictor,1);
    assert.equal(inflateSync(pattern.data).length,DL);
    assert.deepEqual(Matrix,[1,0,0,1,3,4]);
    assert.equal(snapshot.pages[0].renderOps.find(op=>op.type==='setFillTilingPattern')?.pattern.tilingType,1);
  }},
  'pdf-devicen-different-ink-mixes-v16.pdf':{pixel:assertTints,graph(model){
    const [kind,inks,alternate,tint,attributes]=resource(model,1,'ColorSpace','Press');
    assert.equal(kind.value,'DeviceN'); assert.equal(alternate.value,'DeviceRGB');
    assert.equal(model.resolve(tint).dict.entries.FunctionType,4);
    assert.deepEqual(inks.map(ink=>ink.value),['Cyan','LagoonOrange']);
    assert.equal(attributes.entries.Subtype.value,'NChannel');
    const {PrintingOrder,Solidities,DotGain}=attributes.entries.MixingHints.entries;
    assert.deepEqual(PrintingOrder.map(ink=>ink.value),inks.map(ink=>ink.value));
    assert.deepEqual(Solidities.entries,{Default:.14,Cyan:.28,LagoonOrange:.87});
    assert.deepEqual([DotGain.entries.Default.entries.N,DotGain.entries.LagoonOrange.entries.N],[1,1.15]);
  }},
  'pdf-preseparated-color-plates-v13.pdf':{pixel:assertGray,graph(model){
    const pages=model.getPages();
    assert.equal(pages.length,2);
    let linked;
    for(const [index,page] of pages.entries()){
      const {Pages,DeviceColorant,ColorSpace}=page.dict.entries.SeparationInfo.entries;
      if(index===0) linked=Pages;
      else assert.deepEqual(Pages,linked);
      assert.deepEqual(Pages.map(ref=>ref.objectNumber),pages.map(candidate=>candidate.pageRef.objectNumber));
      assert.equal(DeviceColorant.value,index===0?'Cyan':'LagoonOrange');
      assert.equal(ColorSpace[0].value,'Separation');
      assert.equal(ColorSpace[1].value,DeviceColorant.value);
    }
  }},
  'pdf-printer-mark-appearance-states-v14.pdf':{pixel:assertPressMark,layers:{usage:'Print'},graph(model,snapshot){
    const mark=values(model,model.getPages()[0].dict.entries.Annots[0]);
    assert.equal(mark.Subtype.value,'PrinterMark'); assert.equal(mark.AS.value,'Pass');
    for(const phase of ['N','R','D']){
      assert.equal(mark.AP.entries[phase].entries.Pass.kind,'ref');
      assert.equal(mark.AP.entries[phase].entries.Rejected.kind,'ref');
      assert.notEqual(mark.AP.entries[phase].entries.Pass.objectNumber,mark.AP.entries[phase].entries.Rejected.objectNumber);
    }
    const selected=snapshot.pages[0].annotations.find(annot=>annot.subtype==='PrinterMark');
    assert.equal(selected.specialized.markName,'RegistrationTarget');
    assert.equal(selected.specialized.appearanceRef,`${mark.AP.entries.N.entries.Pass.objectNumber}:0`);
  }},
  'pdf-optional-review-header-v15.pdf':{pixel:assertOptionalHeader,async graph(model,snapshot,file,bytes){
    const group=snapshot.optionalContent.groups[0];
    assert.equal(group.name,'Reviewer header');
    assert.deepEqual(group.usage.user,{type:'Org',names:['Harbor survey team','Inspection unit']});
    assert.deepEqual(group.usage.pageElement,{subtype:'HF'});
    assert.ok(snapshot.pages[0].text.includes('Harbor review crew'));
    const hidden=await paint(file,bytes,1,{visibility:{[group.id]:false}});
    assert.ok(!hidden.page.textItems.some(item=>item.text.includes('Harbor review crew')));
    assert.ok(sample(hidden.canvas,370,135)[0]>220);
  }},
  'pdf-press-threshold-halftones-v15.pdf':{pixel:assertTones,graph(model,snapshot){
    const lengths=[4,5,8,16];
    for(const [index,type] of [6,10,16,16].entries()){
      const state=resource(model,index+1,'ExtGState','Screen');
      const threshold=model.resolve(state.entries.HT);
      const bytes=inflateSync(threshold.data);
      assert.equal(threshold.dict.entries.HalftoneType,type);
      assert.equal(threshold.dict.entries.HalftoneName,`PressThreshold${type}`);
      assert.equal(threshold.dict.entries.DL,index===3 ? undefined : lengths[index]);
      assert.equal(bytes.length,lengths[index]);
      assert.equal(threshold.dict.entries.TransferFunction?.value,type===6 ? 'Identity' : undefined);
      if(type===6) assert.deepEqual(numberBytes(bytes),[31,111,175,239]);
      if(type===10) assert.deepEqual(numberBytes(bytes),[31,79,127,177,229]);
      if(type===16) assert.deepEqual(Array.from({length:bytes.length/2},(_,index)=>bytes.readUInt16BE(index*2)),
        [1,0x2000,0x3800,0x5000,0x7000,0x9000,0xb000,0xf000].slice(0,bytes.length/2));
      assert.equal(snapshot.pages[index].renderOps.find(op=>op.type==='setHalftone')?.halftone.halftoneType,type);
    }
    const composite=model.resolve(resource(model,5,'ExtGState','Screen').entries.HT).entries;
    assert.equal(composite.HalftoneType,5);
    for(const [key,mode] of [['Default',6],['Cyan',10],['Gray',16]]) {
      const component=model.resolve(composite[key]);
      assert.equal(component.dict.entries.HalftoneType,mode);
      assert.equal(component.dict.entries.TransferFunction.value,'Identity');
    }
    assert.equal(snapshot.pages[4].renderOps.find(op=>op.type==='setHalftone')?.halftone.halftoneType,5);
  }},
};
const renderNotes={
  'pdf-pattern-coordinate-state-v14.pdf':
    'The independent Poppler reference is page 2, which paints the equivalent shading and opacity using sh and gs.',
  'pdf-press-threshold-halftones-v15.pdf':
    'mokrew recognizes and preserves threshold dictionaries and paints their DeviceGray patches. Physical screening is device-dependent and is outside this test.',
};

mkdirSync(output,{recursive:true});
for(const record of records) test(record.filename,async()=>{
  const {filename,version,title}=record;
  const source=join(fixtures,filename);
  const bytes=readFileSync(source);
  const graph=checks[filename];
  assert.equal(sha(bytes),record.sha256);
  assert.ok(graph);
  const model=parsePdfDocumentModel(bytes);
  assert.equal(model.header.version,version);
  const before=await readPdfDocumentBuffer(source,bytes,{...options,layers:graph.layers});
  await graph.graph(model,before,source,bytes);
  const edited=createPdf2DocumentSession(source,bytes,options);
  const updatedTitle='Verified - '+title;
  assert.equal(edited.apply({kind:'pdf.setMetadata',values:{Title:updatedTitle}}).changed,true);
  assert.equal(edited.undo(),true); assert.equal(edited.redo(),true);
  const saved=Buffer.from(edited.save());
  edited.close();
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const target=join(output,filename.replace('.pdf','-native-reopened.pdf'));
  writeFileSync(target,saved);
  const reopened=parsePdfDocumentModel(saved);
  assert.equal(reopened.header.version,version);
  assert.equal(model.resolve(model.trailer.entries.Info).entries.Title,title);
  assert.equal(reopened.resolve(reopened.trailer.entries.Info).entries.Title,updatedTitle);
  const infoKey=`${model.trailer.entries.Info.objectNumber} ${model.trailer.entries.Info.generationNumber}`;
  for(const [key,object] of model.objects){
    if(key!==infoKey) assert.deepEqual(reopened.objects.get(key).value,object.value,key);
  }
  execFileSync(qpdf,['--check',target]);
  const after=await readPdfDocumentBuffer(target,saved,{...options,layers:graph.layers});
  await graph.graph(reopened,after,target,saved);
  assert.deepEqual(after.pages.map(page=>page.renderOps),before.pages.map(page=>page.renderOps));
  const files=[],evidenceEcho=[],evidencePoppler=[];
  for(const {page} of record.pages){
    const origEcho=await paint(source,bytes,page,graph.layers);
    const newEcho=await paint(target,saved,page,graph.layers);
    const origPoppler=await poppler(source,page);
    const newPoppler=await poppler(target,page);
    for(const {canvas} of [origEcho,newEcho]) graph.pixel(canvas,page,'echo');
    for(const {canvas} of [origPoppler,newPoppler]) graph.pixel(canvas,page,'poppler');
    assert.deepEqual(newEcho.canvas.toBuffer('image/png'),origEcho.canvas.toBuffer('image/png'));
    assert.deepEqual(newPoppler.imageBytes,origPoppler.imageBytes);
    const prefix=filename.replace('.pdf','')+`-page-${page}`;
    writeFileSync(join(output,prefix+'-echo.png'),newEcho.canvas.toBuffer('image/png'));
    writeFileSync(join(output,prefix+'-poppler.png'),newPoppler.imageBytes);
    files.push({page,renderEcho:prefix+'-echo.png',renderPoppler:prefix+'-poppler.png'});
    if(graph.compare){ evidenceEcho.push(newEcho.canvas); evidencePoppler.push(newPoppler.canvas); }
  }
  graph.compare?.(evidenceEcho,evidencePoppler);
  const featureEdit=await graph.edit?.(reopened,filename,evidenceEcho[0]);
  writeFileSync(join(output,filename.replace('.pdf','-evidence.json')),JSON.stringify({
    sourceSha256:sha(bytes),savedSha256:sha(saved),version,schemas:record.pages.flatMap(p=>p.renderWitnesses),
    astEdit:'Incremental document Info Title update, undo/redo, save and reopen',render:files,
    featureEdit,note:renderNotes[filename],
  },null,2)+'\n');
});
