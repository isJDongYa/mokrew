import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [action,pdfArgument,resultArgument,proofArgument]=process.argv.slice(2);
const directory=resolve(resultArgument);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const modulePath=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,name)=>import(pathToFileURL(join(base,name)).href);
const native=name=>load(modulePath,name);
const {parsePdfDocumentModel}=await native('document/pdfDocumentModel.js');
const {createPdfIncrementalUpdate}=await native('document/pdfIncrementalUpdate.js');
const {createPdf2DocumentSession}=await native('editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource,readPdfDocumentBuffer}=await native('pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const hash=data=>createHash('sha256').update(data).digest('hex');
const filename='pdf20-survey-projection-review-comments.pdf';
const sourcePath=join(directory,filename);
const date='D:20261203102400Z';

function generate() {
  const upstream=join(resolve(pdfArgument),'arlington-authored-model-details/pdf20-model-sections-measurements-and-geo.pdf');
  const original=readFileSync(upstream);
  const model=parsePdfDocumentModel(original);
  const objects=[];
  let count=Math.max(...Array.from(model.objects.values(),item=>item.objectNumber));
  const add=value=>{const pointer=ref(++count); objects.push({ref:pointer,value}); return pointer;};
  const set=(pointer,entries)=>objects.push({ref:pointer,value:dict(entries)});
  const page=model.getPages()[1];
  const annotations=model.resolve(page.dict.entries.Annots);
  const target=annotations.find(pointer=>model.resolve(pointer).entries.Subtype.value==='Projection');
  const previous=model.resolve(target).entries;
  const projectionLayer=add(dict({Type:name('OCG'),Name:'Survey angle review'}));
  const descriptor=add(dict({Type:name('Filespec'),F:'bay-angle-reading.csv',UF:'bay-angle-reading.csv',
    Desc:'Angle at the surveyed deck corner',AFRelationship:name('Data')}));
  const csv='label,unit,quantity\nBay corner angle,degree,90\n';
  const attachment=add(stream(csv,{Type:name('EmbeddedFile'),Subtype:name('text/csv'),Params:dict({Size:Buffer.byteLength(csv),ModDate:date})}));
  objects.find(item=>item.ref===descriptor).value.entries.EF=dict({F:attachment,UF:attachment});
  const noteAppearance=add(stream('.85 .69 .26 rg 0 0 70 22 re f .21 .25 .31 RG 2 w 5 11 m 65 11 l S',
    {Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,70,22],Resources:dict({})}));
  const note=add(dict({Type:name('Annot'),Subtype:name('Text'),P:page.pageRef,Rect:[346,276,416,298],F:4,
    AP:dict({N:noteAppearance}),NM:'review-angle-request',Contents:'Check the bay corner against the 90 degree drawing.',
    T:'Survey quality desk',Subj:'Geometry inspection',Name:name('Comment')}));
  const popup=add(dict({Type:name('Annot'),Subtype:name('Popup'),P:page.pageRef,Rect:[490,180,675,220],Parent:target,Open:false}));
  set(target,{...previous,M:date,CreationDate:date,NM:'verified-bay-angle',AS:name('Green'),AP:dict({N:dict({Green:previous.AP.entries.N})}),
    OC:projectionLayer,AF:[descriptor],T:'Survey quality desk',Subj:'Bay corner verified',Contents:'Bay corner angle is 90 degrees.',
    Border:[0,0,0],CA:.79,ca:.84,BM:name('Normal'),Lang:'en-GB',IRT:note,RT:name('R'),Popup:popup,
    RC:'<body xmlns="http://www.w3.org/1999/xhtml"><p>Bay corner angle is <b>90 degrees</b>.</p></body>'});
  set(page.pageRef,{...page.dict.entries,Annots:[...annotations,note,popup]});
  set(model.trailer.entries.Root,{...model.catalog.entries,OCProperties:dict({OCGs:[projectionLayer],
    D:dict({Name:'Survey overlays',BaseState:name('ON'),Order:[projectionLayer]})})});
  const bytes=Buffer.from(createPdfIncrementalUpdate(model,{objects}));
  mkdirSync(directory,{recursive:true});
  writeFileSync(sourcePath,bytes);
  writeFileSync(join(directory,'manifest.json'),JSON.stringify({file:filename,sha256:hash(bytes),upstream:hash(original),
    annotation:target.objectNumber,note:note.objectNumber,popup:popup.objectNumber,layer:projectionLayer.objectNumber},null,2)+'\n');
}

const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
})[id]};
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
async function draw(path,bytes,layers) {
  const source=createPdfPreviewDocumentSource(path,bytes,{environmentBonds,layers});
  const res=await source.createPreviewSnapshot(value=>value,{pageOffset:1,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:res.pages[0],renderResources:res.renderResources,scale:1,browserRuntime});
  return canvas;
}
async function poppler(path) {
  const image=await loadImage(execFileSync('pdftoppm',['-r','72','-f','2','-l','2','-singlefile','-png',path],{stdio:['ignore','pipe','pipe']}));
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return canvas;
}
const pixel=(canvas,x,y)=>[...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data].slice(0,3);
const green=([r,g,b])=>g>r+38 && g>b+16;
async function verify() {
  const proof=resolve(proofArgument);
  mkdirSync(proof,{recursive:true});
  const manifest=JSON.parse(readFileSync(join(directory,'manifest.json'),'utf8'));
  const original=readFileSync(sourcePath);
  assert.equal(hash(original),manifest.sha256);
  const parsed=parsePdfDocumentModel(original);
  assert.equal(parsed.header.version,'2.0');
  const id='annot:'+manifest.annotation+':0';
  const before=await readPdfDocumentBuffer(sourcePath,original,{environmentBonds});
  const overlay=before.pages[1].annotations.find(item=>item.id===id);
  assert.equal(overlay.appearanceState,'Green');
  assert.match(overlay.richText,/90 degrees/);
  assert.equal(overlay.inReplyToRef,manifest.note+':0');
  const display=await draw(sourcePath,original);
  const independent=await poppler(sourcePath);
  for (const canvas of [display,independent]) assert.ok(green(pixel(canvas,350,260)));
  const hidden=await draw(sourcePath,original,{visibility:{['ocg:'+manifest.layer+':0']:false}});
  assert.equal(green(pixel(hidden,350,260)),false);
  const session=createPdf2DocumentSession(sourcePath,original,{environmentBonds});
  let saved;
  try {
    assert.equal(session.apply({kind:'pdf.moveAnnotation',pageNumber:2,annotationId:id,x:346,y:197}).changed,true);
    assert.ok(session.undo() && session.redo());
    saved=Buffer.from(session.save());
  } finally {session.close();}
  const reopened=join(proof,'native-projection-reopened.pdf');
  writeFileSync(reopened,saved);
  assert.deepEqual(saved.subarray(0,original.length),original);
  const revised=parsePdfDocumentModel(saved);
  const {Rect,...fields}=revised.resolve(ref(manifest.annotation)).entries;
  assert.deepEqual(Rect,[346,197,500,227]);
  const {Rect:oldRect,...preserved}=parsed.resolve(ref(manifest.annotation)).entries;
  assert.deepEqual(fields,preserved);
  const raster=await draw(reopened,saved);
  const reference=await poppler(reopened);
  for (const canvas of [raster,reference]) {
    assert.ok(green(pixel(canvas,350,218)));
    assert.equal(green(pixel(canvas,350,260)),false);
  }
  for (const [label,canvas] of Object.entries({display,independent,hidden,raster,reference})) {
    writeFileSync(join(proof,label+'.png'),canvas.toBuffer('image/png'));
  }
  const lock=join(tree,'tree-lock.sha256');
  const treeLock=existsSync(lock)?readFileSync(lock,'utf8').trim():undefined;
  const results=[{source:sourcePath,sourceSha256:hash(original),reopened,reopenedSha256:hash(saved),status:'verified',
    version:'2.0',pages:3,renderers:['mokrew','Poppler']}];
  writeFileSync(join(proof,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},results},null,2)+'\n');
}
if (action==='generate') generate();
else if (action==='verify') await verify();
else throw new Error('Use generate or verify.');
