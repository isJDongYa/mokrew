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
import { execFileSync, spawn } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { canvas as surfaceKit } from './support/raster.mjs';
import { installed, packageFile, buildId } from '../document-check.mjs';
import { engine, out as output, sample as fixture, sha as digest } from './support/runtime.mjs';
import { original as registered, archive } from './support/arlington-fixtures.mjs';

const { createCanvas, DOMMatrix, Image, loadImage } = surfaceKit;
const fixtures = archive('arlington-linear-model-measurement', 'manifest.json', 'pdf20-u3d-linear-measurement.pdf');
const {create}=await installed('growth.document.pdf/dist/format.js');
const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
const {effectivePdfVersion}=await installed('document/dist/pdf/document/pdfVersion.js');
const {createPdfIncrementalUpdate}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {readPdfInitialModelSource}=await engine('document/pdfSpecialAnnotationStructure');
const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const signal=new AbortController().signal;
const qpdf=process.env.MOKREW_TEST_QPDF??packageFile('sand.process/qpdf/bin/qpdf');
const file='pdf20-u3d-linear-measurement.pdf';
const source=join(fixtures,file);
const hash = digest;
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const refText=pointer=>pointer.objectNumber+':'+pointer.generationNumber;
const measureBase={Type:name('3DMeasure'),Subtype:name('LD3'),TRL:'Control gauge width',
  AP:[0,0,1],A1:[0,0,0],N1:'GaugePyramid',A2:[4,0,0],N2:'GaugePyramid',
  TP:[.1,.67,0],TY:[0,1,0],TS:17,C:[.96,.23,.13],V:4,U:'m',P:3,UT:'survey'};
const suffix='survey signed off';

function generate() {
  const bytes=registered('arlington-classic-3d-georeference','pdf20-classic-u3d-georeference-review.pdf');
  const model=parsePdfDocumentModel(bytes);
  const page=model.getPages()[0];
  const annots=model.resolve(page.dict.entries.Annots);
  const annotation=annots[0];
  const view=model.resolve(annotation).entries['3DV'];
  const largest=Math.max(...Array.from(model.objects.values(),item=>item.objectNumber));
  const measurement=ref(largest+1),projection=ref(largest+2),panel=ref(largest+3);
  const art={kind:'stream',dict:dict({Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,45,30],Resources:dict({})}),
    data:Buffer.from('.18 .72 .45 rg 0 0 45 30 re f .10 .29 .22 RG 2 w 5 15 m 40 15 l S')};
  const objects=[
    {ref:view,value:dict({...model.resolve(view).entries,MA:[measurement],
      NA:[dict({Type:name('3DNode'),N:'GaugePyramid',V:true})]})},
    {ref:measurement,value:dict({...measureBase,S:projection})},
    {ref:projection,value:dict({Type:name('Annot'),Subtype:name('Projection'),P:page.pageRef,Rect:[307,65,352,95],
      F:4,Contents:'Control gauge width comment',AP:dict({N:panel}),
      ExData:dict({Type:name('ExData'),Subtype:name('3DM'),M3DREF:measurement})})},
    {ref:panel,value:art},
    {ref:page.pageRef,value:dict({...page.dict.entries,Annots:[...annots,projection]})},
  ];
  const document=Buffer.from(createPdfIncrementalUpdate(model,{objects}));
  assert.deepEqual(document,readFileSync(source));
  assert.deepEqual(JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8')),{
    filename:file,version:'2.0',sha256:hash(document),upstream:hash(bytes),annotation,view,measurement,projection,
  });
}

function pagePixel(bytes,x,y) {
  return loadImage(bytes).then(image=>{
    const canvas=createCanvas(image.width,image.height);
    const context=canvas.getContext('2d');
    context.drawImage(image,0,0);
    return [...context.getImageData(Math.round(x*image.width/360),Math.round((285-y)*image.height/285),1,1).data];
  });
}

async function orangeInk(bytes) {
  const image=await loadImage(bytes);
  const canvas=createCanvas(image.width,image.height);
  const context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  // This rectangle lies above the anchors and includes the authored text, without measuring the geometry itself.
  const pixels=context.getImageData(88,128,490,55).data;
  let count=0;
  for(let i=0;i<pixels.length;i+=4) if (pixels[i]>185 && pixels[i+1]<105 && pixels[i+2]<85) count++;
  return count;
}

mkdirSync(output,{recursive:true});
generate();
const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
const bytes=readFileSync(source);
assert.equal(hash(bytes),manifest.sha256);
execFileSync(qpdf,['--check',source]);
const model=parsePdfDocumentModel(bytes);
assert.equal(effectivePdfVersion(model),manifest.version);
const annotationId='annot:'+refText(manifest.annotation);
const measurementRef=refText(manifest.measurement);
const measure=model.resolve(manifest.measurement);
assert.deepEqual(measure.entries,{...measureBase,S:manifest.projection});
assert.deepEqual(model.resolve(manifest.projection).entries.ExData.entries.M3DREF,manifest.measurement);

async function open(id,data) {
  await driver.open({id,name:file,bytes:data,history:[],cursor:0,cleanCursor:0});
  const projection=await driver.project(id,{page:1});
  const row=projection.annotationIndex.find(item=>item.id===annotationId);
  return {projection,row,assetRef:row.specialized.asset.ref};
}
async function frame(id,assetRef) {
  const result=await driver.project(id,{view:'model-preview',annotationId,assetRef});
  return {result,png:Buffer.from(result.image,'base64')};
}
const saveName=id=>join(output,id+'.png');
async function compareVariant(key,value,assetRef) {
  const variant=Buffer.from(createPdfIncrementalUpdate(model,{objects:[
    {ref:manifest.measurement,value:dict({...measure.entries,[key]:value})},
  ]}));
  await open(key,variant);
  const rendered=await frame(key,assetRef);
  writeFileSync(saveName(key),rendered.png);
  driver.close(key);
  return rendered;
}

try {
  const initial=await open('original',bytes);
  const graph=readPdfInitialModelSource(model,annotationId,initial.assetRef);
  const [record]=graph.view.measurements;
  assert.deepEqual([record.label,record.node1,record.node2,record.textSize,record.color,record.precision,record.suffix,record.projectionRef],
    [measureBase.TRL,measureBase.N1,measureBase.N2,17,measureBase.C,3,'survey',refText(manifest.projection)]);
  const before=await frame('original',initial.assetRef);
  assert.deepEqual(before.result.measurements,['4.000 m survey']);
  assert.ok(before.result.renderedPrimitives>0);
  const pageBefore=Buffer.from((await driver.render('original',1,signal)).bytes);
  writeFileSync(saveName('original'),before.png);
  for(const key of ['N1','N2']) {
    const unavailable=await compareVariant(key,'Unknown fixture node',initial.assetRef);
    assert.equal(unavailable.result.measurements,undefined);
    assert.equal(unavailable.result.renderedPrimitives,before.result.renderedPrimitives);
    assert.notDeepEqual(unavailable.png,before.png);
  }
  const precise=await compareVariant('P',1,initial.assetRef);
  assert.deepEqual(precise.result.measurements,['4.0 m survey']);
  const small=await compareVariant('TS',8,initial.assetRef);
  assert.deepEqual(small.result.measurements,before.result.measurements);
  assert.ok(await orangeInk(before.png)>await orangeInk(small.png)*1.8);
  const green=await compareVariant('C',[.04,.84,.14],initial.assetRef);
  assert.ok(await orangeInk(before.png)>100);
  assert.equal(await orangeInk(green.png),0);
  driver.apply('original',{operation:'setClassic3dNodeVisibility',pageNumber:1,annotationId,nodeName:'GaugePyramid',visible:false});
  const hidden=await frame('original',initial.assetRef);
  assert.equal(hidden.result.measurements,undefined);
  assert.equal(hidden.result.renderedPrimitives,0);
  assert.equal(driver.undo('original'),true);

  driver.apply('original',{operation:'setModelMeasurementCaption',pageNumber:1,annotationId,measurementRef,suffix});
  const saved=Buffer.from(await driver.serialize('original',false));
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const reopened=join(output,'linear-measurement-native-reopened.pdf');
  writeFileSync(reopened,saved);
  execFileSync(qpdf,['--check',reopened]);
  const final=parsePdfDocumentModel(saved);
  assert.equal(effectivePdfVersion(final),manifest.version);
  const current=await open('reopened',saved);
  const finalGraph=readPdfInitialModelSource(final,annotationId,current.assetRef);
  assert.deepEqual(finalGraph.view.measurements,[{...record,suffix}]);
  assert.deepEqual(final.resolve(manifest.projection),model.resolve(manifest.projection));
  const after=await frame('reopened',current.assetRef);
  assert.deepEqual(after.result.measurements,['4.000 m '+suffix]);
  assert.notDeepEqual(after.png,before.png);
  writeFileSync(saveName('reopened'),after.png);
  const pageAfter=Buffer.from((await driver.render('reopened',1,signal)).bytes);
  assert.deepEqual(pageAfter,pageBefore);
  const independent=path=>execFileSync('pdftoppm',['-r','72','-singlefile','-png',path]);
  const poster=independent(source);
  assert.deepEqual(independent(reopened),poster);
  for (const image of [pageBefore,poster]) {
    const panel=await pagePixel(image,330,88);
    assert.ok(panel[1]>panel[0]+65,JSON.stringify(panel));
  }
  writeFileSync(join(output,'poppler-page.png'),poster);
  const treeLock=buildId();
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock,files:1,verified:1,unverified:0},
    results:[{source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),version:manifest.version,pages:1,status:'verified',
      edit:'pdf.setModelMeasurementCaption',initialText:before.result.measurements,finalText:after.result.measurements,
      sourceRender:{model:hash(before.png),pdfPage:hash(pageBefore),referencePage:hash(poster)},
      reopenedRender:{model:hash(after.png),pdfPage:hash(pageAfter),referencePage:hash(poster)}}],
  },null,2)+'\n');
  console.log('Verified linear measurement part visibility, caption formatting, linked projection and native save/reopen.');
} finally { await driver.release() }
