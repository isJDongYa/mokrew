import assert from 'node:assert/strict';
import { execFileSync,spawn } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync,rmSync,existsSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,Image,DOMMatrix,loadImage } from '@napi-rs/canvas';
import { overprintFixture,buildOverprintFixture,width,height,points } from './pdf-overprint-fixture.mjs';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-overprint');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const cli=process.env.MOKREW_MUTOOL;
assert.ok(cli,'Use the real local MuPDF mutool for this test.');
const load=(pkg,file)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',file)));
const {create}=await load('growth.document.pdf','format.js');
const {pdfOverprintProof}=await load('growth.document.pdf','overprint-proof.js');
const {parsePdfDocumentModel}=await load('growth.document.pdf','engine/pdfRuntime/document/pdfDocumentModel.js');
const {decodePdfStreamData}=await load('growth.document.pdf','engine/pdfRuntime/filters/pdfFilters.js');
const {inspectProgram}=await load('sand.process','programs.js');
const {programSupports}=await load('contracts','programs.js');
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const intent='output-intent:9:0';
const tool={...await inspectProgram('mutool',cli,new AbortController().signal),source:'manual'};
assert.ok(programSupports('mutool',tool),JSON.stringify(tool));

export function assertOverprinted(values) {
  const [cyan,green,red,yellow]=values;
  assert.ok(cyan[0]<45 && cyan[1]>200 && cyan[2]>220,JSON.stringify(values));
  assert.ok(green[0]<45 && green[1]>200 && green[2]<55,JSON.stringify(values));
  assert.ok(red[0]>190 && red[1]<90 && red[2]<55,JSON.stringify(values));
  assert.ok(yellow[0]>210 && yellow[1]>210 && yellow[2]<55,JSON.stringify(values));
}
export async function sampleOverprint(png) {
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height),context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  return Object.values(points).map(([x,y])=>[...context.getImageData(Math.floor(x*image.width/width),Math.floor((height-y)*image.height/height),1,1).data]);
}

test('Managed local mutool proofs process and spot inks from the current native revision and selected ICC profile',async()=>{
  mkdirSync(output,{recursive:true});
  const path=join(fixtures,overprintFixture);
  const bytes=readFileSync(path);
  const parsed=parsePdfDocumentModel(bytes);
  const sourceIcc=parsed.resolve(ref(8));
  const icc=decodePdfStreamData(sourceIcc.data,sourceIcc.dict);
  assert.deepEqual(bytes,buildOverprintFixture(icc));
  const iccPath=join(output,'pdf-78-extracted-test-profile.icc');
  writeFileSync(iccPath,icc);
  const version=tool.version.split('.').map(Number);
  const flag=version[0]>1 || version[1]>=28 ? '-M' : '-O';
  const reference=(mode,source)=>execFileSync(cli,['draw','-q','-F','png','-o','-','-r','144','-w','1400','-h','1400',
    '-c','rgb','-L',flag,String(mode),'-e',iccPath,source,'1']);
  const without=reference(0,path);
  const expected=reference(1,path);
  const base=await sampleOverprint(without);
  assert.deepEqual(base[0],base[1],'knockout colors match when simulation is turned off');
  assert.ok(base[2][2]>100,'the independent spot no longer combines with the yellow plate');
  writeFileSync(join(output,'pdf-78-mutool-no-overprint.png'),without);
  let active=0;
  const programs={resolveProgram:async role=>{assert.equal(role,'mutool');return tool},track(role,candidate){
    assert.equal(role,'mutool'); assert.equal(candidate,tool); active++; return ()=>{active--};
  }};
  const proof=pdfOverprintProof({mkdirSync,rmSync,atomicWrite:writeFileSync},(file,args,options)=>{
    const embedded=args[args.indexOf('-e')+1];
    assert.deepEqual(readFileSync(embedded),icc);
    assert.equal(file,tool.path);
    return spawn(file,args,options);
  },programs);
  const driver=create({context:async()=>({createCanvas,Image,DOMMatrix})},{existsSync,readFileSync},{spawn},undefined,proof);
  const doc=(id,bytes)=>({id,name:overprintFixture,bytes,history:[],cursor:0,cleanCursor:0});
  await driver.open(doc('source',bytes));
  assert.equal((await driver.project('source',{view:'output-proof-options'})).available,true);
  const render=async id=>{
    const state=await driver.project(id,{view:'output-proof',outputIntent:intent,page:1,overprint:true});
    assert.equal(state.profile.id,intent);
    assert.equal(state.overprint,true);
    assert.equal(active,0,'the managed tool is released after render');
    return Buffer.from(state.image,'base64');
  };
  const before=await render('source');
  assert.deepEqual(before,expected);
  assertOverprinted(await sampleOverprint(before));
  writeFileSync(join(output,'pdf-78-echo-managed-overprint.png'),before);
  await assert.rejects(driver.project('source',{view:'output-proof',outputIntent:'output-intent:10:0',page:1,overprint:true}),/no supported embedded ICC/u);
  driver.apply('source',{kind:'pdf.appendText',pageNumber:1,x:30,y:164,fontSize:12,text:'Pending native proof'});
  const pending=await render('source');
  assert.notDeepEqual(pending,before,'the external proof sees unsaved native changes');
  const revised=Buffer.from(await driver.serialize('source',false));
  assert.deepEqual(revised.subarray(0,bytes.length),bytes);
  const saved=join(output,'pdf-78-native-overprint-saved-reopened.pdf');
  writeFileSync(saved,revised);
  assert.match(execFileSync(cli,['draw','-q','-F','text','-o','-',saved,'1'],{encoding:'utf8'}),/Pending native proof/u);
  await driver.open(doc('saved',revised));
  const reopened=await render('saved');
  assert.deepEqual(reopened,pending);
  assert.deepEqual(reopened,reference(1,saved));
  assertOverprinted(await sampleOverprint(reopened));
  writeFileSync(join(output,'pdf-78-echo-managed-overprint-reopened.png'),reopened);
  await driver.release();
});
