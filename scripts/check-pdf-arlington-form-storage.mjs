import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [mode,directory,destination]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode) && directory);
const fixtures=resolve(directory);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pkg=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load=file=>import(pathToFileURL(join(pkg,file)).href);
const {writePdfWithFullCrossReference}=await load('engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const {extractPdfLogicalStructure}=await load('engine/pdfRuntime/document/pdfLogicalStructure.js');
const {create}=await load('format.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const file='pdf20-tagged-form-from-embedded-stream.pdf';
const manifestFile=join(fixtures,'form-source.json');
const source=join(fixtures,file);
const title='Harbor calibration graphic';
const updatedTitle='Harbor calibration, verified blue and orange channels';
const background='.96 .97 .99 rg 0 0 340 205 re f\n';
const art='.09 .28 .62 rg 0 0 160 80 re f\n.94 .46 .13 rg 16 20 128 25 re f\n.94 .96 .98 rg 76 10 12 60 re f\n';
const decoy='1 0 1 rg 0 0 160 80 re f';

function generate() {
  const objects=[];
  function add(value) {
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  }
  const put=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
  const stream=(bytes,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(bytes)});
  const root=add(null),pages=add(null),livePage=add(null),controlPage=add(null),structure=add(null),figure=add(null);
  const columns=32,payload=Buffer.from(art.padEnd(Math.ceil(art.length/columns)*columns,' '));
  const filtered=Buffer.alloc(payload.length/columns*(columns+1),2);
  for (let row=0;row<payload.length/columns;row++) for (let column=0;column<columns;column++) {
    const position=row*columns+column;
    filtered[row*(columns+1)+column+1]=payload[position]-(payload[position-columns]??0);
  }
  const packed=deflateSync(filtered);
  const resource=stream(packed,{Type:name('EmbeddedFile'),Subtype:name('application/octet-stream'),Params:dict({Size:packed.length})});
  const filespec=add(dict({Type:name('Filespec'),F:'calibration-operators.bin',UF:'calibration-operators.bin',EF:dict({F:resource,UF:resource})}));
  const form=stream(decoy,{Type:name('XObject'),Subtype:name('Form'),FormType:1,BBox:[0,0,160,80],Resources:dict({}),
    F:filespec,FFilter:name('FlateDecode'),FDecodeParms:dict({Predictor:12,Colors:1,BitsPerComponent:8,Columns:columns}),StructParent:4});
  const base={Type:name('Page'),Parent:pages,MediaBox:[0,0,340,205]};
  put(livePage,dict({...base,Resources:dict({XObject:dict({Cal:form})}),
    Contents:stream('/Artifact BMC\n'+background+'EMC\nq 1 0 0 1 86 65 cm /Cal Do Q\n')}));
  put(controlPage,dict({...base,Resources:dict({}),Contents:stream('/Artifact BMC\n'+background+'q 1 0 0 1 86 65 cm\n'+art+'Q\nEMC\n')}));
  put(pages,dict({Type:name('Pages'),Kids:[livePage,controlPage],Count:2}));
  put(figure,dict({Type:name('StructElem'),S:name('Figure'),P:structure,Pg:livePage,Alt:title,
    K:dict({Type:name('OBJR'),Pg:livePage,Obj:form})}));
  const parentTree=add(dict({Nums:[4,figure]}));
  put(structure,dict({Type:name('StructTreeRoot'),K:[figure],ParentTree:parentTree,ParentTreeNextKey:5}));
  put(root,dict({Type:name('Catalog'),Pages:pages,Lang:'en-US',StructTreeRoot:structure,MarkInfo:dict({Marked:true})}));
  const id={kind:'hex-bytes',data:Buffer.from(sha(payload).slice(0,32),'hex')};
  const bytes=writePdfWithFullCrossReference(objects,{Root:root,ID:[id,id]},'2.0');
  mkdirSync(fixtures,{recursive:true});
  writeFileSync(source,bytes);
  writeFileSync(manifestFile,JSON.stringify({sha256:sha(bytes),form,filespec,resource,figure,
    source:'https://pdf-issues.pdfa.org/32000-2-2020/clause07.html'},null,2)+'\n');
}

function modelOf(bytes,manifest,label) {
  const model=parsePdfDocumentModel(bytes);
  const figure=extractPdfLogicalStructure(model).elements.find(item=>item.type==='Figure');
  assert.equal(figure.alternateDescription,label);
  const form=model.resolve(manifest.form);
  assert.equal(form.dict.entries.FDecodeParms.entries.Predictor,12);
  assert.equal(form.data.toString('latin1'),decoy);
  const structRoot=model.resolve(model.catalog.entries.StructTreeRoot);
  const [key,owner]=model.resolve(structRoot.entries.ParentTree).entries.Nums;
  assert.equal(key,form.dict.entries.StructParent);
  assert.deepEqual(owner,manifest.figure);
  assert.deepEqual(model.resolve(owner).entries.K.entries.Obj,manifest.form);
  return {model,figure};
}

async function pixels(png) {
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height);
  const context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  const coordinates=[[95,65],[130,105],[166,86],[247,100]];
  const scale=image.width/340;
  assert.equal(image.height,205*scale);
  return coordinates.map(([x,y])=>Array.from(context.getImageData(x*scale,y*scale,1,1).data));
}

async function verify() {
  const output=resolve(destination);
  mkdirSync(output,{recursive:true});
  const manifest=JSON.parse(readFileSync(manifestFile,'utf8'));
  const bytes=readFileSync(source);
  assert.equal(sha(bytes),manifest.sha256);
  const first=modelOf(bytes,manifest,title);
  const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const signal=new AbortController().signal;
  const open=(id,bytes)=>driver.open({id,name:file,bytes,history:[],cursor:0,cleanCursor:0});
  const reopened=join(output,'form-structure-native-reopened.pdf');
  const independent=file=>execFileSync('pdftoppm',['-r','72','-singlefile','-f','2','-l','2','-png',file]);
  let saved;
  try {
    execFileSync(qpdf,['--check',source]);
    await open('source',bytes);
    const raster=Buffer.from((await driver.render('source',1,signal)).bytes);
    const expected=await pixels(independent(source));
    assert.deepEqual(await pixels(raster),expected);
    driver.apply('source',{kind:'pdf.setStructureElement',elementId:first.figure.id,alternateDescription:updatedTitle});
    assert.equal(driver.undo('source'),true);
    assert.equal(driver.redo('source'),true);
    saved=Buffer.from(await driver.serialize('source',false));
    assert.deepEqual(saved.subarray(0,bytes.length),bytes);
    writeFileSync(reopened,saved);
    execFileSync(qpdf,['--check',reopened]);
    const changed=modelOf(saved,manifest,updatedTitle).model;
    for (const ref of [manifest.form,manifest.filespec,manifest.resource]) assert.deepEqual(changed.resolve(ref),first.model.resolve(ref));
    await open('reopened',saved);
    const after=Buffer.from((await driver.render('reopened',1,signal)).bytes);
    assert.deepEqual(await pixels(after),expected);
    const reference=independent(reopened);
    assert.deepEqual(await pixels(reference),expected);
    writeFileSync(join(output,'original-echo.png'),raster);
    writeFileSync(join(output,'reopened-echo.png'),after);
    writeFileSync(join(output,'inline-reference-poppler.png'),reference);
  } finally { await driver.release(); }
  const treeLock=sha(readFileSync(join(tree,'tree-lock.json')));
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1},
    results:[{status:'verified',source,sourceSha256:sha(bytes),reopened,reopenedSha256:sha(saved),version:'2.0',pages:2,
      renderers:['mokrew PDF canvas','Poppler inline equivalent'],edit:'native Figure alternative description'}]},null,2)+'\n');
}

if (mode==='generate') generate();
else await verify();
