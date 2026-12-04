import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, ImageData, Path2D, loadImage } from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-stencil-alternates');
const output=resolve(process.argv[3]??'dist/test-results/pdf-stencil-alternates');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pkg=join(tree,'node_modules/@mokrew');
const load=(name,path)=>import(pathToFileURL(join(pkg,name,'dist',path)).href);
const {create:pdfFormat}=await load('growth.document.pdf','format.js');
const {parsePdfDocumentModel}=await load('growth.document.pdf','engine/pdfRuntime/document/pdfDocumentModel.js');
const {renderPdfPageToCanvas}=await load('document','canvas/pdfCanvasDevice.js');
const format=pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
Object.assign(globalThis,{DOMMatrix,ImageData,Path2D});
const open=(id,bytes)=>format.open({id,name:id+'.pdf',bytes,history:[],cursor:0,cleanCursor:0});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const groups=['ocg:10:0','ocg:11:0'];
const source=join(fixtures,'pdf20-stencil-alternates.pdf');
const savedPath=join(output,'pdf20-stencil-alternates-reopened.pdf');
const original=readFileSync(source);
const colors={left:[191,64,32],right:[32,128,191],paper:[230,230,230]};
const pointOffsets=[[18,31],[54,31],[18,66],[54,66]];
const base=[1,0,1,0];
const upper=[1,1,0,0];
const lower=[0,0,1,1];
const diagonals=[1,0,0,1];
const coverage=pattern=>Object.fromEntries(['left','right'].map(tile=>[tile,pattern.map(p=>p ? colors[tile] : colors.paper)]));
const near=(actual,expected)=>{
  for (const tile of ['left','right']) {
    assert.equal(actual[tile].length,expected[tile].length);
    actual[tile].forEach((pixel,index)=>assert.ok(pixel.every((sample,channel)=>Math.abs(sample-expected[tile][index][channel])<=2),
      tile+' '+index+' actual '+pixel+' expected '+expected[tile][index]));
  }
};
mkdirSync(output,{recursive:true});

function pixels(canvas) {
  const ctx=canvas.getContext('2d');
  return Object.fromEntries([['left',12],['right',105]].map(([tile,xStart])=>[tile,pointOffsets.map(([x,y])=>{
    const data=ctx.getImageData(xStart+x,y,1,1).data;
    assert.equal(data[3],255);
    return [...data].slice(0,3);
  })]));
}
async function render(id,page,print) {
  const preview=await format.project(id,{page,print});
  const view=preview.pages[0];
  assert.deepEqual([view.width,view.height],[195,110]);
  const canvas=createCanvas(195,110);
  await renderPdfPageToCanvas({canvas,page:view,renderResources:preview.renderResources,scale:1,browserRuntime});
  return {colors:pixels(canvas),png:canvas.toBuffer('image/png')};
}
async function poppler(file,page) {
  const raster=execFileSync('pdftoppm',['-r','72','-singlefile','-f',String(page),'-l',String(page),'-png',file],{stdio:['ignore','pipe','pipe']});
  const image=await loadImage(raster);
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return pixels(canvas);
}
const python=process.env.MOKREW_PIKEPDF_PYTHON;
assert.ok(python,'Set MOKREW_PIKEPDF_PYTHON to Python with pikepdf installed.');
async function reference(file,tag,page,viewIndex,printIndex) {
  const referencePdf=join(output,'reference-'+tag+'.pdf');
  for (const [mode,index] of [['view',viewIndex],['print',printIndex]]) {
    execFileSync(python,['-c',`
import pikepdf, sys
source, target, page, index=sys.argv[1:]
with pikepdf.open(source) as pdf:
 tree=pdf.Root.Pages
 assert len(tree.Kids)==2 and tree.Kids[int(page)-1].objgen==(3,0)
 xobjects=pdf.pages[int(page)-1].Resources.XObject
 base=xobjects.Stencil
 assert base.objgen==(5,0) and base.ImageMask and '/ColorSpace' not in base
 candidates=base.Alternates
 assert candidates.is_indirect
 for position,kind in enumerate(candidates):
  assert kind.Image.ImageMask and int(kind.Image.BitsPerComponent)==1
  assert '/ColorSpace' not in kind.Image and '/Alternates' not in kind.Image
 assert candidates[0].OC.objgen==(10,0) and candidates[1].OC.objgen==(11,0)
 assert candidates[2].DefaultForPrinting
 assert base.read_bytes()==b'\\x0f'*8
 assert candidates[0].Image.read_bytes()==b'\\x00'*4+b'\\xff'*4
 assert list(candidates[1].Image.Decode)==[1,0]
 assert candidates[2].Image.read_bytes()==b'\\x0f'*4+b'\\xf0'*4
 select=base if index=='base' else candidates[int(index)].Image
 if '/Alternates' in base: del base.Alternates
 xobjects.Stencil=select
 del pdf.Root.OCProperties
 pdf.save(target,min_version='2.0')
 `,file,referencePdf,page,index],{stdio:['ignore','pipe','pipe']});
    const expected=index==='base'?base:index===0?upper:index===1?lower:diagonals;
    near(await poppler(referencePdf,page),coverage(expected));
    const actual=await render(tag,page,mode==='print');
    near(actual.colors,coverage(expected));
    writeFileSync(join(output,tag+'-'+mode+'.png'),actual.png);
  }
}
const toggle=(group,visible)=>({kind:'pdf.setOptionalContentGroupVisibility',groupId:group,visible});
await open('initial',original);
const before=await format.project('initial',{page:1});
assert.deepEqual(before.optionalContent.groups.map(item=>item.id),groups);
await reference(source,'initial',1,0,2);
format.apply('initial',toggle(groups[0],false));
near((await render('initial',1,false)).colors,coverage(lower));
format.apply('initial',toggle(groups[1],false));
near((await render('initial',1,false)).colors,coverage(base));
near((await render('initial',1,true)).colors,coverage(diagonals));
assert.equal(format.undo('initial'),true);
near((await render('initial',1,false)).colors,coverage(lower));
format.apply('initial',{kind:'pdf.movePage',pageNumber:1,position:2});
near((await render('initial',2,false)).colors,coverage(lower));
const saved=Buffer.from(await format.serialize('initial',false));
assert.deepEqual(saved.subarray(0,original.length),original);
writeFileSync(savedPath,saved);
const model=parsePdfDocumentModel(saved);
assert.equal(model.header.version,'2.0');
assert.deepEqual(model.getPages().map(({pageRef})=>pageRef.objectNumber),[12,3]);
const ocConfig=model.resolve(model.resolve(model.catalog.entries.OCProperties).entries.D);
assert.deepEqual(ocConfig.entries.OFF.map(group=>group.objectNumber),[10]);
await open('reopened',saved);
await reference(savedPath,'reopened',2,1,2);
const report={status:'verified',source,sourceSha256:sha(original),reopened:savedPath,reopenedSha256:sha(saved),version:'2.0',pages:2,
  renderers:['mokrew stencil coverage and two nonstroking colours in View and Print','Poppler raster of pikepdf explicit ISO reference stencil'],
  edit:'native alternate layer visibility and page movement, preserving all stencil resources'};
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock:sha(readFileSync(join(tree,'tree-lock.json'))),
  files:1,verified:1},results:[report]},null,2)+'\n');
console.log('Stencil alternates verified by actual ink and unchanged background pixels in View and Print, native layer/page changes, and saved reopen.');
