import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync,mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas,DOMMatrix,Image,loadImage } from '@napi-rs/canvas';

const [sourceArgument,outputArgument] = process.argv.slice(2);
if (!sourceArgument || !outputArgument) throw new Error('Usage: node check-pdf-arlington-cid.mjs PDF OUTPUT_DIRECTORY');
const file=resolve(sourceArgument);
const output=resolve(outputArgument);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,path)=>import(pathToFileURL(join(base,path)).href);
const {createPdfPreviewDocumentSource,readPdfDocumentBuffer}=await load(runtime,'pdfEngine.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const expected = ['句読点、棒ですー。','『括弧も縦書き。』','〔括弧も縦書き。〕','【括弧も縦書き。】','「括弧も縦書き。」','縦書きのテスト'];

async function render(path,bytes) {
  const snapshot=await readPdfDocumentBuffer(path,bytes);
  const page=snapshot.pages[0];
  const columns=page.textItems.filter(item=>item.fontName==='HiraMinPro-W3-Identity-V');
  assert.deepEqual(columns.map(item=>item.text),expected,'Adobe-Japan1 extraction includes vertical punctuation and brackets');
  const source=createPdfPreviewDocumentSource(path,bytes,{environmentBonds});
  const preview=await source.createPreviewSnapshot(id=>id,{pageOffset:0,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime});
  return {canvas,columns,png:canvas.toBuffer('image/png')};
}

function measureColumns(canvas,columns) {
  const context=canvas.getContext('2d');
  return columns.map(column=>{
    const x=Math.floor(column.x)-18;
    const y=Math.floor(canvas.height-column.y)-15;
    const data=context.getImageData(x,y,45,300).data;
    let count=0;
    for (let i=0;i<data.length;i+=4) {
      if (data[i+3]>127 && Math.min(data[i],data[i+1],data[i+2])<160) count++;
    }
    return count;
  });
}

function independentRaster(path) {
  return execFileSync('pdftoppm',['-r','72','-f','1','-l','1','-singlefile','-png',path],{
    maxBuffer:8*1024*1024,timeout:12000,stdio:['ignore','pipe','pipe'],
  });
}

mkdirSync(output,{recursive:true});
const original=readFileSync(file);
assert.equal(digest(original),'64df210d4b119e2af344911a6711764a3569c970265b8b61a2fa08b6c1fe073c');
const before=await render(file,original);
const nativeInk=measureColumns(before.canvas,before.columns);
const popplerBefore=independentRaster(file);
const image=await loadImage(popplerBefore);
const reference=createCanvas(image.width,image.height);
reference.getContext('2d').drawImage(image,0,0);
const referenceInk=measureColumns(reference,before.columns);
writeFileSync(join(output,'echo-vertical.png'),before.png);
writeFileSync(join(output,'poppler-vertical.png'),popplerBefore);
assert.ok(nativeInk.every(count=>count>=280),'each Japanese column visibly paints in mokrew: '+nativeInk.join(', '));
assert.ok(referenceInk.every(count=>count>=280),'each column has independent visible evidence: '+referenceInk.join(', '));

const session=createPdf2DocumentSession(file,original);
let saved;
try {
  assert.equal(session.apply({kind:'pdf.setMetadata',values:{Title:'Vertical Japanese CID witness'}}).changed,true);
  saved=Buffer.from(session.save());
} finally { session.close(); }
const reopened=join(output,'native-reopened.pdf');
writeFileSync(reopened,saved);
const after=await render(reopened,saved);
assert.deepEqual(after.png,before.png);
assert.deepEqual(independentRaster(reopened),popplerBefore);
assert.deepEqual(readFileSync(file),original);
const result={source:file,sourceSha256:digest(original),reopened,reopenedSha256:digest(saved),
  extractedColumns:expected,nativeInk,referenceInk};
writeFileSync(join(output,'results.json'),JSON.stringify(result,null,2)+'\n');
console.log(JSON.stringify(result));
