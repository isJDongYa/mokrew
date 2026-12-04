import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { basename, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { createCanvas,DOMMatrix,Image } from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-official');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-arlington-official-witnesses');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const open=(base,path)=>import(pathToFileURL(join(base,path)).href);
const { createPdf2DocumentSession }=await open(runtime,'editing/pdfDocumentSession.js');
const { countPdfSignatures }=await open(runtime,'editing/pdfSignatureEditingPolicy.js');
const { parsePdfDocumentModel }=await open(runtime,'document/pdfDocumentModel.js');
const { createPdfPreviewDocumentSource }=await open(runtime,'pdfEngine.js');
const shared=join(tree,'node_modules/@mokrew/document/dist/canvas');
const { renderPdfPageToCanvas }=await open(shared,'pdfCanvasDevice.js');
const { replacePdfImageUrls }=await open(shared,'images.js');
const environmentBonds={ requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id]) };
const options={environmentBonds};
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const title='mokrew native metadata round-trip';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const filenames=readdirSync(fixtures).filter(name=>name.endsWith('.pdf')).sort();

async function echoRaster(path,bytes,pageNumber) {
  const source=createPdfPreviewDocumentSource(path,bytes,options);
  const projected=await source.createPreviewSnapshot((_,id)=>'echo-resource:'+id,{pageOffset:pageNumber-1,pageLimit:1});
  const page=projected.pages[0];
  assert.equal(page.pageNumber,pageNumber);
  assert.ok(page.width>0 && page.height>0);
  const rendered=await replacePdfImageUrls(page,async id=>{
    const image=await source.readImageResourceBuffer(id);
    return 'data:'+image.mimeType+';base64,'+Buffer.from(image.buffer).toString('base64');
  });
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:rendered,renderResources:projected.renderResources,browserRuntime,
    scale:Math.min(1,920/Math.max(page.width,page.height))});
  assert.ok(canvas.width>1 && canvas.height>1);
  return { png:canvas.toBuffer('image/png'), drawOperations:rendered.renderOps.length };
}

function popplerRaster(path,pageNumber) {
  return execFileSync('pdftoppm',['-cropbox','-r','36','-f',String(pageNumber),'-l',String(pageNumber),'-singlefile','-png',path],
    {maxBuffer:8*1024*1024});
}

for (const filename of filenames) {
  test(filename,async()=>{
    const source=join(fixtures,filename);
    const bytes=readFileSync(source);
    const original=parsePdfDocumentModel(bytes);
    const folder=join(output,basename(filename,'.pdf'));
    mkdirSync(folder,{recursive:true});
    const pages=original.getPages().length;
    assert.ok(pages>0);
    const evidence={source,sourceSha256:sha(bytes),pages,renderedPages:[]};
    const signed=Boolean(countPdfSignatures(original));
    let saved, native;
    if (signed) {
      assert.throws(()=>createPdf2DocumentSession(filename,bytes,options),{code:'PDF_SIGNED_EDITING_BLOCKED'});
      evidence.nativeOperation='signed-read-only';
    } else {
      const session=createPdf2DocumentSession(filename,bytes,options);
      assert.equal(session.apply({kind:'pdf.setMetadata',values:{Title:title}}).changed,true);
      native=session.serialize();
      assert.notEqual(sha(native),evidence.sourceSha256);
      saved=join(folder,'native-reopened.pdf');
      writeFileSync(saved,native);
      const reopened=parsePdfDocumentModel(readFileSync(saved));
      assert.equal(reopened.resolve(reopened.trailer.entries.Info).entries.Title,title);
      assert.deepEqual(reopened.getPages().map(page=>page.pageRef),original.getPages().map(page=>page.pageRef));
      evidence.nativeOperation='AST-save-and-reopen';
      evidence.nativeSha256=sha(native);
    }
    for (let index=1;index<=pages;index++) {
      const front=await echoRaster(source,bytes,index);
      const independent=popplerRaster(source,index);
      writeFileSync(join(folder,'echo-'+index+'.png'),front.png);
      writeFileSync(join(folder,'poppler-'+index+'.png'),independent);
      if (saved) {
        const again=await echoRaster(saved,native,index);
        assert.deepEqual(again.png,front.png,'mokrew native save preserves the page paint');
        assert.deepEqual(popplerRaster(saved,index),independent,'independent PDF reader preserves the page paint');
      }
      evidence.renderedPages.push({number:index,drawOperations:front.drawOperations,echoPngSha256:sha(front.png),popplerPngSha256:sha(independent)});
    }
    assert.deepEqual(readFileSync(source),bytes);
    writeFileSync(join(folder,'evidence.json'),JSON.stringify(evidence,null,2)+'\n');
  });
}
