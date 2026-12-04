import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas,loadImage } from '@napi-rs/canvas';
import { readingFixture,buildReadingFixture,assertReadingPixels,taggedText,inferredText,rotatedText } from './pdf-reading-order-fixture.mjs';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-reading-order');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const module=name=>import(pathToFileURL(join(runtime,name)));
const { readPdfDocumentBuffer,createPdfPreviewDocumentSource }=await module('pdfEngine.js');
const { parsePdfDocumentModel }=await module('document/pdfDocumentModel.js');
const { createPdf2DocumentSession }=await module('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas }=await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const at=canvas=>(x,y)=>[...canvas.getContext('2d').getImageData(x,y,1,1).data];

async function render(path,phase){
  const bytes=readFileSync(path);
  const view=await readPdfDocumentBuffer(path,bytes);
  const source=createPdfPreviewDocumentSource(path,bytes);
  const preview=await source.createPreviewSnapshot(String);
  for (const [index,page] of view.pages.entries()) {
    const prefix='pdf-61-'+phase+'-p'+(index+1);
    const canvas=createCanvas(page.width,page.height);
    await renderPdfPageToCanvas({canvas,page,renderResources:page.renderResources,scale:1,
      browserRuntime:{document:{createElement:()=>createCanvas(1,1)}}});
    writeFileSync(join(output,prefix+'-echo.png'),canvas.toBuffer('image/png'));
    assertReadingPixels(at(canvas),index+1,'mokrew '+prefix);
    const comparison=join(output,prefix+'-poppler');
    execFileSync('pdftoppm',['-r','72','-f',String(index+1),'-l',String(index+1),'-singlefile','-png',path,comparison]);
    const png=await loadImage(comparison+'.png');
    const reference=createCanvas(png.width,png.height);
    reference.getContext('2d').drawImage(png,0,0);
    assertReadingPixels(at(reference),index+1,'Poppler '+prefix);
  }
  const skipEdit=item=>!item.text.includes('Saved reading order');
  assert.deepEqual(preview.pages[0].textItems.map(item=>item.text),taggedText);
  assert.deepEqual(preview.pages[1].textItems.map(item=>item.text),inferredText);
  assert.deepEqual(preview.pages[2].textItems.filter(skipEdit).map(item=>item.text),rotatedText);
  assert.deepEqual(preview.pages.map(item=>item.readingOrder),[
    {source:'structure',confidence:'authored'},{source:'geometry',confidence:'high'},{source:'geometry',confidence:'high'},
    {source:'geometry',confidence:'low'},
  ]);
  const authored=view.pages[0];
  assert.deepEqual(authored.markedContent.map(item=>[item.mcid,item.actualText]),[
    [1,taggedText[1]],[undefined,undefined],[0,taggedText[0]],[2,taggedText[2]],[3,undefined],
  ]);
  assert.deepEqual(preview.pages[0].textItems.map(item=>item.nativeText),['A','B',undefined,'BA']);
  assert.deepEqual(preview.pages[0].textItems.map(item=>item.readingLine),[0,1,2,3]);
  assert.deepEqual(preview.pages[1].textItems.map(item=>item.readingLine),[0,0,1,2]);
  const copied=source.readTextPages();
  assert.equal(copied[0].text,taggedText.join('\n'));
  assert.equal(copied[1].text,'AB\nAA\nBA');
  assert.ok(copied[2].text.includes(rotatedText.join('\n')));
  assert.deepEqual(source.readTextPages('Vector witness').map(({page})=>page),[1]);
  return copied;
}
test('ActualText spans and structure reading order drive text extraction without changing glyphs or rotated page geometry',async()=>{
  mkdirSync(output,{recursive:true});
  const path=join(fixtures,readingFixture);
  const bytes=readFileSync(path);
  const original=parsePdfDocumentModel(bytes);
  assert.deepEqual(bytes,buildReadingFixture(original.resolve(ref(10)).data));
  await render(path,'before');
  const session=createPdf2DocumentSession(path,bytes);
  const witness='Saved reading order';
  assert.equal(session.apply({kind:'pdf.appendText',pageNumber:3,x:99,y:40,fontSize:7,text:witness}).changed,true);
  const saved=session.serialize();
  assert.deepEqual(Buffer.from(saved.subarray(0,bytes.length)),bytes);
  const copy=join(output,'pdf-61-reading-order-native-reopened.pdf');
  writeFileSync(copy,saved);
  const parsed=parsePdfDocumentModel(saved);
  for(let number=6;number<=21;number++) assert.deepEqual(parsed.resolve(ref(number)),original.resolve(ref(number)));
  const final=await render(copy,'reopened');
  assert.ok(final[2].text.includes(witness));
});
