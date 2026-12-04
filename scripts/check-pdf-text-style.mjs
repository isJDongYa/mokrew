import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { resolve, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import test from 'node:test';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const moduleRoot=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf');
const load=name=>import(pathToFileURL(join(moduleRoot,'dist/engine/pdfRuntime',name)).href);
const { createPdf2DocumentSession }=await load('editing/pdfDocumentSession.js');
const { readPdfDocumentBuffer }=await load('pdfEngine.js');
const base=resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-native-text-style');

test('one isolated native PDF text run preserves neighbouring characters and paints real type/style changes on reopen', async()=>{
  const source=join(base,'__echoink_document_fixtures__/pdf/pdf-50-canal-native-links-bookmarks-and-text.pdf');
  const before=readFileSync(source);
  const inspect=bytes=>readPdfDocumentBuffer(source,bytes,{pageLimit:1});
  const [head,original]=(await inspect(before)).pages[0].textItems;
  const session=createPdf2DocumentSession(source,before);
  const pick={ kind:'pdf.setTextStyle',pageNumber:1,target:original.editTarget,start:6,end:14,
    style:{ family:'Times',size:12,bold:true,italic:true,underline:true,strike:true,rise:'super',spacing:.23,
      color:[198/255,41/255,59/255],opacity:.65 } };
  assert.throws(()=>session.apply({...pick,start:20}),/字符范围/);
  session.apply(pick);
  const first=Buffer.from(session.serialize());
  assert.deepEqual(first.subarray(0,before.length),before);
  const edited=await inspect(first);
  const rendered=edited.pages[0].textItems;
  assert.equal(rendered.map(run=>run.text).slice(1).join(''),original.text);
  const [stillHead,prefix,selected,suffix]=rendered;
  assert.equal(prefix.x,original.x);
  assert.equal(selected.text,'RED TIDE');
  assert.equal(selected.fontSize,12);
  assert.ok(selected.y>original.y+4);
  assert.equal(suffix.y,original.y);
  assert.deepEqual([stillHead.text,stillHead.x,stillHead.y],[head.text,head.x,head.y]);
  assert.ok(first.toString('latin1').includes('/Times-BoldItalic'));
  assert.equal(session.undo(),true);
  assert.deepEqual(Buffer.from(session.serialize()),before);
  assert.equal(session.redo(),true);
  assert.deepEqual(Buffer.from(session.serialize()),first);
  const reopened=createPdf2DocumentSession(source,first);
  reopened.apply({kind:'pdf.setTextStyle',pageNumber:1,target:stillHead.editTarget,start:3,end:11,style:{rise:'sub'}});
  const second=Buffer.from(reopened.save());
  const printed=await inspect(second);
  assert.ok(printed.pages[0].textItems.some(run=>run.text==='Portrait' && run.y<head.y-3));
  mkdirSync(output,{recursive:true});
  const checked=join(output,'pdf-50-native-styled-selection.pdf');
  writeFileSync(checked,second);
  for(const [label,file] of [['source',source],['styled',checked]])
    execFileSync('pdftoppm',['-cropbox','-r','96','-f','1','-l','1','-singlefile','-png',file,join(output,label)]);
  async function countRed(path) {
    const image=await loadImage(path), canvas=createCanvas(image.width,image.height), ctx=canvas.getContext('2d');
    ctx.drawImage(image,0,0);
    const pixels=ctx.getImageData(Math.floor(image.width*.03),Math.floor(image.height*.39),Math.floor(image.width*.71),Math.floor(image.height*.16)).data;
    return pixels.reduce((count,red,index)=>count+Number(index%4===0 && red>160 && pixels[index+1]<155 && red-pixels[index+1]>57),0);
  }
  assert.ok(await countRed(join(output,'styled.png'))>await countRed(join(output,'source.png'))+20);
});
