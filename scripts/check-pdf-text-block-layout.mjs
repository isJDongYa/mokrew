import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { resolve, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import test from 'node:test';

const native=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf');
const load=name=>import(pathToFileURL(join(native,'dist/engine/pdfRuntime',name)).href);
const { createPdf2DocumentSession }=await load('editing/pdfDocumentSession.js');
const { readPdfDocumentBuffer }=await load('pdfEngine.js');
const { planPdfTextStyle }=await load('editing/pdfTextStyleEditing.js');
const samples=resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-native-text-layout');

test('measure overflow, justify and reflow an isolated PDF block without moving another native text object',async()=>{
  const source=join(samples,'__echoink_document_fixtures__','pdf','pdf-87-native-replacement-font.pdf');
  const before=readFileSync(source);
  const inspect=async bytes=>(await readPdfDocumentBuffer(source,bytes,{pageLimit:1})).pages[0];
  const starting=await inspect(before);
  const first=starting.textItems.find(run=>run.text==='LEFT RED TIDE RIGHT');
  const command={kind:'pdf.reflowTextBlock',pageNumber:1,target:first.editTarget,start:0,end:first.text.length,
    layout:{text:'NORTH DOCK EAST WEST SOUTH BAY',width:218,height:100,lineHeight:29,indent:16,align:'justify'}};
  const rejected={...command,layout:{...command.layout,height:26}};
  const session=createPdf2DocumentSession(source,before);
  const overflow=planPdfTextStyle(session.model,rejected,'layout').layout;
  assert.equal(overflow.overflow,true);
  assert.ok(overflow.unfitted.length);
  for(const part of overflow.unfitted){
    const line=overflow.lines[part.line];
    assert.equal(rejected.layout.text.slice(part.start,part.end),line.text);
  }
  console.log('Unfitted',JSON.stringify(overflow.unfitted));
  assert.throws(()=>session.apply(rejected),/超出了选定文字块/);
  assert.deepEqual(Buffer.from(session.serialize()),before);
  const plan=planPdfTextStyle(session.model,command,'layout').layout;
  assert.equal(plan.overflow,false);
  assert.ok(plan.lines.length>=2 && plan.lines.length<=3);
  assert.equal(plan.lines[0].x,16);
  assert.equal(plan.lines[0].width,202);
  assert.equal(plan.lines[1].y,-29);
  const right=planPdfTextStyle(session.model,{...command,layout:{...command.layout,align:'right'}},'layout').layout;
  assert.ok(right.lines.every(line=>Math.abs(line.x+line.width-218)<.05));
  const center=planPdfTextStyle(session.model,{...command,layout:{...command.layout,align:'center'}},'layout').layout;
  assert.ok(center.lines.every((line,index)=>Math.abs(line.x-(218-line.width+(index?0:16))/2)<.05));
  assert.equal(session.apply(command).revision,1);
  const saved=Buffer.from(session.save());
  const reopened=await inspect(saved);
  const oldFooter=starting.textItems.find(run=>run.text==='Unchanged footer');
  const savedFooter=reopened.textItems.find(run=>run.text==='Unchanged footer');
  assert.deepEqual([savedFooter.x,savedFooter.y,savedFooter.fontSize],[oldFooter.x,oldFooter.y,oldFooter.fontSize]);
  const authored=reopened.textItems.filter(run=>run.text!=='Unchanged footer');
  assert.equal(authored.map(run=>run.text).join(' ').replace(/\s+/gu,' ').trim(),command.layout.text);
  assert.ok(authored.some(run=>Math.abs(run.y-(first.y-29))<.05));
  assert.ok(authored.some(run=>Math.abs(run.x-(first.x+16))<.05));
  assert.ok(saved.toString('latin1').match(/\]\s+TJ\b/u));
  assert.deepEqual(saved.subarray(0,before.length),before);
  mkdirSync(output,{recursive:true});
  const file=join(output,'pdf-87-native-block-layout-reopened.pdf');
  writeFileSync(file,saved);
  execFileSync('pdftoppm',['-r','96','-singlefile','-png',file,join(output,'authored-layout')]);
});
