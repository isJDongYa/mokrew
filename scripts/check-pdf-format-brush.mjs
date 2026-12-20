import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { resolve, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import test from 'node:test';

const root=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf');
const load=file=>import(pathToFileURL(join(root,'dist/engine/pdfRuntime',file)).href);
const { createPdf2DocumentSession }=await load('editing/pdfDocumentSession.js');
const { readPdfDocumentBuffer }=await load('pdfEngine.js');
const { planPdfTextStyle }=await load('editing/pdfTextStyleEditing.js');
const samples=resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-format-brush');

test('capture paint and type style from one object, brush it on another and clear only locally authored formatting on reopen',async()=>{
  const file=join(samples,'__echoink_document_fixtures__','pdf','pdf-87-native-replacement-font.pdf');
  const original=readFileSync(file);
  const inspect=async bytes=>(await readPdfDocumentBuffer(file,bytes,{pageLimit:1})).pages[0];
  const find=(page,text)=>page.textItems.find(run=>run.text===text);
  const top='LEFT RED TIDE RIGHT',foot='Unchanged footer';
  const select=(run,kind)=>({kind, pageNumber:1, target:run.editTarget,start:0,end:run.text.length});
  const session=createPdf2DocumentSession(file,original);
  const defaultPage=await inspect(original);
  assert.throws(()=>session.apply(select(find(defaultPage,foot),'pdf.clearTextStyle')),/已单独应用格式/);
  const style={family:'Times',size:23,bold:true,italic:true,underline:true,strike:true,spacing:.11,color:[.18,.4,.78],opacity:.8};
  session.apply({...select(find(defaultPage,top),'pdf.setTextStyle'),style});
  const formatted=await inspect(session.serialize());
  const brush=planPdfTextStyle(session.model,select(find(formatted,top),'pdf.setTextStyle'),'style').captured;
  assert.deepEqual(brush,{...style,risePoints:0});
  session.apply({...select(find(formatted,foot),'pdf.setTextStyle'),style:brush});
  const applied=Buffer.from(session.save());
  const after=await inspect(applied);
  assert.equal(find(after,foot).fontSize,23);
  assert.ok(after.renderOps.filter(op=>op.type==='stroke').length>=4);
  const reopened=createPdf2DocumentSession(file,applied);
  reopened.apply({...select(find(after,foot),'pdf.setTextStyle'),style:{size:20}});
  const changed=await inspect(reopened.serialize());
  assert.equal(find(changed,foot).fontSize,20);
  reopened.apply(select(find(changed,foot),'pdf.clearTextStyle'));
  const cleared=Buffer.from(reopened.save());
  const final=await inspect(cleared);
  assert.ok(final.renderOps.filter(op=>op.type==='stroke').length<after.renderOps.filter(op=>op.type==='stroke').length);
  const attributes=({text,x,y,fontSize})=>[text,x,y,fontSize];
  assert.deepEqual(attributes(find(final,foot)),attributes(find(defaultPage,foot)));
  assert.deepEqual(attributes(find(final,top)),attributes(find(after,top)));
  const split=createPdf2DocumentSession(file,applied);
  split.apply({...select(find(after,top),'pdf.clearTextStyle'),start:5,end:8});
  const partial=Buffer.from(split.save());
  const fragments=await inspect(partial);
  const retained=createPdf2DocumentSession(file,partial);
  for(const word of ['LEFT ',' TIDE RIGHT']) {
    const target=select(find(fragments,word),'pdf.setTextStyle');
    assert.deepEqual(planPdfTextStyle(retained.model,target,'style').captured,brush);
  }
  const middle=find(fragments,'RED');
  assert.equal(middle.fontSize,find(defaultPage,top).fontSize);
  assert.deepEqual(middle.color,find(defaultPage,top).color);
  assert.deepEqual(attributes(find(fragments,foot)),attributes(find(after,foot)));
  assert.equal(fragments.renderOps.filter(op=>op.type==='stroke').length,
    after.renderOps.filter(op=>op.type==='stroke').length+2);
  assert.throws(()=>retained.apply(select(middle,'pdf.clearTextStyle')),/已单独应用格式/);
  mkdirSync(output,{recursive:true});
  for(const [name,bytes] of [['brushed',applied],['cleared',cleared],['partial',partial]]) {
    const saved=join(output,'pdf-87-format-'+name+'-reopened.pdf');
    writeFileSync(saved,bytes);
    execFileSync('pdftoppm',['-r','96','-singlefile','-png',saved,join(output,name)]);
  }
});
