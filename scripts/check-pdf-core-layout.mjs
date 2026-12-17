import assert from 'node:assert/strict';
import { test } from 'node:test';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync,writeFileSync,mkdirSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import * as canvas from '@napi-rs/canvas';
const folder=resolve(process.argv[2]);
const output=resolve(process.argv[3]);
const root=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree','node_modules/@mokrew/growth.document.pdf/dist');
const component=path=>import(pathToFileURL(join(root,path+'.js')));
const load=path=>component('engine/pdfRuntime/'+path);
const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:preview}=await load('editing/pdfDocumentSession');
const {planPdfTextStyle}=await load('editing/pdfTextStyleEditing');
const {createPdfPreviewDocumentSourceFromAst:source}=await load('pdfEngine');
const {readPdfAgentAst:read}=await load('document/pdfAgentAst');
const {compilePdfDocumentAst:compile,parsePdfDocumentAst:parse}=await load('document/pdfDocumentAst');
const {pdfLineBreakUnits}=await load('editing/pdfTextBlockLayout');
const {createBlankPdfAst}=await component('blank-pdf');
const {scanComposer,createScanPdfAst}=await component('scan-compose');
const file='pdf-core-mokrew-k092-cjk-cid-20261214-a7d6.pdf';
const pdf=readFileSync(join(folder,file));
const text='合计（上海），发货。';
const page=async ast=>(await source(file,ast).createPreviewSnapshot(String,{textHitGeometry:true,pageLimit:1})).pages[0];
const layout=(target,content,width)=>({kind:'pdf.reflowTextBlock',pageNumber:1,target,start:0,end:text.length,
  layout:{text:content,width,height:390,indent:0,align:'left',lineHeight:22}});
const python=(code,...args)=>execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON ?? 'python3',
  ['-c','import sys,pypdf,pymupdf as f; '+code,...args],{encoding:'utf8'});
mkdirSync(output,{recursive:true});

test('PDF-K-010 blank and scanned PDFs start from a document tree and have no empty incremental base',async()=>{
  const a=createBlankPdfAst();
  const b=createBlankPdfAst();
  assert.notEqual(a.documentId,b.documentId);
  assert.equal(a.baseModel.originalBytes.length,0);
  assert.equal(a.pages.length,1);
  assert.equal(a.model.trailer.entries.Root.objectNumber,1);
  const first=a.pages[0].dict.entries;
  assert.equal(first.Resources.kind,'dict');
  assert.ok(Math.abs(first.MediaBox[2]-595.276)<.01);
  assert.throws(()=>compile(a,{mode:'incremental'}),/首次/u);
  const bytes=compile(a);
  const restored=parse(bytes);
  assert.equal(restored.pages.length,1);
  assert.deepEqual(restored.pages[0].dict.entries.MediaBox.map(Math.round),first.MediaBox.map(Math.round));
  assert.equal(restored.pages[0].dict.entries.Resources.kind,'dict');
  writeFileSync(join(output,'blank.pdf'),bytes);
  const drawing={context:async()=>canvas},composer=scanComposer(drawing);
  const bitmap={name:'signature-30-blue-review.png',bytes:readFileSync(join(folder,'signature-30-blue-review.png'))};
  const options={margin:12,paper:'a4',orientation:'portrait',dpi:144};
  const run=signal=>composer.composeScanPdf([bitmap,bitmap],'Scans.pdf',options,signal);
  await assert.rejects(run(AbortSignal.abort()),/abort/iu);
  const staged=await createScanPdfAst(drawing,[bitmap,bitmap],'Scans.pdf',options,new AbortController().signal);
  assert.equal(staged.baseModel.originalBytes.length,0);
  assert.equal(staged.pages.length,2);
  assert.throws(()=>compile(staged,{mode:'incremental'}),/首次/u);
  for(const ast of [a,staged]){
    assert.equal(ast.model.security.decryption.status,'not-encrypted');
    for(const scope of ['overview','capabilities','diagnostics','text','fields','outline','annotations','tables','paragraphs'])
      assert.equal(read(ast,{scope}).scope,scope);
    assert.equal(read(ast,{scope:'page',page:1}).page,1);
    assert.equal(read(ast,{scope:'object',objectNumber:1}).value.kind,'dict');
    assert.equal(read(ast,{scope:'search',query:'foo'}).items.length,0);
    assert.equal(read(ast,{scope:'compilation'}).canCompile,true);
  }
  // Full compilation assigns new object numbers. Verify the bytes reached by each binding.
  const {decodePdfStream}=await load('content/pdfStreamContexts');
  const digest=(ast,ref)=>{
    if(!ref)return;
    const stream=ast.model.resolve(ref);
    assert.equal(stream.kind,'stream');
    return {kind:ref.kind,sha:createHash('sha256').update(decodePdfStream(stream,ast.model.objects)).digest('hex'),
      mask:digest(ast,stream.dict.entries.SMask)};
  };
  const describe=ast=>({
    root:ast.model.trailer.entries.Root,
    pages:ast.pages.map(({dict})=>({
      mediaBox:dict.entries.MediaBox.map(n=>Number(n.toFixed(4))),
      source:digest(ast,dict.entries.Contents),
      image:digest(ast,dict.entries.Resources.entries.XObject?.entries.ScanImage),
    })),
    images:read(ast,{scope:'objects'}).items.filter(i=>i.type==='image').map(i=>[i.page,i.item.width,i.item.height]),
  });
  const draft=describe(staged);
  assert.equal(draft.root.objectNumber,1);
  assert.ok(draft.pages.every(p=>p.image.kind==='ref' && p.source.kind==='ref' && Math.abs(p.mediaBox[2]-595.276)<.01));
  assert.deepEqual(draft.images.map(i=>i[0]),[1,2]);
  assert.deepEqual(describe(parse(compile(staged))),draft);
  const result=await run(new AbortController().signal);
  const scanned=parse(result);
  assert.deepEqual(describe(scanned),draft);
  writeFileSync(join(output,'creation.json'),JSON.stringify({draft,reopened:describe(scanned),blank:describe(a)},null,2));
  assert.equal(scanned.pages.length,2);
  const images=read(scanned,{scope:'objects'}).items.filter(i=>i.type==='image');
  assert.deepEqual(images.map(i=>i.page),[1,2]);
  const dest=join(output,'scans.pdf');
  writeFileSync(dest,result);
  python('d=pypdf.PdfReader(sys.argv[1],strict=True); assert len(d.pages)==2; assert all(len(p.get_images())==1 for p in f.open(sys.argv[1]))',dest);
});

test('PDF-K-085/092/093/094 CJK, clusters, punctuation, numeric groups and explicit overflow',async()=>{
  assert.equal(createHash('sha256').update(pdf).digest('hex'),'085da0359a4b1284f0f657def44ac8c2b3c1d9b3e7060153193b2fe3235debc4');
  const ast=parse(pdf);
  const run=read(ast,{scope:'text'}).items[0];
  assert.equal(run.text,text);
  const measure=(value,width)=>planPdfTextStyle(ast.model,layout(run.editTarget,value,width),'layout').layout;
  const rows=[];
  for(let width=16;width<=176;width+=8) {
    const plan=measure(text,width);
    assert.equal(plan.lines.map(line=>line.text).join(''),text);
    assert.equal(plan.overflow,width<48);
    for (const line of plan.lines) {
      assert.doesNotMatch(line.text,/^[，。）]|（$/u);
      if (!plan.overflow) assert.ok(line.width<=width+.001);
    }
    rows.push({width,lines:plan.lines.map(line=>line.text),overflow:plan.overflow});
  }
  assert.deepEqual(measure(text,80).lines.map(line=>line.text),['合计（上','海），发','货。']);
  assert.deepEqual(measure(text,160).lines.map(line=>line.text),[text]);
  const value='金额￥1,234.50元，税率13％\n日期2026-12-14 货号AB-1209';
  const plan=measure(value,112);
  assert.equal(plan.overflow,false);
  for(const token of ['￥1,234.50元，','13％','2026-12-14','AB-1209']) assert.ok(plan.lines.some(line=>line.text.includes(token)),token);
  assert.equal(measure(value,90).overflow,true);
  assert.deepEqual(pdfLineBreakUnits('（中）A\u0301……👩‍💻'),['（中）','A\u0301','……','👩‍💻']);
  const editor=open(file,pdf);
  const original=editor.ast();
  const target=read(original,{scope:'text'}).items[0].editTarget;
  assert.throws(()=>editor.apply(layout(target,value,90)),/超出/u);
  assert.equal(editor.ast(),original);
  assert.throws(()=>editor.apply({operation:'replaceText',pageNumber:1,target,text:'北京'}),/encode|缺少/u);
  assert.deepEqual(compile(editor.ast()),pdf);
  editor.apply(layout(target,value,112));
  editor.undo();
  assert.deepEqual(compile(editor.ast()),pdf);
  editor.redo();
  const saved=compile(editor.ast());
  const reopened=read(parse(saved),{scope:'text'}).items;
  const external=join(output,'amount.pdf');
  writeFileSync(external,saved);
  assert.equal(reopened.filter(item=>item.fontSize===16).map(item=>item.text).join('').replace(/\s+/gu,''),value.replace(/\s+/gu,''));
  const actual=python('print(pypdf.PdfReader(sys.argv[1],strict=True).pages[0].extract_text())',external);
  for(const token of ['￥1,234.50元','13％','2026-12-14','AB-1209']) assert.ok(actual.includes(token),actual);
  writeFileSync(join(output,'layout-boundaries.json'),JSON.stringify({file,rows,plan,actual},null,2));
});

test('PDF-K-092 shrink, save and expand a native Chinese text block without losing explicit empty paragraphs',async()=>{
  const editor=open(file,pdf);
  const first=await page(editor.ast());
  const value=text+'\n\n'+text;
  const block=first.textBlocks.find(b=>b.text===text);
  assert.ok(block?.canEditText);
  const command={operation:'setTextBlockGeometry',pageNumber:1,target:block.target,width:80,height:320,text:value};
  const draft=await page(preview(editor.ast(),command));
  const words=p=>p.textItems.filter(item=>item.fontSize===16).map(item=>[item.text,item.x,item.y]);
  assert.equal(words(draft).length,6);
  editor.apply(command);
  assert.deepEqual(words(await page(editor.ast())),words(draft));
  editor.undo();
  assert.deepEqual(words(await page(editor.ast())),words(first));
  editor.redo();
  const saved=compile(editor.ast());
  writeFileSync(join(output,'narrow.pdf'),saved);
  const again=open(file,saved);
  const fresh=await page(again.ast());
  const narrow=fresh.textBlocks.find(b=>b.text===value);
  assert.ok(narrow,JSON.stringify(fresh.textBlocks.map(b=>b.text)));
  assert.deepEqual(words(fresh),words(draft));
  again.apply({operation:'setTextBlockGeometry',pageNumber:1,target:narrow.target,width:200});
  const expanded=compile(again.ast());
  writeFileSync(join(output,'wide.pdf'),expanded);
  const wide=await page(parse(expanded));
  assert.ok(wide.textBlocks.some(b=>b.text===value));
  assert.deepEqual(words(wide).map(r=>r[0]),[text,text]);
  assert.ok(words(wide)[0][2]-words(wide)[1][2]>32);
  assert.deepEqual(wide.textItems.filter(r=>r.fontSize===12).map(r=>[r.text,r.x,r.y]),
    first.textItems.filter(r=>r.fontSize===12).map(r=>[r.text,r.x,r.y]));
});

test('PDF-K-091/094 contract reflow preserves spaces across soft wraps and full-width numbers in real outputs',()=>{
  const file='pdf-core-mokrew-k086-font-boundaries-20261214-cd72.pdf';
  const bytes=readFileSync(join(folder,file));
  const reports=[];
  const content='合同  ２０２６－１２－１４ 金额￥１，２３４．５０元  税率１３％ 货号AB-1209';
  const tokens=['２０２６－１２－１４','￥１，２３４．５０元','１３％','AB-1209'];
  const rows=ast=>read(ast,{scope:'text',page:3,order:'drawing',glyphDetails:true}).items;
  const compare=ast=>rows(ast).map(r=>[r.text,r.x,r.y,r.width,r.glyphs.map(g=>g.advance)]);
  for(const width of [190,200,210,220,230,240]) {
    const session=open(file,bytes);
    const [first]=rows(session.ast());
    const command={kind:'pdf.reflowTextBlock',pageNumber:3,target:first.editTarget,start:0,end:first.text.length,
      layout:{text:content,width,height:300,indent:0,align:'left',lineHeight:22}};
    const plan=planPdfTextStyle(session.model,command,'layout').layout;
    assert.equal(plan.overflow,false);
    const parts=plan.lines.map(l=>l.text);
    assert.equal(parts.join(''),content);
    for(const token of tokens)assert.ok(parts.some(t=>t.includes(token)));
    const before=session.ast();
    const simulated=compare(preview(before,command));
    assert.equal(session.ast(),before);
    assert.deepEqual(simulated.map(r=>r[0]),parts);
    session.apply(command);
    assert.deepEqual(compare(session.ast()),simulated);
    session.undo();
    assert.deepEqual(compile(session.ast()),bytes);
    session.redo();
    const data=compile(session.ast());
    const reopened=compare(parse(data));
    assert.deepEqual(reopened,simulated);
    const outputFile=join(output,'contract-'+width+'.pdf');
    writeFileSync(outputFile,data);
    const expected=parts.join('\n');
    const actual=JSON.parse(python("import json;print(json.dumps([pypdf.PdfReader(sys.argv[1],strict=True).pages[2].extract_text(),f.open(sys.argv[1])[2].get_text()]))",outputFile));
    assert.equal(actual[0],expected);
    assert.equal(actual[1],expected+'\n');
    reports.push({width,parts,actual,coordinates:reopened.map(r=>r.slice(1,4)),sha:createHash('sha256').update(data).digest('hex')});
  }
  writeFileSync(join(output,'contracts.json'),JSON.stringify({file,content,reports}));
});
