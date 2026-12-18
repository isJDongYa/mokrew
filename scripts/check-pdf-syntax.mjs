import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import * as cryptography from 'node:crypto';
import { brotliCompressSync, constants as zlib } from 'node:zlib';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixture = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-syntax');
const runtime = resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const compiled = path => import(pathToFileURL(join(runtime, path)).href);
const { parsePdfDocumentModel } = await compiled('document/pdfDocumentModel.js');
const { createPdf2DocumentSession } = await compiled('editing/pdfDocumentSession.js');
const { readPdfDocumentModel } = await compiled('pdfEngine.js');
const { parsePdfIndirectObjectAt } = await compiled('syntax/objectParser/pdfIndirectObjectParser.js');
const { decodePdfTextString } = await compiled('syntax/pdfTextString.js');
const { readXrefStreamField } = await compiled('document/xref/parser.js');
const { protectPdfPassword } = await compiled('document/pdfPasswordProtection.js');
const { createPdfFile, createPdfIncrementalUpdate, writePdfWithFullCrossReference } = await compiled('document/pdfIncrementalUpdate.js');
const { loadProtectedPdfForReading } = await compiled('document/pdfDocumentAccess.js');
const { parsePdfContentStreamAst, validatePdfContentStreamAst } = await compiled('content/pdfContentStream.js');
const { decodePdfStreamDataWithDiagnostics, getPdfStreamDecodeParams } = await compiled('filters/pdfFilters.js');

const syntaxName = 'pdf-36-lexical-objects-and-extensions.pdf';
const hybridName = 'pdf-37-hybrid-reference-and-filter-pipeline.pdf';
const linearizationName = 'pdf-38-linearized-first-window-and-hints.pdf';
const driftName = 'comparison-38-startxref-drift.pdf';
const brotliName = 'comparison-38-brotli-extension-registry.pdf';
const read = name => readFileSync(join(fixture,name));
const text = (bytes, span) => bytes.toString('latin1', span.startOffset, span.endOffset);
const obj = (model, key) => model.objects.get(key)?.value;
mkdirSync(output,{recursive:true});

async function verifyRoundTrip(name, original, title, verify, renderWithPoppler = true) {
  const source = createPdf2DocumentSession(name, original);
  assert.deepEqual(source.serialize(), original, 'unedited native output is byte identical');
  const prior = await readPdfDocumentModel(name, source.ast().model);
  assert.equal(source.apply({ kind: 'pdf.setMetadata', values: { Title: title } }).changed, true);
  const saved = source.serialize();
  assert.deepEqual(saved.subarray(0,original.length), original, 'native incremental edit retains source bytes');
  const path = join(output, name.replace(/\.pdf$/u,'-native-reopened.pdf'));
  writeFileSync(path,saved);
  const reopened = createPdf2DocumentSession(path,readFileSync(path));
  const result = await readPdfDocumentModel(path,reopened.ast().model);
  assert.equal(result.documentInfo.Title,title);
  assert.deepEqual(result.pages[0].renderOps,prior.pages[0].renderOps);
  await verify(reopened.ast().model,result);
  if (!renderWithPoppler) return;
  const render = (input, suffix) => {
    const prefix = join(output, name.replace(/\.pdf$/u,suffix));
    execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-f','1','-singlefile','-r','88','-png',input,prefix]);
    return readFileSync(prefix+'.png');
  };
  const originalPixels = render(join(fixture,name),'-source');
  assert.ok(originalPixels.byteLength > 1000);
  assert.deepEqual(render(path,'-reopened'),originalPixels,'independent Poppler renders unchanged exact pixels');
}

test('PDF-P001–P004 PDF-P006–P028 reads declared version, original primitive bytes and indirect stream Length through native AST save and actual render', async () => {
  const source = read(syntaxName);
  await verifyRoundTrip(syntaxName,source,'Harbor syntax verified', (model,snapshot) => {
    const {syntax} = snapshot;
    assert.equal(syntax.headerVersion,'1.7');
    assert.equal(text(source,syntax.headerSpan),'%PDF-1.7');
    assert.equal(syntax.catalogVersion,'2.0');
    assert.equal(syntax.effectiveVersion,'2.0');
    assert.deepEqual(syntax.extensions.map(row=>[row.prefix,row.baseVersion,row.level,row.revision,row.support]),[
      ['ISO_','2.0',32004,':2024','standalone-read-supported'],
      ['ISO_','2.0',24064,':2023','unimplemented'],
      ['HRBR','1.7',9,undefined,'unimplemented'],
    ]);
    const {entries} = obj(model,'8 0');
    assert.deepEqual(entries.Numbers,[17,-0.625,40,-3]);
    assert.equal(entries['Harbor Call#'],'one (nested) (octal)');
    assert.equal(entries.OddHex,'ab`');
    assert.equal(entries.Newlines,'first\nsecond\nthird');
    assert.deepEqual(entries.Array,[true,false,null,{kind:'name',value:'Pilot'},{kind:'ref',objectNumber:7,generationNumber:3}]);
    assert.deepEqual(Object.entries(entries.Ordered.entries),[['First',9],['Second','mapped']]);
    assert.equal(decodePdfTextString(entries.DocEncoding),'Deck•€');
    assert.equal(decodePdfTextString(entries.Unicode16),'港口 🚢');
    assert.equal(decodePdfTextString(entries.Unicode8),'潮位 ¥');
    assert.ok(model.resolve(entries.Array[4]).entries.Font.entries.F1,'nonzero-generation resource resolves');
    assert.equal(model.objects.get('7 0'),undefined);
    const trace = model.inspectObjectSyntax('8:0');
    assert.equal(trace.space,'file');
    assert.deepEqual(trace.tokens.filter(row=>row.raw).map(row=>[row.kind,row.raw,text(source,row.span)]),[
      ['integer','+00017','+00017'], ['real','-.625','-.625'], ['real','40.0','40.0'], ['integer','-3','-3'], ['integer','9','9'],
    ]);
    assert.ok(trace.tokens.some(row=>row.kind === 'comment' && text(source,row.span) === '% dictionary note begins here'));
    for (const [kind, value] of [
      ['name','/Harbor#20Call#23'],['literal-string','(one (nested) \\050octal\\051)'],
      ['hex-string','<61\t62 6>'],['boolean','true'],['boolean','false'],['null','null'],['ref','7 3 R'],
    ]) assert.ok(trace.tokens.some(row=>row.kind===kind && text(source,row.span)===value),kind+' '+value);
    assert.equal(trace.valueSpan.startOffset,trace.tokens[0].span.startOffset);
    assert.equal(trace.valueSpan.endOffset,trace.tokens[0].span.endOffset);
    const raw = obj(model,'9 0');
    assert.deepEqual(raw.data,Buffer.from('harbor\x00stream\xff\r\nraw','latin1'));
    assert.equal(raw.dict.entries.Filter.value,'HarborPrivate');
    const content = obj(model,'4 0');
    assert.equal(model.resolve(content.dict.entries.Length),content.data.length);
    assert.deepEqual(content.data,source.subarray(content.source.dataSpan.startOffset,content.source.dataSpan.endOffset));
    assert.equal(text(source,content.source.endstreamSpan),'endstream');
    assert.equal(snapshot.pages[0].text,'Harbor syntax reference');
    assert.deepEqual(snapshot.pages[0].renderOps.find(op=>op.type==='setFillColor')?.color,[0.08,0.38,0.42]);
  });
});

test('PDF-P029–P035 PDF-P037 PDF-P041–P043 PDF-P045–P048 PDF-V008–V011 decodes filters and preserves hybrid xref precedence through native save and rendering', async () => {
  const original = read(hybridName);
  const base = parsePdfDocumentModel(original);
  const [, first] = base.xref.revisions;
  assert.equal(base.xref.revisions[0].sections[1].source.kind,'hybrid-reference');
  const previousEof = original.indexOf('%%EOF',first.startOffset) + 6;
  const history = parsePdfDocumentModel(original.subarray(0,previousEof));
  assert.equal(history.xref.sections.length,1);
  assert.equal(obj(history,'21 0').entries.BaseFont.value,'Courier');
  assert.equal(obj(history,'22 0'),'Historical object now retired');
  assert.equal(obj(history,'23 0'),'Historical generation');
  assert.equal((await readPdfDocumentModel(hybridName,history)).pages[0].text,'Historical revision');
  await verifyRoundTrip(hybridName,original,'Harbor hybrid verified',(model,snapshot)=>{
    assert.deepEqual(model.xref.sections.map(section=>section.kind),['table','table','stream','table']);
    assert.equal(model.xref.revisions[1].sections[1].source.tableOffset,model.xref.revisions[1].startOffset);
    assert.deepEqual(model.xref.revisions[1].sections[1].trailer.entries.W,[1,5,2]);
    assert.equal(readXrefStreamField(Buffer.from('0100234567','hex'),0,5,0),0x100234567);
    assert.equal(readXrefStreamField(Buffer.alloc(0),0,0,1),1);
    assert.equal(model.xref.entries.get('12 0').objectStreamIndex,1);
    assert.equal(model.xref.entries.get('21 0').objectStreamIndex,0);
    assert.equal(model.xref.entries.get('22 1').kind,'free');
    assert.equal(model.xref.entries.has('22 0'),false);
    assert.equal(model.xref.entries.has('23 0'),false);
    assert.equal(obj(model,'23 1'),'Current generation');
    assert.equal(obj(model,'12 0'),'Compressed second');
    assert.equal(obj(model,'21 0').entries.BaseFont.value,'Helvetica');
    const trace = model.inspectObjectSyntax('21:0');
    assert.equal(trace.space,'decoded-object-stream');
    assert.equal(trace.objectStreamRef,'25:0');
    assert.ok(trace.valueSpan.startOffset > 0);
    assert.ok(trace.tokens.some(item=>item.kind==='name'));
    assert.deepEqual(model.trailer.entries.Root,{kind:'ref',objectNumber:1,generationNumber:0});
    const identifiers=trailer=>trailer.entries.ID.map(value=>Buffer.from(value,'latin1').toString('hex'));
    const previous=identifiers(model.xref.revisions[1].sections[0].trailer);
    assert.deepEqual(previous,['0123456789abcdef1032547698badcfe','abcdef0123456789547698badcfe1032']);
    const current=identifiers(model.trailer);
    assert.equal(current.length,2);
    assert.equal(current[0],previous[0]);
    assert.match(current[1],/^[0-9a-f]{32}$/u);
    assert.notEqual(current[1],previous[1]);
    const lzwStream = obj(model,'7 0');
    assert.deepEqual(getPdfStreamDecodeParams(lzwStream.dict).map(params=>params?.entries.Predictor ?? null),[null,2]);
    for (const [id, expected, result] of [
      ['6 0',['ASCIIHexDecode'],'0.10 0.34 0.65 rg 36 145 108 37 re f'],
      ['7 0',['ASCII85Decode','LZWDecode'],'0.75 0.25 0.12 rg 153 145 108 37 re f'],
      ['8 0',['RunLengthDecode'],'0.31 0.58 0.15 rg 270 145 108 37 re f'],
      ['9 0',['FlateDecode'],'0.45 0.19 0.58 rg 36 93 108 37 re f'],
    ]) {
      const stream = obj(model,id);
      const decoded = decodePdfStreamDataWithDiagnostics(stream.data,stream.dict);
      assert.deepEqual(decoded.appliedFilters,expected);
      assert.equal(decoded.data.toString(),result);
    }
    assert.equal(snapshot.pages[0].text,'Harbor hybrid final');
    assert.deepEqual(snapshot.pages[0].renderOps.filter(op=>op.type==='setFillColor').map(({color})=>color),
      [[0,0,0],[.1,.34,.65],[.75,.25,.12],[.31,.58,.15],[.45,.19,.58]]);
  });
});

test('PDF-P005 PDF-P054 PDF-P055 reports truncation at the last available byte and enforces decode and nesting budgets',()=>{
  const original = read(syntaxName);
  const cutoff = original.subarray(0,original.length-4);
  assert.throws(()=>parsePdfDocumentModel(cutoff),error=>error.code==='unexpected-end' && error.offset===cutoff.length);
  const malformed = Buffer.from('1 0 obj\n(unfinished','ascii');
  assert.throws(()=>parsePdfIndirectObjectAt(malformed,0),error=>error.code==='unexpected-end' && error.offset===malformed.length);
  const tooDeep = Buffer.from('1 0 obj\n'+'['.repeat(130)+'0'+']'.repeat(130)+'\nendobj','ascii');
  assert.throws(()=>parsePdfIndirectObjectAt(tooDeep,0),error=>error.code==='depth-limit' && error.offset===136);
  const files = Array.from({length:66},(_,offset)=>{
    const number = offset+1;
    const ref = identity=>({kind:'ref',objectNumber:identity,generationNumber:0});
    const dict = entries=>({kind:'dict',entries});
    const value = number === 66 ? 0 : {kind:'stream',dict:dict({}),data:Buffer.alloc(0)};
    return {ref:ref(number),value};
  });
  // Serialize the base structure then expand the stream Length declarations into an invalid dependency chain.
  const bytes = createPdfFile(files,files[0].ref);
  const indirect = Buffer.from(bytes);
  const parts = indirect.toString('latin1').split('xref\n')[0];
  const revised = parts.replace(/(\d+) 0 obj\n<< \/Length 0 >>/gu,(_,value)=>value+' 0 obj\n<< /Length '+(Number(value)+1)+' 0 R >>');
  const offsets = [...revised.matchAll(/(?:^|\n)(\d+) 0 obj\n/gu)].map(match=>match.index+1);
  const rows = '0000000000 65535 f \n' + offsets.map(offset=>String(offset).padStart(10,'0')+' 00000 n \n').join('');
  const source = Buffer.from(revised+'xref\n0 67\n'+rows+'trailer\n<< /Size 67 /Root 1 0 R >>\nstartxref\n'+revised.length+'\n%%EOF\n','latin1');
  assert.throws(()=>parsePdfDocumentModel(source),error=>error.code==='depth-limit' && error.offset===offsets[65]);
  const hybrid = parsePdfDocumentModel(read(hybridName));
  const flate = obj(hybrid,'9 0');
  assert.throws(()=>decodePdfStreamDataWithDiagnostics(flate.data,flate.dict,{limits:{maxDecodedBytes:30}}),/resource budget/u);
  const result = decodePdfStreamDataWithDiagnostics(Buffer.from('x'),{kind:'dict',entries:{Filter:[
    {kind:'name',value:'HarborPrivate'},{kind:'name',value:'FlateDecode'},
  ]}});
  assert.deepEqual(result.unsupportedFilters,['HarborPrivate']);
  assert.deepEqual(result.appliedFilters,[]);
  assert.deepEqual(result.data,Buffer.from('x'));
});

test('PDF-P052 PDF-P053 records unambiguous xref repair and object reference cycles without changing page paint',async()=>{
  const original = read(driftName);
  const source = parsePdfDocumentModel(original);
  const repair = source.xref.repairs[0];
  assert.equal(repair.kind,'startxref-offset');
  assert.equal(repair.declaredOffset,repair.recoveredOffset + 1);
  assert.equal(text(original,repair.span),String(repair.declaredOffset));
  assert.equal(original.toString('latin1',repair.recoveredOffset,repair.recoveredOffset + 4),'xref');
  const earlier = await readPdfDocumentModel(driftName, source);
  assert.deepEqual(earlier.syntax.crossReferenceRepairs,source.xref.repairs);
  assert.ok(earlier.objectIndex.referenceCycles.cycles.some(cycle=>
    cycle.objectRefs.join(',')==='2:0,3:0,2:0' && cycle.closingPath.join(',')==='Parent'));
  assert.equal(earlier.pages[0].text,'Harbor syntax reference');
  await verifyRoundTrip(driftName,original,'Harbor repaired native revision',(model,snapshot)=>{
    assert.deepEqual(model.xref.repairs,[]);
    assert.equal(model.xref.revisions[1].startOffset,repair.recoveredOffset);
    assert.ok(snapshot.objectIndex.referenceCycles.cycles.some(cycle=>cycle.objectRefs.join(',')==='2:0,3:0,2:0'));
  });
});

test('PDF-P049–P051 PDF-V033–V034 reads QPDF hints, detects outside edits, and retires invalid hints in native AST saves',async()=>{
  const bytes = read(linearizationName);
  const model = parsePdfDocumentModel(bytes);
  const snapshot = await readPdfDocumentModel(linearizationName,model);
  const linearization = snapshot.syntax.linearization;
  assert.equal(linearization.status,'valid');
  assert.equal(linearization.expectedLength,bytes.length);
  assert.equal(linearization.pageCount,3);
  assert.deepEqual(linearization.hints.streams,[{offset:686,length:139}]);
  assert.deepEqual(linearization.hints.offsets,{sharedObjects:49});
  assert.equal(linearization.hints.pageHints.firstPageOffset,825);
  assert.deepEqual(linearization.hints.pageHints.pages.map(page=>[page.objectCount,page.byteLength]),
    [[8,767],[3,434],[4,435]]);
  assert.deepEqual(linearization.hints.pageHints.pages[1].shared,[{group:6,numerator:0},{group:7,numerator:0}]);
  assert.equal(linearization.hints.sharedObjectHints.firstPageGroups,8);
  assert.equal(linearization.firstPage.index,0);
  assert.equal(linearization.firstPage.objectRef,'16:0');
  assert.equal(linearization.firstPage.objects.length,8);
  assert.match(bytes.toString('latin1',linearization.firstPage.startOffset,linearization.firstPage.endOffset),/^16 0 obj\b/u);
  assert.match(snapshot.pages[0].text,/FIELD CALIBRATION/u);
  const externallyUpdated = createPdfIncrementalUpdate(model,{objects:[{ref:model.trailer.entries.Info,value:{
    kind:'dict',entries:{Title:'Canal survey after a foreign incremental edit'},
  }}]});
  const stale = (await readPdfDocumentModel(linearizationName,parsePdfDocumentModel(externallyUpdated))).syntax.linearization;
  assert.equal(stale.status,'stale');
  assert.equal(stale.hints,undefined);
  assert.equal(stale.issues[0].field,'L');
  assert.equal(text(bytes,stale.issues[0].span),'/L');

  await verifyRoundTrip(linearizationName,bytes,'Canal survey with newly saved metadata',async(reopened,result)=>{
    assert.deepEqual(result.pages.map(page=>page.text),snapshot.pages.map(page=>page.text));
    assert.equal(result.syntax.linearization,undefined);
    assert.equal(reopened.getPages().length,3);
    assert.equal(reopened.xref.entries.get('13 1').kind,'free');
    assert.equal(reopened.xref.entries.get('15 1').kind,'free');
    assert.equal(reopened.objects.has('13 0'),false);
    assert.equal(reopened.objects.has('15 0'),false);
    assert.equal(reopened.xref.revisions[1].sections[0].entries.get('13 0').kind,'in-use');
  });

  const incorrect = Buffer.from(bytes);
  const hintLocation = incorrect.indexOf('/H [ 686 139 ]');
  assert.ok(hintLocation > 0);
  incorrect.write('/H [ 686 039 ]',hintLocation,'ascii');
  const badHints = await readPdfDocumentModel(linearizationName,parsePdfDocumentModel(incorrect));
  assert.equal(badHints.syntax.linearization.status,'invalid');
  assert.equal(badHints.syntax.linearization.issues[0].field,'H');
  assert.equal(badHints.syntax.linearization.issues[0].span.startOffset,686);
  assert.deepEqual(badHints.pages[0].renderOps,snapshot.pages[0].renderOps);
});

test('PDF-V007 recovers an ancestor link locally and commits the repaired page tree with a native edit',async()=>{
  const name = 'comparison-38-page-tree-cycle.pdf';
  const original = read(name);
  const source = parsePdfDocumentModel(original);
  assert.deepEqual(source.getPages().map(page=>page.pageRef.objectNumber),[3]);
  const before = await readPdfDocumentModel(name,source);
  assert.equal(before.pages[0].text,'Harbor syntax reference');
  assert.deepEqual(before.syntax.pageTreeRepairs,[
    {objectRef:'2:0',omitted:[{index:1,targetRef:'2:0'}],declaredCount:2,recoveredCount:1},
  ]);
  await verifyRoundTrip(name,original,'Harbor page tree repaired',(model,snapshot)=>{
    assert.deepEqual(snapshot.syntax.pageTreeRepairs,[]);
    assert.deepEqual(obj(model,'2 0').entries.Kids,[{kind:'ref',objectNumber:3,generationNumber:0}]);
    assert.equal(obj(model,'2 0').entries.Count,1);
  });
  const session = createPdf2DocumentSession(name,original);
  assert.deepEqual(session.serialize(),original);
  session.apply({kind:'pdf.insertBlankPage',position:2,width:500,height:280});
  assert.equal(parsePdfDocumentModel(session.serialize()).getPages().length,2);
  session.undo();
  assert.deepEqual(session.serialize(),original);
  session.redo();
  assert.equal(parsePdfDocumentModel(session.serialize()).getPages().length,2);
  for (const [filename,message] of [
    ['comparison-35-pages-inner-count-mismatch.pdf',/does not match descendant pages/u],
    ['comparison-35-pages-self-parent.pdf',/cycle in Parent references/u],
  ]) assert.throws(()=>parsePdfDocumentModel(read(filename)).getPages(),message);
});

test('PDF-P036 selects each explicit Crypt filter before reading content and verifies a native reprotected save',async()=>{
  const name = 'comparison-34-r6-explicit-crypt-filters.pdf';
  const original = read(name);
  const owner = 'synthetic-owner-34';
  const changedOwner = 'HarborProofOwner-Stage70';
  const open = (bytes,password) => parsePdfDocumentModel(bytes,{password,environmentBonds:{
    requireById: name=>name==='mokrew.trait.environment.cryptography' ? cryptography : undefined,
  }});
  const raw = parsePdfDocumentModel(original);
  assert.deepEqual(raw.getPages().map(page=>page.contents[0].dict.entries.Filter).slice(1),
    [[{kind:'name',value:'Crypt'},{kind:'name',value:'FlateDecode'}],{kind:'name',value:'Crypt'}]);
  const source = open(original,owner);
  for (const [index,applied] of [[0,['FlateDecode']],[1,['FlateDecode']],[2,[]]]) {
    const stream = source.getPages()[index].contents[0];
    const data = decodePdfStreamDataWithDiagnostics(stream.data,stream.dict);
    assert.deepEqual(data.appliedFilters,applied);
    assert.deepEqual(data.unsupportedFilters,[]);
  }
  const labels = ['AESV3 DEFAULT STREAM 34','AESV3 EXPLICIT STDCF 34','IDENTITY EXPLICIT STREAM 34'];
  const snapshot = await readPdfDocumentModel(name,source);
  assert.deepEqual(snapshot.pages.map(page=>page.text.split('\n')[0]),labels);
  assert.ok(snapshot.pages.every(page=>page.renderOps.length > 3));
  const saved = protectPdfPassword(original,{currentPassword:owner,ownerPassword:changedOwner,userPassword:'',
    permissions:['print','printHigh','copy','content','annotations','form','assembly'],encryptMetadata:true});
  const filename = join(output,'pdf-34-explicit-crypt-native-reprotected.pdf');
  writeFileSync(filename,saved);
  const reopened = await readPdfDocumentModel(filename,open(readFileSync(filename),changedOwner));
  assert.deepEqual(reopened.pages.map(page=>page.renderOps),snapshot.pages.map(page=>page.renderOps));
  for (const [index] of labels.entries()) {
    const path = join(output,'pdf-34-reprotected-page-'+(index+1));
    execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
      ['-opw',changedOwner,'-f',String(index+1),'-singlefile','-r','88','-png',filename,path]);
    assert.ok(readFileSync(path+'.png').byteLength > 1000);
  }
});

test('PDF-V006 PDF-V032 checks published developer identifiers and renders and rewrites the Brotli extension in PDF 2.0',async()=>{
  const original = read(brotliName);
  const first = await readPdfDocumentModel(brotliName,parsePdfDocumentModel(original));
  const extensions = first.syntax.extensions;
  assert.deepEqual(extensions.map(({prefix,baseVersion,level})=>[prefix,baseVersion,level]),[
    ...[32001,32002,32003,32004,24064,32007].map(level=>['ISO_','2.0',level]),
    ['ESIC','1.7',1],['ESIC','1.7',2],['ESIX','1.7',1], ...[1,3,5,8].map(level=>['ADBE','1.7',level]),
    ['PDFa','2.0',1],
  ]);
  assert.ok(extensions.every(item=>item.versionMatches && item.revisionMatches && item.standard));
  assert.deepEqual(extensions.filter(item=>item.support==='implemented').map(item=>item.prefix),['PDFa']);
  assert.equal(first.pages[0].text,'Brotli canal registry');
  assert.deepEqual(first.pages[0].renderOps.find(op=>op.type==='setFillColor')?.color,[.11,.43,.51]);
  await verifyRoundTrip(brotliName,original,'Brotli registry reload verified',(model,snapshot)=>{
    assert.deepEqual(model.xref.sections.map(section=>section.kind),['table','stream']);
    assert.deepEqual(snapshot.syntax.extensions,extensions);
    assert.match(snapshot.pages[0].text,/Brotli canal registry/u);
  },false);

  const filter = {kind:'dict',entries:{Filter:{kind:'name',value:'BrotliDecode'}}};
  const data = Buffer.from('canal-audit '.repeat(200));
  const largeWindow = brotliCompressSync(data,{params:{[zlib.BROTLI_PARAM_LARGE_WINDOW]:1,[zlib.BROTLI_PARAM_LGWIN]:26}});
  assert.deepEqual(decodePdfStreamDataWithDiagnostics(largeWindow,filter).data,data);
  assert.throws(()=>decodePdfStreamDataWithDiagnostics(largeWindow,filter,{limits:{maxDecodedBytes:500}}),/resource budget/u);
  assert.throws(()=>decodePdfStreamDataWithDiagnostics(largeWindow.subarray(0,-2),filter),/unexpected end/u);
  assert.throws(()=>decodePdfStreamDataWithDiagnostics(Buffer.concat([largeWindow,Buffer.from([0])]),filter),/trailing bytes/u);
  const nodes = parsePdfContentStreamAst('BI /W 1 /H 1 /BPC 8 /CS /G /F /BrotliDecode ID a EI');
  assert.ok(validatePdfContentStreamAst(nodes).some(issue=>issue.code==='pdf-content.inline-image-filter' && issue.clause==='8.9.7'));
  const lowerVersion = Buffer.from(original);
  lowerVersion.write('1.7',5,'ascii');
  const low = await readPdfDocumentModel(brotliName,parsePdfDocumentModel(lowerVersion));
  assert.equal(low.syntax.effectiveVersion,'1.7');
  assert.equal(low.syntax.extensions.at(-1).versionMatches,false);
  assert.equal(low.syntax.extensions.at(-1).support,'unimplemented');
});

test('PDF-P057 PDF-P063 identifies certificate envelopes and distinguishes GCM content encryption from a document MAC declaration',()=>{
  const certificate = read('comparison-38-cms-recipient-certificate.pdf');
  const { security: publicKey } = parsePdfDocumentModel(certificate);
  assert.equal(publicKey.filter,'Adobe.PubSec');
  assert.equal(publicKey.subFilter,'adbe.pkcs7.s5');
  assert.equal(publicKey.publicKeyHandler.truncated,false);
  assert.deepEqual(publicKey.publicKeyHandler.recipientEnvelopes.map(({location,format,recipientCount})=>[location,format,recipientCount]),[
    ['DefaultCryptFilter','CMS EnvelopedData',1],
  ]);
  assert.throws(()=>loadProtectedPdfForReading(certificate),/证书加密/u);
  const mac = read('comparison-38-aes-gcm-with-pdf-mac.pdf');
  const { security } = parsePdfDocumentModel(mac);
  assert.deepEqual([security.version,security.revision,security.cryptFilters[0].method],[6,7,'AESV4']);
  assert.deepEqual(security.extensionAlgorithms,['AES-GCM']);
  assert.deepEqual([security.integrity.location,security.integrity.kdfSaltBytes,security.integrity.tokenType,security.integrity.status],
    ['Standalone',32,'CMS AuthenticatedData','declared']);
  assert.equal(security.integrity.byteRange[2]+security.integrity.byteRange[3],mac.length);
  assert.throws(()=>loadProtectedPdfForReading(mac),{code:'pdf-password-required'});
});

test('PDF-ISO32003/32004 authorizes actual GCM and CBC/MAC samples and rejects unverified bytes in the native model',async()=>{
  const password = 'synthetic-mac-software-proof-38';
  const samples = [
    ['comparison-38-aes-gcm-with-pdf-mac.pdf','AESV4','validated','user'],
    ['comparison-38-aes-cbc-with-pdf-mac.pdf','AESV3','validated','owner'],
    ['comparison-38-aes-gcm-without-mac.pdf','AESV4',undefined,'owner'],
  ];
  const reference = await readPdfDocumentModel(linearizationName,parsePdfDocumentModel(read(linearizationName)));
  for (const [name,method,integrity,credentialRole] of samples) {
    const bytes = read(name);
    assert.throws(()=>loadProtectedPdfForReading(bytes,'incorrect'),{code:'pdf-password-required'});
    const model = loadProtectedPdfForReading(bytes,password);
    assert.deepEqual([model.security.decryption.method,model.security.integrity?.status,model.security.decryption.authenticatedAs],
      [method,integrity,credentialRole]);
    const result = await readPdfDocumentModel(name,model);
    assert.deepEqual(result.pages.map(page=>page.text),reference.pages.map(page=>page.text));
    assert.deepEqual(result.pages.map(page=>page.renderOps),reference.pages.map(page=>page.renderOps));
    assert.throws(()=>createPdf2DocumentSession(name,bytes),/Encrypted PDF editing is unavailable/u);
    assert.throws(()=>protectPdfPassword(bytes,{currentPassword:password,ownerPassword:'Different-Owner',userPassword:'',permissions:['print'],encryptMetadata:true}),
      /would remove the PDF AES-GCM or document integrity protections/u);
    const locked = parsePdfDocumentModel(bytes);
    const stream = locked.getPages()[0].contents[0];
    const tampered = Buffer.from(bytes);
    tampered[stream.source.dataSpan.startOffset + 17] ^= 1;
    assert.throws(()=>loadProtectedPdfForReading(tampered,password),
      integrity ? /PDF integrity MAC: document contents do not match/u : /authenticate data|bad decrypt/u);
  }
  const compressed = 'comparison-38-aes-cbc-with-object-streams.pdf';
  const protectedBytes = read(compressed);
  const locked = parsePdfDocumentModel(protectedBytes);
  assert.ok([...locked.xref.entries.values()].some(entry=>entry.kind==='compressed'));
  assert.throws(()=>loadProtectedPdfForReading(protectedBytes),{code:'pdf-password-required'});
  const unlocked = loadProtectedPdfForReading(protectedBytes,password);
  const reopened = await readPdfDocumentModel(compressed,unlocked);
  assert.deepEqual(reopened.pages.map(page=>page.text),reference.pages.map(page=>page.text));

  const legacy = 'pdf-34-calibration-packet-protection.pdf';
  const legacyBytes = read(legacy);
  const legacyModel = loadProtectedPdfForReading(legacyBytes,'synthetic-owner-34');
  assert.equal(legacyModel.security.permissions,772);
  assert.equal(legacyModel.security.integrity,undefined);
  assert.equal(legacyModel.security.decryption.authenticatedAs,'owner');
  assert.ok((await readPdfDocumentModel(legacy,legacyModel)).pages[0].renderOps.length > 0);

  const declared = parsePdfDocumentModel(read(samples[0][0]));
  const { Root,Info,Encrypt,ID } = declared.trailer.entries;
  const newBytes = writePdfWithFullCrossReference([...declared.objects.values()].map(object=>{
    const ref = {kind:'ref',objectNumber:object.objectNumber,generationNumber:object.generationNumber};
    if (object.objectNumber !== Encrypt.objectNumber || object.generationNumber !== Encrypt.generationNumber)
      return {ref,value:object.value};
    const {KDFSalt,...entries}=object.value.entries;
    return {ref,value:{...object.value,entries}};
  }),{Root,Info,Encrypt,ID});
  assert.throws(()=>loadProtectedPdfForReading(newBytes,password),/无法验证的文档完整性保护/u);
});

test('PDF-V031 renders predefined simple fonts and Differences against the independently painted source',async()=>{
  const name = 'comparison-38-predefined-font-encodings.pdf';
  const bytes = read(name);
  await verifyRoundTrip(name,bytes,'Annex D native font registry verified',async(model,snapshot)=>{
    const full = await readPdfDocumentModel(name,model,{textGeometry:true});
    assert.deepEqual(full.pages[0].textItems.map(item=>item.text),[
      'Canal font registry','Standard','’‘','MacRoman','éÄé','WinAnsi','€Ž–',
      'MacExpert','¼½¾','Symbol','ΑΒΩ','Dingbats','✁✂',
    ]);
    assert.equal(snapshot.pages[0].renderOps.length>10,true);
  });
});
