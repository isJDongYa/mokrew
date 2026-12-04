import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import test from 'node:test';
import { deflateSync } from 'node:zlib';
import { evaluateArlington, evaluateArlingtonOptions, inactive, unknown, validArlingtonDate } from './pdf-arlington-predicates.mjs';

const name = value => ({ kind:'name', value });
const dict = entries => ({ kind:'dict', entries });
const ref = objectNumber => ({ kind:'ref', objectNumber, generationNumber:0 });
const stream = (source,entries={}) => ({ kind:'stream', dict:dict(entries), data:Buffer.from(source) });

test('gates bit masks by the PDF version and retains unknown expressions',()=>{
  const rule = '[fn:Eval(fn:IsPDFVersion(1.6,fn:BitsClear(10,32)) && fn:SinceVersion(1.7,fn:BitsClear(11,32)))]';
  assert.equal(evaluateArlingtonOptions(rule,{version:1.6,value:516}),false);
  assert.equal(evaluateArlingtonOptions(rule,{version:1.7,value:516}),true);
  assert.equal(evaluateArlingtonOptions(rule,{version:2,value:2052}),false);
  assert.equal(evaluateArlingtonOptions(rule,{version:2,value:4}),true);
  assert.equal(evaluateArlingtonOptions('[fn:Eval(fn:BitsClear(17,32))]',{version:2,value:-3904}),false);
  assert.equal(evaluateArlington('fn:IsRequired(fn:AppDoesNotImplementThis())',{}),unknown);
});

test('reads annot appearance states, conditional rectangle sizes and DeviceN colorants',()=>{
  const resolves = value => value === 9 ? dict({On:ref(10)}) : value === 10 ? dict({}) : value;
  const entries = { AP:dict({N:9}), Rect:[76,85,76.25,85] };
  const context = { version:2,resolve:resolves,frame:{entries} };
  const hasState = 'fn:IsPresent(AP::N::*)';
  assert.equal(evaluateArlington(hasState,{...context,resolve:value=>value?.kind==='ref' ? resolves(value.objectNumber) : resolves(value)}),true);
  assert.equal(evaluateArlington(hasState,{...context,frame:{entries:{AP:dict({N:dict({})})}}}),false);
  assert.equal(evaluateArlington(hasState,{...context,frame:{entries:{
    AP:dict({N:stream('q Q',{Subtype:name('Form'),BBox:[0,0,10,10]})}),
  }}}),false);
  const requiresAppearance = 'fn:IsRequired(fn:SinceVersion(2.0,(fn:RectWidth(Rect)>0) || (fn:RectHeight(Rect)>0)))';
  assert.equal(evaluateArlington(requiresAppearance,context),true);
  assert.equal(evaluateArlington(requiresAppearance,{...context,version:1.7}),inactive);
  assert.equal(evaluateArlington(requiresAppearance,{...context,frame:{entries:{Rect:[76,85,76,85]}}}),false);
  const ink = { ...context,frame:{parent:{entries:[name('DeviceN'),[name('Cyan'),name('Orange')]]}} };
  assert.equal(evaluateArlington('fn:HasProcessColorants(parent::1)',ink),true);
  assert.equal(evaluateArlington('fn:HasSpotColorants(parent::1)',ink),true);
  ink.frame.parent.entries[1].pop();
  assert.equal(evaluateArlington('fn:HasSpotColorants(parent::1)',ink),false);
  ink.frame.parent.entries[1].push('Orange');
  assert.equal(evaluateArlington('fn:HasSpotColorants(parent::1)',ink),unknown);
});

test('checks date strings, version-only literal alternatives and positive extension declarations',()=>{
  assert.equal(evaluateArlingtonOptions('[true,false,auto]',{version:2,value:name('false')}),true);
  assert.equal(evaluateArlingtonOptions('[true,false,auto]',{version:2,value:name('False')}),false);
  assert.equal(evaluateArlingtonOptions('[fn:Eval((@*>=0) && (@*<=1))]',{version:2,value:.35,wildcardEntry:true}),true);
  assert.equal(evaluateArlingtonOptions('[fn:Eval((@*>=0) && (@*<=1))]',{version:2,value:1.35,wildcardEntry:true}),false);
  assert.equal(validArlingtonDate('D:20240229073108+08\'00\''),true);
  assert.equal(validArlingtonDate('D:20230229073108Z'),false);
  assert.equal(validArlingtonDate('D:20240431073108Z'),false);
  assert.equal(validArlingtonDate('D:20240430123108+24\'00'),false);
  assert.equal(evaluateArlingtonOptions('[1.7]',{version:2,value:name('1.7')}),true);
  assert.equal(evaluateArlingtonOptions('[1.7]',{version:2,value:name('1.70')}),false);
  assert.equal(evaluateArlingtonOptions('[1.7]',{version:2,value:1.7}),true);
  assert.equal(evaluateArlingtonOptions('[H,fn:SinceVersion(2.0,Signature)]',{version:1.7,value:name('Signature')}),false);
  assert.equal(evaluateArlingtonOptions('[H,fn:SinceVersion(2.0,Signature)]',{version:2,value:name('Signature')}),true);
  assert.equal(evaluateArlington('fn:Eval(fn:Extension(PDF_VT2,1.6) || 2.0)',{mode:'since',version:1.6}),unknown);
  assert.equal(evaluateArlington('fn:Eval(fn:Extension(PDF_VT2,1.6) || 2.0)',{mode:'since',version:2}),true);
  assert.equal(evaluateArlington('fn:Eval(fn:Extension(PDF_VT2,1.6) || 2.0)',
    {mode:'since',version:1.6,extensions:new Map([['PDF_VT2',true]])}),true);
});

test('proves standard colorant names only in Type 5 halftone wildcard rows',()=>{
  const context = { version:2, wildcardEntry:true, frame:{definition:{name:'HalftoneType5'}} };
  const predicate = 'fn:KeyNameIsColorant()';
  for (const entryKey of ['Cyan','Magenta','Yellow','Black','Gray','Red','Green','Blue']) {
    assert.equal(evaluateArlington(predicate,{...context,entryKey}),true);
  }
  for (const entryKey of ['BrandOrange','cyan','Default','All','None']) {
    assert.equal(evaluateArlington(predicate,{...context,entryKey}),unknown);
  }
  assert.equal(evaluateArlington(predicate,{...context,entryKey:'Cyan',wildcardEntry:false}),unknown);
  assert.equal(evaluateArlington(predicate,{...context,entryKey:'Cyan',frame:{definition:{name:'GraphicsStateParameter'}}}),unknown);
});

test('uses the catalog tagging declaration and default external-stream filter parameters',()=>{
  const context={resolve:value=>value, frame:{entries:{FFilter:[name('FlateDecode')]}},
    defaultDecodeParameters:{key:'FDecodeParms',count:1}};
  const tagged=marked=>({entries:{Root:dict({MarkInfo:dict({Marked:marked})})}});
  assert.equal(evaluateArlington('fn:IsPDFTagged()',{...context,trailerFrame:tagged(true)}),true);
  assert.equal(evaluateArlington('fn:IsPDFTagged()',{...context,trailerFrame:tagged(false)}),false);
  assert.equal(evaluateArlington('fn:IsPDFTagged()',{...context,trailerFrame:tagged(name('True'))}),unknown);
  assert.equal(evaluateArlington('fn:ArrayLength(FDecodeParms)==fn:ArrayLength(FFilter)',context),true);
  assert.notEqual(evaluateArlington('fn:ArrayLength(DecodeParms)==fn:ArrayLength(FFilter)',context),true);
});

test('uses image storage filters and rejects extension cycles between object streams',()=>{
  const inline={Filter:[name('ASCII85Decode'),name('JBIG2Decode')]};
  const encoded={F:dict({}),FFilter:[name('FlateDecode'),name('DCTDecode')]};
  const bitDepth=(entries,value,version=2)=>evaluateArlingtonOptions('[fn:Eval(fn:ImageBitDepth())]',
    {frame:{entries},value,version,resolve:item=>item});
  assert.equal(bitDepth(inline,1),true);
  assert.equal(bitDepth(inline,8),false);
  assert.equal(bitDepth(encoded,8),true);
  assert.equal(bitDepth(encoded,4),false);
  assert.equal(bitDepth({},16,1.4),false);
  assert.equal(bitDepth({},16,1.5),true);
  assert.equal(bitDepth({Filter:name('JPXDecode')},4),true);
  const base=stream('',{Type:name('ObjStm')});
  const next=stream('',{Type:name('ObjStm'),Extends:ref(1)});
  const context={frame:{value:next},value:base,resolve:item=>item.objectNumber===1 ? base : next};
  assert.equal(evaluateArlington('fn:NoCycle()',context),true);
  base.dict.entries.Extends=ref(2);
  assert.equal(evaluateArlington('fn:NoCycle()',context),false);
});

const runtime=process.env.MOKREW_PDF_RUNTIME;
const arlington=process.env.MOKREW_ARLINGTON_MODEL;
const corpus=process.env.MOKREW_PDF_PREDICATE_FIXTURES;
const output=process.env.MOKREW_PDF_PREDICATE_REPORT;
test('native PDF rendering and saved AST preserve version-sensitive valid and invalid PDF witnesses',
  {skip:!(runtime && arlington && corpus && output)},async()=>{
    const load=path=>import(pathToFileURL(join(runtime,path)).href);
    const {createPdfFile}=await load('document/pdfIncrementalUpdate.js');
    const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
    const {readPdfDocumentBuffer}=await load('pdfEngine.js');
    const checker=join(dirname(fileURLToPath(import.meta.url)),'check-pdf-arlington-coverage.mjs');
    mkdirSync(corpus,{recursive:true});
    mkdirSync(output,{recursive:true});
    const cases=[
      {file:'v20-appearance-print-flag.pdf',version:'2.0',flags:4,appearance:true,date:'D:20240229073108Z'},
      {file:'v20-required-appearance-negative.pdf',version:'2.0',flags:2052,appearance:false,date:'D:20230229073108Z',params:[null,null]},
      {file:'v16-flag-introduced-later-negative.pdf',version:'1.6',flags:516,appearance:true,date:'D:20240229073108Z'},
      {file:'v17-toggle-no-view-flag.pdf',version:'1.7',flags:516,appearance:true,date:'D:20240229073108Z'},
    ];
    for (const fixture of cases) {
      const pageText='PDF standards witness';
      const resources=dict({Font:dict({F1:ref(4)})});
      const annotation={Type:name('Annot'),Subtype:name('Square'),Rect:[201,66,253,102],F:fixture.flags,P:ref(3)};
      const compression={ Filter:[name('FlateDecode')] };
      if (fixture.params) compression.DecodeParms=fixture.params;
      if (fixture.appearance) annotation.AP=dict({N:ref(7)});
      const values=[
        dict({Type:name('Catalog'),Pages:ref(2)}),
        dict({Type:name('Pages'),Count:1,Kids:[ref(3)]}),
        dict({Type:name('Page'),Parent:ref(2),MediaBox:[0,0,320,150],Annots:[ref(6)],Contents:ref(5),Resources:resources}),
        dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica')}),
        stream(deflateSync(`.1 .3 .5 rg 50 63 120 34 re f BT /F1 14 Tf 50 110 Td (${pageText}) Tj ET`),compression),
        dict(annotation),
        stream('.1 .6 .7 rg 1 1 50 34 re f',{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,52,36],Resources:dict({})}),
        dict({Title:'Arlington predicate witness',CreationDate:fixture.date}),
      ];
      const bytes=createPdfFile(values.map((value,index)=>({ref:ref(index+1),value})),ref(1),ref(8),fixture.version);
      const source=join(corpus,fixture.file);
      writeFileSync(source,bytes);
      const before=await readPdfDocumentBuffer(source,bytes);
      assert.equal(before.version,fixture.version);
      assert.equal(before.pages[0].text,pageText);
      assert.equal(before.pages[0].renderOps.filter(operation=>operation.type==='fill').length,fixture.appearance ? 2 : 1);
      assert.equal(before.pages[0].annotations[0].flags,fixture.flags);
      const editor=createPdf2DocumentSession(source,bytes);
      const beforeAnnot=editor.model.objects.get('6 0').value;
      editor.apply({kind:'pdf.setMetadata',values:{Title:'Reopened Arlington predicate witness'}});
      const saved=Buffer.from(editor.save());
      assert.deepEqual(saved.subarray(0,bytes.length),bytes);
      const revisedPath=join(output,fixture.file);
      writeFileSync(revisedPath,saved);
      const reopened=createPdf2DocumentSession(revisedPath,saved);
      assert.deepEqual(reopened.model.objects.get('6 0').value,beforeAnnot);
      assert.equal(reopened.model.resolve(reopened.model.trailer.entries.Info).entries.CreationDate,fixture.date);
      const after=await readPdfDocumentBuffer(source,saved);
      assert.deepEqual(after.pages[0].renderOps,before.pages[0].renderOps);
      assert.equal(after.pages[0].text,pageText);
      for (const [step,file] of [['original',source],['reopened',revisedPath]])
        execFileSync('pdftoppm',['-r','96','-f','1','-l','1','-singlefile','-png',file,join(output,`${fixture.file}.${step}`)]);
      assert.deepEqual(readFileSync(join(output,`${fixture.file}.original.png`)),
        readFileSync(join(output,`${fixture.file}.reopened.png`)));
    }
    for (const [phase,directory] of [['original',corpus],['reopened',output]]) {
      const report=join(output,phase);
      execFileSync(process.execPath,[checker,arlington,report,...cases.map(fixture=>join(directory,fixture.file))],{env:process.env});
      const rows=JSON.parse(readFileSync(join(report,'key-witnesses.json'),'utf8'));
      const statuses=(schema,key)=>Object.fromEntries(rows.find(row=>row.schema===schema && row.key===key)
        .witnesses.map(witness=>[witness.sample,witness.result]));
      const flags=statuses('AnnotSquare','F');
      assert.equal(flags[cases[0].file],'basic-checks-pass');
      assert.equal(flags[cases[1].file],'predicate-mismatch');
      assert.equal(flags[cases[2].file],'predicate-mismatch');
      assert.equal(flags[cases[3].file],'basic-checks-pass');
      const dates=statuses('DocInfo','CreationDate');
      assert.equal(dates[cases[0].file],'basic-checks-pass');
      assert.equal(dates[cases[1].file],'date-format-mismatch');
      const filters=statuses('Stream','Filter');
      assert.equal(filters[cases[0].file],'basic-checks-pass');
      assert.equal(filters[cases[1].file],'predicate-mismatch');
      const absences=JSON.parse(readFileSync(join(report,'required-key-absences.json'),'utf8'));
      assert.ok(absences.some(item=>item.schema==='AnnotSquare' && item.key==='AP' && item.sample===cases[1].file));
      assert.equal(absences.filter(item=>item.schema==='AnnotSquare' && item.key==='AP').length,1);
    }
  });
