/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { test } from 'node:test';
import { deflateSync } from 'node:zlib';
import { compareFileEdit } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { fixtures, out, sample, sha } from './support/runtime.mjs';
import { auditFiles } from './support/arlington-audit.mjs';
import { arlingtonRevision } from './support/arlington-grammar.mjs';
import { evaluateArlington, evaluateArlingtonOptions, inactive, unknown, validArlingtonDate } from './support/arlington-predicates.mjs';

const { pdfName: name, pdfDict: dict, pdfRef: ref, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const stream = (value, entries) => pdfStream(Buffer.from(value), entries);
// The low-level fixture writer can express deliberately invalid and obsolete inputs.
// Opening, editing, compiling and both grammar walks always use native document ASTs.
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const generated = join(out, 'generated');
mkdirSync(generated, { recursive: true });
const report = (folder, file) => JSON.parse(readFileSync(join(out, folder, file + '.json'), 'utf8'));

function fixtureFile(filename, values, info, version) {
  const objects = values.map((value, i) => ({ ref: ref(i + 1), value }));
  const path = join(generated, filename);
  writeFileSync(path, createPdfFile(objects, ref(1), info, version));
  return { name: filename, path };
}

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

const ownedMark='/P << /MCID 0 >> BDC .14 .4 .62 rg 30 30 120 24 re f EMC\n';
const unownedMark='/Span << /MCID 1 >> BDC 5 5 m 10 10 l S EMC\n';
const positive='positive-page-content.pdf', empty='dangling-page-registration.pdf', orphan='orphan-parent-reference.pdf';
const missing='missing-but-required.pdf', form='form-owned-content.pdf', uncertain='incomplete-marked-content.pdf';
const noRoot='registration-without-structure-root.pdf', emptySlots='registration-with-no-parent-slots.pdf';
function fixture(file,{contents=ownedMark,structParents=0,parentArray=[ref(7)],formOwned=false,includeOrphan=false,includeRoot=true}={}) {
  const page=ref(3), root=ref(5), element=ref(7), markedForm=ref(8);
  const entry=formOwned ? dict({Type:name('MCR'),Pg:page,Stm:markedForm,MCID:0}) : 0;
  const values=[
    dict({Type:name('Catalog'),Pages:ref(2),...(includeRoot ? {StructTreeRoot:root,MarkInfo:dict({Marked:true})} : {})}),
    dict({Type:name('Pages'),Kids:[page],Count:1}),
    dict({Type:name('Page'),Parent:ref(2),Contents:ref(4),MediaBox:[0,0,160,80],
      Resources:formOwned ? dict({XObject:dict({TaggedForm:markedForm})}) : dict({}),
      ...(structParents===null ? {} : {StructParents:structParents})}),
    stream(contents),
    dict({Type:name('StructTreeRoot'),K:[element],ParentTree:ref(6),ParentTreeNextKey:formOwned?2:1}),
    dict({Nums:[formOwned?1:0,parentArray]}),
    dict({Type:name('StructElem'),S:name('P'),P:root,Pg:page,K:entry}),
  ];
  if (formOwned) values.push(stream(ownedMark,{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,160,80],
    StructParents:1,Resources:dict({})}));
  if (includeOrphan) values.push(dict({Type:name('StructElem'),S:name('P'),P:root,Pg:page,K:0}));
  return fixtureFile(file, values, undefined, '1.7');
}

test('marked content belongs to the correct page or form before a parent registration can pass', async () => {
  const irsPath = 'arlington-archive-timestamps/pdf17-irs-f1040-2026-reader-rights.pdf';
  const veraPath = 'arlington-official/verapdf-a4-3d-measurement.pdf';
  for (const [file, records] of [[irsPath, 'arlington-archive-timestamps/official-sources.json'],
    [veraPath, 'arlington-official/sources.json']]) {
    const manifest = JSON.parse(sample(records));
    assert.equal(sha(sample(file)), manifest.find(entry => entry.file === basename(file)).sha256);
  }
  const sources = [
    fixture(positive,{contents:ownedMark+unownedMark,parentArray:[ref(7),null]}),
    fixture(empty,{contents:''}),
    fixture(orphan,{parentArray:[ref(8)],includeOrphan:true}),
    fixture(missing,{structParents:null}),
    fixture(form,{contents:'/TaggedForm Do\n',structParents:null,formOwned:true}),
    fixture(uncertain,{contents:'/P /UnresolvedProperty BDC .2 .4 .6 rg 30 30 120 24 re f EMC\n'}),
    fixture(noRoot,{includeRoot:false}),
    fixture(emptySlots,{contents:'',parentArray:[]}),
    ...[irsPath, veraPath].map(file => ({ name: basename(file), file })),
  ];
  const summary = await auditFiles('ownership', sources);
  assert.equal(summary.astInputs, 10);
  const read = file => report('ownership', file);
  const page=read('key-witnesses').find(row=>row.schema==='PageObject'&&row.key==='StructParents');
  const status=filename=>page.witnesses.filter(item=>item.sample===filename).map(item=>item.result);
  const required=filename=>page.ruleResults.filter(item=>item.sample===filename&&item.column==='required').map(item=>item.result);
  assert.deepEqual(status(positive),['basic-checks-pass']);
  assert.deepEqual(required(positive),['pass']);
  assert.deepEqual(status(empty),['dangling-page-structure-parent']);
  assert.deepEqual(required(empty),['not-applicable']);
  assert.deepEqual(status(orphan),['basic-checks-pass-with-unevaluated-rules']);
  assert.deepEqual(status(uncertain),['basic-checks-pass-with-unevaluated-rules']);
  assert.deepEqual(status(noRoot),['dangling-page-structure-parent']);
  assert.deepEqual(status(emptySlots),['dangling-page-structure-parent']);
  assert.deepEqual(status(basename(irsPath)),['basic-checks-pass','basic-checks-pass']);
  assert.deepEqual(required(basename(irsPath)),['pass','pass']);
  assert.deepEqual(status(basename(veraPath)),['dangling-page-structure-parent']);
  assert.deepEqual(required(basename(veraPath)),['not-applicable']);
  assert.deepEqual(page.witnesses.find(item=>item.sample===basename(veraPath)).dangling,{key:0,registeredSlots:9,physicalMarkedContent:0});
  const absences=read('required-key-absences').filter(row=>row.schema==='PageObject'&&row.key==='StructParents');
  assert.deepEqual(absences.map(item=>item.sample),[missing]);
  assert.deepEqual(status(form), []);
  assert.deepEqual(status(missing), []);
});

const cases=[
  {file:'v20-appearance-print-flag.pdf',version:'2.0',flags:4,appearance:true,date:'D:20240229073108Z'},
  {file:'v20-required-appearance-negative.pdf',version:'2.0',flags:2052,appearance:false,date:'D:20230229073108Z',params:[null,null]},
  {file:'v16-flag-introduced-later-negative.pdf',version:'1.6',flags:516,appearance:true,date:'D:20240229073108Z'},
  {file:'v17-toggle-no-view-flag.pdf',version:'1.7',flags:516,appearance:true,date:'D:20240229073108Z'},
];
function square(fixture) {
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
  return fixtureFile(fixture.file, values, ref(8), fixture.version);
}

function verifyRules(label) {
  const rows = report(label, 'key-witnesses');
  const statuses = (schema, key) => cases.map(({ file }) => rows.find(row => row.schema === schema && row.key === key)
    .witnesses.filter(item => item.sample === file).map(item => item.result));
  const pass = ['basic-checks-pass'], fail = ['predicate-mismatch'];
  assert.deepEqual(statuses('AnnotSquare','F'), [pass, fail, fail, pass]);
  assert.deepEqual(statuses('DocInfo','CreationDate'), [pass, ['date-format-mismatch'], pass, pass]);
  assert.deepEqual(statuses('Stream','Filter'), [pass, fail, pass, pass]);
  const missing = report(label, 'required-key-absences').filter(item => item.schema === 'AnnotSquare' && item.key === 'AP');
  assert.deepEqual(missing.map(item => item.sample), [cases[1].file]);
}

test('unknown, inactive and invalid rules cannot supply positive evidence', () => {
  assert.equal(evaluateArlington('fn:Not(', {}), unknown);
  assert.equal(evaluateArlington('('.repeat(82) + '1' + ')'.repeat(82), {}), unknown);
  assert.equal(evaluateArlingtonOptions('[' + '1'.repeat(8192) + ']', { value: 1 }), unknown);
  assert.equal(validArlingtonDate('D:20240229073108+'), false);
  assert.equal(evaluateArlington('fn:SinceVersion(2.0,TRUE)', { version: 1.7 }), inactive);
});

for (const origin of ['archive', 'authored']) {
  test(origin + ' annotation flags, dates, filters and required appearances persist through a native title edit', async () => {
    assert.equal(JSON.parse(sample('arlington-graphics-next/graphics-source.json')).arlingtonRevision, arlingtonRevision);
    const sources = [], copies = [], records = [];
    for (const fixture of cases) {
      const file = 'arlington-predicates/' + fixture.file;
      const source = origin === 'archive' ? { name: fixture.file, file } : square(fixture);
      const input = source.file ? sample(file) : readFileSync(source.path);
      const path = source.path ?? join(fixtures, file);
      const label = origin + '-' + fixture.file.slice(0, -4);
      const Title = 'Reopened Arlington predicate witness';
      const { before, after, output } = await compareFileEdit({ file, path, input, label,
        edit: doc => checkedEdit(doc, { operation: 'setMetadata', values: { Title } }) });
      for (const { page, model } of [before, after]) {
        assert.equal(model.header.version, fixture.version);
        assert.equal(page.textItems.map(item => item.text).join(''), 'PDF standards witness');
        assert.equal(page.renderOps.filter(item => item.type === 'fill').length, fixture.appearance ? 2 : 1);
        assert.equal(page.annotations[0].flags, fixture.flags);
        assert.equal(model.resolve(model.trailer.entries.Info).entries.CreationDate, fixture.date);
      }
      assert.deepEqual(after.model.resolve(ref(6)), before.model.resolve(ref(6)));
      assert.equal(after.model.resolve(after.model.trailer.entries.Info).entries.Title, Title);
      assert.deepEqual(after.page.renderOps, before.page.renderOps);
      assert.deepEqual(before.rendered, after.rendered);
      const pixels = [path, output].map(name => execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
        ['-r', '96', '-f', '1', '-l', '1', '-singlefile', '-png', name]));
      assert.deepEqual(pixels[0], pixels[1]);
      sources.push(source);
      copies.push({ name: fixture.file, path: output });
      records.push({ name: fixture.file, source: sha(input), saved: sha(readFileSync(output)), reference96: sha(pixels[0]) });
    }
    for (const [phase, list] of [['original', sources], ['reopened', copies]]) {
      const label = origin + '-' + phase;
      const summary = await auditFiles(label, list);
      assert.deepEqual([summary.totalDefinitions, summary.rows, summary.astInputs], [613, 3985, 4]);
      verifyRules(label);
    }
    writeFileSync(join(out, origin + '-pairs.json'), JSON.stringify(records, null, 2));
  });
}
