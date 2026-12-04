import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {basename,join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';

const [modelPath,outputPath,irsPath,veraPath]=process.argv.slice(2);
assert.ok(modelPath&&outputPath&&irsPath&&veraPath,'Supply the pinned Arlington model, output directory, IRS rights PDF and veraPDF edge case.');
const output=resolve(outputPath);
const runtime=resolve(process.env.MOKREW_PDF_RUNTIME??'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {createPdfFile}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const checker=fileURLToPath(new URL('./check-pdf-arlington-coverage.mjs',import.meta.url));
const dict=entries=>({kind:'dict',entries});
const name=value=>({kind:'name',value});
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const ownedMark='/P << /MCID 0 >> BDC .14 .4 .62 rg 30 30 120 24 re f EMC\n';
const unownedMark='/Span << /MCID 1 >> BDC 5 5 m 10 10 l S EMC\n';
const positive='positive-page-content.pdf', empty='dangling-page-registration.pdf', orphan='orphan-parent-reference.pdf';
const missing='missing-but-required.pdf', form='form-owned-content.pdf', uncertain='incomplete-marked-content.pdf';
const noRoot='registration-without-structure-root.pdf', emptySlots='registration-with-no-parent-slots.pdf';
const scanned='./generated';
const fixtures=resolve(output,scanned);
mkdirSync(fixtures,{recursive:true});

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
  const objects=values.map((value,index)=>({ref:ref(index+1),value}));
  const bytes=createPdfFile(objects,ref(1),undefined,'1.7');
  const path=join(fixtures,file);
  writeFileSync(path,bytes);
  return path;
}

const generated=[
  fixture(positive,{contents:ownedMark+unownedMark,parentArray:[ref(7),null]}),
  fixture(empty,{contents:''}),
  fixture(orphan,{parentArray:[ref(8)],includeOrphan:true}),
  fixture(missing,{structParents:null}),
  fixture(form,{contents:'/TaggedForm Do\n',structParents:null,formOwned:true}),
  fixture(uncertain,{contents:'/P /UnresolvedProperty BDC .2 .4 .6 rg 30 30 120 24 re f EMC\n'}),
  fixture(noRoot,{includeRoot:false}),
  fixture(emptySlots,{contents:'',parentArray:[]}),
];
const audit=join(output,'audit');
execFileSync(process.execPath,[checker,modelPath,audit,...generated,irsPath,veraPath],{
  env:{...process.env,MOKREW_PDF_RUNTIME:runtime},maxBuffer:2*1024*1024,
});
const read=file=>JSON.parse(readFileSync(join(audit,file+'.json'),'utf8'));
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
console.log('Page-owned marked content, Form-owned content, absent required keys, and dangling registrations verified.');
