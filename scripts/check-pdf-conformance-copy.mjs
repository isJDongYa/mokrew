import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,rmSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-conformance-copy');
const packages=resolve(process.env.MOKREW_OFFICE_NATIVE_PACKAGES??'dist/tree/node_modules/@mokrew');
const validator=process.env.MOKREW_VERAPDF;
assert.ok(validator&&existsSync(validator),'Set MOKREW_VERAPDF to the official local verifier');
const imported=part=>import(pathToFileURL(join(packages,'growth.document.pdf/dist',part+'.js')).href);
const [{create},{pdfConformanceCopy}]=await Promise.all([imported('format'),imported('pdf-conformance-copy')]);
const {processes}=await import(pathToFileURL(join(packages,'sand.process/dist/processes.js')).href);
const sources={
  '4':'comparison-96-unprofiled-archive-source.pdf',
  '4e':'comparison-53-verapdf-4e-annotation-pass.pdf',
  '4f':'comparison-53-verapdf-4f-embedded-pass.pdf',
};
const rejected='comparison-53-verapdf-a4-font-missing.pdf';
const signal=new AbortController().signal;
const opened=(id,bytes)=>({id,name:id+'.pdf',bytes,history:[],cursor:0,cleanCursor:0});
const reportOracle=`
from json import dumps
from sys import argv
from pypdf import PdfReader
from xml.etree.ElementTree import fromstring
before,after=[PdfReader(path) for path in argv[1:]]
profiles=[]
for r in [before,after]:
  root=r.trailer['/Root']
  xml=fromstring(root['/Metadata'].get_data().strip())
  ns='{http://www.aiim.org/pdfa/ns/id/}'
  values={}
  for node in xml.iter():
    if node.tag.startswith(ns): values[node.tag[len(ns):]]=node.text
    values.update({key[len(ns):]:value for key,value in node.attrib.items() if key.startswith(ns)})
  profiles.append({'profile':values,'language':root.get('/Lang'),'pages':[p.extract_text() for p in r.pages]})
print(dumps(profiles))
`;

test('PDF-E264 saves only copies that pass the full selected PDF/A profile after a native edit',async()=>{
  mkdirSync(output,{recursive:true});
  let usage=0;
  const tool=pdfConformanceCopy({atomicWrite:writeFileSync,mkdirSync,rmSync},processes.openPipe,{
    resolveProgram:async(kind)=>{assert.equal(kind,'verapdf');return {path:validator,version:'1.30.4',source:'manual'};},
    track:()=>{usage++;return ()=>usage--},
  });
  const pdf=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},processes,undefined,tool);
  const openedView=async id=>pdf.project(id,{view:'workbench',page:1},signal);
  const render=async id=>Buffer.from((await pdf.render(id,1,signal)).bytes);
  for(const [profile,fixture] of Object.entries(sources)) {
    const original=join(fixtures,fixture);
    const bytes=readFileSync(original);
    const id='archive-source-'+profile;
    await pdf.open(opened(id,bytes));
    await pdf.editable(id);
    const prior=await render(id);
    if(profile==='4') assert.deepEqual((await openedView(id)).profileDeclarations,[]);
    pdf.apply(id,{kind:'pdf.setCatalogMetadata',language:'en-GB'});
    const options=await pdf.project(id,{view:'conformance-copy-options'},signal);
    assert.deepEqual(options,{available:true,version:'1.30.4',profiles:['4','4e','4f']});
    const result=await pdf.project(id,{view:'conformance-copy',profile},signal);
    assert.equal(result.compliant,true);
    assert.equal(result.ruleFailures,0);
    const generated=Buffer.from(result.base64,'base64');
    const destination=join(output,'validated-PDF-A-'+profile+'.pdf');
    assert.notDeepEqual(generated,bytes);
    writeFileSync(destination,generated);
    const saved='archive-copy-'+profile;
    await pdf.open(opened(saved,generated));
    const snapshot=await openedView(saved);
    assert.equal(snapshot.documentLanguage,'en-GB');
    assert.equal(snapshot.profileDeclarations.find(value=>value.family==='PDF/A').label,'PDF/A-'+profile);
    assert.deepEqual(await render(saved),prior);
    writeFileSync(join(output,'PDF-A-'+profile+'-image.png'),prior);
    const directly=spawnSync(validator,['--format','json','--flavour',profile,destination],
      {encoding:'utf8',timeout:30_000,maxBuffer:8*1024*1024});
    assert.equal(directly.status,0,directly.stderr||directly.error?.message);
    const actual=JSON.parse(directly.stdout).report.jobs[0].validationResult;
    const outcome=Array.isArray(actual)?actual[0]:actual;
    assert.equal(outcome.profileName,'PDF/A-'+profile+' validation profile');
    assert.equal(outcome.compliant,true);
    writeFileSync(join(output,'independent-veraPDF-'+profile+'.json'),directly.stdout);
    const inspector=spawnSync(process.env.MOKREW_PDF_COMPARE_PYTHON??'python3',['-c',reportOracle,original,destination],
      {encoding:'utf8',timeout:15_000});
    assert.equal(inspector.status,0,inspector.stderr||inspector.error?.message);
    const [before,after]=JSON.parse(inspector.stdout);
    assert.deepEqual(after.pages,before.pages);
    assert.equal(after.language,'en-GB');
    assert.deepEqual(after.profile,{part:'4',rev:'2020',...(profile==='4'?{}:{conformance:profile[1].toUpperCase()})});
    assert.deepEqual(readFileSync(original),bytes);
    assert.equal(usage,0);
  }
  const source=join(fixtures,rejected);
  const before=readFileSync(source);
  await pdf.open(opened('invalid',before));
  await pdf.editable('invalid');
  const failed=await pdf.project('invalid',{view:'conformance-copy',profile:'4'},signal);
  assert.equal(failed.compliant,false);
  assert.equal(failed.base64,undefined);
  assert.ok(failed.failures.some(rule=>rule.clause==='6.2.10.4.1'));
  assert.deepEqual(readFileSync(source),before);
  assert.equal(usage,0);
  await pdf.release();
});
