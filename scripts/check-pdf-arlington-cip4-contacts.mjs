import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const [mode,input,result,upstream]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode) && input && result);
const fixtures=resolve(input),output=resolve(result);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pdf=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load=file=>import(pathToFileURL(join(pdf,file)).href);
const {create}=await load('format.js');
const {parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const {effectivePdfVersion,extractPdfSyntax}=await load('engine/pdfRuntime/document/pdfDocumentHeader.js');
const {createPdfIncrementalUpdate}=await load('engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {pdfDocumentPartIndex}=await load('engine/pdfRuntime/document/pdfDocumentPartStructure.js');
const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const file='pdf20-harbour-cip4-contact-roles.pdf';
const source=join(fixtures,file);
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const dict=entries=>({kind:'dict',entries});
const name=value=>({kind:'name',value});
const ref=id=>({kind:'ref',objectNumber:Number(id.split(':')[0]),generationNumber:Number(id.split(':')[1])});
const people={
  CIP4_Accounting:['Invoices for the press job','Casey','Quill','Harbour','Dr','Jr'],
  CIP4_Administrator:['Production approval contact','Samira','Pearl','Example','Ms','Sr'],
  CIP4_Sender:['Dispatch origin contact','Jordan','Reef','Sample','Mx','III'],
};
const fields=['DescriptiveName','FirstName','AdditionalNames','FamilyName','NamePrefix','NameSuffix'];
const person=values=>Object.fromEntries(fields.map((field,i)=>['CIP4_'+field,values[i]]));

mkdirSync(fixtures,{recursive:true});
mkdirSync(output,{recursive:true});
if (mode==='generate') {
  assert.ok(upstream);
  const authored=readFileSync(upstream);
  const original=parsePdfDocumentModel(authored);
  const job=pdfDocumentPartIndex(original).nodes.find(item=>item.metadata?.CIP4_Root?.CIP4_Metadata);
  const jobRef=ref(job.ref);
  const value=original.resolve(jobRef);
  const dpm=value.entries.DPM.entries;
  const metadataRoot=dpm.CIP4_Root.entries;
  const metadata={...metadataRoot.CIP4_Metadata.entries};
  for(const [role,values] of Object.entries(people)) {
    metadata[role]=dict({Type:name('CIP4_Contact'),CIP4_Person:dict({Type:name('CIP4_Person'),...person(values)})});
  }
  const enriched=Buffer.from(createPdfIncrementalUpdate(original,{objects:[{ref:jobRef,value:dict({
    ...value.entries,DPM:dict({...dpm,CIP4_Root:dict({...metadataRoot,CIP4_Metadata:dict(metadata)})}),
  })}]}));
  writeFileSync(source,enriched);
  writeFileSync(join(fixtures,'manifest.json'),JSON.stringify({
    file,version:'2.0',sha256:hash(enriched),upstream:hash(authored),jobRef:job.ref,people,
  },null,2)+'\n');
}
const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
const bytes=readFileSync(source);
assert.equal(hash(bytes),manifest.sha256);
assert.deepEqual(manifest.people,people);
const opened=parsePdfDocumentModel(bytes);
const signal=new AbortController().signal;
const normalized=tree=>{
  assert.deepEqual(tree.issues,[]);
  assert.ok(tree.pageLinks.every(page=>page.verified));
  const metadata=tree.nodes.find(node=>node.ref===manifest.jobRef).metadata.CIP4_Root.CIP4_Metadata;
  for(const [role,values] of Object.entries(people)) {
    assert.equal(metadata[role].Type,'CIP4_Contact');
    assert.deepEqual(metadata[role].CIP4_Person,{Type:'CIP4_Person',...person(values)});
  }
  return tree.nodes.filter(node=>typeof node.pageStart==='number').map(node=>({id:node.id,start:node.pageStart,end:node.pageEnd}));
};
const render=async(id,path,count)=>{
  const pages=[];
  for(let page=1;page<=count;page++) {
    const echo=Buffer.from((await driver.render(id,page,signal)).bytes);
    const reference=execFileSync('pdftoppm',['-r','66','-f',String(page),'-l',String(page),'-singlefile','-png',path]);
    assert.ok(echo.length>4000 && reference.length>3500);
    pages.push({echo:hash(echo),poppler:hash(reference)});
  }
  return pages;
};
try {
  assert.equal(effectivePdfVersion(opened),'2.0');
  assert.ok(extractPdfSyntax(opened).extensions.some(entry=>entry.prefix==='GTSm' && entry.level===1));
  execFileSync(qpdf,['--check',source]);
  await driver.open({id:'source',name:file,bytes,history:[],cursor:0,cleanCursor:0});
  const state=await driver.project('source',{page:1});
  const before=normalized(state.documentParts);
  assert.deepEqual(before.map(({start,end})=>[start,end]),[[1,1],[2,3],[4,4]]);
  const beforePages=await render('source',source,4);
  const ranges=[{...before[0],end:2},{...before[1],start:3}];
  driver.apply('source',{kind:'pdf.setDocumentPartRanges',ranges});
  const saved=Buffer.from(await driver.serialize('source',false));
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const reopened=join(output,'cip4-contacts-native-reopened.pdf');
  writeFileSync(reopened,saved);
  const next=parsePdfDocumentModel(saved);
  assert.equal(effectivePdfVersion(next),'2.0');
  assert.deepEqual(next.resolve(ref(manifest.jobRef)),opened.resolve(ref(manifest.jobRef)));
  execFileSync(qpdf,['--check',reopened]);
  await driver.open({id:'reopened',name:file,bytes:saved,history:[],cursor:0,cleanCursor:0});
  const reopenedState=await driver.project('reopened',{page:1});
  assert.deepEqual(normalized(reopenedState.documentParts),[...ranges,before[2]]);
  assert.equal(reopenedState.documentParts.pageLinks[1].partRef,before[0].id.slice(6));
  const afterPages=await render('reopened',reopened,4);
  assert.deepEqual(afterPages,beforePages);
  const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock,files:1,verified:1,unverified:0},
    results:[{source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),version:'2.0',pages:4,status:'verified',
      edit:'pdf.setDocumentPartRanges',roles:people,sourceRender:beforePages,reopenedRender:afterPages}],
  },null,2)+'\n');
  console.log('Verified CIP4 print metadata for three contact roles, native document part ranges and four reopened pages.');
} finally { await driver.release() }
