import assert from 'node:assert/strict';
import {spawn,spawnSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-print-tagged-destination');
const compiled=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE??'dist/tree/node_modules/@mokrew/growth.document.pdf');
const {create}=await import(pathToFileURL(join(compiled,'dist','format.js')).href);
const name='pdf-76-print-marks-and-tagged-destinations.pdf';
mkdirSync(output,{recursive:true});
const oracle=`
from hashlib import sha256
from json import dumps
from sys import argv
from pypdf import PdfReader
pdf=PdfReader(argv[1],strict=True)
indices={page.indirect_reference.idnum:i for i,page in enumerate(pdf.pages,1)}
front=next(page for page in pdf.pages if '/Annots' in page)
mark,direct,paired,remote=[entry.get_object() for entry in front['/Annots']]
appearance=mark['/AP']['/N']
root=pdf.root_object
heading=direct['/Dest'][0].get_object()
namespace=root['/StructTreeRoot']['/IDTree']['/Names']
assert heading['/ID']==namespace[0]
assert heading is namespace[1].get_object()
assert heading is paired['/A']['/SD'][0].get_object()
assert heading is root['/Outlines']['/First']['/Dest'][0].get_object()
named=root['/Names']['/Dests']['/Names']
assert heading is named[1][0].get_object()
assert str(named[3]['/SD'][0])==str(heading['/ID'])
print(dumps({'front':indices[front.indirect_reference.idnum], 'true':indices[heading['/K'].raw_get('/Pg').idnum],
  'fallback':indices[paired['/A']['/D'][0].idnum], 'trim':list(front['/TrimBox']), 'bleed':list(front['/BleedBox']),
  'markRect':list(mark['/Rect']),'markStyle':str(appearance['/MarkStyle']), 'markName':str(mark['/MN']),
  'appearance':sha256(appearance.get_data()).hexdigest(), 'role':str(heading['/S']),
  'targetRef':f"{direct['/Dest'][0].idnum}:0", 'remoteStructure':list(remote['/A']['/SD'])}))
`;
function independent(file,phase) {
  const python=process.env.MOKREW_PDF_COMPARE_PYTHON??'python3';
  const result=spawnSync(python,['-c',oracle,file],{encoding:'utf8',timeout:15_000});
  assert.equal(result.status,0,result.stderr||result.error?.message);
  writeFileSync(join(output,phase+'-pypdf.json'),result.stdout);
  return JSON.parse(result.stdout);
}
const source=(id,bytes)=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
const crop=[8,8,472,372];
async function painted(driver,id,page,kind) {
  const result=await driver.render(id,page,new AbortController().signal);
  const bytes=Buffer.from(result.bytes);
  writeFileSync(join(output,kind+'.png'),bytes);
  const image=await loadImage(bytes);
  const ctx=createCanvas(image.width,image.height).getContext('2d');
  ctx.drawImage(image,0,0);
  const pixel=(x,y)=>Array.from(ctx.getImageData(Math.round((x-crop[0])/(crop[2]-crop[0])*image.width),
    Math.round((crop[3]-y)/(crop[3]-crop[1])*image.height),1,1).data);
  if (kind.includes('front')) assert.ok(pixel(31,347).every((channel,i)=> i===3 ? channel===255 : channel<12));
  else assert.ok(pixel(265,122).slice(0,3).every((channel,i)=>Math.abs(channel-[64,140,94][i])<4));
  return bytes;
}
function check(view,read) {
  const [mark,direct,paired,remote]=view.pages[0].annotations;
  const states=mark.specialized;
  assert.equal('/'+states.markName,read.markName);
  assert.equal(states.markStyle,read.markStyle);
  assert.deepEqual(states.rectangle,read.markRect);
  assert.deepEqual(states.colorants,['Black']);
  assert.deepEqual(states.linkedBoxes.find(box=>box.name==='TrimBox'),{name:'TrimBox',rectangle:read.trim,declaredHere:true,
    position:'intersects',alignedEdges:['left','top']});
  assert.deepEqual(states.linkedBoxes.find(box=>box.name==='BleedBox'),{name:'BleedBox',rectangle:read.bleed,declaredHere:true,
    position:'intersects',alignedEdges:['top']});
  const tag=direct.destination.structureDestination;
  assert.equal(tag.elementRef,read.targetRef);
  assert.equal(tag.elementId,'harbor-target');
  assert.equal('/'+tag.role,read.role);
  assert.equal(tag.pageNumber,read.true);
  assert.equal(direct.destination.pageNumber,read.true);
  assert.equal(paired.destination.pageNumber,read.fallback);
  assert.deepEqual(paired.action.destination.structureDestination,{...tag,fit:'XYZ',parameters:[null,303,1]});
  assert.deepEqual(remote.action.structureDestination,{elementId:read.remoteStructure[0],fit:'FitH',parameters:[294]});
  assert.equal(remote.action.destination.pageIndex,2);
  assert.equal(view.outline[0].relatedStructureRef,tag.elementRef);
  assert.deepEqual(view.outline[0].structureDestination,tag);
  assert.deepEqual(view.namedDestinations.find(item=>item.name==='Harbor direct').structureDestination,tag);
  const named=view.namedDestinations.find(item=>item.name==='Harbor dual');
  assert.equal(named.pageNumber,read.fallback);
  assert.deepEqual(named.structureDestination,{...tag,fit:'FitH',parameters:[303]});
  return states;
}

test('PDF-P310 P314 preserve the printed crop mark placement and both structured and physical link targets after moving a page',async()=>{
  const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
  const file=join(fixtures,name);
  const bytes=readFileSync(file);
  const raw=independent(file,'before');
  assert.deepEqual([raw.front,raw.fallback,raw.true],[1,2,3]);
  await driver.open(source('source',bytes));
  const before=check(await driver.project('source',{page:1}),raw);
  const front=await painted(driver,'source',1,'front-before');
  const target=await painted(driver,'source',3,'target-before');
  driver.apply('source',{kind:'pdf.movePage',pageNumber:3,position:1});
  const result=join(output,'pdf-76-native-marks-destinations-reopened.pdf');
  writeFileSync(result,await driver.serialize('source',false));
  const after=independent(result,'after');
  assert.deepEqual(after,{...raw,front:2,fallback:3,true:1});
  await driver.open(source('reopened',readFileSync(result)));
  assert.deepEqual(check(await driver.project('reopened',{page:2}),after),before);
  assert.deepEqual(await painted(driver,'reopened',2,'front-after'),front);
  assert.deepEqual(await painted(driver,'reopened',1,'target-after'),target);
  await driver.release();
});
