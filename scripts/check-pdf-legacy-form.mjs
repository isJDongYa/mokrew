import assert from 'node:assert/strict';
import { spawn, spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3]??'dist/test-results/pdf-legacy-form');
const compiled=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE??'dist/tree/node_modules/@mokrew/growth.document.pdf');
const {create}=await import(pathToFileURL(join(compiled,'dist','format.js')).href);
const names={fields:'pdf-73-saved-calculated-fields.pdf',static:'comparison-73-xfa-static-fallback.pdf',
  dynamic:'comparison-73-xfa-dynamic-shell.pdf',fdf:'form-73-harbor-exchange.fdf',xfdf:'form-73-harbor-exchange.xfdf',
  parts:'pdf-45-harbor-variable-print-parts.pdf'};
mkdirSync(output,{recursive:true});
const oracle=`
from hashlib import sha256
from json import dumps
from sys import argv
from pypdf import PdfReader
from pypdf.generic import BooleanObject
def plain(value):
    value=value.get_object()
    if isinstance(value,BooleanObject): return value.value
    if isinstance(value,dict): return {str(key):plain(item) for key,item in value.items()}
    if isinstance(value,list): return [plain(item) for item in value]
    return value
pdf=PdfReader(argv[1],strict=True)
form=pdf.root_object.get('/AcroForm')
if form is not None: form=form.get_object()
result={'pages':len(pdf.pages),'language':pdf.root_object.get('/Lang')}
if form:
    result['fields']={str(k):str(v.get('/V')) for k,v in pdf.get_fields().items()}
    if '/XFA' in form:
        source=form['/XFA']
        pairs=zip(source[::2],source[1::2]) if isinstance(source,list) else [('XDP',source)]
        result['xfa']={str(name):sha256(value.get_object().get_data()).hexdigest() for name,value in pairs}
        result['needsRendering']=pdf.root_object['/NeedsRendering'].value
    if '/CO' in form:
        field=form['/CO'][0].get_object()
        result['calculation']=[str(field['/T']),str(field['/V']),str(field['/DV']),str(field['/AA']['/C']['/S']),str(field['/AA']['/C']['/JS'])]
if '/DPartRoot' in pdf.root_object:
    root=pdf.root_object['/DPartRoot']['/DPartRootNode']
    result['printClasses']=[plain(node.get_object()['/DPM']) for group in root['/DParts'] for node in group]
    result['pageClasses']=[page['/DPart']['/DPM']['/Batch'] for page in pdf.pages]
print(dumps(result))
`;
function independent(path,kind) {
  const python=process.env.MOKREW_PDF_COMPARE_PYTHON??'python3';
  const result=spawnSync(python,['-c',oracle,path],{encoding:'utf8',timeout:15_000});
  assert.equal(result.status,0,result.stderr||result.error?.message);
  writeFileSync(join(output,kind+'-pypdf.json'),result.stdout);
  return JSON.parse(result.stdout);
}
const driverFor=()=>create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const asSource=(id,name,bytes)=>({id,name,bytes,history:[],cursor:0,cleanCursor:0});
const open=(driver,id,name)=>driver.open(asSource(id,name,readFileSync(join(fixtures,name))));
const snapshot=(driver,id,page=1)=>driver.project(id,{page});
const pixel=(context,x,y)=>Array.from(context.getImageData(x,y,1,1).data);
const saved=async (driver,id,outputName)=>{
  const target=join(output,outputName);
  writeFileSync(target,await driver.serialize(id,false));
  await driver.open(asSource(id+'-reopened',outputName,readFileSync(target)));
  return target;
};
async function paint(driver,id,name,page=1) {
  const img=Buffer.from((await driver.render(id,page,new AbortController().signal)).bytes);
  writeFileSync(join(output,name+'.png'),img);
  const raster=await loadImage(img);
  const context=createCanvas(raster.width,raster.height).getContext('2d');
  context.drawImage(raster,0,0);
  return {image:img,context,width:raster.width,height:raster.height};
}

const fieldValues=view=>Object.fromEntries(view.formFields.map(row=>[row.name,row.value]));
function readCalculation(view) {
  assert.equal(view.acroForm.calculations.length,1);
  const calculation=view.acroForm.calculations[0];
  assert.deepEqual(view.acroForm.calculationOrder,[calculation.id]);
  assert.deepEqual(calculation,{id:calculation.id,name:'cachedTotal',status:'stored',value:'18.30',action:'JavaScript'});
  assert.notEqual(Number(calculation.value),Number(fieldValues(view).quantity)*Number(fieldValues(view).rate));
  return calculation;
}
test('PDF-P269 and P270 display stored results and ingest both genuine FDF and XFDF forms as native edits',async()=>{
  const driver=driverFor();
  const original=join(fixtures,names.fields);
  const old=independent(original,'forms-original');
  await open(driver,'fields',names.fields);
  const first=await snapshot(driver,'fields');
  assert.deepEqual(fieldValues(first),{quantity:'3',rate:'7.25',cachedTotal:'18.30'});
  const cached=readCalculation(first);
  const baseline=await paint(driver,'fields','forms-original');
  for (const [format,values] of [['fdf',{quantity:'7',rate:'8.10',cachedTotal:'18.30'}],['xfdf',{quantity:'11',rate:'9.25',cachedTotal:'18.30'}]]) {
    const imported=readFileSync(join(fixtures,names[format]));
    driver.apply('fields',{kind:'pdf.importFormData',dataBase64:imported.toString('base64')});
    assert.deepEqual(fieldValues(await snapshot(driver,'fields')),values);
    const target=await saved(driver,'fields','pdf-73-'+format+'-native-reopened.pdf');
    const independentlyRead=independent(target,format+'-reopened');
    assert.deepEqual(independentlyRead.fields,values);
    assert.deepEqual(independentlyRead.calculation,old.calculation);
    const view=await snapshot(driver,'fields-reopened');
    assert.deepEqual(fieldValues(view),values);
    assert.deepEqual(readCalculation(view),cached);
    const painted=await paint(driver,'fields-reopened','forms-'+format+'-reopened');
    assert.notDeepEqual(painted.image,baseline.image);
    assert.deepEqual(pixel(painted.context,84,150),pixel(baseline.context,84,150));
    driver.close('fields-reopened');
  }
  await driver.release();
});

test('PDF-P271 and P272 preserve source streams and distinguish the real static form page from the dynamic XFA compatibility sheet',async()=>{
  const driver=driverFor();
  for (const [id,mode,packetNames] of [['static','packets',['preamble','template','datasets','postamble']],['dynamic','xdp',['XDP']]]) {
    const from=join(fixtures,names[id]);
    const before=independent(from,id+'-original');
    await open(driver,id,names[id]);
    const view=await snapshot(driver,id);
    const xfa=view.acroForm.xfa;
    assert.equal(xfa.mode,mode);
    assert.deepEqual(xfa.packets.map(item=>item.name),packetNames);
    assert.ok(xfa.packets.every(item=>item.storageByteLength>0 && item.ref));
    assert.equal(xfa.needsRendering,id==='dynamic');
    assert.deepEqual(xfa.staticPages,id==='static'?[1]:[]);
    assert.ok(view.pages[0].textItems.some(item=>item.text.includes(id==='static'?'Native static XFA fallback page':'This page is a static compatibility notice')));
    const original=await paint(driver,id,id+'-original');
    assert.deepEqual(pixel(original.context,84,140),[20,69,102,255]);
    driver.apply(id,{kind:'pdf.setCatalogMetadata',language:'en-GB'});
    const target=await saved(driver,id,'pdf-73-xfa-'+id+'-native-reopened.pdf');
    assert.deepEqual(independent(target,id+'-reopened'),{...before,language:'en-GB'});
    assert.deepEqual((await snapshot(driver,id+'-reopened')).acroForm.xfa,xfa);
    assert.deepEqual((await paint(driver,id+'-reopened',id+'-reopened')).image,original.image);
  }
  await driver.release();
});

test('PDF-P312 keeps nested PDF/VT job classification data with the revised page ranges after native AST save and reopen',async()=>{
  const driver=driverFor();
  const source=join(fixtures,names.parts);
  const baseline=independent(source,'print-classifications-original');
  await open(driver,'print',names.parts);
  const state=await snapshot(driver,'print');
  const leaves=state.documentParts.nodes.filter(row=>row.pageStart);
  assert.deepEqual(leaves.map(row=>row.metadata),[{Batch:'North Pier',Copies:18,Spec:{Paper:'Coated',Check:true},Marks:['Blue','Teal']},
    {Batch:'South Pier',Copies:22}]);
  const first=await paint(driver,'print','print-classifications-original',2);
  driver.apply('print',{kind:'pdf.setDocumentPartRanges',ranges:[{id:leaves[0].id,start:1,end:2},{id:leaves[1].id,start:3,end:3}]});
  const target=await saved(driver,'print','pdf-45-job-classification-native-reopened.pdf');
  const after=independent(target,'print-classifications-reopened');
  assert.deepEqual(after.printClasses,baseline.printClasses);
  assert.deepEqual(after.pageClasses,['North Pier','North Pier','South Pier']);
  const reopened=await snapshot(driver,'print-reopened',2);
  assert.deepEqual(reopened.documentParts.nodes.filter(row=>row.pageStart).map(row=>row.metadata),leaves.map(row=>row.metadata));
  assert.deepEqual((await paint(driver,'print-reopened','print-classifications-reopened',2)).image,first.image);
  await driver.release();
});
