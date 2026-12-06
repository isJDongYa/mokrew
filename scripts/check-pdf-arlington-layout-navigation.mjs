import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {inflateSync} from 'node:zlib';
import {after,test} from 'node:test';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const input=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-layout-navigation');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-layout-nav96/package');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(root,path)=>import(pathToFileURL(join(root,path)).href);
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {decodePdfTextString}=await load(runtime,'syntax/pdfTextString.js');
const {extractPdfLogicalStructure}=await load(runtime,'document/pdfLogicalStructure.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {readPdfDocumentBuffer,createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const options={environmentBonds};
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const object=(model,id)=>model.objects.get(id+' 0').value;
const ocg=id=>'ocg:'+id+':0';

async function echo(file,bytes){
  const source=createPdfPreviewDocumentSource(file,bytes,options);
  const snapshot=await source.createPreviewSnapshot(()=>'',{pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:snapshot.pages[0],renderResources:snapshot.renderResources,browserRuntime,scale:1});
  return {canvas,png:canvas.toBuffer('image/png')};
}
async function independent(file){
  const png=execFileSync('pdftoppm',['-r','72','-cropbox','-f','1','-l','1','-singlefile','-png',file]);
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height);
  canvas.getContext('2d').drawImage(image,0,0);
  return {canvas,png};
}
function paint(canvas,x,y,expected,label=''){
  const actual=[...canvas.getContext('2d').getImageData(x,y,1,1).data].slice(0,3);
  assert.ok(expected.every((component,index)=>Math.abs(component-actual[index])<=8),
    JSON.stringify({label,x,y,expected,actual}));
}
function taggedGraph(model,snapshot,refs,changed){
  const cell=object(model,refs.cell).entries.A.entries;
  assert.deepEqual(cell.BackgroundColor,[.82,.91,.94]);
  for(const key of ['BorderStyle','TBorderStyle']) assert.equal(cell[key].value,'Solid');
  for(const key of ['Padding','TPadding']) assert.deepEqual(cell[key],[8,8,8,8]);
  const line=object(model,refs.line).entries;
  assert.equal(line.PhoneticAlphabet.value,'ipa');
  assert.equal(decodePdfTextString(line.Phoneme),'nɔːθ bɜːθ');
  assert.equal(model.resolve(line.A.entries.NS).entries.NS,'https://example.invalid/harbor-survey/attributes');
  const first=object(model,refs.first).entries;
  const continuation=object(model,refs.second).entries;
  assert.equal(continuation.Ref[0].objectNumber,refs.first);
  assert.equal(continuation.A.entries.ContinuedFrom,first.ID);
  assert.equal(continuation.A.entries.ContinuedList,true);
  const attached=model.resolve(continuation.AF[0]).entries;
  assert.equal(attached.AFRelationship.value,'Data');
  assert.equal(model.resolve(attached.EF.entries.F).data.toString(),'task,status\narchive depth checks,complete\n');
  const structure=extractPdfLogicalStructure(model);
  assert.equal(structure.elements.find(x=>x.type==='H1').alternateDescription,changed?'Completed handover checklist':undefined);
  assert.ok(structure.elements.some(x=>x.type==='TH'&&x.attributes[0].values.BlockAlign==='Middle'));
  assert.match(snapshot.pages[0].text,/Archive depth checks/u);
}
function layerGraph(model,snapshot,refs,changed){
  const defaultConfig=snapshot.optionalContent.defaultConfig;
  assert.deepEqual(defaultConfig.locked,[ocg(refs.baseline)]);
  const raw=model.resolve(model.catalog.entries.OCProperties).entries.D.entries;
  assert.equal(raw.Creator,'Echo Ink survey archive');
  assert.equal(raw.Intent.value,'View');
  const expression=object(model,refs.ve).entries;
  assert.equal(expression.P.value,'AnyOn');
  assert.equal(expression.VE[0].value,'And');
  assert.equal(expression.VE[2][0].value,'Not');
  assert.equal(defaultConfig.on.includes(ocg(refs.annotated)),changed);
}
function rotatedGraph(model,snapshot,refs,changed){
  assert.equal(model.resolve(model.catalog.entries.Pages).entries.Rotate,90);
  assert.equal(model.getPages()[0].rotation,90);
  assert.equal(model.getPages()[0].dict.entries.Trans.entries.Dm.value,'V');
  assert.equal(snapshot.viewerPreferences.viewArea,'CropBox');
  assert.equal(snapshot.viewerPreferences.viewClip,'ArtBox');
  assert.equal(snapshot.viewerPreferences.printArea,'TrimBox');
  assert.equal(snapshot.viewerPreferences.printClip,changed?'ArtBox':'BleedBox');
  const {dict,data}=object(model,refs.form);
  assert.equal(dict.entries.DL,inflateSync(data).length);
  assert.equal(dict.entries.DecodeParms.entries.Predictor,1);
  assert.equal(dict.entries.LastModified,model.resolve(dict.entries.PieceInfo.entries.Echo_Survey).entries.LastModified);
  assert.match(model.resolve(dict.entries.Metadata).data.toString(),/Painted harbor inset/u);
}
const cases={
  'pdf-survey-qualified-layout-v20.pdf':{
    graph:taggedGraph,
    command(original){return {kind:'pdf.setStructureElement',elementId:extractPdfLogicalStructure(original).elements.find(x=>x.type==='H1').id,
      alternateDescription:'Completed handover checklist'};},
    paint(canvas){paint(canvas,300,95,[209,232,240]);paint(canvas,34,96,[41,125,148]);},
  },
  'pdf-survey-layer-membership-v17.pdf':{
    graph:layerGraph,
    command(_model,refs,session){
      assert.throws(()=>session.apply({kind:'pdf.setOptionalContentGroupVisibility',groupId:ocg(refs.baseline),visible:false}),/locked/u);
      return {kind:'pdf.setOptionalContentGroupVisibility',groupId:ocg(refs.annotated),visible:true};
    },
    paint(canvas,changed) {
      paint(canvas,382,155,[38,130,176],'any review');
      paint(canvas,382,207,changed?[227,237,245]:[33,150,87],'verified review only');
    },
  },
  'pdf-survey-rotated-layout-v17.pdf':{
    graph:rotatedGraph,
    command(){return {kind:'pdf.setViewerPreferences',printClip:'ArtBox'};},
    paint(canvas){
      assert.deepEqual([canvas.width,canvas.height],[284,448]);
      for(const y of [61,263]) paint(canvas,108,y,[48,143,176],'placed form in rotated viewport');
    },
  },
  'pdf-survey-legacy-form-identity-v12.pdf':{
    graph(model,_snapshot,refs){assert.deepEqual(object(model,refs.form).dict.entries.XUID,[1000000,1906,713]);},
    command(){return {kind:'pdf.setMetadata',values:{Title:'Archived blueprint form'}};},
    paint(canvas){paint(canvas,241,157,[46,133,166]);},
  },
};

mkdirSync(output,{recursive:true});
const records=JSON.parse(readFileSync(join(input,'layout-navigation-source.json'),'utf8')).records;
const results=[];
for(const record of records) test(record.filename,async()=>{
  const {filename,version,refs}=record;
  const methods=cases[filename];
  const path=join(input,filename);
  const before=readFileSync(path);
  assert.equal(hash(before),record.sha256);
  const model=parsePdfDocumentModel(before);
  assert.equal(model.header.version,version);
  const snapshot=await readPdfDocumentBuffer(path,before,options);
  methods.graph(model,snapshot,refs,false);
  const session=createPdf2DocumentSession(path,before,options);
  const command=methods.command(model,refs,session);
  assert.equal(session.apply(command).changed,true);
  assert.equal(session.undo(),true); assert.equal(session.redo(),true);
  const saved=Buffer.from(session.save());
  session.close();
  assert.deepEqual(saved.subarray(0,before.length),before);
  const target=join(output,filename.replace('.pdf','-native-reopened.pdf'));
  writeFileSync(target,saved);
  execFileSync(qpdf,['--check',target]);
  const reopened=parsePdfDocumentModel(saved);
  assert.equal(reopened.header.version,version);
  const updated=await readPdfDocumentBuffer(target,saved,options);
  methods.graph(reopened,updated,refs,true);
  for(const number of [refs.cell,refs.first,refs.second,refs.line,refs.form,refs.any,refs.ve].filter(Boolean)) {
    assert.deepEqual(object(reopened,number),object(model,number));
  }
  const artifact=[];
  const renders=[['echo',await echo(path,before),await echo(target,saved)],['poppler',await independent(path),await independent(target)]];
  for(const [reader,source,edited] of renders) {
    methods.paint(source.canvas,false);
    methods.paint(edited.canvas,true);
    if(filename.includes('layer-membership')) assert.notDeepEqual(source.png,edited.png);
    else assert.deepEqual(source.png,edited.png);
    for(const [phase,image] of [['original',source],['reopened',edited]]) {
      const file=filename.replace('.pdf',`-${reader}-${phase}.png`);
      writeFileSync(join(output,file),image.png);
      artifact.push(file);
    }
  }
  results.push({status:'verified',source:path,sourceSha256:hash(before),reopened:target,reopenedSha256:hash(saved),pages:1,operation:command.kind});
  writeFileSync(join(output,filename.replace('.pdf','-evidence.json')),JSON.stringify({
    sourceSha256:hash(before),reopenedSha256:hash(saved),version,edit:command.kind,render:artifact,
    ...(filename.includes('rotated')?{scope:'Inherited rotation and active reusable Form paints verified. Historical print/view box settings were inspected and edited at the native data layer.'}:{}),
  },null,2)+'\n');
});

after(()=>{
  const lock=join(tree,'tree-lock.json');
  const treeLock=existsSync(lock)?hash(readFileSync(lock)):undefined;
  const summary={treeLock,fixtures:records.length,verified:results.length};
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary,results},null,2)+'\n');
});
