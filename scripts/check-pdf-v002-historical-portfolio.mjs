import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const [mode,fixtureArg,outputArg,upstreamArg]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode) && fixtureArg && outputArg);
const fixture=resolve(fixtureArg), output=resolve(outputArg);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packageDir=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load=file=>import(pathToFileURL(join(packageDir,file)).href);
const runtime=file=>load('engine/pdfRuntime/'+file);
const {create}=await load('format.js');
const {parsePdfDocumentModel}=await runtime('document/pdfDocumentModel.js');
const {createPdfIncrementalUpdate}=await runtime('document/pdfIncrementalUpdate.js');
const {effectivePdfVersion}=await runtime('document/pdfDocumentHeader.js');
const {collectPdfNameTree}=await runtime('document/pdfDocumentStructureHelpers.js');
const {decodePdfEmbeddedStreamData}=await runtime('filters/pdfEmbeddedStreamData.js');
const qpdf=process.env.MOKREW_QPDF ?? join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const filename='pdf17-extension3-adobe-portfolio.pdf';
const source=join(fixture,filename);
const manifestPath=join(fixture,'manifest.json');
const provenance='https://acrobatusers.com/assets/collections/tutorials/legacy/id_2091/AUC_Navigator_01.pdf';
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const dict=entries=>({kind:'dict',entries});
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const expectedLocale='en_US';
const approvedTitle='Acrobat 9 portfolio archive review';

function generate() {
  assert.ok(upstreamArg,'Provide the Adobe AcrobatUsers portfolio example.');
  const input=readFileSync(upstreamArg);
  const model=parsePdfDocumentModel(input);
  assert.equal(effectivePdfVersion(model),'1.7');
  const collectionRef=model.catalog.entries.Collection;
  const collection=model.resolve(collectionRef);
  const navigator=model.resolve(collection.entries.Navigator);
  const entries=collectPdfNameTree(model,navigator.entries.Resources).entries;
  const icon=entries.find(item=>item.name===navigator.entries.Icon);
  assert.ok(icon);
  const resourceTree=ref(model.trailer.entries.Size);
  const stringTree=ref(resourceTree.objectNumber+1);
  const bytes=Buffer.from(createPdfIncrementalUpdate(model,{objects:[
    {ref:collectionRef,value:dict({...collection.entries,Resources:resourceTree})},
    {ref:collection.entries.Navigator,value:dict({...navigator.entries,Locale:expectedLocale,Strings:stringTree})},
    {ref:resourceTree,value:dict({Names:['Icon.png',icon.value]})},
    {ref:stringTree,value:dict({Names:['portfolioTitle','AcrobatUsers portfolio']})},
  ]}));
  writeFileSync(source,bytes);
  writeFileSync(manifestPath,JSON.stringify({filename,sha256:digest(bytes),source:provenance,upstreamSha256:digest(input)},null,2)+'\n');
}

const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const signal=new AbortController().signal;
async function inspect(id,path,bytes) {
  const model=parsePdfDocumentModel(bytes);
  assert.equal(effectivePdfVersion(model),'1.7');
  execFileSync(qpdf,['--check',path],{stdio:'pipe'});
  await driver.open({id,name:filename,bytes,history:[],cursor:0,cleanCursor:0});
  const snapshot=await driver.project(id,{page:1});
  const collection=snapshot.catalogResources.collection;
  assert.equal(collection.view,'C');
  const navigator=collection.legacyNavigator;
  assert.deepEqual([navigator.name,navigator.description,navigator.category,navigator.id,navigator.version,
    navigator.apiVersion,navigator.loadType,navigator.locale,navigator.movie,navigator.icon,navigator.movieEmbedded],[
    'AcrobatUsers.com v1','AUC Portfolio Design','AcrobatUsers.com','AUC_01:CODIFYDESIGNSTUDIO:GeraciTestApp.swf','0.5',
    '0.1','Module',expectedLocale,'GeraciTestApp.swf','Icon.png',true,
  ]);
  assert.equal(navigator.initialFields.length,4);
  assert.deepEqual(navigator.localizedStrings,[{name:'portfolioTitle',value:'AcrobatUsers portfolio'}]);
  assert.deepEqual(navigator.collectionResources.map(item=>item.name),['Icon.png']);
  const metadata=model.resolve(model.catalog.entries.Collection);
  const navigation=model.resolve(metadata.entries.Navigator);
  const assets=collectPdfNameTree(model,navigation.entries.Resources).entries.map(({name,value})=>{
    const stream=model.resolve(value);
    const bytes=Buffer.from(decodePdfEmbeddedStreamData(model.objects,stream));
    if (name===navigator.movie) assert.match(bytes.toString('ascii',0,3),/^[CFZ]WS$/u);
    if (name===navigator.icon) assert.equal(bytes.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
    return {name,sha256:digest(bytes)};
  });
  const echo=Buffer.from((await driver.render(id,1,signal)).bytes);
  const poppler=execFileSync('pdftoppm',['-r','76','-f','1','-l','1','-singlefile','-png',path]);
  assert.ok(echo.length>3_000 && poppler.length>3_000);
  writeFileSync(join(output,id+'-echo.png'),echo);
  writeFileSync(join(output,id+'-poppler.png'),poppler);
  return {navigator,assets,attachments:snapshot.attachments.map(item=>item.filename),
    render:{echo:digest(echo),poppler:digest(poppler)},title:snapshot.documentInfo.Title};
}

mkdirSync(fixture,{recursive:true});
mkdirSync(output,{recursive:true});
if (mode==='generate') generate();
const manifest=JSON.parse(readFileSync(manifestPath,'utf8'));
const original=readFileSync(source);
assert.equal(digest(original),manifest.sha256);
try {
  const before=await inspect('source',source,original);
  assert.ok(before.attachments.length>0);
  driver.apply('source',{kind:'pdf.setMetadata',values:{Title:approvedTitle}});
  const saved=Buffer.from(await driver.serialize('source',false));
  assert.deepEqual(saved.subarray(0,original.length),original);
  const reopened=join(output,'historical-portfolio-native-reopened.pdf');
  writeFileSync(reopened,saved);
  assert.deepEqual(await inspect('reopened',reopened,saved),{...before,title:approvedTitle});
  const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock,files:1,verified:1,unverified:0},
    results:[{source,sourceSha256:digest(original),reopened,reopenedSha256:digest(saved),version:'1.7',pages:1,status:'verified',
      edit:'pdf.setMetadata',provenance,legacyNavigator:before.navigator,assetDigests:before.assets,render:before.render}],
  },null,2)+'\n');
  console.log('Verified the historical catalog, retained navigator assets, native metadata edit and both page renders.');
} finally {
  await driver.release();
}
