import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';

const [mode,fixtureArg,reportArg,quartzArg]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode)&&fixtureArg&&reportArg);
const fixtures=resolve(fixtureArg), proof=resolve(reportArg);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pkg=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const runtime=file=>import(pathToFileURL(join(pkg,'engine/pdfRuntime',file)).href);
const {create}=await import(pathToFileURL(join(pkg,'format.js')).href);
const {parsePdfDocumentModel}=await runtime('document/pdfDocumentModel.js');
const {effectivePdfVersion}=await runtime('document/pdfDocumentHeader.js');
const {createPdfFile,createPdfIncrementalUpdate}=await runtime('document/pdfIncrementalUpdate.js');
const {decodePdfEmbeddedStreamData}=await runtime('filters/pdfEmbeddedStreamData.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const filename='pdf17-template-archive-and-tag-revision.pdf';
const source=join(fixtures,filename), manifestPath=join(fixtures,'manifest.json');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const stream=(text,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(text)});
const templateName='InspectionSlip';
const title='Inspection archive';
const xfaName='datasets';
const xfa='<xfa:datasets xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/"><xfa:data><inspection><gate>12</gate><status>cleared</status></inspection></xfa:data></xfa:datasets>';
const keywords=['harbour','gate, inspection','archive'];
const description='Reference copy for gate 12';

function generate() {
  assert.ok(quartzArg,'Provide a Core Graphics PDF containing array-valued keywords.');
  const donor=readFileSync(quartzArg);
  const quartz=parsePdfDocumentModel(donor);
  const baseInfo=quartz.resolve(quartz.trailer.entries.Info).entries;
  assert.deepEqual(quartz.resolve(baseInfo['AAPL:Keywords']),keywords);
  const objects=[];
  const add=value=>{
    const item=ref(objects.length+1);
    objects.push({ref:item,value});
    return item;
  };
  const put=(pointer,value)=>{objects[pointer.objectNumber-1].value=dict(value);};
  const root=add(null), pages=add(null), page=add(null);
  const structure=add(null), document=add(null), heading=add(null), detail=add(null);
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}));
  const resources=dict({Font:dict({F1:font})});
  const rectangle=[0,0,450,275];
  const templateContent=add(stream('/Artifact BMC .08 .20 .32 rg 0 202 450 73 re f .95 .96 .97 rg 39 45 372 99 re f EMC\n'));
  const template=add(dict({Type:name('Template'),MediaBox:rectangle,Resources:resources,Contents:templateContent}));
  const instantiated=add(stream(
    '/H1 <</MCID 0>> BDC 1 g BT /F1 23 Tf 50 230 Td ('+title+') Tj ET EMC\n'+
    '/P <</MCID 1>> BDC .08 .20 .32 rg BT /F1 14 Tf 55 102 Td (Gate 12 clearance) Tj ET EMC\n'));
  const packet=add(stream(xfa));
  put(page,{Type:name('Page'),Parent:pages,MediaBox:rectangle,Resources:resources,
    Contents:[templateContent,instantiated],StructParents:0,TemplateInstantiated:name(templateName)});
  put(pages,{Type:name('Pages'),Count:1,Kids:[page]});
  put(root,{Type:name('Catalog'),Pages:pages,Lang:'en-GB',StructTreeRoot:structure,MarkInfo:dict({Marked:true,Suspects:true}),
    Extensions:dict({ADBE:dict({BaseVersion:name('1.7'),ExtensionLevel:3})}),
    Names:dict({Templates:add(dict({Names:[templateName,template]})),XFAResources:add(dict({Names:[xfaName,packet]}))})});
  put(structure,{Type:name('StructTreeRoot'),K:document,ParentTree:dict({Nums:[0,[heading,detail]]}),ParentTreeNextKey:1});
  put(document,{Type:name('StructElem'),S:name('Document'),P:structure,K:[heading,detail]});
  put(heading,{Type:name('StructElem'),S:name('H1'),P:document,Pg:page,K:0});
  const oldAttribute=dict({O:name('Layout'),SpaceAfter:4});
  put(detail,{Type:name('StructElem'),S:name('P'),P:document,Pg:page,K:1,R:0,A:[oldAttribute,0]});
  const info=add(dict({Title:title,Keywords:baseInfo.Keywords,'AAPL:Keywords':keywords}));
  const original=createPdfFile(objects,root,info,'1.7');
  const prior=parsePdfDocumentModel(original);
  const newerAttribute=dict({O:name('Layout'),SpaceAfter:7});
  const specimen=Buffer.from(createPdfIncrementalUpdate(prior,{objects:[{
    ref:detail,value:dict({...prior.resolve(detail).entries,R:1,A:[oldAttribute,0,newerAttribute,1]}),
  }]}));
  writeFileSync(source,specimen);
  writeFileSync(manifestPath,JSON.stringify({filename,sha256:hash(specimen),quartzSha256:hash(donor),xfaSha256:hash(xfa)},
    null,2)+'\n');
}

const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const signal=new AbortController().signal;
async function inspect(id,file,bytes) {
  execFileSync(qpdf,['--check',file],{stdio:'pipe'});
  const model=parsePdfDocumentModel(bytes);
  assert.equal(effectivePdfVersion(model),'1.7');
  const names=model.resolve(model.catalog.entries.Names).entries;
  const [,templateRef]=model.resolve(names.Templates).entries.Names;
  assert.equal(model.resolve(templateRef).entries.Type.value,'Template');
  const visible=model.getPages()[0];
  assert.deepEqual(visible.dict.entries.Contents[0],model.resolve(templateRef).entries.Contents);
  const [,xfaRef]=model.resolve(names.XFAResources).entries.Names;
  assert.equal(Buffer.from(decodePdfEmbeddedStreamData(model.objects,model.resolve(xfaRef))).toString(),xfa);

  await driver.open({id,name:filename,bytes,history:[],cursor:0,cleanCursor:0});
  const snapshot=await driver.project(id,{page:1});
  assert.equal(snapshot.pageCount,1);
  assert.deepEqual(snapshot.documentInfo['AAPL:Keywords'],keywords);
  assert.deepEqual(snapshot.catalogResources.templateInstantiations,[{pageNumber:1,template:templateName}]);
  assert.deepEqual(snapshot.catalogResources.legacyXfaResources.map(item=>item.name),[xfaName]);
  assert.equal(snapshot.logicalStructure.suspects,true);
  const detail=snapshot.logicalStructure.elements.find(item=>item.type==='P');
  assert.equal(detail.revision,1);
  assert.deepEqual(detail.attributes.map(item=>[item.revision,item.values.SpaceAfter]),[[0,4],[1,7]]);
  const echo=Buffer.from((await driver.render(id,1,signal)).bytes);
  const poppler=execFileSync('pdftoppm',['-r','76','-f','1','-l','1','-singlefile','-png',file]);
  assert.ok(echo.length>3_000&&poppler.length>3_000);
  writeFileSync(join(proof,id+'-echo.png'),echo);
  writeFileSync(join(proof,id+'-poppler.png'),poppler);
  return {detail,raster:{echo:hash(echo),poppler:hash(poppler)}};
}

mkdirSync(fixtures,{recursive:true});
mkdirSync(proof,{recursive:true});
if (mode==='generate') generate();
const original=readFileSync(source);
assert.equal(hash(original),JSON.parse(readFileSync(manifestPath,'utf8')).sha256);
try {
  const before=await inspect('source',source,original);
  driver.apply('source',{kind:'pdf.setStructureElement',elementId:before.detail.id,alternateDescription:description});
  const saved=Buffer.from(await driver.serialize('source',false));
  assert.deepEqual(saved.subarray(0,original.length),original);
  const reopened=join(proof,'legacy-tags-native-reopened.pdf');
  writeFileSync(reopened,saved);
  const after=await inspect('reopened',reopened,saved);
  assert.equal(after.detail.alternateDescription,description);
  assert.deepEqual(after.raster,before.raster);
  const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  writeFileSync(join(proof,'roundtrip.json'),JSON.stringify({
    summary:{treeLock,files:1,verified:1,unverified:0},
    results:[{source,sourceSha256:hash(original),reopened,reopenedSha256:hash(saved),version:'1.7',
      pages:1,status:'verified',edit:'pdf.setStructureElement',renders:after.raster}],
  },null,2)+'\n');
  console.log('Verified template provenance, original Quartz keywords, XFA archive and structure revision history.');
} finally { await driver.release(); }
