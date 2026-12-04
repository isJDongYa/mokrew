import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync,inflateSync} from 'node:zlib';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [mode,directory,report]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode) && directory && report);
const fixtures=resolve(directory),output=resolve(report);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const packages=join(tree,'node_modules/@mokrew');
const runtime=join(packages,'growth.document.pdf/dist/engine/pdfRuntime');
const load=(root,file)=>import(pathToFileURL(join(root,file)).href);
const {createPdfFile}=await load(runtime,'document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {effectivePdfVersion}=await load(runtime,'document/pdfDocumentHeader.js');
const {extractPdfMetadata,extractPdfObjectMetadata}=await load(runtime,'document/pdfMetadataStructure.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {pdfDict:dict,pdfName:name,pdfRef:ref,pdfStream}=await load(runtime,'editing/pdfSessionMutationValues.js');
const {createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(packages,'document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_PDFTOPPM??'pdftoppm';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const stream=(bytes,entries={})=>pdfStream(Buffer.from(bytes),entries);
const browserRuntime={window:{DOMException,DOMMatrix,Image},document:{createElement:()=>createCanvas(1,1)}};
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const title='Harbor spectrum inventory';
const originalDescription='Readings from the synthetic survey.';
const revisedTitle='Harbor spectrum inventory, second pass';
const program='{ dup 1 exch sub exch 1 exch sub 1 }';
const packet=[
  '<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>',
  '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">',
  '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">',
  '<dc:title><rdf:Alt><rdf:li xml:lang="x-default">'+title+'</rdf:li></rdf:Alt></dc:title>',
  '<dc:description><rdf:Alt><rdf:li xml:lang="x-default">'+originalDescription+'</rdf:li></rdf:Alt></dc:description>',
  '</rdf:Description></rdf:RDF></x:xmpmeta>',
  '<?xpacket end="w"?>',
].join('\n');
const control={file:'pdf15-inline-xmp-and-calculator.pdf',version:'1.5',external:false};
const specimens=[control,{file:'pdf20-embedded-xmp-and-calculator.pdf',version:'2.0',external:true}];

function author(version,external) {
  const objects=[];
  const add=value=>{
    const pointer=ref(objects.length+1);
    objects.push({ref:pointer,value});
    return pointer;
  };
  const catalog=add(null),pages=add(null),page=add(null);
  const put=(pointer,value)=>{objects[pointer.objectNumber-1].value=value};
  const metadataKeys={Type:name('Metadata'),Subtype:name('XML')};
  const tintKeys={FunctionType:4,Domain:[0,1],Range:[0,1,0,1,0,1]};
  const store=(source,entries,filename)=>{
    const data=Buffer.from(source);
    const encoded=deflateSync(data);
    const filter=name('FlateDecode'),params=dict({Predictor:1});
    if (!external) return add(stream(encoded,{...entries,Filter:filter,DecodeParms:params,DL:data.length}));
    const embedded=add(stream(encoded,{Type:name('EmbeddedFile'),Subtype:name('application/octet-stream'),
      Params:dict({Size:encoded.length})}));
    const specification=add(dict({Type:name('Filespec'),F:filename,UF:filename,EF:dict({F:embedded,UF:embedded})}));
    return add(stream('Unused inline bytes',{...entries,F:specification,FFilter:filter,FDecodeParms:params,DL:data.length}));
  };
  const metadata=store(packet,metadataKeys,'survey-packet.xmp.deflate');
  const tint=store(program,tintKeys,'screen-calc.deflate');
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica')}));
  const contents=add(stream('1 g 0 0 306 166 re f /SurveyBlue cs .25 scn 18 57 74 54 re f .6 scn 116 57 74 54 re f '+
    '1 scn 214 57 74 54 re f 0 g BT /F1 14 Tf 18 137 Td (Synthetic harbor spectrum survey) Tj ET'));
  put(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,306,166],Contents:contents,Metadata:metadata,
    Resources:dict({ColorSpace:dict({SurveyBlue:[name('Separation'),name('SurveyBlue'),name('DeviceRGB'),tint]}),Font:dict({F1:font})})}));
  put(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
  put(catalog,dict({Type:name('Catalog'),Pages:pages,Metadata:metadata}));
  const info=add(dict({Title:'Synthetic harbor survey'}));
  return createPdfFile(objects,catalog,info,version);
}

function readAuthoredStream(model,value,isExternal) {
  const original=model.resolve(value);
  const {entries}=original.dict;
  if (isExternal) {
    assert.equal(original.data.toString(),'Unused inline bytes');
    assert.equal(entries.FFilter.value,'FlateDecode');
    assert.equal(entries.FDecodeParms.entries.Predictor,1);
  } else {
    assert.equal(entries.Filter.value,'FlateDecode');
    assert.equal(entries.DecodeParms.entries.Predictor,1);
  }
  const bytes=isExternal
    ? model.resolve(model.resolve(model.resolve(entries.F).entries.EF).entries.UF).data
    : original.data;
  const clear=inflateSync(bytes);
  assert.equal(clear.length,entries.DL);
  return clear;
}

async function render(path,bytes) {
  const preview=createPdfPreviewDocumentSource(path,bytes,{environmentBonds});
  const result=await preview.createPreviewSnapshot(id=>id,{pageOffset:0,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:result.pages[0],renderResources:result.renderResources,scale:1,browserRuntime});
  return canvas;
}

function readTint(canvas) {
  const ctx=canvas.getContext('2d');
  return [55,153,251].map(x=>[...ctx.getImageData(x,82,1,1).data]);
}

mkdirSync(fixtures,{recursive:true});
mkdirSync(output,{recursive:true});
if (mode==='generate') for (const item of specimens) {
  const document=author(item.version,item.external);
  writeFileSync(join(fixtures,item.file),document);
}
// Poppler independently renders the inline equivalent. Its CPU raster also serves as the pixel reference for /F.
const reference=execFileSync(poppler,['-r','72','-singlefile','-png',join(fixtures,control.file)]);
const pixels=await loadImage(reference);
const referenceCanvas=createCanvas(pixels.width,pixels.height);
referenceCanvas.getContext('2d').drawImage(pixels,0,0);
writeFileSync(join(output,'inline-poppler.png'),reference);
const referenceTint=readTint(referenceCanvas);
assert.ok(referenceTint.every(([red,green,blue],i)=>Math.abs(red-[191,102,0][i])<=2 && Math.abs(red-green)<=2 && blue>=253));

const results=[];
for (const item of specimens) {
  const source=join(fixtures,item.file);
  execFileSync(qpdf,['--check',source]);
  const bytes=readFileSync(source);
  const model=parsePdfDocumentModel(bytes);
  assert.equal(effectivePdfVersion(model),item.version);
  const page=model.getPages()[0];
  const metadataRef=model.catalog.entries.Metadata;
  const tintRef=model.resolve(page.resources.entries.ColorSpace).entries.SurveyBlue[3];
  assert.equal(readAuthoredStream(model,metadataRef,item.external).toString(),packet);
  assert.equal(readAuthoredStream(model,tintRef,item.external).toString(),program);
  assert.equal(extractPdfMetadata(model).metadata.title,title);
  assert.equal(extractPdfMetadata(model).metadata.description,originalDescription);
  assert.equal(extractPdfObjectMetadata(model).find(row=>row.pageNumber===1)?.title,title);
  const canvas=await render(source,bytes);
  readTint(canvas).forEach((pixel,i)=>pixel.forEach((value,j)=>assert.ok(Math.abs(value-referenceTint[i][j])<=4)));
  const sourcePng=canvas.toBuffer('image/png');
  const session=createPdf2DocumentSession(source,bytes,{environmentBonds});
  let saved;
  try {
    assert.equal(session.apply({kind:'pdf.setCatalogMetadata',xmp:{title:revisedTitle}}).changed,true);
    saved=Buffer.from(session.save());
  } finally { session.close() }
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const base=item.file.replace(/\.pdf$/u,'');
  const reopened=join(output,base+'-native-reopened.pdf');
  writeFileSync(reopened,saved);
  execFileSync(qpdf,['--check',reopened]);
  const final=parsePdfDocumentModel(saved);
  assert.equal(effectivePdfVersion(final),item.version);
  assert.notDeepEqual(final.catalog.entries.Metadata,metadataRef);
  const revisedStream=final.resolve(final.catalog.entries.Metadata);
  assert.deepEqual(Object.keys(revisedStream.dict.entries).sort(),['Length','Subtype','Type']);
  assert.equal(extractPdfMetadata(final).metadata.title,revisedTitle);
  assert.equal(extractPdfMetadata(final).metadata.description,originalDescription);
  assert.equal(extractPdfObjectMetadata(final).find(row=>row.pageNumber===1)?.title,title);
  assert.equal(readAuthoredStream(final,final.getPages()[0].dict.entries.Metadata,item.external).toString(),packet);
  assert.equal(readAuthoredStream(final,tintRef,item.external).toString(),program);
  const finalCanvas=await render(reopened,saved);
  const finalPng=finalCanvas.toBuffer('image/png');
  assert.deepEqual(finalPng,sourcePng);
  writeFileSync(join(output,base+'-source.png'),sourcePng);
  writeFileSync(join(output,base+'-reopened.png'),finalPng);
  results.push({source,sourceSha256:sha(bytes),reopened,reopenedSha256:sha(saved),version:item.version,pages:1,status:'verified',
    edit:'pdf.setCatalogMetadata',echoPage:sha(sourcePng),popplerInlineControl:sha(reference),referenceTint,
    xmpSha256:sha(packet),type4ProgramSha256:sha(program),sharedMetadataPreserved:true});
}
const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
  summary:{treeLock,files:results.length,verified:results.length,unverified:0},results,
},null,2)+'\n');
console.log('Verified inline and embedded XMP, PDF calculator pixels, and a native catalog edit that preserves shared page metadata.');
