import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync,inflateSync} from 'node:zlib';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const input=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-postscript-storage');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-postscript-storage105');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(root,file)=>import(pathToFileURL(join(root,file)).href);
const {createPdfFile}=await load(native,'document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load(native,'document/pdfDocumentModel.js');
const {effectivePdfVersion}=await load(native,'document/pdfDocumentHeader.js');
const {createPdf2DocumentSession}=await load(native,'editing/pdfDocumentSession.js');
const {decodePdfEmbeddedStreamData,pdfStreamStorageDictionary}=await load(native,'filters/pdfEmbeddedStreamData.js');
const {decodePdfStreamData}=await load(native,'filters/pdfFilters.js');
const {createPdfPreviewDocumentSource}=await load(native,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const poppler=process.env.MOKREW_PDFTOPPM??'pdftoppm';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const filename='pdf12-legacy-postscript-stream-storage.pdf';
const version='1.2';
const storageKeys=['Level1','Filter','DecodeParms','F','FFilter','FDecodeParms'];
const columns=33;
const title='Legacy PostScript inspection card';
const editedTitle='Inspected legacy PostScript storage';
const normalInk='gsave 1 0 0 setrgbcolor\n0 0 190 100 rectfill grestore\n';
const levelOneInk='gsave 0 0 0 setrgbcolor\nnewpath 0 0 moveto 20 0 lineto 20 20 lineto closepath fill grestore\n';
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const filter=name('FlateDecode');
const params=dict({Predictor:12,Colors:1,BitsPerComponent:8,Columns:columns});

function printSample(label,program) {
  const bytes=Buffer.from('% '+label+'\n'+program,'ascii');
  const padding=(columns-bytes.length%columns)%columns;
  return Buffer.concat([bytes,Buffer.alloc(padding,32)]);
}

function encode(bytes) {
  assert.equal(bytes.length%columns,0);
  const rows=[];
  for (let start=0;start<bytes.length;start+=columns) {
    const row=Buffer.alloc(columns+1,2);
    for (let column=0;column<columns;column++) {
      const index=start+column;
      row[column+1]=bytes[index]-(bytes[index-columns]??0);
    }
    rows.push(row);
  }
  return deflateSync(Buffer.concat(rows));
}

function independentDecode(bytes) {
  const rows=inflateSync(bytes);
  assert.equal(rows.length%(columns+1),0);
  const decoded=Buffer.alloc(rows.length/(columns+1)*columns);
  for (let row=0;row<rows.length;row+=columns+1) {
    assert.equal(rows[row],2,'PNG Up predictor in independently decoded test bytes');
    const start=row/(columns+1)*columns;
    for (let column=0;column<columns;column++) {
      const index=start+column;
      decoded[index]=rows[row+column+1]+(decoded[index-columns]??0);
    }
  }
  return decoded;
}

const records=[
  {key:'InlinePS',wrapper:false},
  {key:'ExternalPS',wrapper:false,sidecar:'print-inline-source.flate'},
  {key:'InlinePass',wrapper:true},
  {key:'ExternalPass',wrapper:true,sidecar:'empty-pdf-fallback.flate'},
].map(record=>({ ...record,print:printSample(record.key+' printer-only fragment',normalInk),
  levelOne:printSample(record.key+' LanguageLevel 1 fragment',levelOneInk) }));

function corpus() {
  const objects=[];
  const add=(value=null)=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
  };
  const replace=(ref,value)=>{objects[ref.objectNumber-1].value=value};
  const root=add(),pages=add(),page=add();
  const sidecars=new Map();
  const objectsByName={};
  for (const record of records) {
    const levelOne=add(stream(encode(record.levelOne),{Filter:filter,DecodeParms:params}));
    const print=record.wrapper ? add(stream(encode(record.print),{Filter:filter,DecodeParms:params})) : undefined;
    const contents=record.wrapper ? Buffer.alloc(0) : record.print;
    const encoded=encode(contents);
    const storage=record.sidecar ? {F:record.sidecar,FFilter:filter,FDecodeParms:params} : {Filter:filter,DecodeParms:params};
    if (record.sidecar) sidecars.set(record.sidecar,encoded);
    objectsByName[record.key]=add(stream(record.sidecar ? Buffer.alloc(0) : encoded,{
      Type:name('XObject'),Subtype:name(record.wrapper?'Form':'PS'),Level1:levelOne,...storage,
      ...(record.wrapper ? {Subtype2:name('PS'),PS:print,FormType:1,BBox:[0,0,0,0],Matrix:[1,0,0,1,0,0]} : {}),
    }));
  }
  const xobjectPaint=records.map(record=>'q /'+record.key+' Do Q').join('\n');
  const content=add(stream('1 1 1 rg 0 0 320 240 re f\n.08 .52 .69 rg 196 86 75 72 re f\n'+xobjectPaint+'\n'));
  replace(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,320,240],Resources:dict({XObject:dict(objectsByName)}),Contents:content}));
  replace(pages,dict({Type:name('Pages'),Kids:[page],Count:1}));
  replace(root,dict({Type:name('Catalog'),Pages:pages}));
  const info=add(dict({Title:title,Producer:'Echo Ink native synthetic PDF 1.2 test material'}));
  return {bytes:createPdfFile(objects,root,info,version),sidecars};
}

const synthetic=corpus();
assert.throws(()=>decodePdfStreamData(encode(Buffer.alloc(0)),dict({Filter:filter,
  DecodeParms:dict({...params.entries,Columns:-1})})),/invalid PDF predictor dimensions/iu);
assert.throws(()=>decodePdfStreamData(deflateSync(Buffer.alloc(columns+2,2)),dict({Filter:filter,
  DecodeParms:params})),/predictor row is truncated/iu);
const manifestPath=join(input,'postscript-storage-source.json');
const originalPath=join(input,filename);
if (process.env.MOKREW_GENERATE_FIXTURE==='1') {
  mkdirSync(input,{recursive:true});
  writeFileSync(originalPath,synthetic.bytes);
  for (const [file,bytes] of synthetic.sidecars) writeFileSync(join(input,file),bytes);
  writeFileSync(manifestPath,JSON.stringify({filename,version,sha256:hash(synthetic.bytes),
    sidecars:Object.fromEntries([...synthetic.sidecars].map(([file,bytes])=>[file,hash(bytes)])),
    source:'mokrew synthetic PDF 1.2 stream storage and inert printing fragments',
    standards:[
      'https://archive.org/details/pdfy-BlvEmBYkKNozvGeg',
      'Adobe PDF Reference 1.2 Table 4.2, p. 48 and §7.11.5/Table 7.27, pp. 181–182',
    ],
  },null,2)+'\n');
}
const manifest=JSON.parse(readFileSync(manifestPath,'utf8'));
const original=readFileSync(originalPath);
assert.equal(hash(original),manifest.sha256);
assert.deepEqual(original,synthetic.bytes);
const sidecars=new Map();
for (const [file,expected] of synthetic.sidecars) {
  const bytes=readFileSync(join(input,file));
  assert.equal(hash(bytes),manifest.sidecars[file]);
  assert.deepEqual(bytes,expected);
  sidecars.set(file,bytes);
}
let automaticFileReads=0;
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync(path){
    if (typeof path==='string' && [...sidecars.keys()].some(name=>path.endsWith(name))) automaticFileReads++;
    return existsSync(path);
  },readFileSync(path,...args){
    if (typeof path==='string' && [...sidecars.keys()].some(name=>path.endsWith(name))) automaticFileReads++;
    return readFileSync(path,...args);
  }},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};

function checkGraph(model,edited=false) {
  assert.equal(effectivePdfVersion(model),version);
  assert.equal(model.getPages().length,1);
  assert.equal(model.resolve(model.trailer.entries.Info).entries.Title,edited?editedTitle:title);
  const resources=model.resolve(model.getPages()[0].resources.entries.XObject).entries;
  return records.map(record=>{
    const ref=resources[record.key];
    const object=model.resolve(ref);
    const {entries}=object.dict;
    assert.equal(entries.Type.value,'XObject');
    assert.equal(entries.Subtype.value,record.wrapper?'Form':'PS');
    assert.equal(entries.Length,object.data.length);
    assert.equal(entries.Level1.kind,'ref');
    const levelOne=model.resolve(entries.Level1);
    assert.deepEqual(independentDecode(levelOne.data),record.levelOne);
    assert.deepEqual(decodePdfEmbeddedStreamData(model.objects,levelOne),record.levelOne);
    const encoded=record.sidecar ? sidecars.get(record.sidecar) : object.data;
    const effective=record.wrapper ? Buffer.alloc(0) : record.print;
    let decoded;
    if (record.sidecar) {
      assert.equal(entries.F,record.sidecar);
      assert.equal(entries.FFilter.value,'FlateDecode');
      assert.deepEqual(entries.FDecodeParms,params);
      assert.equal(object.data.length,0);
      assert.throws(()=>decodePdfEmbeddedStreamData(model.objects,object),/no embedded data/u);
      // Supply the pinned adjacent test asset explicitly to the normal PDF stream filters.
      decoded=decodePdfStreamData(encoded,pdfStreamStorageDictionary(object.dict));
    } else {
      assert.equal(entries.Filter.value,'FlateDecode');
      assert.deepEqual(entries.DecodeParms,params);
      decoded=decodePdfEmbeddedStreamData(model.objects,object);
    }
    assert.deepEqual(independentDecode(encoded),effective);
    assert.deepEqual(decoded,effective);
    let printer=decoded;
    if (record.wrapper) {
      assert.equal(entries.Subtype2.value,'PS');
      assert.equal(entries.PS.kind,'ref');
      assert.equal(entries.FormType,1);
      assert.deepEqual(entries.BBox,[0,0,0,0]);
      assert.deepEqual(entries.Matrix,[1,0,0,1,0,0]);
      const separate=model.resolve(entries.PS);
      printer=decodePdfEmbeddedStreamData(model.objects,separate);
      assert.deepEqual(printer,independentDecode(separate.data));
    }
    assert.deepEqual(printer,record.print);
    return {name:record.key,ref:`${ref.objectNumber}:${ref.generationNumber}`,
      schema:record.wrapper?'XObjectFormPSpassthrough':'XObjectFormPS',
      keys:['Level1',...(record.sidecar?['F','FFilter','FDecodeParms']:['Filter','DecodeParms'])],
      storageSha256:hash(encoded),logicalStreamSha256:hash(decoded),printerSha256:hash(printer),
      levelOneSha256:hash(record.levelOne)};
  });
}

async function echo(path,bytes) {
  const reader=createPdfPreviewDocumentSource(path,bytes,{environmentBonds});
  const projection=await reader.createPreviewSnapshot(()=>'',{pageOffset:0,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:projection.pages[0],renderResources:projection.renderResources,scale:1,browserRuntime});
  return canvas.toBuffer('image/png');
}
function independent(path) {
  return execFileSync(poppler,['-r','72','-singlefile','-png',path],{timeout:15000,stdio:['ignore','pipe','pipe']});
}
async function verifyPixels(bytes) {
  const image=await loadImage(bytes);
  assert.deepEqual([image.width,image.height],[320,240]);
  const canvas=createCanvas(image.width,image.height);
  const context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  const rgba=(x,y)=>[...context.getImageData(x,canvas.height-y,1,1).data];
  assert.deepEqual(rgba(82,40),[255,255,255,255],'PostScript fragments did not paint to a PDF viewer');
  assert.deepEqual(rgba(14,5),[255,255,255,255],'LanguageLevel 1 alternatives did not paint to a PDF viewer');
  assert.ok(rgba(220,120).every((value,index)=>Math.abs(value-[20,133,176,255][index])<=2),'native PDF page control');
}

mkdirSync(output,{recursive:true});
const originalModel=parsePdfDocumentModel(original);
const before=checkGraph(originalModel);
const edit='pdf.setMetadata';
const session=createPdf2DocumentSession(originalPath,original,{environmentBonds});
assert.equal(session.apply({kind:edit,values:{Title:editedTitle}}).changed,true);
assert.equal(session.undo(),true);
assert.equal(session.redo(),true);
const saved=Buffer.from(session.save());
session.close();
assert.deepEqual(saved.subarray(0,original.length),original);
const reopened=join(output,filename.replace('.pdf','-native-reopened.pdf'));
writeFileSync(reopened,saved);
for (const [file,bytes] of sidecars) writeFileSync(join(output,file),bytes);
for (const path of [originalPath,reopened]) execFileSync(qpdf,['--check',path]);
const reopenedModel=parsePdfDocumentModel(readFileSync(reopened));
const after=checkGraph(reopenedModel,true);
assert.deepEqual(after,before);
const originalRasters={echo:await echo(originalPath,original),poppler:independent(originalPath)};
const reopenedRasters={echo:await echo(reopened,saved),poppler:independent(reopened)};
assert.deepEqual(reopenedRasters,originalRasters);
assert.equal(automaticFileReads,0);
for (const [engine,png] of Object.entries(originalRasters)) {
  await verifyPixels(png);
  writeFileSync(join(output,engine+'-page.png'),png);
}
const rasterProof=Object.fromEntries(Object.entries(originalRasters).map(([engine,bytes])=>[engine,hash(bytes)]));
const checked=Object.fromEntries(['XObjectFormPS','XObjectFormPSpassthrough'].map(schema=>{
  const observed=[...new Set(before.filter(record=>record.schema===schema).flatMap(record=>record.keys))];
  assert.deepEqual(observed,storageKeys);
  return [schema,observed];
}));
const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
assert.match(treeLock,/^[a-f0-9]{64}$/u);
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},
  results:[{status:'verified',source:originalPath,sourceSha256:hash(original),reopened,reopenedSha256:hash(saved),
    version:effectivePdfVersion(reopenedModel),pages:reopenedModel.getPages().length,edit,renderers:['echo','poppler'],
    sourceRender:rasterProof,reopenedRender:rasterProof}],
},null,2)+'\n');
writeFileSync(join(output,'postscript-storage-evidence.json'),JSON.stringify({checked,source:before,reopened:after,
  rasters:rasterProof,automaticFileReads,sourceSha256:hash(original),reopenedSha256:hash(saved),
  sidecars:manifest.sidecars,postScriptExecuted:false,wrapperEffectiveContentBytes:0,
},null,2)+'\n');
console.log('PDF 1.2 inline and referenced PostScript storage, inert rendering, and native incremental save reopened with all twelve keys.');
