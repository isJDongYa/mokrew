import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';
import {zipSync} from 'fflate';

const [mode,inputArg,outputArg]=process.argv.slice(2);
assert.ok(['generate','verify'].includes(mode)&&inputArg);
const input=resolve(inputArg), tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const packages=join(tree,'node_modules/@mokrew');
const pdf=join(packages,'growth.document.pdf/dist');
const load=file=>import(pathToFileURL(join(pdf,file)).href);
const {createPdfFile,createPdfIncrementalUpdate}=await load('engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const {readPdfFileAttachmentBytes}=await load('engine/pdfRuntime/document/pdfAttachmentStructure.js');
const {create}=await load('format.js');
const engine=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn:undefined});
const qpdf=process.env.MOKREW_QPDF??join(packages,'sand.process/qpdf/bin/qpdf');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const filename='pdf20-associated-file-embedded-storage.pdf';
const assetName='harbor-survey.csv';
const companionName='survey-units.txt';
const payload=Buffer.from('station,depth_m\nNorth,18.4\nSouth,21.2\n');
const companion=Buffer.from('Depth measurements are in metres.\n');
const alternate=Buffer.from(zipSync({'DO-NOT-EXPORT.txt':Buffer.from('Unreferenced inline stream bytes')},{mtime:new Date('2026-01-01T00:00:00Z')}));
const updated='Harbor survey read and checked against the datum';
const date='D:20261203140000Z';
const columns=8;

function predictUp(data) {
  const padded=Buffer.concat([data,Buffer.alloc((columns-data.length%columns)%columns,32)]);
  const rows=Array.from({length:padded.length/columns},(_,row)=>Buffer.from([2,...Array.from({length:columns},(_,col)=>{
    const offset=row*columns+col;
    return (padded[offset]-(padded[offset-columns]??0))&255;
  })]));
  return {encoded:deflateSync(Buffer.concat(rows)),decoded:padded};
}
const data=predictUp(payload);
const relatedData=predictUp(companion);

function generate() {
  const objects=[];
  const add=value=>{const id=ref(objects.length+1);objects.push({ref:id,value});return id;};
  const set=(id,value)=>{objects[id.objectNumber-1].value=value;};
  const root=add(null), pages=add(null), page=add(null);
  const paint=add(stream('.91 .95 .97 rg 0 0 400 170 re f .17 .29 .43 rg 18 105 364 44 re f\n'+
    '1 g 32 127 m 49 127 l 44 130 l 49 127 l 44 124 l 1.4 w S\n'+
    '.68 .76 .8 RG .8 w 38 27 m 38 89 l 262 89 l S 94 27 m 94 89 l 150 27 m 150 89 l 206 27 m 206 89 l 262 27 m 262 89 l S\n'+
    '.18 .48 .62 rg 38 60 184 13 re f .22 .64 .65 rg 38 37 212 13 re f'));
  function externalStorage(file,mime,{encoded,decoded}) {
    const container=add(stream(encoded,{Type:name('EmbeddedFile'),Subtype:name('application/octet-stream'),
      Params:dict({Size:encoded.length,ModDate:date})}));
    const filespec=add(dict({Type:name('Filespec'),F:file+'.deflate',EF:dict({F:container})}));
    return add(stream(alternate,{Type:name('EmbeddedFile'),Subtype:name(mime),
      Params:dict({Size:decoded.length,ModDate:date}),F:filespec,FFilter:name('FlateDecode'),
      FDecodeParms:dict({Predictor:12,Columns:columns}),DL:decoded.length}));
  }
  const main=externalStorage(assetName,'text/csv',data);
  const secondary=externalStorage(companionName,'text/plain',relatedData);
  const related=add([companionName,secondary]);
  const attached=add(dict({Type:name('Filespec'),F:assetName,UF:assetName,Desc:'Depth samples collected from the harbor',
    AFRelationship:name('Data'),EF:dict({F:main,UF:main}),RF:dict({UF:related})}));
  set(root,dict({Type:name('Catalog'),Pages:pages,AF:[attached],Names:dict({EmbeddedFiles:dict({Names:[assetName,attached]})})}));
  set(pages,dict({Type:name('Pages'),Kids:[page],Count:1}));
  set(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,400,170],Contents:paint,Resources:dict({})}));
  const bytes=Buffer.from(createPdfFile(objects,root,add(dict({Title:'Harbor sounding survey'})),'2.0'));
  mkdirSync(input,{recursive:true});
  writeFileSync(join(input,filename),bytes);
  writeFileSync(join(input,'associated-file-storage-source.json'),JSON.stringify({
    filename,sha256:hash(bytes),version:'2.0',refs:{associated:attached.objectNumber,main:main.objectNumber,related:secondary.objectNumber},
    standard:'ISO 32000-2 Table 5, Table 43 and §7.11.4.2',
    description:'Document-associated depth survey and related units note. Both use file storage wholly inside the PDF. Their unused inline streams contain a ZIP decoy.',
  },null,2)+'\n');
}

async function verify() {
  const output=resolve(outputArg);
  mkdirSync(output,{recursive:true});
  const manifest=JSON.parse(readFileSync(join(input,'associated-file-storage-source.json'),'utf8'));
  const source=join(input,filename), bytes=readFileSync(source);
  assert.equal(hash(bytes),manifest.sha256);
  const original=parsePdfDocumentModel(bytes);
  assert.equal(original.header.version,manifest.version);
  const associated=original.resolve(ref(manifest.refs.associated));
  assert.equal(associated.entries.RF.entries.UF.kind,'ref');
  assert.deepEqual(original.resolve(ref(manifest.refs.main)).data,alternate);
  assert.deepEqual(original.resolve(ref(manifest.refs.related)).data,alternate);
  const open=(id,raw,extra={})=>engine.open({id,name:filename,bytes:raw,history:[],cursor:0,cleanCursor:0,...extra});
  const get=async(id,description)=>{
    const {attachments}=await engine.project(id,{page:1});
    assert.equal(attachments.length,1);
    const [attachment]=attachments;
    assert.equal(attachment.filename,assetName);
    assert.equal(attachment.association,'Data');
    assert.equal(attachment.associations[0].scope,'document');
    if(description) assert.equal(attachment.description,description);
    assert.equal(attachment.size,data.decoded.length);
    assert.equal(attachment.relatedFiles[0].filename,companionName);
    const main=await engine.asset(id,attachment.resourceId);
    const related=await engine.asset(id,attachment.relatedFiles[0].resourceId);
    assert.equal(main.mimeType,'text/csv');
    assert.deepEqual(main.bytes,data.decoded);
    assert.equal(related.mimeType,'text/plain');
    assert.deepEqual(related.bytes,relatedData.decoded);
    return attachment;
  };
  await open('original',bytes);
  const attachment=await get('original');
  const inlineFile=readPdfFileAttachmentBytes(original,ref(manifest.refs.associated));
  assert.deepEqual(inlineFile.bytes,data.decoded);
  engine.apply('original',{kind:'pdf.updateAttachment',attachmentId:attachment.id,description:updated});
  await get('original',updated);
  assert.equal(engine.undo('original'),true);
  assert.equal(engine.redo('original'),true);
  const saved=Buffer.from(await engine.serialize('original',false));
  const reopened=join(output,'harbor-survey-native-reopened.pdf');
  writeFileSync(reopened,saved);
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  execFileSync(qpdf,['--check',reopened]);
  await open('reopened',saved);
  await get('reopened',updated);
  const again=parsePdfDocumentModel(saved);
  for(const key of ['main','related']) assert.deepEqual(again.resolve(ref(manifest.refs[key])),original.resolve(ref(manifest.refs[key])));
  assert.deepEqual(again.resolve(ref(manifest.refs.associated)).entries.RF,associated.entries.RF);

  const stored=original.resolve(ref(manifest.refs.main));
  mkdirSync(join(output,'relative-path-fixture'),{recursive:true});
  writeFileSync(join(output,'forbidden-file.csv'),Buffer.from('This fixture must not be read through a PDF stream path.\n'));
  for(const [id,file] of [['outside-path','../forbidden-file.csv'],['outside-url',dict({Type:name('Filespec'),FS:name('URL'),F:'https://example.invalid/forbidden.csv'})]]) {
    const invalid=createPdfIncrementalUpdate(original,{objects:[{ref:ref(manifest.refs.main),value:{...stored,
      dict:dict({...stored.dict.entries,F:file}),
    }}]});
    await open(id,invalid,{path:join(output,'relative-path-fixture',filename)});
    await assert.rejects(engine.asset(id,attachment.resourceId),/附件引用已过期/u);
    const current=(await engine.project(id,{page:1})).attachments[0];
    await assert.rejects(engine.asset(id,current.resourceId),/has no embedded data/u);
  }
  const protectedFile=join(output,'harbor-survey-no-copy.pdf');
  const reader='fixture-survey-reader', owner='fixture-survey-owner';
  execFileSync(qpdf,['--encrypt',reader,owner,'256','--extract=n','--',source,protectedFile]);
  const protectedBytes=readFileSync(protectedFile);
  await open('protected',protectedBytes,{password:reader});
  assert.equal((await engine.project('protected',{page:1})).pdfAccess.copy,false);
  await assert.rejects(engine.asset('protected',attachment.resourceId),/权限/u);
  await assert.rejects(engine.asset('protected',attachment.relatedFiles[0].resourceId),/权限/u);
  await open('owner',protectedBytes,{password:owner});
  assert.equal((await engine.project('owner',{page:1})).pdfAccess.copy,true);
  await get('owner');

  const authored=await engine.render('reopened',1,new AbortController().signal);
  writeFileSync(join(output,'cover-echo.png'),authored.bytes);
  const poppler=execFileSync('pdftoppm',['-r','72','-singlefile','-png',reopened]);
  writeFileSync(join(output,'cover-poppler.png'),poppler);
  for(const png of [authored.bytes,poppler]) {
    const image=await loadImage(png);
    const canvas=createCanvas(image.width,image.height), context=canvas.getContext('2d');
    context.drawImage(image,0,0);
    const pixel=[...context.getImageData(Math.round(image.width*.75),Math.round(image.height*.2),1,1).data];
    assert.deepEqual(pixel,[43,74,110,255]);
  }
  const lock=join(tree,'tree-lock.json');
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock:existsSync(lock)?hash(readFileSync(lock)):undefined,fixtures:1,verified:1},
    results:[{status:'verified',source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),pages:1,
      operation:'native-associated-file-description-and-embedded-stream-content',resources:[hash(data.decoded),hash(relatedData.decoded)]}],
  },null,2)+'\n');
  console.log('Associated file and related attachment resources resolve embedded external storage before and after save.');
}

if(mode==='generate') generate();
else await verify();
