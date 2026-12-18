import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const folder=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-collection-folder-presentation');
const output=resolve(process.argv[3]??'dist/test-results/pdf-collection-folder-presentation');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pkg=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load=path=>import(pathToFileURL(join(pkg,path)).href);
const {create:pdfFormat}=await load('format.js');
const {parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const {decodePdfTextString}=await load('engine/pdfRuntime/syntax/pdfTextString.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const format=pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const fixture=join(folder,'pdf20-collection-folder-presentation.pdf');
const outputFile=join(output,'pdf20-collection-folder-presentation-reopened.pdf');
const original=readFileSync(fixture);
const open=(id,bytes)=>format.open({id,name:id+'.pdf',bytes,history:[],cursor:0,cleanCursor:0});
const folders=projection=>projection.catalogResources.collection.folders;
const fields=entry=>Object.fromEntries(entry.collectionFields.map(field=>[field.key,field.value]));
const pixel=async(bytes,x=4,y=4)=>{
  const image=await loadImage(bytes);
  const canvas=createCanvas(image.width,image.height);
  const ctx=canvas.getContext('2d');
  ctx.drawImage(image,0,0);
  return [...ctx.getImageData(x,y,1,1).data];
};
mkdirSync(output,{recursive:true});
await open('first',original);
const before=await format.project('first',{page:1});
assert.equal(before.catalogResources.collection.navigator.selected,'Tree');
assert.deepEqual(folders(before).map(({id,parentId,name})=>[id,parentId,name]),
  [[0,undefined,'Harbor survey'],[1,0,'Near channel'],[2,0,'Far channel']]);
const [,near,far]=folders(before);
assert.deepEqual(fields(near),{Team:'Crew one',Reading:7});
assert.deepEqual(fields(far),{Team:'Crew two',Reading:12});
const file=before.attachments[0];
assert.equal(file.filename,'soundings.csv');
assert.equal(file.collectionFolderId,near.id);
assert.equal(file.associations,undefined);
const sourceThumb=(await format.asset('first',near.thumbnailResourceId)).bytes;
assert.deepEqual(await pixel(sourceThumb),[12,110,95,255]);
assert.deepEqual(await pixel(sourceThumb,28,4),[205,146,47,255]);
for(const resource of [far.thumbnailResourceId,file.thumbnailResourceId]) {
  assert.deepEqual((await format.asset('first',resource)).bytes,sourceThumb);
}
assert.equal((await format.asset('first',file.resourceId)).bytes.toString(),'channel,depth\n1,7\n');

const values=(key,value)=>({kind:'pdf.setCollectionFolderValues',folderId:near.id,values:[{key,value}]});
assert.throws(()=>format.apply('first',values('Private','hidden change')),/不可编辑/u);
assert.throws(()=>format.apply('first',{...values('Team','No folder'),folderId:99}),/有效的 PDF 集合文件夹/u);
format.apply('first',values('Team','近岸小组'));
format.apply('first',values('Reading',11));
const created=createCanvas(20,10);
const ink=created.getContext('2d');
ink.fillStyle='#d73b77';
ink.fillRect(0,0,20,10);
const replacement=created.toBuffer('image/png').toString('base64');
format.apply('first',{kind:'pdf.setCollectionFolderThumbnail',folderId:near.id,dataBase64:replacement});
format.apply('first',{kind:'pdf.setAttachmentThumbnail',attachmentId:file.id,dataBase64:null});
assert.equal(format.undo('first'),true);
assert.deepEqual((await format.asset('first',file.thumbnailResourceId)).bytes,sourceThumb);
assert.equal(format.redo('first'),true);
const saved=Buffer.from(await format.serialize('first',false));
assert.deepEqual(saved.subarray(0,original.length),original);
writeFileSync(outputFile,saved);

await open('saved',saved);
const after=await format.project('saved',{page:1});
const [,savedNear,savedFar]=folders(after);
assert.deepEqual(fields(savedNear),{Team:'近岸小组',Reading:11});
assert.deepEqual(fields(savedFar),fields(far));
const newThumb=(await format.asset('saved',savedNear.thumbnailResourceId)).bytes;
assert.deepEqual(await pixel(newThumb),[215,59,119,255]);
assert.deepEqual((await format.asset('saved',savedFar.thumbnailResourceId)).bytes,sourceThumb);
assert.equal(after.attachments[0].thumbnailResourceId,undefined);
assert.equal(await format.asset('saved',file.thumbnailResourceId),undefined);
await assert.rejects(async()=>format.asset('saved',file.resourceId),/附件引用已过期/u);
const reopenedFile=after.attachments.find(item=>item.filename===file.filename);
assert.ok(reopenedFile && reopenedFile.resourceId!==file.resourceId);
assert.equal((await format.asset('saved',reopenedFile.resourceId)).bytes.toString(),'channel,depth\n1,7\n');
const model=parsePdfDocumentModel(saved);
assert.equal(model.header.version,'2.0');
const collection=model.resolve(model.catalog.entries.Collection);
const root=model.resolve(collection.entries.Folders);
const left=model.resolve(root.entries.Child);
const right=model.resolve(left.entries.Next);
assert.equal(left.entries.Parent.objectNumber,collection.entries.Folders.objectNumber);
assert.equal(right.entries.Parent.objectNumber,collection.entries.Folders.objectNumber);
assert.equal(left.entries.CI.kind,'dict');
assert.equal(decodePdfTextString(left.entries.CI.entries.Team),'近岸小组');
assert.equal(decodePdfTextString(left.entries.CI.entries.Private),'ignored');
assert.equal(left.entries.Thumb.kind,'ref');
assert.notEqual(left.entries.Thumb.objectNumber,right.entries.Thumb.objectNumber);

const png=file=>execFileSync('pdftoppm',['-r','72','-singlefile','-png',file],{stdio:['ignore','pipe','pipe']});
const rendered=png(fixture);
assert.deepEqual(png(outputFile),rendered);
assert.ok((await pixel(rendered,40,60)).every((value,index)=>Math.abs(value-[13,110,94,255][index])<=2));
if (process.env.MOKREW_PIKEPDF_PYTHON) {
  execFileSync(process.env.MOKREW_PIKEPDF_PYTHON,['-c',`
import pikepdf, sys
source, edited=sys.argv[1:]
with pikepdf.open(source) as original,pikepdf.open(edited) as reopened:
 initial=original.Root.Collection.Folders.Child
 left=reopened.Root.Collection.Folders.Child
 right=left.Next
 file=reopened.Root.Names.EmbeddedFiles.Names[1]
 assert left.Thumb.is_indirect and right.Thumb.is_indirect
 assert not left.CI.is_indirect and str(left.CI.Team)=="近岸小组"
 assert str(left.CI.Private)=="ignored" and int(left.CI.Reading)==11
 assert str(right.CI.Team)=="Crew two"
 assert file.get('/Thumb') is None
 assert pikepdf.PdfImage(initial.Thumb).as_pil_image().getpixel((4,4))==(12,110,95)
 assert pikepdf.PdfImage(left.Thumb).as_pil_image().getpixel((4,4))==(215,59,119)
 assert pikepdf.PdfImage(right.Thumb).as_pil_image().getpixel((4,4))==(12,110,95)
 `,fixture,outputFile],{stdio:['ignore','pipe','pipe']});
}
writeFileSync(join(output,'folder-thumbnail-original.png'),sourceThumb);
writeFileSync(join(output,'folder-thumbnail-reopened.png'),newThumb);
const report={status:'verified',source:fixture,sourceSha256:sha(original),reopened:outputFile,reopenedSha256:sha(saved),
  version:'2.0',pages:1,renderers:['mokrew folder and attachment thumbnails','Poppler page',...(process.env.MOKREW_PIKEPDF_PYTHON?['pikepdf folder thumbnail and metadata']:[])],
  edit:'native collection folder fields and thumbnail replacement, ordinary file specification thumbnail removal'};
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock:sha(readFileSync(join(tree,'tree-lock.json'))),
  files:1,verified:1},results:[report]},null,2)+'\n');
console.log('CollectionFolder CI/Thumb and FileSpecification Thumb verified by native edit, saved reopen, and independent rendering.');
