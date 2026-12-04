import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const folder=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-associated-file-presentation');
const output=resolve(process.argv[3]??'dist/test-results/pdf-associated-file-presentation');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const pkg=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load=path=>import(pathToFileURL(join(pkg,path)).href);
const {create:pdfFormat}=await load('format.js');
const {parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const {createPdfDocumentAst,applyPdfDocumentAstMutation,serializePdfDocumentAst}=await load('engine/pdfRuntime/document/pdfDocumentAst.js');
const {collectPdfAttachmentContexts}=await load('engine/pdfRuntime/document/pdfAttachmentStructure.js');
const {decodePdfTextString}=await load('engine/pdfRuntime/syntax/pdfTextString.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const format=pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const fixture=join(folder,'pdf20-associated-file-presentation.pdf');
const outputFile=join(output,'pdf20-associated-file-presentation-reopened.pdf');
const original=readFileSync(fixture);
const open=(id,bytes)=>format.open({id,name:id+'.pdf',bytes,history:[],cursor:0,cleanCursor:0});
const attachment=(projection,index)=>projection.attachments[index];
const fields=attachment=>Object.fromEntries(attachment.collectionFields.map(field=>[field.key,field]));
const setThumbnail=(id,dataBase64)=>({kind:'pdf.setAttachmentThumbnail',attachmentId:id,dataBase64});
const setValues=(id,entries)=>({kind:'pdf.setAttachmentCollectionValues',attachmentId:id,
  values:Object.entries(entries).map(([key,value])=>({key,value}))});
const canvasPixel=async(bytes,x,y)=>{
  const image=await loadImage(bytes);
  const canvas=createCanvas(image.width,image.height);
  const ctx=canvas.getContext('2d');ctx.drawImage(image,0,0);
  return {width:image.width,height:image.height,color:Array.from(ctx.getImageData(x,y,1,1).data)};
};
mkdirSync(output,{recursive:true});
await open('before',original);
const originalProjection=await format.project('before',{page:1});
const a=attachment(originalProjection,0);
const b=attachment(originalProjection,1);
assert.equal(a.association,'Data');
assert.equal(a.contentType,'text/csv');
assert.equal(a.filename,'berth-a.csv');
assert.deepEqual(Object.keys(fields(a)),['Station','Priority','Inspected','Serial','Lot']);
assert.deepEqual(Object.values(fields(a)).map(field=>field.value),['South berth',6,'D:20251006','Station 17','4']);
assert.equal(fields(a).Lot.prefix,'B-');
assert.equal(fields(a).Serial.editable,false);
const oldPicture=await format.asset('before',a.thumbnailResourceId);
assert.equal(oldPicture.mimeType,'image/png');
assert.deepEqual(await canvasPixel(oldPicture.bytes,4,4),{width:40,height:24,color:[33,71,121,255]});
assert.deepEqual(await canvasPixel(oldPicture.bytes,32,4),{width:40,height:24,color:[238,165,61,255]});
assert.equal(sha(oldPicture.bytes),sha((await format.asset('before',b.thumbnailResourceId)).bytes));
assert.equal((await format.asset('before',a.resourceId)).bytes.toString(),'station,reading\nA,6\n');

assert.throws(()=>format.apply('before',setValues(a.id,{Serial:'read-only'})),/不可编辑/u);
assert.throws(()=>format.apply('before',setValues(a.id,{Priority:'9'})),/有限的数字/u);
assert.throws(()=>format.apply('before',setValues(a.id,{Inspected:'2026-02-30'})),/集合日期无效/u);
assert.throws(()=>format.apply('before',setThumbnail('unknown','AQ==')),/没有可编辑/u);
assert.throws(()=>format.apply('before',setThumbnail(a.id,'AQ==')),/有效的 PNG/u);
format.apply('before',setValues(a.id,{Station:'北码头',Priority:9.25,Inspected:'2026-02-05',Lot:'8'}));
const replacement=createCanvas(18,12);
const ink=replacement.getContext('2d');
ink.fillStyle='#298561'; ink.fillRect(0,0,9,12);
ink.fillStyle='rgba(119,33,79,.5)'; ink.fillRect(9,0,9,12);
format.apply('before',setThumbnail(a.id,replacement.toBuffer('image/png').toString('base64')));
assert.equal(format.undo('before'),true);
assert.equal(sha((await format.asset('before',a.thumbnailResourceId)).bytes),sha(oldPicture.bytes));
assert.equal(format.redo('before'),true);
const saved=Buffer.from(await format.serialize('before',false));
assert.deepEqual(saved.subarray(0,original.length),original);
writeFileSync(outputFile,saved);

await open('saved',saved);
const after=await format.project('saved',{page:1});
const edited=attachment(after,0);
const unchanged=attachment(after,1);
assert.deepEqual(Object.values(fields(edited)).map(field=>field.value),['北码头',9.25,'D:20260205','Station 17','8']);
assert.equal(fields(edited).Lot.prefix,'B-');
assert.deepEqual(fields(unchanged),fields(b));
const newPicture=await format.asset('saved',edited.thumbnailResourceId);
assert.deepEqual(await canvasPixel(newPicture.bytes,4,4),{width:18,height:12,color:[41,133,97,255]});
const alpha=await canvasPixel(newPicture.bytes,14,4);
assert.ok(alpha.color.every((value,index)=>Math.abs(value-[187,144,167,255][index])<=2));
assert.deepEqual((await format.asset('saved',unchanged.thumbnailResourceId)).bytes,oldPicture.bytes);
assert.equal((await format.asset('saved',edited.resourceId)).bytes.toString(),'station,reading\nA,6\n');
const model=parsePdfDocumentModel(saved);
const contexts=collectPdfAttachmentContexts(model);
assert.equal(model.header.version,'2.0');
assert.equal(model.catalog.entries.AF[0].objectNumber,5);
const fileSpec=contexts[0].fileSpec.entries;
assert.equal(fileSpec.CI.kind,'ref');
assert.equal(fileSpec.Thumb.kind,'ref');
assert.notEqual(fileSpec.CI.objectNumber,contexts[1].fileSpec.entries.CI.objectNumber);
assert.notEqual(fileSpec.Thumb.objectNumber,contexts[1].fileSpec.entries.Thumb.objectNumber);
assert.equal(decodePdfTextString(model.resolve(fileSpec.CI).entries.Station),'北码头');
assert.equal(model.resolve(fileSpec.Thumb).dict.entries.Width,18);
assert.equal(model.resolve(fileSpec.Thumb).dict.entries.SMask,undefined);
format.apply('saved',setThumbnail(edited.id,null));
assert.equal(attachment(await format.project('saved',{page:1}),0).thumbnailResourceId,undefined);
assert.equal(await format.asset('saved',edited.thumbnailResourceId),undefined);

// An external data reference is outside the embedded thumbnail provider's scope.
const src=model.resolve(fileSpec.Thumb);
const unsafe=serializePdfDocumentAst(applyPdfDocumentAstMutation(createPdfDocumentAst(model),{
  objects:[{ref:fileSpec.Thumb,value:{...src,dict:{kind:'dict',entries:{...src.dict.entries,F:'external.png'}}}}],
}));
await open('external',unsafe);
assert.equal(attachment(await format.project('external',{page:1}),0).thumbnailResourceId,undefined);
assert.equal(await format.asset('external',edited.thumbnailResourceId),undefined);

const png=file=>execFileSync('pdftoppm',['-r','72','-singlefile','-png',file],{stdio:['ignore','pipe','pipe']});
const beforePage=png(fixture);
assert.deepEqual(png(outputFile),beforePage);
assert.deepEqual((await canvasPixel(beforePage,40,60)).color,[33,71,120,255]);
if (process.env.MOKREW_PIKEPDF_PYTHON) {
  execFileSync(process.env.MOKREW_PIKEPDF_PYTHON,['-c',`
import pikepdf, sys
source, edited=sys.argv[1:]
with pikepdf.open(source) as original,pikepdf.open(edited) as reopened:
 a,b=reopened.Root.AF
 assert a.CI.is_indirect and a.Thumb.is_indirect
 assert str(a.CI.Station)=="北码头" and float(a.CI.Priority)==9.25
 assert str(a.CI.Inspected)=="D:20260205"
 assert str(a.CI.Lot.P)=="B-" and str(a.CI.Lot.D)=="8"
 assert a.EF.F.read_bytes()==original.Root.AF[0].EF.F.read_bytes()
 assert pikepdf.PdfImage(a.Thumb).as_pil_image().getpixel((4,4))==(41,133,97)
 assert pikepdf.PdfImage(b.Thumb).as_pil_image().getpixel((4,4))==(33,71,121)
 `,fixture,outputFile],{stdio:['ignore','pipe','pipe']});
}
writeFileSync(join(output,'original-thumbnail.png'),oldPicture.bytes);
writeFileSync(join(output,'reopened-thumbnail.png'),newPicture.bytes);
const report={status:'verified',source:fixture,sourceSha256:sha(original),reopened:outputFile,reopenedSha256:sha(saved),
  version:'2.0',pages:1,renderers:['mokrew authored thumbnail','Poppler page',...(process.env.MOKREW_PIKEPDF_PYTHON?['pikepdf thumbnail and metadata']:[])],
  edit:'native schema-typed collection fields and embedded thumbnail replacement'};
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock:sha(readFileSync(join(tree,'tree-lock.json'))),
  files:1,verified:1},results:[report]},null,2)+'\n');
console.log('Associated File CI and Thumb verified through native editing, saved reopen, and independent rendering.');
