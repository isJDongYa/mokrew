import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [fixtureArgument,outputArgument]=process.argv.slice(2);
const fixtures=resolve(fixtureArgument);
const output=resolve(outputArgument);
const runtime=resolve(process.env.MOKREW_PDF_RUNTIME);
const load=path=>import(pathToFileURL(join(runtime,path)).href);
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {pdfDocumentPartIndex}=await load('document/pdfDocumentPartStructure.js');
const {createPdfPreviewDocumentSource,readPdfDocumentBuffer}=await load('pdfEngine.js');
const {renderPdfPageToCanvas}=await load('../../../../document/dist/canvas/pdfCanvasDevice.js');
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
}[id])};
const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const records=JSON.parse(readFileSync(join(fixtures,'fixture-source.json'),'utf8')).books;
const reports=[];

function verifyStructure(model,book) {
  const entries=ref=>model.resolve(ref).entries;
  const parts=pdfDocumentPartIndex(model).snapshot;
  const root=entries(model.catalog.entries.DPartRoot);
  const job=entries(root.DPartRootNode);
  const rootMetadata=entries(entries(job.DPM).CIP4_Root);
  const conformance=entries(rootMetadata.CIP4_Metadata);
  const summary=entries(rootMetadata.CIP4_IntentSummary);
  const record=entries(job.DParts[0][0]);
  const recipientMetadata=entries(entries(record.DPM).CIP4_Root);
  const recipient=entries(recipientMetadata.CIP4_Recipient);
  assert.deepEqual(parts.issues,[]);
  assert.equal(parts.recordLevel,1);
  assert.ok(parts.pageLinks.length===book.pageTitles.length && parts.pageLinks.every(page=>page.verified));
  assert.deepEqual(parts.nodes[0].pageCoverage,{first:1,last:book.pageTitles.length,count:book.pageTitles.length,contiguous:true});
  assert.equal(parts.nodes[1].depth,parts.recordLevel);
  assert.deepEqual(conformance.CIP4_Conformance,['CIP4_IntentBase_2.0']);
  assert.equal(parts.nodes[0].metadata.CIP4_Root.CIP4_Metadata.CIP4_Creator,conformance.CIP4_Creator);
  assert.equal(parts.nodes[1].metadata.CIP4_Root.CIP4_Recipient.CIP4_ExternalID,book.recipient);
  assert.equal(recipient.CIP4_ExternalID.value,book.recipient);
  assert.equal(entries(recipientMetadata.CIP4_Production).CIP4_CopyCount,book.copies);
  function verifySharedIntents(ref) {
    const intent=entries(ref);
    for (const [key,value] of Object.entries(intent)) {
      if (value?.kind==='ref') assert.ok(summary[key]?.some(member=>member.objectNumber===value.objectNumber),key);
    }
    return intent;
  }
  const recipientIntent=verifySharedIntents(recipientMetadata.CIP4_Intent);
  assert.equal(recipientIntent.CIP4_ProductType.value,book.product);
  if (book.assembly) {
    const assembling=entries(recipientIntent.CIP4_AssemblingIntent);
    const [container,child]=record.DParts[0];
    const item=entries(assembling['CIP4_'+book.assembly][0]);
    assert.equal(assembling.Type.value,'CIP4_AssemblingIntent');
    assert.deepEqual(assembling.CIP4_Container,container);
    assert.equal(item.Type.value,'CIP4_'+book.assembly);
    assert.deepEqual(item.CIP4_Child,child);
    assert.equal(Object.keys(assembling).length,3);
    assert.ok(parts.nodes[2].metadata.CIP4_Root.CIP4_ExternalID.endsWith('-container-static'));
  }
  for (const [index,group] of book.groups.entries()) {
    const node=parts.nodes[index+2];
    assert.deepEqual([node.pageStart,node.pageEnd],[group.from,group.to]);
    const leaf=entries(record.DParts[0][index]);
    const intent=verifySharedIntents(entries(entries(leaf.DPM).CIP4_Root).CIP4_Intent);
    assert.equal(entries(intent.CIP4_MediaIntent).CIP4_Weight,group.weight);
    assert.deepEqual(entries(intent.CIP4_LayoutIntent).CIP4_FinishedDimensions.slice(0,2),group.dimensions ?? [420,595]);
  }
  return parts;
}

async function pageRasters(file,bytes,pageNumber,dimensions) {
  const source=createPdfPreviewDocumentSource(file,bytes,{environmentBonds});
  const snapshot=await source.createPreviewSnapshot(()=>'',{pageOffset:pageNumber-1,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:snapshot.pages[0],scale:1,renderResources:snapshot.renderResources,browserRuntime});
  const poppler=execFileSync('pdftoppm',['-r','72','-f',String(pageNumber),'-l',String(pageNumber),'-singlefile','-png',file]);
  const image=await loadImage(poppler);
  for (const raster of [canvas,createCanvas(image.width,image.height)]) {
    if (raster!==canvas) raster.getContext('2d').drawImage(image,0,0);
    assert.deepEqual([raster.width,raster.height],dimensions);
    const context=raster.getContext('2d');
    const x=source=>Math.floor(source*raster.width/420);
    const y=source=>Math.floor(source*raster.height/595);
    assert.ok([...context.getImageData(x(10),y(14),1,1).data].slice(0,3).every(channel=>channel<150));
    const content=context.getImageData(x(18),y(228),x(384),y(248)).data;
    let occupied=0;
    for (let i=0;i<content.length;i+=4) if (content[i]<160 && content[i+1]<160 && content[i+2]<160) occupied++;
    assert.ok(occupied>Math.max(10,x(20)*y(5)),'page body text paints visible glyphs');
  }
  return {native:canvas.toBuffer('image/png'),poppler};
}

mkdirSync(output,{recursive:true});
for (const book of records) {
  const original=join(fixtures,book.filename);
  const bytes=readFileSync(original);
  assert.equal(digest(bytes),book.sha256);
  const before=await readPdfDocumentBuffer(original,bytes,{environmentBonds});
  assert.equal(before.version,book.version);
  assert.equal(before.pages.length,book.pageTitles.length);
  const session=createPdf2DocumentSession(original,bytes);
  const expected=verifyStructure(session.model,book);
  const oldInfo=session.model.trailer.entries.Info;
  const title=book.title+' - verified copy';
  session.apply({kind:'pdf.setMetadata',values:{Title:title}});
  const saved=Buffer.from(session.save());
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const target=join(output,book.filename);
  writeFileSync(target,saved);
  const reopened=createPdf2DocumentSession(target,saved);
  assert.equal(reopened.model.resolve(reopened.model.trailer.entries.Info).entries.Title,title);
  assert.equal(reopened.model.trailer.entries.Info.objectNumber,oldInfo.objectNumber);
  assert.deepEqual(verifyStructure(reopened.model,book),expected);
  const after=await readPdfDocumentBuffer(target,saved,{environmentBonds});
  const pages=[];
  for (const [index,pageTitle] of book.pageTitles.entries()) {
    assert.ok(before.pages[index].textItems.some(item=>item.text===pageTitle),pageTitle);
    assert.deepEqual(after.pages[index].renderOps,before.pages[index].renderOps);
    const group=book.groups.find(item=>item.from<=index+1 && item.to>=index+1);
    const dimensions=group.dimensions ?? [420,595];
    const originalPaint=await pageRasters(original,bytes,index+1,dimensions);
    const savedPaint=await pageRasters(target,saved,index+1,dimensions);
    assert.deepEqual(savedPaint,originalPaint);
    writeFileSync(join(output,`${book.filename}.${index+1}.native.png`),savedPaint.native);
    writeFileSync(join(output,`${book.filename}.${index+1}.poppler.png`),savedPaint.poppler);
    pages.push({page:index+1,title:pageTitle,nativeSha256:digest(savedPaint.native),popplerSha256:digest(savedPaint.poppler)});
  }
  reports.push({filename:book.filename,sourceSha256:book.sha256,savedSha256:digest(saved),pages,
    recordLevel:expected.recordLevel,verifiedPageLinks:expected.pageLinks.length,copyCount:book.copies});
}
writeFileSync(join(output,'render-and-reopen.json'),JSON.stringify(reports,null,2)+'\n');
console.log(`Verified ${reports.length} print products and ${reports.reduce((sum,report)=>sum+report.pages.length,0)} rendered pages.`);
