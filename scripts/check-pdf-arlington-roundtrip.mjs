import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [outputArgument, ...inputs] = process.argv.slice(2);
if (!outputArgument || !inputs.length) {
  throw new Error('Usage: node check-pdf-arlington-roundtrip.mjs OUTPUT_DIRECTORY PDF_OR_DIRECTORY ...');
}
const output = resolve(outputArgument);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load = (root, path) => import(pathToFileURL(join(root, path)).href);
const { createPdf2DocumentSession } = await load(runtime, 'editing/pdfDocumentSession.js');
const { parsePdfDocumentModel } = await load(runtime, 'document/pdfDocumentModel.js');
const { inspectPdfLinearization } = await load(runtime, 'document/pdfLinearization.js');
const { createPdfPreviewDocumentSource } = await load(runtime, 'pdfEngine.js');
const readOnlyWitness = process.env.MOKREW_PDF_READONLY_WITNESS === '1';
const pdfFormat = readOnlyWitness
  ? (await load(join(runtime, '../..'), 'format.js')).create({
      context: async () => ({createCanvas, DOMMatrix, Image}),
    }, {existsSync, readFileSync}, {})
  : undefined;

const { isPdfRef, objectKey } = await load(runtime, 'syntax/pdfValues.js');
const { renderPdfPageToCanvas } = await load(join(tree, 'node_modules/@mokrew/document/dist/canvas'), 'pdfCanvasDevice.js');
const environmentBonds = { requireById: id => ({
  'mokrew.trait.environment.filesystem': { existsSync, readFileSync },
  'mokrew.trait.environment.module': { createRequire },
}[id]) };
const browserRuntime = { window:{Image,DOMException,DOMMatrix}, document:{createElement:()=>createCanvas(1,1)} };
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const filenameLock = join(tree, 'tree-lock.sha256');
const treeLock = existsSync(filenameLock) ? readFileSync(filenameLock, 'utf8').trim() : undefined;
const sheetSize = 900;

function* pdfFiles(path) {
  if (!statSync(path).isDirectory()) {
    if (/\.pdf$/iu.test(path)) yield path;
    return;
  }
  for (const child of readdirSync(path, { withFileTypes:true }).sort((a,b) => a.name.localeCompare(b.name))) {
    if (child.isDirectory() || child.isFile() && /\.pdf$/iu.test(child.name)) yield* pdfFiles(join(path, child.name));
  }
}

function painted(canvas) {
  const width = canvas.width, height = canvas.height;
  const rgba = canvas.getContext('2d').getImageData(0, 0, width, height).data;
  let pixels = 0;
  for (let index=0; index<rgba.length; index+=4) {
    if (rgba[index+3] > 16 && Math.min(rgba[index],rgba[index+1],rgba[index+2]) < 242) pixels++;
  }
  return pixels;
}

async function pdfPages(file, bytes, count) {
  const source = createPdfPreviewDocumentSource(file, bytes, { environmentBonds });
  const pages = [];
  const sharedImageCache = new Map();
  for (let index=0; index<count; index++) {
    const preview = await source.createPreviewSnapshot(id=>id, {pageOffset:index,pageLimit:1});
    const page = preview.pages[0];
    assert.equal(page?.pageNumber,index+1);
    assert.ok(Number.isFinite(page.width) && page.width>0 && Number.isFinite(page.height) && page.height>0);
    for (const asset of page.images) if (!sharedImageCache.has(asset.resourceId)) {
      const {buffer} = await source.readImageResourceBuffer(asset.resourceId);
      sharedImageCache.set(asset.resourceId,await loadImage(buffer));
    }
    const canvas = createCanvas(1,1);
    const scale = Math.min(1,sheetSize/Math.max(page.width,page.height));
    await renderPdfPageToCanvas({canvas,page,renderResources:preview.renderResources,scale,browserRuntime,sharedImageCache});
    pages.push({page:index+1, width:canvas.width, height:canvas.height,
      sha256:digest(canvas.toBuffer('image/png')), painted:painted(canvas)});
  }
  return pages;
}

async function referencePages(file, count) {
  const pages = [];
  for (let index=1; index<=count; index++) {
    const bytes = execFileSync('pdftoppm', ['-cropbox','-scale-to',String(sheetSize),'-f',String(index),'-l',String(index),'-singlefile','-png',file],
      {maxBuffer:32*1024*1024,timeout:12000,stdio:['ignore','pipe','pipe']});
    const image = await loadImage(bytes);
    const canvas = createCanvas(image.width,image.height);
    canvas.getContext('2d').drawImage(image,0,0);
    pages.push({page:index,width:image.width,height:image.height,sha256:digest(bytes),painted:painted(canvas)});
  }
  return pages;
}

function compareHybridTrailers(before, after) {
  const witnesses=[];
  for (const section of before.xref.sections) {
    const streamOffset=section.trailer.entries.XRefStm;
    if (section.kind!=='table' || !Number.isSafeInteger(streamOffset)) continue;
    const stream=before.xref.sections.find(item=>item.kind==='stream' && item.startOffset===streamOffset
      && item.source.kind==='hybrid-reference' && item.source.tableOffset===section.startOffset);
    if (!stream) continue;
    const revision=after.xref.revisions.find(item=>item.startOffset===section.startOffset);
    const sameTable=revision?.sections.find(item=>item.startOffset===section.startOffset);
    const sameStream=revision?.sections.find(item=>item.startOffset===streamOffset);
    assert.deepEqual(sameTable?.trailer,section.trailer,'native save keeps the reachable historic hybrid trailer');
    assert.deepEqual(sameStream?.entries,stream.entries,'native save keeps its active xref stream records');
    if (section.startOffset===before.xref.revisions[0]?.startOffset) {
      const next=after.xref.revisions.find(item=>item.previousOffset===section.startOffset);
      assert.ok(next,'the new native revision points to the original hybrid table');
      witnesses.push({path:'trailer/XRefStm',offset:section.startOffset,streamOffset,newRevision:next.startOffset});
    }
  }
  return witnesses;
}

function compareGraph(before, after, modDate) {
  const info=before.trailer.entries.Info;
  const excluded=isPdfRef(info) ? objectKey(info.objectNumber, info.generationNumber) : undefined;
  const retired=[];
  const linearization=inspectPdfLinearization(before);
  if (linearization?.status==='valid' && !inspectPdfLinearization(after)) {
    const hintOffsets=new Set(linearization.hints.streams.map(stream=>stream.offset));
    for (const [key,source] of before.objectSources) {
      if (key!==linearization.parameterRef.replace(':',' ') && !hintOffsets.has(source.offset)) continue;
      const free=objectKey(source.objectNumber,Math.min(source.generationNumber+1,65535));
      assert.equal(after.xref.entries.get(free)?.kind,'free','retire obsolete linearization objects explicitly');
      assert.equal(after.objects.has(key),false);
      assert.equal(before.objectReferences.incoming.has(key),false,'retired hint must be unreferenced');
      retired.push(key);
    }
    assert.equal(retired.length,1+hintOffsets.size);
  }
  let preserved=0;
  for (const [key, object] of before.objects) {
    if (key===excluded || retired.includes(key)) continue;
    assert.deepEqual(after.objects.get(key)?.value,object.value,'original native object '+key);
    preserved++;
  }
  const oldInfo=before.resolve(info);
  const savedInfo=after.resolve(after.trailer.entries.Info);
  assert.deepEqual(savedInfo?.entries,{...oldInfo?.entries,ModDate:modDate},'only the requested native metadata value changed');
  assert.equal(after.header.version,before.header.version);
  assert.deepEqual(after.catalog.entries.Version,before.catalog.entries.Version);
  assert.deepEqual(after.catalog.entries.Extensions,before.catalog.entries.Extensions);
  assert.deepEqual(after.getPages().map(page=>page.pageRef),before.getPages().map(page=>page.pageRef));
  return {preserved,retired,hybridTrailers:compareHybridTrailers(before,after)};
}

async function verify(file) {
  const original=readFileSync(file);
  const sourceHash=digest(original);
  const result={source:file,sourceSha256:sourceHash};
  if (basename(file)==='comparison-45-cal-poly-cerebellum-10-pdfvt1.pdf') {
    return {...result,status:'unverified',phase:'license',reason:'The published Cal Poly PDF/VT suite requires unchanged samples.'};
  }
  let phase='parse-source';
  try {
    const model=parsePdfDocumentModel(original);
    const pages=model.getPages();
    result.pages=pages.length;
    assert.ok(pages.length>0,'at least one page is required for an actual render witness');
    phase='render-source';
    const nativeBefore=await pdfPages(file,original,pages.length);
    const referenceBefore=await referencePages(file,pages.length);
    result.sourceRender={echo:nativeBefore,poppler:referenceBefore};
    const isolated=join(output,'native',sourceHash);
    mkdirSync(isolated,{recursive:true});
    let saved;
    const firstDate='D:20261203000000Z';
    const date=model.resolve(model.trailer.entries.Info)?.entries.ModDate===firstDate ? 'D:20261203000001Z' : firstDate;
    if (pdfFormat) {
      phase='read-only-save';
      await pdfFormat.open({id:sourceHash,name:basename(file), bytes:original, history:[],cursor:0,cleanCursor:0});
      try {
        saved=Buffer.from(await pdfFormat.serialize(sourceHash,true));
        assert.deepEqual(saved,original,'read-only checkpoints preserve every source byte');
        result.saveBehavior='read-only-byte-preservation';
      } finally { await pdfFormat.close(sourceHash); }
    } else {
      phase='edit-and-save';
      const pending=createPdf2DocumentSession(file,original,{environmentBonds});
      try {
        assert.equal(pending.apply({kind:'pdf.setMetadata',values:{ModDate:date}}).changed,true);
        saved=Buffer.from(pending.save());
      } finally { pending.close(); }
      assert.ok(saved.length>original.length,'the native edit wrote an incremental revision');
      assert.deepEqual(saved.subarray(0,original.length),original);
    }
    const destination=join(isolated,basename(file).replace(/\.pdf$/iu,'-reopened.pdf'));
    writeFileSync(destination,saved);
    result.reopened=destination;
    result.reopenedSha256=digest(saved);
    phase='reopen-and-compare-graph';
    const next=parsePdfDocumentModel(saved);
    const graph=pdfFormat ? {preserved:next.objects.size,retired:[],hybridTrailers:[]} : compareGraph(model,next,date);
    result.preservedOriginalObjects=graph.preserved;
    result.retiredObjects=graph.retired;
    if (graph.hybridTrailers.length) result.reachableHybridTrailers=graph.hybridTrailers;
    result.linearization={before:inspectPdfLinearization(model)?.status,after:inspectPdfLinearization(next)?.status};
    phase='render-reopened';
    const nativeAfter=await pdfPages(destination,saved,pages.length);
    const referenceAfter=await referencePages(destination,pages.length);
    assert.deepEqual(nativeAfter,nativeBefore,'mokrew renders every reopened page consistently');
    assert.deepEqual(referenceAfter,referenceBefore,'Poppler renders every reopened page consistently');
    phase='compare-reference-paint';
    for (let index=0; index<pages.length; index++) {
      const native=nativeAfter[index], reference=referenceAfter[index];
      if (Math.min(native.painted,reference.painted)<8 && Math.max(native.painted,reference.painted)>80) {
        throw new Error('Only one renderer paints visible material on page '+(index+1));
      }
    }
    assert.deepEqual(readFileSync(file),original,'leave the test1 original byte-identical');
    result.status='verified';
  } catch (error) {
    result.status='unverified';
    result.phase=phase;
    result.reason=error instanceof Error ? error.message.slice(0,400) : String(error);
  }
  return result;
}

mkdirSync(output,{recursive:true});
const files=[...new Set(inputs.flatMap(path=>[...pdfFiles(resolve(path))]))];
const results=[];
for (const [index,file] of files.entries()) {
  const result=await verify(file);
  results.push(result);
  console.log(index+1+'/'+files.length,result.status,basename(file),result.phase ?? '');
}
await pdfFormat?.release();
const summary={treeLock, files:files.length, verified:results.filter(item=>item.status==='verified').length,
  unverified:results.filter(item=>item.status!=='verified').length};
writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary,results},null,2)+'\n');
console.log(JSON.stringify(summary));
