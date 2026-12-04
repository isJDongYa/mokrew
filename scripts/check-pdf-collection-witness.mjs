import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image } from '@napi-rs/canvas';

const dateMode = process.argv[4];
const filename = dateMode ? 'portfolio-collection-dates.pdf' : 'portfolio-collection-views.pdf';
assert.ok(dateMode === undefined || dateMode === 'generate-dates' || dateMode === 'verify-dates');
const fixture = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-authored');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-collection-witness');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = resolve(process.env.MOKREW_PDF_RUNTIME ?? join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime'));
const qpdf = process.env.MOKREW_QPDF ?? join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const open = (base, path) => import(pathToFileURL(join(base,path)).href);
const { createPdf2DocumentSession } = await open(runtime,'editing/pdfDocumentSession.js');
const { createPdfIncrementalUpdate } = await open(runtime,'document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await open(runtime,'document/pdfDocumentModel.js');
const { createPdfPreviewDocumentSource, readPdfDocumentBuffer, readPdfDocumentModel } = await open(runtime,'pdfEngine.js');
const { decodePdfTextString } = await open(runtime,'syntax/pdfTextString.js');
const { renderPdfPageToCanvas } = await open(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const environmentBonds = { requireById:id => ({
  'mokrew.trait.environment.filesystem':{ existsSync,readFileSync },
  'mokrew.trait.environment.module':{ createRequire },
}[id]) };
const options = { environmentBonds };
const browserRuntime = { window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)} };
const path = join(fixture,filename);
const originalSurvey = 'Survey.pdf';
const updatedSurvey = '潮汐测绘.pdf';
const updatedNotes = 'Verified Readings.txt';
const updatedNoteBytes = Buffer.from('Tide observations\n2026-11-27: checked midday reading 3.6 m.\n');
const description = 'Verified harbor bathymetry chart';
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const collection = model => model.resolve(model.catalog.entries.Collection).entries;
const catalog = (model, entries) => createPdfIncrementalUpdate(model,{
  objects:[{ref:model.trailer.entries.Root,value:{kind:'dict',entries}}],
});
const embeddedKeys = model => model.resolve(model.resolve(model.catalog.entries.Names).entries.EmbeddedFiles).entries.Names;
const displayKeys = model => embeddedKeys(model).filter((_,index)=>index%2 === 0).map(decodePdfTextString);
const reviewDates = ['D:20260228091500Z', "D:20260301152736+01'00'"];
if (dateMode === 'generate-dates') {
  const basis = parsePdfDocumentModel(readFileSync(join(dirname(fixture), 'arlington-authored', 'portfolio-collection-views.pdf')));
  const author = basis.catalog.entries.Collection;
  const fields = collection(basis).Schema;
  const dictionary = entries => ({ kind: 'dict', entries });
  const name = value => ({ kind: 'name', value });
  const objects = [
    { ref: author, value: dictionary({ ...collection(basis), Schema: dictionary({ ...basis.resolve(fields).entries,
      Reviewed: dictionary({ Type: name('CollectionField'), Subtype: name('D'), N: 'Review date', O: 4, V: true, E: false }),
    }) }) },
  ];
  for (const [index, date] of reviewDates.entries()) {
    const ref = embeddedKeys(basis)[index * 2 + 1];
    const entries = basis.resolve(ref).entries;
    const CI = dictionary({ ...basis.resolve(entries.CI).entries,
      Reviewed: dictionary({ Type: name('CollectionSubitem'), D: date, P: 'Reviewed ' }),
    });
    objects.push({ ref, value: dictionary({ ...entries, CI }) });
  }
  mkdirSync(fixture,{recursive:true});
  writeFileSync(path,createPdfIncrementalUpdate(basis,{objects}));
}
const source = readFileSync(path);
const original = parsePdfDocumentModel(source);
function expectedReviewDates(model) {
  const field = model.resolve(model.resolve(collection(model).Schema).entries.Reviewed);
  assert.equal(field.entries.Subtype.value,'D');
  assert.deepEqual(embeddedKeys(model).filter((_,index)=>index%2===1).map(ref=>{
    const item = model.resolve(model.resolve(ref).entries.CI);
    return model.resolve(item.entries.Reviewed).entries.D;
  }).sort(),reviewDates.toSorted());
}
const pick = (snapshot,name) => {
  const record = snapshot.attachments.find(item=>item.filename === name);
  assert.ok(record,`native attachment \"${name}\" exists`);
  return record;
};
const independent = (file,...args) => execFileSync(qpdf,[...args,file]);
const poppler = file => execFileSync('pdftoppm',['-r','72','-singlefile','-png',file]);

async function paint(file,bytes,title) {
  const source = createPdfPreviewDocumentSource(file,bytes,options);
  const snapshot = await source.createPreviewSnapshot(()=>'',{pageOffset:0,pageLimit:1});
  const page = snapshot.pages[0];
  assert.equal(page.pageNumber,1);
  assert.match(page.textItems.map(item=>item.text).join(' '),title);
  const canvas = createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page,scale:1,renderResources:snapshot.renderResources,browserRuntime});
  const [red,green,blue,alpha] = canvas.getContext('2d').getImageData(6,10,1,1).data;
  assert.ok(alpha === 255 && red < green && green < blue && blue < 90,'the painted canvas shows the dark blue header');
  return canvas.toBuffer('image/png');
}

mkdirSync(output,{recursive:true});

test('portfolio folder IDs and initial attachment survive native Unicode rename and payload replacement',async()=>{
  const before = await readPdfDocumentBuffer(path,source,options);
  const beforeCover = await paint(path,source,/Harbor field portfolio/);
  const popplerBefore = poppler(path);
  assert.equal(before.catalogResources.collection.view,'D');
  assert.equal(before.catalogResources.collection.initialDocument,'<1>Survey.pdf');
  assert.deepEqual(before.catalogResources.collection.fields.map(field=>[field.key,field.name]),[
    ['Name','File'],['Subject','Subject'],['Series','Sequence'], ...(dateMode ? [['Reviewed','Review date']] : []),
  ]);
  if (dateMode) expectedReviewDates(original);
  assert.deepEqual(displayKeys(original),['<1>Survey.pdf','<2>Notes.txt']);
  const native = createPdf2DocumentSession(path,source,options);
  const first = pick(before,originalSurvey);
  const notes = pick(before,'Notes.txt');
  const originalSurveyBytes = native.readPreviewResource(first.resourceId).bytes;
  assert.deepEqual(originalSurveyBytes,independent(path,'--show-attachment=<1>Survey.pdf'));
  assert.match(native.readPreviewResource(notes.resourceId).bytes.toString(),/midday reading 3\.4 m/u);
  assert.equal(native.apply({kind:'pdf.updateAttachment',attachmentId:first.id,filename:updatedSurvey,description}).changed,true);
  assert.equal(native.undo(),true);
  assert.equal(decodePdfTextString(collection(native.ast().model).D),'<1>Survey.pdf');
  assert.equal(native.redo(),true);
  assert.equal(decodePdfTextString(collection(native.ast().model).D),'<1>'+updatedSurvey);
  assert.equal(native.apply({kind:'pdf.updateAttachment',attachmentId:notes.id,filename:updatedNotes,
    dataBase64:updatedNoteBytes.toString('base64')}).changed,true);
  const saved = join(output,'native-renamed.pdf');
  writeFileSync(saved,native.save());
  native.close();

  const next = readFileSync(saved);
  assert.deepEqual(next.subarray(0,source.length),source,'native save appends a revision to the original PDF');
  const reopened = createPdf2DocumentSession(saved,next,options);
  const model = reopened.ast().model;
  const snapshot = await readPdfDocumentModel(saved,model,options);
  const renamed = pick(snapshot,updatedSurvey);
  const replaced = pick(snapshot,updatedNotes);
  assert.equal(renamed.description,description);
  assert.deepEqual(reopened.readPreviewResource(renamed.resourceId).bytes,originalSurveyBytes);
  assert.deepEqual(reopened.readPreviewResource(replaced.resourceId).bytes,updatedNoteBytes);
  assert.deepEqual(displayKeys(model),['<1>'+updatedSurvey,'<2>'+updatedNotes]);
  const editedCollection = collection(model);
  const { D:initial, ...otherKeys } = editedCollection;
  assert.equal(initial,embeddedKeys(model)[0],'the initial document uses exactly the name-tree key byte string');
  const { D:oldDefault, ...originalCollection } = collection(original);
  assert.equal(decodePdfTextString(oldDefault),'<1>Survey.pdf');
  assert.deepEqual(otherKeys,originalCollection,'collection schema, view, color scheme, layout, sort and folder reference remain unchanged');
  assert.equal(snapshot.catalogResources.collection.initialDocument,'<1>'+updatedSurvey);
  const root = model.resolve(editedCollection.Folders);
  const firstFolder = model.resolve(root.entries.Child);
  const secondFolder = model.resolve(firstFolder.entries.Next);
  assert.deepEqual([root,firstFolder,secondFolder].map(folder=>[folder.entries.ID,folder.entries.Name]),[
    [0,'Harbor station'],[1,'Survey'],[2,'Readings'],
  ]);
  assert.deepEqual(model.resolve(embeddedKeys(model)[1]).entries.CI,original.resolve(embeddedKeys(original)[1]).entries.CI);
  if (dateMode) expectedReviewDates(model);
  const editedDetail = model.resolve(model.resolve(embeddedKeys(model)[1]).entries.CI).entries.Subject.entries;
  assert.deepEqual([editedDetail.D,editedDetail.P],['Bathymetry','Chart: ']);
  independent(saved,'--check');
  assert.deepEqual(independent(saved,'--show-attachment=<1>'+updatedSurvey),originalSurveyBytes);
  assert.deepEqual(independent(saved,'--show-attachment=<2>'+updatedNotes),updatedNoteBytes);
  assert.deepEqual(await paint(saved,next,/Harbor field portfolio/),beforeCover);
  assert.deepEqual(poppler(saved),popplerBefore,'the independent render preserves the cover after the rename');
  const embedded = join(output,'reopened-survey.pdf');
  writeFileSync(embedded,originalSurveyBytes);
  const embeddedPaint = await paint(embedded,originalSurveyBytes,/Survey map/);
  writeFileSync(join(output,'cover-echo.png'),beforeCover);
  writeFileSync(join(output,'cover-poppler.png'),popplerBefore);
  writeFileSync(join(output,'survey-echo.png'),embeddedPaint);
  writeFileSync(join(output,'survey-poppler.png'),poppler(embedded));
  writeFileSync(join(output,'evidence.json'),JSON.stringify({sourceSha256:sha(source),nativeSha256:sha(next),
    renamed:[originalSurvey,updatedSurvey],initialDocument:snapshot.catalogResources.collection.initialDocument,
    independentlyExtracted:[updatedSurvey,updatedNotes],preservedKeys:Object.keys(otherKeys)},null,2)+'\n');
  if (dateMode) writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),files:1,verified:1,unverified:0},
    results:[{source:path,sourceSha256:sha(source),reopened:saved,reopenedSha256:sha(next),status:'verified',
      pages:1,version:model.header.version,reviewDates}],
  },null,2)+'\n');
  assert.deepEqual(readFileSync(path),source);
  reopened.close();
});

test('plain PDFs keep opaque name-tree keys unless their own file is explicitly renamed',async()=>{
  const { Collection:removed, ...entries } = original.catalog.entries;
  assert.ok(removed);
  const plain = catalog(original,entries);
  const native = createPdf2DocumentSession(path,plain,options);
  const before = await readPdfDocumentModel(path,native.ast().model,options);
  const first = pick(before,originalSurvey);
  native.apply({kind:'pdf.updateAttachment',attachmentId:first.id,filename:'Chart.pdf'});
  const model = parsePdfDocumentModel(native.save());
  assert.equal(model.catalog.entries.Collection,undefined);
  assert.deepEqual(displayKeys(model),['Chart.pdf','<2>Notes.txt']);
  assert.equal(model.resolve(embeddedKeys(model)[1]).entries.F,'Chart.pdf');
  native.close();
});

test('unfoldered collections preserve their exact default attachment with a direct dictionary',async()=>{
  const { Folders:removed, ...attributes } = collection(original);
  assert.ok(removed);
  const direct = catalog(original,{...original.catalog.entries,Collection:{kind:'dict',entries:attributes}});
  const native = createPdf2DocumentSession(path,direct,options);
  const before = await readPdfDocumentModel(path,native.ast().model,options);
  native.apply({kind:'pdf.updateAttachment',attachmentId:pick(before,originalSurvey).id,filename:'Chart.pdf'});
  const model = parsePdfDocumentModel(native.save());
  assert.equal(model.catalog.entries.Collection.kind,'dict');
  assert.equal(decodePdfTextString(collection(model).D),'Chart.pdf');
  assert.deepEqual(displayKeys(model),['<2>Notes.txt','Chart.pdf']);
  native.close();
});

test('deleting the default portfolio attachment clears only the missing initial document reference',async()=>{
  const native = createPdf2DocumentSession(path,source,options);
  const before = await readPdfDocumentModel(path,native.ast().model,options);
  native.apply({kind:'pdf.deleteAttachment',attachmentId:pick(before,'Notes.txt').id});
  assert.equal(decodePdfTextString(collection(native.ast().model).D),'<1>Survey.pdf');
  assert.equal(native.undo(),true);
  native.apply({kind:'pdf.deleteAttachment',attachmentId:pick(before,originalSurvey).id});
  const saved = join(output,'native-default-deleted.pdf');
  writeFileSync(saved,native.save());
  const reopened = createPdf2DocumentSession(saved,readFileSync(saved),options);
  const model = reopened.ast().model;
  const snapshot = await readPdfDocumentModel(saved,model,options);
  assert.equal(collection(model).D,undefined);
  assert.equal(snapshot.catalogResources.collection.initialDocument,undefined);
  assert.deepEqual(displayKeys(model),['<2>Notes.txt']);
  assert.match(reopened.readPreviewResource(pick(snapshot,'Notes.txt').resourceId).bytes.toString(),/midday reading 3\.4 m/u);
  assert.deepEqual(poppler(saved),poppler(path));
  independent(saved,'--check');
  assert.match(independent(saved,'--list-attachments').toString(),/^<2>Notes\.txt -> \d+,0\s*$/u);
  reopened.close();
  native.close();
});
