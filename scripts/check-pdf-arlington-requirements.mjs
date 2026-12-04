import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const [mode, fixtureArgument, proofArgument] = process.argv.slice(2);
if (!['generate','verify'].includes(mode) || !fixtureArgument || mode==='verify' && !proofArgument) {
  throw new Error('Usage: node check-pdf-arlington-requirements.mjs generate|verify FIXTURE_DIRECTORY [PROOF_DIRECTORY]');
}
const fixture = resolve(fixtureArgument);
const base = resolve(fixture,'..');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load = path => import(pathToFileURL(join(runtime,path)).href);
const {parsePdfDocumentModel} = await load('document/pdfDocumentModel.js');
const {createPdfIncrementalUpdate} = await load('document/pdfIncrementalUpdate.js');
const {effectivePdfVersion} = await load('document/pdfDocumentHeader.js');
const {createPdf2DocumentSession} = await load('editing/pdfDocumentSession.js');
const {readPdfDocumentBuffer} = await load('pdfEngine.js');
const {isPdfDict, isPdfName, isPdfStream, objectKey} = await load('syntax/pdfValues.js');
const dict = entries => ({kind:'dict',entries});
const name = value => ({kind:'name',value});
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
const has = (value, key) => isPdfDict(value) && Object.hasOwn(value.entries,key);

function documentFacts(model) {
  const {entries} = model.catalog;
  const resolve = value => model.resolve(value);
  const annotations = model.getPages().flatMap(page => {
    const values = resolve(resolve(page.pageRef)?.entries.Annots);
    return Array.isArray(values) ? values.map(resolve).filter(isPdfDict) : [];
  });
  const nameIs = (entry, key, expected) => {
    const value=resolve(entry?.entries?.[key]);
    return isPdfName(value) && value.value===expected;
  };
  const objects = [...model.objects.values()].map(object=>object.value);
  const streams = objects.filter(isPdfStream);
  const layers = resolve(entries.OCProperties);
  const names = resolve(entries.Names);
  return {
    layers: has(layers,'OCGs'),
    automaticLayerUsage: has(resolve(layers?.entries.D),'AS'),
    form: has(resolve(entries.AcroForm),'Fields'),
    action: annotations.some(annot=>has(annot,'A')) || !!entries.OpenAction,
    navigation: has(names,'Dests') || !!entries.Dests || !!entries.Outlines
      || annotations.some(annot=>has(annot,'Dest') || nameIs(resolve(annot.entries.A),'S','GoTo')),
    markup: annotations.some(annot=>['Text','FreeText','Highlight','Line'].some(type=>nameIs(annot,'Subtype',type))),
    attachment: !!entries.AF || has(names,'EmbeddedFiles'),
    collection: has(resolve(entries.Collection),'View'),
    documentParts: !!entries.DPartRoot,
    geospatial: model.getPages().some(page=>has(resolve(page.pageRef),'VP')),
    transitions: model.getPages().some(page=>has(resolve(page.pageRef),'Trans')),
    richMedia: annotations.some(annot=>nameIs(annot,'Subtype','RichMedia') && has(annot,'RichMediaContent')),
    multimedia: annotations.some(annot=>nameIs(annot,'Subtype','Screen') && nameIs(resolve(annot.entries.A),'S','Rendition')),
    approvalSignature: objects.some(entry=>nameIs(entry,'FT','Sig') && !has(entry,'V')),
    step: streams.some(entry=>nameIs(entry.dict,'Type','3D') && nameIs(entry.dict,'Subtype','STEP')),
    u3d: streams.some(entry=>nameIs(entry.dict,'Type','3D') && nameIs(entry.dict,'Subtype','U3D')),
    prc: streams.some(entry=>nameIs(entry.dict,'Type','3D') && nameIs(entry.dict,'Subtype','PRC')),
    gltf: streams.some(entry=>nameIs(entry.dict,'Type','EmbeddedFile') && nameIs(entry.dict,'Subtype','model/gltf-binary')),
    markup3d: annotations.some(annot=>nameIs(resolve(annot.entries.ExData),'Subtype','3DM')),
    javascript: objects.some(object=>nameIs(object,'S','JavaScript') && has(object,'JS'))
      || has(names,'JavaScript') || annotations.some(annot=>nameIs(resolve(annot.entries.A),'S','JavaScript')),
    separations: objects.some(object=>nameIs(object,'Type','ExtGState') && (has(object,'OP') || has(object,'op'))),
  };
}

const targets = [
  ['layers','pdf-97-standard-drawing-usage-and-user-properties.pdf',{OCInteract:'layers',OCAutoStates:'automaticLayerUsage'}],
  ['forms','pdf-03-multipage-acroform.pdf',{AcroFormInteract:'form'}],
  ['action','pdf-50-canal-native-links-bookmarks-and-text.pdf',{Action:'action'}],
  ['navigation','pdf-91-linked-contents-pages.pdf',{Navigation:'navigation'}],
  ['markup','pdf-18-annotation-review-and-measurement.pdf',{Markup:'markup'}],
  ['attachments','pdf-44-harbor-multiscope-associated-files.pdf',{Attachment:'attachment',AttachmentEditing:'attachment'}],
  ['collection','arlington-authored/portfolio-collection-views.pdf',{Collection:'collection',CollectionEditing:'collection'}],
  ['document-parts','pdf-45-harbor-variable-print-parts.pdf',{DPartInteract:'documentParts'}],
  ['geospatial','arlington-authored-geospatial/pdf20-georeferenced-survey-map.pdf',{Geospatial2D:'geospatial'}],
  ['transitions','pdf-11-native-presentation.pdf',{Transitions:'transitions'}],
  ['rich-media','pdf-68-passive-media-and-print-annotations.pdf',{RichMedia:'richMedia',U3D:'u3d',PRC:'prc','3DMarkup':'markup3d'}],
  ['media-selector','arlington-authored-media/pdf20-selector-and-nested-audio-slice.pdf',{Multimedia:'multimedia'}],
  ['approval-signature','arlington-authored-signature-seed/pdf20-unsigned-release-approval-seed.pdf',{DigSig:'approvalSignature'}],
  ['model-extensions','pdf-81-initial-gltf-and-step-geometry.pdf',{STEP:'step',glTF:'gltf'}],
  ['overprint','pdf-78-native-overprint-and-spot-proof.pdf',{SeparationSimulation:'separations'}],
  ['legacy-js','pdf-13-actions-and-annotation-properties.pdf',{EnableJavaScripts:'javascript'},'1.7'],
];

const modelExtensions=Object.fromEntries([
  [24064,['1:2023','https://www.iso.org/standard/77686.html']],
  [32007,['1:2024','https://www.iso.org/standard/45880.html']],
]);

function versionedModelExtensions(model) {
  const extensions=model.resolve(model.catalog.entries.Extensions);
  const group=model.resolve(extensions.entries.ISO_);
  assert.ok(Array.isArray(group));
  return dict({...extensions.entries,ISO_:group.map(item=>{
    const entry=model.resolve(item);
    const published=modelExtensions[entry.entries.ExtensionLevel];
    if (!published) return item;
    const [revision,url]=published;
    return dict({...entry.entries,Type:name('DeveloperExtensions'),ExtensionRevision:revision,URL:url});
  })});
}

function generate() {
  mkdirSync(fixture,{recursive:true});
  const records = [];
  for (const [slug,sourceFile,requirements,version='2.0'] of targets) {
    const input=readFileSync(join(base,sourceFile));
    const model=parsePdfDocumentModel(input);
    const facts=documentFacts(model);
    for (const evidence of Object.values(requirements)) {
      assert.equal(facts[evidence],true,sourceFile+' contains '+evidence);
    }
    assert.equal(model.catalog.entries.Requirements,undefined,'start with an original catalog without the new declarations');
    const legacy=version==='1.7';
    const handlers=dict({Type:name('ReqHandler'),S:name('NoOp')});
    const declarations=Object.keys(requirements).map((type,index)=>dict({
      Type:name('Requirement'),S:name(type),RH:index%2 ? handlers : [handlers],
      ...(legacy ? {} : {V:name(version),Penalty:25+index*10}),
    }));
    const catalog=dict({...model.catalog.entries,Version:name(version),Requirements:declarations,
      ...(slug==='model-extensions' ? {Extensions:versionedModelExtensions(model)} : {})});
    const documentId=Buffer.from(sha256(input).slice(0,32),'hex').toString('latin1');
    const trailerEntries=!legacy && !model.trailer.entries.ID ? {ID:[documentId,documentId]} : {};
    const bytes=createPdfIncrementalUpdate(model,{objects:[{ref:model.trailer.entries.Root,value:catalog}],trailerEntries});
    const filename='pdf-requirements-'+slug+'.pdf';
    writeFileSync(join(fixture,filename),bytes);
    records.push({filename,sourceFile,sourceSha256:sha256(input),sha256:sha256(bytes),version,requirements});
  }
  writeFileSync(join(fixture,'manifest.json'),JSON.stringify(records,null,2)+'\n');
  console.log(JSON.stringify({authored:records.length,requirements:records.reduce((count,item)=>count+Object.keys(item.requirements).length,0)}));
}

function referenceRender(file) {
  return sha256(execFileSync('pdftoppm',['-f','1','-l','1','-scale-to','720','-singlefile','-png',file],{
    maxBuffer:16*1024*1024,timeout:12000,stdio:['ignore','pipe','pipe'],
  }));
}

async function verify() {
  const output = resolve(proofArgument);
  mkdirSync(output,{recursive:true});
  const results = [];
  for (const item of JSON.parse(readFileSync(join(fixture,'manifest.json'),'utf8'))) {
    const source=join(fixture,item.filename);
    const bytes=readFileSync(source);
    assert.equal(sha256(bytes),item.sha256);
    const originalPath=join(base,item.sourceFile);
    assert.equal(sha256(readFileSync(originalPath)),item.sourceSha256);
    const model=parsePdfDocumentModel(bytes);
    assert.equal(effectivePdfVersion(model),item.version);
    const facts=documentFacts(model);
    const original=await readPdfDocumentBuffer(source,bytes);
    if (item.requirements.glTF) {
      const active=original.syntax.extensions.filter(extension=>Object.hasOwn(modelExtensions,extension.level));
      assert.equal(active.length,2);
      for (const extension of active) {
        assert.equal(extension.versionMatches && extension.revisionMatches,true);
        assert.equal(extension.url,modelExtensions[extension.level][1]);
      }
    }
    const before=original.catalogResources.requirements;
    assert.deepEqual(before.map(requirement=>requirement.type),Object.keys(item.requirements));
    for (const [index,requirement] of before.entries()) {
      assert.equal(facts[item.requirements[requirement.type]],true);
      assert.deepEqual(requirement.handlers,[{mode:'NoOp',ref:undefined,scriptDeclared:false}]);
      assert.equal(requirement.penalty,item.version==='1.7' ? undefined : 25+index*10);
    }
    assert.equal(referenceRender(originalPath),referenceRender(source),'the new declaration preserves visible content');
    const session=createPdf2DocumentSession(source,bytes);
    try {
      if (item.version==='1.7') {
        assert.throws(()=>session.apply({kind:'pdf.setRequirementPenalty',index:0,penalty:57}),/PDF 2.0/u);
        results.push({filename:item.filename,version:item.version,readOnlyLegacyRule:true});
        continue;
      }
      assert.throws(()=>session.apply({kind:'pdf.setRequirementPenalty',index:0,penalty:101}),/0 to 100/u);
      assert.throws(()=>session.apply({kind:'pdf.setRequirementPenalty',index:99,penalty:57}),/unavailable/u);
      assert.equal(session.apply({kind:'pdf.setRequirementPenalty',index:0,penalty:57}).changed,true);
      assert.equal(session.undo(),true);
      assert.equal(session.redo(),true);
      const saved=Buffer.from(session.save());
      const destination=join(output,basename(source,'.pdf')+'-reopened.pdf');
      writeFileSync(destination,saved);
      const reopened=await readPdfDocumentBuffer(destination,saved);
      assert.equal(reopened.version,original.version);
      assert.deepEqual(reopened.catalogResources.requirements,[{...before[0],penalty:57},...before.slice(1)]);
      assert.deepEqual(reopened.pages.map(page=>page.renderOps),original.pages.map(page=>page.renderOps));
      const after=parsePdfDocumentModel(saved);
      const root=model.trailer.entries.Root;
      for (const [key,object] of model.objects) {
        if (key!==objectKey(root.objectNumber,root.generationNumber)) assert.deepEqual(after.objects.get(key)?.value,object.value);
      }
      assert.equal(referenceRender(source),referenceRender(destination));
      results.push({filename:item.filename,version:item.version,requirements:Object.keys(item.requirements),
        sourceSha256:item.sha256,reopened:destination,reopenedSha256:sha256(saved),pixelMatch:true});
    } finally { session.close(); }
  }
  writeFileSync(join(output,'results.json'),JSON.stringify(results,null,2)+'\n');
  console.log(JSON.stringify({verified:results.length}));
}

if (mode==='generate') generate();
else await verify();
