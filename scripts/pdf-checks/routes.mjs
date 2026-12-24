/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync,readdirSync} from 'node:fs';
import {resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import ts from 'typescript';
import {save,sha,engine,parse,compile,sample} from './support/runtime.mjs';

import { packageFile } from '../document-check.mjs';
import { pdfDesktopScenarios } from '../pdf-desktop-scenarios.mjs';
const tree=packageFile('');
const source=(pkg,path)=>readFileSync(resolve(tree,pkg,'dist',path+'.js'),'utf8');
const service=source('growth.documents','documents');
const format=source('growth.document.pdf','format');
const split=s=>s.trim().split(/\s+/u).sort();

// Each declaration names an executable case. The read perimeter is shared by the
// tool dispatcher and selections, with separate identifiers for disk snapshots.
const tools={
  document_open:['authorized workspace or scoped attachment','open','version','access-resources'],
  document_read:['owner, reference and copy','readPdfSnapshot / readPdfAgentAst','snapshot','access-resources'],
  document_render:['owner, reference, copy and resource snapshot','renderImage / asset or render','snapshot','ast-revisions'],
  document_edit:['revision, scope, mode and PDF policy','editPdf / command / editPdfDocumentAst','revision','targets'],
  document_save:['revision, workspace and disk identity','save / serialize / compilePdfDocumentAst','version','save-receipt'],
  document_create:['write path and no overwrite','createBlankPdf / compilePdfDocumentAst','version','access-resources'],
};
const groups=[
  ['source','open status mode discard','active-boundaries'],
  ['queries','preview resource','access-resources'],
  ['edit','command pdfEdit','targets'],
  ['output','save download','save-receipt'],
  ['compose','scanSources scanCreate','pdfScanCopy'],
  ['security','pdfProtect','policy'],
  ['sign','pdfSign pdfTimestamp pdfSigningTargets','query-revisions'],
  ['identities','pdfSigningCertificates pdfSigningImport pdfSigningRename pdfSigningRemove','pdfCertificate'],
];
const separateOperations={
  cancelPptxOpen:'owner.presentationEditors.cancel(',recoverPptx:'owner.recoverPptx(',
  releasePptxEditor:'owner.releasePptxEditor(',sheetPresence:'owner.sheetPresence(',
};
const declarations=[
  ['agent','pdf-agent-ast selection-reference','access-resources'],
  ['assistive','pdf-accessible-page','permissions'],
  ['images','pdf-image-export','images'],
  ['presentation','workbench page-thumbnail model-preview alternate-presentation-preview process-screen-proof profile-inspection rich-media-view embedded-link','pdfAst'],
  ['security','security signatures signed-revision actions','policy'],
  ['read','text search search-matches','ast-revisions'],
  ['compare','compare-pdf compare-pdf-page','output-sources'],
  ['review','annotation-appearances annotation-data annotation-import-preview form-data form-data-import-preview','pdfFormValidation'],
  ['preview','contents-plan page-import-preview page-decoration-draft image-replacement-preview pdf-edit-plan','preflight'],
  ['page decoration targets: copy and modify allowed, selected role on the current AST','page-decorations','pdfDecorations'],
  ['source page: selected workspace input, format and size limits, independent authored AST','page-source-copy','pdfSourcePages'],
  ['image compression: copy and modify permitted, unsigned document and same revision before publishing','compressed-copy','pdfCompression'],
  ['page watermarks: unique authored streams for the active revision','page-watermarks','watermarks'],
  ['table boundary review: page AST, inferred separators and independent editable cells','table-boundary-review','table-boundaries'],
  ['finalization: selected forms and annotations or a byte-identical signed copy','finalization-review finalized-copy','finalization'],
  ['watermark PDF copy: reviewed range, group, text and unsigned source','watermark-copy','watermark-copies'],
  ['label draft: modify permitted, one range on a private AST','page-label-draft','draft-policies'],
  ['OCR draft: copy and modify permitted, one matching candidate page on a private AST','ocr-write-preview','draft-policies'],
  ['OCR suggestion removal: current branch and original line id','ocr-drop-candidate','ocr-drop'],
  ['display tile: approved device, target and bounds','pdf-display-tile','display-target'],
  ['text','inline-text-draft text-block-layout text-font-replacement text-format-preview text-style-source','text-selection'],
  ['searchable PDF copy: checked candidates and unsigned writable source','ocr-layer-copy','local-copies'],
  ['ocr','ocr ocr-block-prepare ocr-languages scan-prepare scan-preview scan-export','command-ocr'],
  ['page source','pdf-import-source','page-imports'],
  ['convert','pdf-output-input pdf-output-origin pdf-output-tables','output-sources'],
  ['editable slide layers: copy permission, source page and scale','pdf-pptx-layers','output-sources'],
  ['print','output-proof-options output-proof','overprint'],
  ['rewrite','clean-copy clean-copy-options conformance-copy conformance-copy-options fast-web-copy fast-web-options form-fields-copy annotation-flatten-copy page-copy resource-cleanup-copy resource-cleanup-options','policy'],
  ['redaction','content-redacted-copy redacted-copy-verification redaction-plan redaction-preview text-redacted-copy text-redaction-options','policy'],
];
const projectionNames=(js)=>{
  const file=ts.createSourceFile('format.js',js,ts.ScriptTarget.Latest,true);
  const found=new Set();
  function walk(node) {
    if(ts.isBinaryExpression(node) && ts.isStringLiteralLike(node.right) && node.left.getText(file)==='request.view') found.add(node.right.text);
    ts.forEachChild(node,walk);
  }
  walk(file);
  return [...found].sort();
};
const ensure=(routes,declared)=>{
  const keys=declared.flatMap(([,entries])=>split(entries));
  assert.deepEqual([...new Set(routes)].sort(),keys.sort(),'A new PDF route needs a policy, AST projection and regression declaration');
};

function desktopRoutes(){
  const runner=new URL('../check-desktop.mjs',import.meta.url);
  const source=readFileSync(runner,'utf8');
  const file=ts.createSourceFile(runner.pathname,source,ts.ScriptTarget.Latest,true,ts.ScriptKind.JS);
  const matches=[];
  function visit(node){
    if(ts.isVariableDeclaration(node) && node.name.getText()==='modules' && ts.isObjectLiteralExpression(node.initializer)){
      const entries=node.initializer.properties;
      if(entries.some(x=>ts.isSpreadAssignment(x)&&x.expression.getText()==='pdfDesktopScenarios')){
        const names=[];
        for(const entry of entries){
          if(ts.isSpreadAssignment(entry)){
            assert.equal(entry.expression.getText(),'pdfDesktopScenarios');
            names.push(...Object.keys(pdfDesktopScenarios));
          }else{
            assert.ok(ts.isPropertyAssignment(entry));
            assert.ok(ts.isIdentifier(entry.name)||ts.isStringLiteral(entry.name));
            names.push(entry.name.text);
          }
        }
        matches.push(names);
      }
    }
    ts.forEachChild(node,visit);
  }
  visit(file);
  assert.equal(matches.length,1);
  const [keys]=matches;
  assert.deepEqual(keys.filter((key,i)=>keys.indexOf(key)!==i),[]);
  return keys;
}

test('PDF-K-230 the desktop runner must not shadow an existing PDF scenario',()=>{
  const keys=desktopRoutes();
  assert.ok(Object.isFrozen(pdfDesktopScenarios));
  for (const name of ['pdfScope','pdfBenchLocalCompact','pdfBenchLocalWide']) assert.ok(keys.includes(name));
  for (const [name,[file,fixtures,run]] of Object.entries(pdfDesktopScenarios)) {
    assert.match(file,/^\.\/check-pdf-[a-z0-9-]+-desktop\.mjs$/u,name);
    assert.ok(fixtures && run,name);
  }
  save('desktop-routes',keys.sort());
});

test('PDF-K-011/020/031 all built document tools, operations and PDF views must have a source declaration',()=>{
  const file=ts.createSourceFile('documents.js',service,ts.ScriptTarget.Latest,true);
  const names=[],operations=[];
  function visit(node) {
    if(ts.isPropertyAssignment(node) && ts.isIdentifier(node.name) && node.name.text.startsWith('document_')) {
      const name=node.name.text;
      assert.ok(ts.isIdentifier(node.initializer), 'document handlers must be statically registered');
      assert.equal(node.initializer.text, name.slice(9)+'Document');
      names.push(name);
    }
    if(ts.isPropertyAssignment(node) && ts.isStringLiteral(node.name) && node.name.text.startsWith('document.')) {
      const name=node.name.text.slice(9);
      if(Object.hasOwn(separateOperations,name)){
        const implementation=node.initializer.getText(file);
        assert.ok(implementation.includes(separateOperations[name]));
        assert.doesNotMatch(implementation,/pdf|\.preview\(|readFileSync|\.project\(/iu);
      }else operations.push(name);
    }
    ts.forEachChild(node,visit);
  }
  visit(file);
  assert.deepEqual(names.sort(),Object.keys(tools).sort());
  ensure(operations,groups);
  const views=projectionNames(format);
  ensure(views,declarations);
  for(const key of ['page-label-draft','ocr-write-preview','ocr-drop-candidate','pdf-display-tile']){
    const row=declarations.find(([,name])=>name===key);
    assert.ok(row && views.includes(key));
    assert.throws(()=>ensure(views,declarations.filter(entry=>entry!==row)),/needs a policy/);
    assert.match(readFileSync(new URL('./'+row[2]+'.mjs',import.meta.url),'utf8'),new RegExp(key));
  }
  assert.throws(()=>ensure(projectionNames(format+"\nif(request.view==='unregistered') return 1;"),declarations));
  const starts=service.indexOf("const readDocument = (");
  const block=service.slice(starts,service.indexOf("const renderDocument = (",starts));
  assert.ok(starts>0 && block.includes('readPdfSnapshot('));
  assert.equal(block.match(/pdfQuery\(/gu)?.length,2);
  // All disk projections run inside the same access and version check.
  const savedWorkbook=block.indexOf('await readWorkbookAst(args, { id, ...document }');
  const endWorkbook=block.indexOf(' : await provider.project(id, { ...readRequest(',savedWorkbook);
  assert.ok(savedWorkbook>block.indexOf('await pdfQuery({ id, ...document }') && endWorkbook>savedWorkbook);
  const workbookOnly=block.slice(savedWorkbook,endWorkbook);
  assert.doesNotMatch(workbookOnly,/pdf/iu);
  assert.equal(block.match(/this\.readSavedTarget\(/gu)?.length,4);
  assert.ok(block.includes('this.readSavedTarget(path, context, async ({ id, ...document }, provider)'));
  const pdfBody=block.slice(block.indexOf('const pdfQuery ='),savedWorkbook);
  assert.doesNotMatch(pdfBody,/readFileSync|\.serialize\(|createPreviewSnapshot|extractPdf/u);
  assert.doesNotMatch(block,/readFileSync|\.serialize\(|createPreviewSnapshot|extractPdf/u);
  const reference=source('growth.documents','reference-selection');
  const selection=source('growth.document.pdf','engine/pdfRuntime/document/pdfReferenceSelection');
  const branch=format.slice(format.indexOf("if (request.view === 'pdf-agent-ast'"),format.indexOf('return readPdfAgentAst(snapshot, selector, options);'));
  assert.match(reference,/'selection-reference'/u);
  assert.match(selection,/readPdfAgentAst\(ast, \{ scope: 'selection'/u);
  assert.doesNotMatch(reference+selection,/readFileSync|\.serialize\(|workbench/u);
  assert.match(branch,/request.view === 'selection-reference'/u);
  assert.match(branch,/policy.actions.agentRead/u);
  assert.doesNotMatch(branch,/readFileSync|\.serialize\(|workbench/u);
  const report={tools,groups,declarations,views,separateOperations,hashes:{service:sha(service),format:sha(format),reference:sha(reference),selection:sha(selection)},
    selection:['session owner and content rights','readReferenceSelection / selection','selectionVersion','access-resources'],
    goal:['saved path only','readPdfSnapshot / readPdfAgentAst','snapshot','access-resources'],
    replay:['document and command digests','history / editPdfDocumentAst','revision','active-boundaries']};
  save('routes',report);
});

test('Saved projections must recheck access before reading a changed file and always close their isolated session', async()=>{
  const {Documents}=await import(pathToFileURL(resolve(tree,'growth.documents/dist/documents.js')).href);
  for (const format of ['pdf','xlsx','docx','pptx']) {
    for (const outcome of ['stable','changed','revoked']) {
      const path='saved.'+format, events=[];
      const documents=Object.create(Documents.prototype);
      let projected=false;
      documents.documentReadPath=()=>{
        events.push('authorize');
        return projected && outcome==='revoked' ? undefined : path;
      };
      documents.files={readFileSync(file) {
        assert.equal(file,path);
        events.push('read');
        return Buffer.from(projected && outcome==='changed' ? 'updated' : 'original');
      }};
      let opened;
      documents.provider=()=>({
        probe:()=>true,
        open({id,isolatedRead}) {
          assert.equal(isolatedRead,true);
          opened=id;
          events.push('open');
        },
        close(id) {
          assert.equal(id,opened);
          events.push('close');
        },
      });
      const result=documents.readSavedTarget(path,{signal:new AbortController().signal},async source=>{
        assert.equal(source.format,format);
        assert.equal(source.id,opened);
        events.push('project');
        projected=true;
        return 'snapshot';
      });
      if (outcome==='stable') assert.equal(await result,'snapshot');
      if (outcome==='changed') await assert.rejects(result,{code:format==='xlsx'?'XLSX_STALE_READ':'DOCUMENT_STALE_READ'});
      if (outcome==='revoked') await assert.rejects(result,/读取路径已变化/u);
      assert.deepEqual(events,['authorize','read','open','project','authorize',...(outcome==='revoked'?[]:['read']),'close']);
    }
  }
});

// Inventory every dispatched operation, including commands recognized by separate
// validators. Changes to dispatch or to a writer must update the inventory.
const writes=[
  ['decorations','removePageDecoration','selected page, role and current decoration group','pdfDecorations'],
  ['decorations','removePageWatermark','unique authored group and stream on the selected page','watermarks'],
  ['text','appendText replaceText replaceTextWithFont reflowTextBlock setTextBlockGeometry setTextStyle clearTextStyle','glyphs, encoding, metrics and clearance','text-geometry'],
  ['inferred table','replaceTableCellText','confirmed boundaries and post-edit table identity','table-edges'],
  ['ocr','writeOcrTextLayer writeOcrEditableBlocks editOcrBlock','source page and block ownership','command-ocr'],
  ['page composition','stitchPages','placed regions, inherited resources and live link destinations','stitch'],
  ['page tree','insertBlankPage importPages keepPages movePage deletePage duplicatePage transformPageContent setPageGeometry setPageLabelRange deletePageLabelRange setPageBackground setPagePresentation setPageTabOrder','page origins, references, geometry and final count','authored-structure'],
  ['navigation','addNamedDestination deleteNamedDestination updateNamedDestination addOutlineItem deleteOutlineItem updateOutlineItem setOutlineItemOpen moveOutlineItem writeContentsPage','name tree, parent and destination','contents-links'],
  ['review','addCaretAnnotation addFileAttachmentAnnotation addFreeTextAnnotation addInkAnnotation addLinkAnnotation addPopupAnnotation addRedactAnnotation addReplyAnnotation addShapeAnnotation addStampAnnotation addTextAnnotation addTextMarkupAnnotation deleteAnnotation flattenAnnotations importAnnotations moveAnnotation setAnnotationFlags setAnnotationState updateAnnotationReviewMetadata updateCaretAnnotation updateFileAttachmentAnnotation updateFreeTextAnnotation updateInkAnnotation updateLinkAnnotation updatePopupAnnotation updateRedactAnnotation updateShapeAnnotation updateStampAnnotation updateTextAnnotation updateTextMarkupAnnotation','subtype, ownership and geometry','policy'],
  ['form','addFormField deleteFormFields duplicateFormField executeFormAction flattenFields importFormData resetForm setFormAction setFormFieldValue setSignatureAppearance updateFormField','field tree, flags, values and action policy','fields'],
  ['images','addImage addImageWatermark deleteImage replaceImage replaceImageDefinition replaceImageOccurrence setImageCrop setImageOpacity setImagePlacement','resource identity, scope and transform','images'],
  ['object matrices','transformFormInstance transformPageObjects transformVectorShape','current revision, parent matrix, occurrence, invertibility and group boundaries','oblique'],
  ['paths and forms','addReusableForm addVectorShape deleteFormInstance deleteVectorPath detachFormInstance groupVectorShapes moveVectorShape orderVectorShape placeReusableForm setFormInstanceFill setVectorOutline setVectorVertices ungroupVectorShapes','occurrence path, group and graphics state','nested'],
  ['semantics','setStructureElement setStructureOrder setStructureTableHeaders tagContent setDocumentPartRanges','structure references and owner page','tagged-reading'],
  ['layers','applyOptionalContentConfiguration setOptionalContentBaseState setOptionalContentGroupLocked setOptionalContentGroupVisibility','layer, configuration and locks','layers'],
  ['files','addAttachment deleteAttachment setAttachmentCollectionValues setAttachmentThumbnail setCollectionFolderThumbnail setCollectionFolderValues updateAttachment','file specification, folder and embedded resource','passive-reading'],
  ['media','addEmbeddedMedia setClassic3dNodeVisibility setClassic3dPlacement setModelAnimationSpeed setModelMeasurementCaption setRichMediaInitialView','media annotation and asset references','pdfModelPreview'],
  ['catalog','setCatalogMetadata setLegacyProcessCurve setMetadata setOpenView setProcessScreenOrigin setRequirementPenalty setViewerPreferences useDefaultProcessScreen','catalog, print settings, metadata types','targets'],
];
const derivatives=[
  ['finalized-copy','reviewed fields, annotations and signature state','previewPdfDocumentAstCommand on private tree','compilePdfDocumentAst or preserve signed bytes','no overwrite, no invalidation','finalization'],
  ['watermark-copy','chosen pages, independent marked stream, permissions','previewPdfDocumentAstCommand','compilePdfDocumentAst full','no copy if restricted or no matching target','watermark-copies'],
  // input, check, AST effect, compiler, rejection, regression
  ['zero-offset recovery','source version and single complete xref table','quarantined objects and detached optional links','compilePdfDocumentAst full and strict graph check','no overwrite','zero-xref'],
  ['blank / scanCreate','page geometry, source resolution','createAuthoredPdfAst','compilePdfDocumentAst','no output','pdfScanCopy'],
  ['page-copy / form-fields-copy / annotation-flatten-copy','selected pages, annotations or fields and permissions','previewPdfDocumentAstCommand','compilePdfDocumentAst full','no copy','pageCopies'],
  ['clean-copy','metadata, attachment ids, layers, scripts, field values, comments and signature policy','isolated AST scope edits + removal plan','compilePdfFullCopy','stale plan rejected','clean'],
  ['resource-cleanup-copy','resource references and policy','fork with pruned resource dictionaries','compilePdfDocumentAst full','preserve source','resourceCleanup'],
  ['text-redacted-copy / content-redacted-copy','marks, polygons and source fingerprint','filtered content and removal set','compilePdfFullCopy','reject unverifiable output','redaction-assets'],
  ['redaction-preview / model-preview','appearance id or model asset','applyPdfDocumentAstMutation on private snapshot','render from AST','discard draft','pdfModelPreview'],
  ['conformance-copy','profile and document restrictions','catalog override','compilePdfDocumentAst','block invalid profile','standard-archive'],
  ['scan-export / PDF','rasterized selected pages and optional recognized text','private scan AST and OCR layer','compilePdfDocumentAst full','no partial PDF','pdfScanCopy'],
  ['compressed-copy','unsigned writable document, safe image definitions','replace resolved image streams on a private AST','compilePdfDocumentAst full','no publication on stale source','pdfCompression'],
  ['page-source-copy','bounded input and format, explicit paper settings','independent source page AST before import','compilePdfDocumentAst full','reject unusable input before insertion','pdfSourcePages'],
  ['fast-web-copy','unsigned writable source and strict linearization checks','flatten inherited attributes in fresh object graph','compilePdfDocumentAst full, first-page xref and hints','no output','fastWebCopy'],
  ['print','selection and permissions','page labels on output tree','compilePdfDocumentAst / raster','no job','pdfBatchPrint'],
  ['pdfProtect','owner and signature checks','materializePdfDocumentAst + encryption policy','writePdfAes256ProtectedCopy','discard key and output','policy'],
  ['pdfSign / pdfTimestamp','revision, certificate, seed and byte range','candidate signature dictionary and reserved slot','compilePdfDocumentAst then fill slot in copy','no published file','signing-authorization'],
  ['undo / redo / recovery','history digest and base version','restore snapshot or revalidate recorded operation','serializePdfDocumentAst','do not move cursor','active-boundaries'],
];
const writers={
  applyPdfMutationToDocumentModel:'document/pdfDocumentAst document/pdfDocumentCompiler',
  applyPdfDocumentAstMutation:'compressed-copy page-source document/pdfZeroOffsetRecovery editing/pdfCleanScope editing/pdfDocumentEditor editing/pdfDocumentTimestamp editing/pdfPageCopy editing/pdfResourceCleanup editing/pdfRedactedCopy editing/pdfSigning model3d/pdfModelOverlay format pdf-conformance-copy',
  createAuthoredPdfAst:'blank-pdf scan-compose',
  editPdfDocumentAst:'editing/pdfDocumentSession editing/pdfDocumentSessionLifecycle',
  materializePdfDocumentAst:'document/pdfDocumentCompiler document/pdfPasswordProtection editing/pdfResourceCleanup format',
  writePdfAes256ProtectedCopy:'document/pdfPasswordProtection document/pdfPublicKeyProtection',
  // Static signing only compares a canonical round trip against the input.
  writePdfWithFullCrossReference:'document/pdfPasswordProtection editing/pdfSigningStaticQuality',
  createPdfIncrementalUpdate:'document/pdfDocumentCompiler',
  rewritePdfDocument:'document/pdfDocumentCompiler',
  compilePdfFullCopy:'document/pdfDocumentCompiler editing/pdfCleanCopy editing/pdfRedactedCopy',
  serializePdfDocumentAst:'compressed-copy editing/pdfDocumentSessionLifecycle',
  compilePdfDocumentAst:'blank-pdf fast-web-copy compressed-copy page-source scan-copy scan-compose pdf-conformance-copy format document/pdfDocumentCompiler editing/pdfDocumentTimestamp editing/pdfResourceCleanup editing/pdfSigning',
};

function auditWrites(extra=[]) {
  const names=new Set(),edges=[],seen=new Map();
  const root=resolve(tree,'growth.document.pdf','dist');
  const selectors=split('pdfDocumentEditor pdfDocumentSession pdfOptionalContentEditing pdfStructureEditing pdfFlattenEditing pdfOutlineEditing pdfNamedDestinationEditing pdfImagePlacementEditing');
  const relevant=new RegExp(Object.keys(writers).join('|'),'u');
  const files=readdirSync(root,{recursive:true}).filter(f=>f.endsWith('.js')).map(f=>[
    f.replaceAll('\\','/').replace(/^engine\/pdfRuntime\//u,'').slice(0,-3),readFileSync(resolve(root,f),'utf8')]);
  for(const [path,js] of [...files,...extra]) {
    const dispatch=selectors.some(s=>path==='editing/'+s);
    if(!dispatch && !relevant.test(js)) continue;
    const file=ts.createSourceFile(path+'.js',js,ts.ScriptTarget.Latest,true);
    const aliases=new Map();
    function visit(node) {
      if(dispatch && ts.isStringLiteralLike(node) && /^pdf\.[a-zA-Z0-9]+$/u.test(node.text)) names.add(node.text.slice(4));
      if(ts.isImportSpecifier(node) && node.propertyName) aliases.set(node.name.text,node.propertyName.text);
      if(ts.isCallExpression(node)) {
        const exp=node.expression;
        const local=ts.isPropertyAccessExpression(exp)?exp.name.text:ts.isElementAccessExpression(exp)?
          exp.argumentExpression.text:ts.isIdentifier(exp)?exp.text:undefined;
        const key=aliases.get(local)??local;
        if(Object.hasOwn(writers,key)) {
          assert.ok(split(writers[key]).includes(path),'Unregistered PDF writer '+key+' in '+path);
          if(!seen.has(key)) seen.set(key,new Set());
          seen.get(key).add(path);
          edges.push({path,writer:key,line:file.getLineAndCharacterOfPosition(node.getStart(file)).line+1});
        }
      }
      ts.forEachChild(node,visit);
    }
    visit(file);
  }
  for(const [key,paths] of Object.entries(writers)) assert.deepEqual([...(seen.get(key)??[])].sort(),split(paths),key);
  const operations=writes.flatMap(([group,commands,guard,run])=>split(commands).map(operation=>({
    group,operation,command:'pdf.'+operation,guard,run,
    editor:'editPdfDocumentAst',validate:'normalizeAstTarget / validatePdfCommand / validatePdfEditResult',
    mutation:'buildPdfMutation / applyPdfDocumentAstMutation',compiler:'serializePdfDocumentAst / compilePdfDocumentAst',
    failure:'throw before publication, discard staged prefix, report operationIndex for batch',
  })));
  assert.deepEqual(operations.map(op=>op.operation).sort(),[...names].sort());
  return {operations,derivatives,edges};
}
test('PDF-K-031 inventory dispatched intents, AST materialization, compilation and full-copy writers',async()=>{
  const graph=auditWrites();
  assert.throws(()=>auditWrites([['bypass',"import {rewritePdfDocument as direct} from './writer.js';direct(model);"]]),/Unregistered PDF writer/u);
  const file='pdf-50-canal-native-links-bookmarks-and-text.pdf',bytes=sample(file),tree=parse(bytes);
  const {previewPdfDocumentCommand,previewPdfDocumentAstCommand}=await engine('editing/pdfDocumentSession');
  const rotation={operation:'setPageGeometry',pageNumber:1,rotation:90};
  const model=previewPdfDocumentCommand(tree.model,rotation);
  const candidate=previewPdfDocumentAstCommand(tree,rotation);
  assert.equal(model.getPages()[0].rotation,90);
  assert.equal(candidate.model.getPages()[0].rotation,90);
  assert.equal(tree.model.getPages()[0].rotation,0);
  assert.equal(parse(compile(candidate)).model.getPages()[0].rotation,90);
  const invalid={operation:'batch',edits:[rotation,{...rotation,rotation:91}]};
  for(const run of [()=>previewPdfDocumentCommand(tree.model,invalid),()=>previewPdfDocumentAstCommand(tree,invalid)])
    assert.throws(run,e=>e.operationIndex===1 && /rotation/u.test(e.message));
  assert.deepEqual(compile(tree),bytes);
  const {compilePdfFullCopy}=await engine('document/pdfDocumentCompiler');
  assert.throws(()=>compilePdfFullCopy(tree.model,()=>({})));
  assert.throws(()=>compilePdfFullCopy(tree,()=>{throw new Error('stale removal plan');}),/stale removal/u);
  assert.deepEqual(compile(tree),bytes);
  const desktop=new Set(desktopRoutes());
  for (const row of [...Object.values(tools), ...groups, ...declarations, ...writes, ...derivatives]) {
    const check=row.at(-1);
    if (!desktop.has(check)) {
      assert.ok(readFileSync(new URL('./'+check+'.mjs',import.meta.url)).length,check);
    }
  }
  save('writers',{...graph,file,original:sha(bytes),candidate:sha(compile(candidate)),rolledBack:sha(compile(tree))});
});
