import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync,readdirSync} from 'node:fs';
import {resolve} from 'node:path';
import ts from 'typescript';
import {save,sha,engine,parse,compile,sample} from './pdf-core-runtime.mjs';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const source=(pkg,path)=>readFileSync(resolve(tree,pkg,'dist',path+'.js'),'utf8');
const service=source('growth.documents','documents');
const format=source('growth.document.pdf','format');
const split=s=>s.trim().split(/\s+/u).sort();

// Each declaration names an executable case. The read perimeter is shared by the
// tool dispatcher and selections, with separate identifiers for disk snapshots.
const tools={
  document_open:['authorized workspace or scoped attachment','open','version','core-access'],
  document_read:['owner, reference and copy','readPdfSnapshot / readPdfAgentAst','snapshot','core-access'],
  document_render:['owner, reference, copy and resource snapshot','renderImage / asset or render','snapshot','core-ast'],
  document_edit:['revision, scope, mode and PDF policy','editPdf / command / editPdfDocumentAst','revision','core-intents'],
  document_save:['revision, workspace and disk identity','save / serialize / compilePdfDocumentAst','version','ast-save'],
  document_create:['write path and no overwrite','createBlankPdf / compilePdfDocumentAst','version','core-layout'],
};
const groups=[
  ['source','open status mode discard','core-recovery'],
  ['queries','preview resource','core-access'],
  ['edit','command pdfEdit','core-intents'],
  ['output','save download','ast-save'],
  ['compose','scanSources scanCreate','core-layout'],
  ['security','pdfProtect','core-policy'],
  ['sign','pdfSign pdfTimestamp pdfSigningTargets','signature-revisions'],
  ['identities','pdfSigningCertificates pdfSigningImport pdfSigningRename pdfSigningRemove','pdfCertificate'],
];
const separateOperations={
  cancelPptxOpen:'owner.presentationEditors.cancel(',recoverPptx:'owner.recoverPptx(',
  releasePptxEditor:'owner.releasePptxEditor(',sheetPresence:'owner.sheetPresence(',
};
const declarations=[
  ['agent','pdf-agent-ast','core-access'],
  ['assistive','pdf-accessible-page','core-permissions'],
  ['images','pdf-image-export','core-images'],
  ['presentation','workbench page-thumbnail model-preview alternate-presentation-preview process-screen-proof profile-inspection rich-media-view embedded-link','pdfAst'],
  ['security','security signatures signed-revision actions','core-policy'],
  ['read','text search search-matches','core-ast'],
  ['compare','compare-pdf compare-pdf-page','core-output-sources'],
  ['review','annotation-appearances annotation-data annotation-import-preview form-data form-data-import-preview','pdfFormValidation'],
  ['preview','contents-plan page-import-preview page-decoration-draft image-replacement-preview pdf-edit-plan','core-preflight'],
  ['page decoration targets: copy and modify allowed, selected role on the current AST','page-decorations','pdfDecorations'],
  ['source page: selected workspace input, format and size limits, independent authored AST','page-source-copy','pdfSourcePages'],
  ['image compression: copy and modify permitted, unsigned document and same revision before publishing','compressed-copy','pdfCompression'],
  ['page watermarks: unique authored streams for the active revision','page-watermarks','core-watermarks'],
  ['table boundary review: page AST, inferred separators and independent editable cells','table-boundary-review','core-table-boundaries'],
  ['finalization: selected forms and annotations or a byte-identical signed copy','finalization-review finalized-copy','core-finalization'],
  ['watermark PDF copy: reviewed range, group, text and unsigned source','watermark-copy','core-watermark-copies'],
  ['label draft: modify permitted, one range on a private AST','page-label-draft','core-draft-policies'],
  ['OCR draft: copy and modify permitted, one matching candidate page on a private AST','ocr-write-preview','core-draft-policies'],
  ['OCR suggestion removal: current branch and original line id','ocr-drop-candidate','core-ocr-drop'],
  ['display tile: approved device, target and bounds','pdf-display-tile','display-target'],
  ['text','inline-text-draft text-block-layout text-font-replacement text-format-preview text-style-source','core-layout'],
  ['searchable PDF copy: checked candidates and unsigned writable source','ocr-layer-copy','local-desktop'],
  ['ocr','ocr ocr-block-prepare ocr-languages scan-prepare scan-preview scan-export','core-ocr'],
  ['page source','pdf-import-source','core-page-imports'],
  ['convert','pdf-output-input pdf-output-origin pdf-output-tables','core-output-sources'],
  ['editable slide layers: copy permission, source page and scale','pdf-pptx-layers','core-output-sources'],
  ['print','output-proof-options output-proof','output-proof'],
  ['rewrite','clean-copy clean-copy-options conformance-copy conformance-copy-options fast-web-copy fast-web-options form-fields-copy annotation-flatten-copy page-copy resource-cleanup-copy resource-cleanup-options','core-policy'],
  ['redaction','content-redacted-copy redacted-copy-verification redaction-plan redaction-preview text-redacted-copy text-redaction-options','core-policy'],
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

test('PDF-K-230 the desktop runner must not shadow an existing PDF scenario',()=>{
  const file=new URL('./check-desktop.mjs',import.meta.url);
  const unit=ts.createSourceFile(file.pathname,readFileSync(file,'utf8'),ts.ScriptTarget.Latest,true,ts.ScriptKind.JS);
  const registries=[];
  function visit(node) {
    if(ts.isVariableDeclaration(node)&&node.name.getText()==='modules'&&ts.isObjectLiteralExpression(node.initializer)){
      const props=node.initializer.properties.filter(ts.isPropertyAssignment);
      if(props.some(prop=>prop.name.text==='pdfScope'))registries.push(props.map(prop=>prop.name.text));
    }
    ts.forEachChild(node,visit);
  }
  visit(unit);
  assert.equal(registries.length,1);
  const [keys]=registries;
  assert.deepEqual(keys.filter((key,i)=>keys.indexOf(key)!==i),[]);
  save('desktop-routes',keys.sort());
});

test('PDF-K-011/020/031 all built document tools, operations and PDF views must have a source declaration',()=>{
  const file=ts.createSourceFile('documents.js',service,ts.ScriptTarget.Latest,true);
  const names=[],operations=[];
  function visit(node) {
    if(ts.isCallExpression(node) && node.expression.getText(file)==='documentTool') {
      const name=node.arguments[0];
      assert.ok(name && ts.isStringLiteralLike(name),'all document tool names must be statically registered');
      names.push(name.text);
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
    assert.match(readFileSync(new URL('./check-pdf-'+row[2]+'.mjs',import.meta.url),'utf8'),new RegExp(key));
  }
  assert.throws(()=>ensure(projectionNames(format+"\nif(request.view==='unregistered') return 1;"),declarations));
  const starts=service.indexOf("documentTool('document_read'");
  const block=service.slice(starts,service.indexOf("documentTool('document_render'",starts));
  assert.ok(starts>0 && block.includes('readPdfSnapshot('));
  assert.equal(block.match(/pdfQuery\(/gu)?.length,2);
  // The saved workbook branch rechecks its source file on disk after each read.
  const savedWorkbook=block.indexOf('await readWorkbookAst(args, { id, ...document }');
  const endWorkbook=block.indexOf(' : await provider.project(id, { ...readRequest(',savedWorkbook);
  assert.ok(savedWorkbook>block.indexOf('await pdfQuery({ id, ...document }') && endWorkbook>savedWorkbook);
  const workbookOnly=block.slice(savedWorkbook,endWorkbook);
  assert.doesNotMatch(workbookOnly,/pdf/iu);
  const versionCheck='versionOf(this.files.readFileSync(path))';
  assert.ok(workbookOnly.includes(versionCheck));
  assert.doesNotMatch(block.replace(versionCheck,''),/readFileSync|\.serialize\(|createPreviewSnapshot|extractPdf/u);
  const reference=source('growth.documents','reference-selection');
  const branch=reference.slice(reference.indexOf('function pdfSelection'),reference.indexOf('function readOfficeSelection'));
  assert.match(branch,/view:\s*'pdf-agent-ast'/u);
  assert.doesNotMatch(branch,/readFileSync|\.serialize\(|workbench/u);
  const report={tools,groups,declarations,views,separateOperations,hashes:{service:sha(service),format:sha(format),reference:sha(reference)},
    selection:['session owner and content rights','readReferenceSelection / selection','selectionVersion','core-access'],
    goal:['saved path only','readPdfSnapshot / readPdfAgentAst','snapshot','core-access'],
    replay:['document and command digests','history / editPdfDocumentAst','revision','core-recovery']};
  save('routes',report);
});

// Inventory every dispatched operation, including commands recognized by separate
// validators. Changes to dispatch or to a writer must update the inventory.
const writes=[
  ['decorations','removePageDecoration','selected page, role and current decoration group','pdfDecorations'],
  ['decorations','removePageWatermark','unique authored group and stream on the selected page','core-watermarks'],
  ['text','appendText replaceText replaceTextWithFont reflowTextBlock setTextBlockGeometry setTextStyle clearTextStyle','glyphs, encoding, metrics and clearance','core-text'],
  ['inferred table','replaceTableCellText','confirmed boundaries and post-edit table identity','core-tables'],
  ['ocr','writeOcrTextLayer writeOcrEditableBlocks editOcrBlock','source page and block ownership','core-ocr'],
  ['page composition','stitchPages','placed regions, inherited resources and live link destinations','core-stitch'],
  ['page tree','insertBlankPage importPages keepPages movePage deletePage duplicatePage transformPageContent setPageGeometry setPageLabelRange deletePageLabelRange setPageBackground setPagePresentation setPageTabOrder','page origins, references, geometry and final count','core-structure'],
  ['navigation','addNamedDestination deleteNamedDestination updateNamedDestination addOutlineItem deleteOutlineItem updateOutlineItem setOutlineItemOpen moveOutlineItem writeContentsPage','name tree, parent and destination','linked-contents'],
  ['review','addCaretAnnotation addFileAttachmentAnnotation addFreeTextAnnotation addInkAnnotation addLinkAnnotation addPopupAnnotation addRedactAnnotation addReplyAnnotation addShapeAnnotation addStampAnnotation addTextAnnotation addTextMarkupAnnotation deleteAnnotation flattenAnnotations importAnnotations moveAnnotation setAnnotationFlags setAnnotationState updateAnnotationReviewMetadata updateCaretAnnotation updateFileAttachmentAnnotation updateFreeTextAnnotation updateInkAnnotation updateLinkAnnotation updatePopupAnnotation updateRedactAnnotation updateShapeAnnotation updateStampAnnotation updateTextAnnotation updateTextMarkupAnnotation','subtype, ownership and geometry','core-policy'],
  ['form','addFormField deleteFormFields duplicateFormField executeFormAction flattenFields importFormData resetForm setFormAction setFormFieldValue setSignatureAppearance updateFormField','field tree, flags, values and action policy','core-fields'],
  ['images','addImage addImageWatermark deleteImage replaceImage replaceImageDefinition replaceImageOccurrence setImageCrop setImageOpacity setImagePlacement','resource identity, scope and transform','core-images'],
  ['object matrices','transformFormInstance transformPageObjects transformVectorShape','current revision, parent matrix, occurrence, invertibility and group boundaries','core-oblique'],
  ['paths and forms','addReusableForm addVectorShape deleteFormInstance deleteVectorPath detachFormInstance groupVectorShapes moveVectorShape orderVectorShape placeReusableForm setFormInstanceFill setVectorOutline setVectorVertices ungroupVectorShapes','occurrence path, group and graphics state','core-nested'],
  ['semantics','setStructureElement setStructureOrder setStructureTableHeaders tagContent setDocumentPartRanges','structure references and owner page','tagged-page-order'],
  ['layers','applyOptionalContentConfiguration setOptionalContentBaseState setOptionalContentGroupLocked setOptionalContentGroupVisibility','layer, configuration and locks','core-layers'],
  ['files','addAttachment deleteAttachment setAttachmentCollectionValues setAttachmentThumbnail setCollectionFolderThumbnail setCollectionFolderValues updateAttachment','file specification, folder and embedded resource','core-passive'],
  ['media','addEmbeddedMedia setClassic3dNodeVisibility setClassic3dPlacement setModelAnimationSpeed setModelMeasurementCaption setRichMediaInitialView','media annotation and asset references','pdfModelPreview'],
  ['catalog','setCatalogMetadata setLegacyProcessCurve setMetadata setOpenView setProcessScreenOrigin setRequirementPenalty setViewerPreferences useDefaultProcessScreen','catalog, print settings, metadata types','core-intents'],
];
const derivatives=[
  ['finalized-copy','reviewed fields, annotations and signature state','previewPdfDocumentAstCommand on private tree','compilePdfDocumentAst or preserve signed bytes','no overwrite, no invalidation','core-finalization'],
  ['watermark-copy','chosen pages, independent marked stream, permissions','previewPdfDocumentAstCommand','compilePdfDocumentAst full','no copy if restricted or no matching target','core-watermark-copies'],
  // input, check, AST effect, compiler, rejection, regression
  ['zero-offset recovery','source version and single complete xref table','quarantined objects and detached optional links','compilePdfDocumentAst full and strict graph check','no overwrite','core-zero-xref'],
  ['blank / scanCreate','page geometry, source resolution','createAuthoredPdfAst','compilePdfDocumentAst','no output','scan'],
  ['page-copy / form-fields-copy / annotation-flatten-copy','selected pages, annotations or fields and permissions','previewPdfDocumentAstCommand','compilePdfDocumentAst full','no copy','pageCopies'],
  ['clean-copy','metadata, attachment ids, layers, scripts, field values, comments and signature policy','isolated AST scope edits + removal plan','compilePdfFullCopy','stale plan rejected','cleanup'],
  ['resource-cleanup-copy','resource references and policy','fork with pruned resource dictionaries','compilePdfDocumentAst full','preserve source','resourceCleanup'],
  ['text-redacted-copy / content-redacted-copy','marks, polygons and source fingerprint','filtered content and removal set','compilePdfFullCopy','reject unverifiable output','redaction-verifiers'],
  ['redaction-preview / model-preview','appearance id or model asset','applyPdfDocumentAstMutation on private snapshot','render from AST','discard draft','pdfModelPreview'],
  ['conformance-copy','profile and document restrictions','catalog override','compilePdfDocumentAst','block invalid profile','conformance-copy'],
  ['scan-export / PDF','rasterized selected pages and optional recognized text','private scan AST and OCR layer','compilePdfDocumentAst full','no partial PDF','pdfScanCopy'],
  ['compressed-copy','unsigned writable document, safe image definitions','replace resolved image streams on a private AST','compilePdfDocumentAst full','no publication on stale source','pdfCompression'],
  ['page-source-copy','bounded input and format, explicit paper settings','independent source page AST before import','compilePdfDocumentAst full','reject unusable input before insertion','pdfSourcePages'],
  ['fast-web-copy','unsigned writable source and strict linearization checks','flatten inherited attributes in fresh object graph','compilePdfDocumentAst full, first-page xref and hints','no output','fastWebCopy'],
  ['print','selection and permissions','page labels on output tree','compilePdfDocumentAst / raster','no job','pdfBatchPrint'],
  ['pdfProtect','owner and signature checks','materializePdfDocumentAst + encryption policy','writePdfAes256ProtectedCopy','discard key and output','protected-edit'],
  ['pdfSign / pdfTimestamp','revision, certificate, seed and byte range','candidate signature dictionary and reserved slot','compilePdfDocumentAst then fill slot in copy','no published file','core-signing'],
  ['undo / redo / recovery','history digest and base version','restore snapshot or revalidate recorded operation','serializePdfDocumentAst','do not move cursor','core-recovery'],
];
const writers={
  applyPdfMutationToDocumentModel:'document/pdfDocumentAst document/pdfDocumentCompiler',
  applyPdfDocumentAstMutation:'compressed-copy page-source document/pdfZeroOffsetRecovery editing/pdfCleanScope editing/pdfDocumentEditor editing/pdfDocumentTimestamp editing/pdfPageCopy editing/pdfResourceCleanup editing/pdfRedactedCopy editing/pdfSigning model3d/pdfModelOverlay format pdf-conformance-copy print-page-labels',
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
  compilePdfDocumentAst:'blank-pdf fast-web-copy compressed-copy page-source scan-copy scan-compose print-page-labels pdf-conformance-copy format document/pdfDocumentCompiler editing/pdfDocumentTimestamp editing/pdfResourceCleanup editing/pdfSigning',
};

function auditWrites(extra=[]) {
  const names=new Set(),edges=[],seen=new Map();
  const root=resolve(tree,'growth.document.pdf','dist');
  const selectors=split('pdfDocumentEditor pdfDocumentSession pdfOptionalContentEditing pdfStructureEditing pdfFlattenEditing');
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
  const rotation={kind:'pdf.setPageGeometry',pageNumber:1,rotation:90};
  const model=previewPdfDocumentCommand(tree.model,rotation);
  const candidate=previewPdfDocumentAstCommand(tree,rotation);
  assert.equal(model.getPages()[0].rotation,90);
  assert.equal(candidate.model.getPages()[0].rotation,90);
  assert.equal(tree.model.getPages()[0].rotation,0);
  assert.equal(parse(compile(candidate)).model.getPages()[0].rotation,90);
  const invalid={kind:'document.batch',commands:[rotation,{...rotation,rotation:91}]};
  for(const run of [()=>previewPdfDocumentCommand(tree.model,invalid),()=>previewPdfDocumentAstCommand(tree,invalid)])
    assert.throws(run,e=>e.operationIndex===1 && /rotation/u.test(e.message));
  assert.deepEqual(compile(tree),bytes);
  const {compilePdfFullCopy}=await engine('document/pdfDocumentCompiler');
  assert.throws(()=>compilePdfFullCopy(tree.model,()=>({})));
  assert.throws(()=>compilePdfFullCopy(tree,()=>{throw new Error('stale removal plan');}),/stale removal/u);
  assert.deepEqual(compile(tree),bytes);
  save('writers',{...graph,file,original:sha(bytes),candidate:sha(compile(candidate)),rolledBack:sha(compile(tree))});
});
