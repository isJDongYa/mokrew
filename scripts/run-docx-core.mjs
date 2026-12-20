import { documentRunEvidence } from './document-run-evidence.mjs';
import { docxSuites, followups, schemaChecks } from './docx-suites.mjs';
import { tree, buildId } from './document-check.mjs';
// After npm run build, set MOKREW_TEST1_DIR and run:
// node scripts/run-docx-core.mjs [smoke|objects|ranges|stress|desktop|full|replay]
// "ranges" runs after changing shared range, story or hit-testing code.
// replay [suite ...] limits replay to selected suites. To compare an earlier
// installation on exactly those commands, set MOKREW_DOCX_REFERENCE_TREE.
// Optional desktop scenario names limit only the Electron portion, e.g.
// node scripts/run-docx-core.mjs ranges coreColumns coreClusters
import { spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { cpSync, existsSync, mkdirSync, mkdtempSync, realpathSync, readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs';
import { join, resolve, relative } from 'node:path';
import { fileURLToPath } from 'node:url';

const root=fileURLToPath(new URL('../',import.meta.url));
const testRoot=process.env.MOKREW_TEST1_DIR;
const profile=process.argv[2] ?? 'smoke';
const smoke='agent-read boundary command-catalog core direct-ast docx-layers shared-command versions'.split(' ');
const ranges='agent-read boundaries comment-ast control-design core direct-ast field-pagination page-stories-ast positions projection-edges story-edges structure-edges text-boxes'.split(' ');
const groups={smoke, ranges, stress:['core','corpus'], objects:[], desktop:[], full:[], replay:[]};
if(!Object.hasOwn(groups,profile)) throw new Error('Choose '+Object.keys(groups).join(', '));
if(!testRoot) throw new Error('Set MOKREW_TEST1_DIR to your local test1 directory');

if(!existsSync(join(tree,'node_modules/@mokrew/growth.document.docx/dist'))) throw new Error('Build this worktree with npm run build first');
const area=resolve(process.env.MOKREW_DOCX_CHECK_OUTPUT ?? join(root,'tmp/docx-core'));
mkdirSync(area,{recursive:true});
const out=mkdtempSync(join(area,profile+'-'));
console.log(out);
const fixture='__echoink_document_fixtures__';
const samples=join(out,'samples');
const docx=join(fixture,'docx');
const record=(path,data)=>writeFileSync(join(out,path),JSON.stringify(data,null,2)+'\n');
const read=path=>JSON.parse(readFileSync(path));
const hash=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
const sources=readdirSync(join(testRoot,docx)).filter(name=>statSync(join(testRoot,docx,name)).isFile());
const hashes=Object.fromEntries(sources.map(name=>[name,hash(join(testRoot,docx,name))]));
record('input-hashes.json',hashes);
const replay=profile==='replay';
const full=profile==='full'||replay;
const desktop=profile==='desktop'||profile==='ranges';
if(profile!=='desktop'){
  const folders=[docx,'files','__echoink_docx_e2e__'];
  if(full) folders.push(...['xlsx','pptx','pdf'].map(f=>join(fixture,f)));
  for(const part of folders)cpSync(join(testRoot,part),join(samples,part),{recursive:true,dereference:true});
}
const suites=docxSuites();
const focused=replay ? process.argv.slice(3) : [];
const selected=focused.length ? [...new Set(['command-catalog', ...focused])] :
  full ? [...suites.keys()] : profile==='objects' ? [...suites.keys()].filter(n=>!smoke.includes(n)&&n!=='corpus'&&n!=='cross-suite') :
  [...groups[profile]];
if (!full && profile!=='desktop' && !selected.includes('docx-local')) selected.push('docx-local');
for (const name of selected) if (!suites.has(name)) throw new Error('Unknown DOCX suite ' + name);
record('plan.json',{build:buildId(),profile,focused,selected:Object.fromEntries(selected.map(name=>[name,suites.get(name)]))});
const skipped=[
  {suite:'schema checks',checks:schemaChecks,reason:'Run with separate versioned schema inputs'},
  {suite:'system-ime',reason:'Needs a configured macOS input source and IME helper'},
  {suite:'external-reference',reason:'Requires a local reference application and print environment'},
];
if(!desktop)skipped.push({suite:'desktop',reason:'Run the desktop profile separately with an isolated Electron binary'});
const env={...process.env,MOKREW_TEST1_DIR:resolve(testRoot),MOKREW_DOCUMENT_TREE:tree,MOKREW_DOCX_VERIFY_AST:'1'};
const results=[], records=[];
const run=async(name,checklist,dependent)=>{
  const dest=join(out,checklist?'desktop':'',name);
  const artifacts=join(dest,'artifacts'),tmp=join(dest,'tmp');
  for(const folder of [artifacts,tmp])mkdirSync(folder,{recursive:true});
  const source=checklist?'scripts/check-desktop.mjs':dependent?'scripts/docx-checks/'+name+'.mjs':suites.get(name);
  const args=dependent?.args ?? (checklist?[process.env.MOKREW_DOCX_APP ?? '.']:source.startsWith('tests/')?[]:
    name==='field-revisions'?[artifacts]:[samples,artifacts]);
  // Instrument the driver, keeping Node preloads out of Electron subprocesses.
  // This test asserts that opening a document cannot fetch its linked media.
  // Resolve symlinks first so the loader needs no access to their ancestors.
  const offline=source==='scripts/docx-checks/parts/offline.mjs';
  const access=offline?['--permission',...[root,tree,samples,dest].map(path=>'--allow-fs-read='+realpathSync(path)),
    '--allow-fs-write='+realpathSync(dest)]:[];
  const params=[...access,...(checklist?['--import','./scripts/docx-command-trace.mjs']:[]),...(name==='cross-suite'?['--test-name-pattern=DOCX|[Ww]ordprocessingML']:[]),source,...args];
  const isolated=checklist?{MOKREW_DOCUMENT_CHECKLIST:checklist,MOKREW_DOCX_SCENARIO:name,
    MOKREW_DOCX_SCENARIO_ONLY:'1',MOKREW_CHECKLIST_SAVED:artifacts,MOKREW_TEST_SCREENSHOTS:artifacts}:
    {MOKREW_CHECKLIST_SAVED:artifacts,MOKREW_TEST1_DIR:samples};
  const scriptHash=hash(join(root,source));
  const start=Date.now();
  const child=spawn(process.execPath,params,{cwd:root,timeout:replay?600000:300000,env:{...env,...isolated,...(offline?{MOKREW_DOCUMENT_TREE:realpathSync(tree)}:{}),TMPDIR:tmp,MOKREW_DATA_DIR:join(tmp,'data'),
    MOKREW_DEFAULT_WORKSPACE_DIR:join(tmp,'workspace'),MOKREW_DOCX_TRACE_DIR:join(dest,'trace'),
    ...(replay?{MOKREW_DOCX_REPLAY_DIR:join(dest,'replays')}:{}),
    NODE_OPTIONS:checklist?'':'--import=./scripts/docx-command-trace.mjs'+(replay?' --import=./scripts/docx-replay-probe.mjs':'')}});
  const log=[];
  for(const stream of [child.stdout,child.stderr])stream.on('data',chunk=>log.push(chunk));
  const code=await new Promise(res=>child.once('close',n=>res(n??124)));
  const output=Buffer.concat(log).toString();
  writeFileSync(join(dest,'run.log'),output);
  const status=code||(/^ℹ tests 0$/mu.test(output)?1:0);
  writeFileSync(join(dest,'status.txt'),status+'\n');
  const item=[name,status,args];
  results.push(item);
  records.push({name,script:source,scriptHash,code:status,directory:relative(out,dest)});
  console.log(name,status,Date.now()-start+'ms');
  for (const child of followups(name,artifacts)) {
    if (status) skipped.push({suite:child.task,reason:'Failed prerequisite '+name});
    else await run(child.task, undefined, child);
  }
  return item;
};
const queue=[...selected];
async function worker(){while(queue.length)await run(queue.shift())}
await Promise.all(Array.from({length:profile==='stress'?1:3},worker));

if(desktop){
  const electron=env.MOKREW_DOCX_APP ?? env.MOKREW_ELECTRON;
  if(!electron||!existsSync(electron))skipped.push({suite:'desktop',reason:'Missing MOKREW_ELECTRON for this worktree'});
  else {
    const scenarios={coreRoundtrip:'42',coreHistory:'42',coreComposition:'42',coreReflow:'42',coreReflowEdges:'42',coreDependencies:'42',sharedCommand:'42',paperInput:'38',paperCellEditing:'38',
      paperContentWidgets:'38',paperBox:'38',paperCommentCards:'38',paperReflow:'38',localImeReflow:'38',paperGraphemes:'38',
      coreActors:'38',coreNested:'38',localSplit:'38',paperInputLoad:'38',protectedCommands:'42',paperRepeatedHeader:'38',
      ocText:'38',ocDesign:'38',ocEntry:'38',ocDate:'38',ocDrop:'38',ocCheck:'38',ocPhoto:'38',ocBlock:'38',ocRepeat:'38',ocGrid:'38',ocMetrics:'38',
      coreInputBurst:'38',corePageTyping:'38',corePageAnchor:'38',paperGlyphHits:'38',
      paperPlaceholder:'38',paperTrackedEditing:'38',localFooterLinks:'38',auxiliary:'38',paperAuthoredTheme:'38',
      localControlBoundaries:'38',localFontSources:'38',corePageStories:'38',corePictureGeometry:'38',
      watermark:'41',compatibility:'42',paperPathPoints:'38',shapeGuides:'43',tableBorders:'41',localDrag:'38',paperLinkedBox:'38',nativeGrouping:'44',printFields:'45',paperShapeTransform:'38',paperShapeAdjustment:'38',paperWritingDirections:'38',localCellDirections:'38',localTransferEdges:'38',localClipboardList:'38',localImport:'38',paperTableBorderTool:'38',localTablePen:'38',paperInlineEquation:'38',localEquation:'38',localContentsPreview:'38',localReferences:'38',localCaptionOrder:'38',paperTextDrag:'38',paperPasteSplit:'38',
      themes:'41',numbering:'41',controls:'41',paperList:'38',
      localShapeGallery:'38',localPlace:'38',topCompare:'38',topComparisonReport:'38',
      coreOverlayTargets:'38',coreThemePrint:'38',coreScaling:'38',coreDecimal:'38',coreLineTrace:'38',coreCollected:'38',coreRelocate:'38',coreOffscreen:'38',coreBand:'38',coreNavigation:'38',coreGridPitch:'38',coreInitial:'38',coreFloatClearance:'38',coreBookTargets:'38',coreReturnToBody:'38',coreLines:'38',coreFrames:'38',coreLegacyFlags:'38',coreFormula:'38',coreJobRange:'38',coreJobBooklet:'38',coreJobReview:'38',coreJobDevice:'38',coreTransfer:'38',coreStoryChain:'38',coreSpoken:'38',coreCellEdges:'38',coreVertical:'38',coreComposite:'38',coreMatrix:'38',coreContentsWidth:'38',coreWindowCycles:'38',coreTableZoom:'38',corePageAssets:'38',coreImposition:'38',coreMixedBaseline:'38',coreNoteShift:'38',coreNoteNotice:'38',coreSearchablePdf:'38',paperOverlayTheme:'38',localPagePaint:'38',localOverlayModes:'38',coreSectionInstances:'38',corePageLimits:'38',coreTableFlow:'38',coreFloatingFlow:'38',coreHeaderFlow:'38',topHeaderEntry:'38',headerThreeSections:'38',headerMissingFirst:'38',headerMissingEven:'38',headerMissingDefault:'38',headerTallFooter:'38',storyLifecycle:'38',storyOffsets:'38',storyOptions:'38',storyNavigation:'38',storyRestart:'38',storyLifecycleMixed:'38',storyOffsetsMixed:'38',storyOptionsMixed:'38',storyUnlinkHeader:'38',storyUnlinkFooter:'38',storyDeleteHere:'38',storyDeleteAll:'38',storyTidalVariants:'38',storyPaperMenu:'38',storyPaperMenuMixed:'38',storyDeleteSection:'38',storyPaperSpan:'38',storyPaperLayout:'38',paragraphLayoutEnds:'38',storyMathDetails:'38',chartAxisRepair:'38',fontPicker:'38',fontMissing:'38',fontFamilyFaces:'38',anchorWrapFlow:'38',anchorMirrorFlow:'38',paragraphDraft:'38',paragraphIndents:'38',paragraphSpacing:'38',tableSurface:'38',tableSurfaceSelection:'38',tableSurfaceSplit:'38',tableSurfaceInsert:'38',tableSurfaceDelete:'38',tableSurfaceProperties:'38',tableSurfaceClip:'38',ribbonComments:'38',ribbonResolve:'38',ribbonBatch:'38',ribbonTracking:'38',ribbonDisplay:'38',ribbonReject:'38',fontCheckDraft:'38',fontCheckScript:'38',fontCheckColor:'38',fontCheckDefault:'38',fontCheckEffects:'38',fontCheckBaseline:'38',fontCheckSize:'38',fontCheckSizeMenu:'38',fontCheckBidi:'38',fontCheckFace:'38',fontCheckCase:'38',ribbonBatchReject:'38',ribbonCommentAdd:'38',paragraphGrid:'38',paragraphBaseline:'38',tableSurfaceBands:'38',tableSurfaceShift:'38',tableSurfaceGeometry:'38',paragraphDirection:'38',ribbonFilters:'38',fontCheckHidden:'38',fontCheckMark:'38',tableSurfaceAlign:'38',tableSurfaceQuick:'38',ribbonProtect:'38',paragraphShading:'38',paragraphEdges:'38',paragraphShared:'38',paragraphBorderDialog:'38',fontCheckParagraphMarks:'38',fontCheckTheme:'38',ribbonNavigation:'38',ribbonMoves:'38',tableSurfaceRowCopy:'38',fontCheckUnderline:'38',fontCheckStrike:'38',fontCheckPosition:'38',fontCheckLineColor:'38',fontCheckMarker:'38',fontCheckInk:'38',ribbonCommentSteps:'38',tableSurfaceAuto:'38',tableSurfaceDistribute:'38',ribbonCommentPane:'38',tableRibbonContext:'38',tableRibbonRows:'38',tableRibbonColumns:'38',tableRibbonRemove:'38',tableRibbonMerge:'38',tableRibbonHeaders:'38',tableRibbonFlow:'38',tableRibbonSizes:'38',tableRibbonProperties:'38',tableRibbonAlign:'38',tableRibbonPen:'38',tableRibbonFit:'38',tableRibbonStyleBorder:'38',tsBorders:'38',tsShared:'38',tsFill:'38',tsContext:'38',tsStyle:'38',tsRows:'38',tsColumns:'38',tsCatalog:'38',tsPen:'38',tsPrint:'38',ribbonToc:'38',ribbonLevels:'38',ribbonRefresh:'38',ribbonFootnotes:'38',ribbonEndnotes:'38',ribbonNoteOptions:'38',ribbonCaption:'38',ribbonXref:'38',tableRibbonWide:'38',miniCopy:'38',miniPaste:'38',miniOptions:'38',miniFamily:'38',miniSize:'38',miniGrow:'38',miniShrink:'38',miniCut:'38',miniBrush:'38',miniBold:'38',miniItalic:'38',miniUnderline:'38',miniMark:'38',miniMarkOptions:'38',miniColor:'38',miniColorOptions:'38',miniSpacing:'38',miniAlign:'38',miniPlain:'38',miniSpecial:'38',miniContextBrush:'38',miniContextComment:'38',miniContextFont:'38',miniContextParagraph:'38',miniContextLink:'38',ribbonNoteRules:'38',ribbonNoteMarks:'38',ribbonFigures:'38',ribbonAppearance:'38',tableRibbonTransform:'38',tableRibbonShift:'38',tableRibbonMeta:'38',tableRibbonSort:'38',tableRibbonFormula:'38',tableRibbonDirection:'38',tableRibbonStyles:'38',tableRibbonFloating:'38',miniSource:'38',miniDestination:'38',miniPlainMenu:'38',miniPlainShortcut:'38',miniDefaults:'38',tableRibbonLayout:'38',tableRibbonRowProps:'38',tsWeight:'38',tsCompound:'38',miniRich:'38',miniPersistent:'38',closeDiscard:'38',closeKeys:'38',closeBlock:'38',tabCloseSingle:'38',tabCloseOther:'38',tabCloseAll:'38',wordTabSave:'38',wordTabSaveAs:'38',tabClosePin:'38',tabCloseRight:'38',rbBlankPortrait:'38',rbBlankLandscape:'38',rbPage:'38',rbColumn:'38',rbLine:'38',rbNext:'38',rbContinuous:'38',rbOdd:'38',rbEven:'38',rbNative:'38',rbNormal:'38',rbNormalEnd:'38',rbMixedWide:'38',rbMixedTall:'38',rbParity:'38',rbCover:'38',tableGridInput:'38',tableGridKeys:'38',tableGridDrag:'38',tableGridMerge:'38',tableGridClear:'38',tableGridProtected:'38',tableGridScroll:'38',tableGridRepeat:'38',tableGridSplit:'38',tableGridBands:'38',tableGridMany:'38',tableGridNested:'38',tableGridSparse:'38',tableGridSole:'38',tableGridMove:'38',tableGridPlus:'38',tableGridResize:'38',tableGridMinimum:'38',tableGridPaint:'38',tableGridFormat:'38',tableGridContext:'38',tableGridTall:'38',tableGridCopy:'38',tableGridFloat:'38',tableGridRuler:'38',numberHeader:'38',numberFooter:'38',numberMirror:'38',numberOptions:'38',storyLinkOptions:'38',storyDeleteOptions:'38',storyAutoText:'38',storyRuleOptions:'38',storyPhoto:'38',storyPageTab:'38',storyPageTarget:'38',wordQuickMenu:'38',wordQuickNames:'38',wordQuickAuto:'38',wordQuickCenter:'38',wordQuickHistory:'38',wordQuickSave:'38',wordQuickPrint:'38',wordQuickPreview:'38',wordQuickPdf:'38',wordQuickDirect:'38',wordQuickLayout:'38',wordQuickOpen:'38',wordQuickNew:'38',wordQuickFilePrint:'38',wordQuickFilePreview:'38',wordQuickFileSave:'38',rbLayoutSplit:'38',wordQuickFileNew:'38',wordQuickPlus:'38',storyFields:'38',tableGridDimensions:'38',tableGridMergedPlus:'38',wordQuickSaveAs:'38',rbColumnEdges:'38',tableGridPopover:'38',tableGridPaste:'38',tableGridScope:'38',tableGridGuides:'38',tableGridScopeBlocked:'38',wordQuickTabs:'38',imagePaperSelect:'38',imagePaperCrop:'38',imagePaperCropPair:'38',imagePaperCorner:'38',imagePaperHeight:'38',imagePaperWidth:'38',imagePaperRotate:'38',imagePaperReplace:'38',imagePaperChange:'38',imagePaperWrap:'38',imagePaperSide:'38',imagePaperColor:'38',imagePaperContext:'38',imagePaperInline:'38',imagePaperQuick:'38',imagePaperDrop:'38',imagePaperPreview:'38',imagePaperStyle:'38',imagePaperAnchor:'38',imagePaperLocked:'38',imagePaperBack:'38',imagePaperRatio:'38',outlineDisplay:'38',outlineLevels:'38',outlineMoves:'38',outlineToc:'38',viewPaper:'38',viewWidth:'38',viewWriting:'38',viewWeb:'38',viewSplit:'38',viewRuler:'38',viewZoom:'38',viewSingle:'38',viewNavigation:'38',eqInsert:'38',eqDefault:'38',eqTwin:'38',eqBoundary:'38',eqDelete:'38',eqContext:'38',eqNested:'38',eqConvert:'38',eqSymbols:'38',eqGreek:'38',eqRecipes:'38',eqFractions:'38',eqScripts:'38',eqRoots:'38',eqIntegral:'38',eqContour:'38',eqSums:'38',eqProducts:'38',eqBrackets:'38',eqFunctions:'38',eqAccent:'38',eqLimits:'38',eqOperators:'38',eqMatrix:'38',eqSparse:'38',eqFormats:'38',findRun:'38',findScope:'38',findGuard:'38',gotoPage:'38',gotoSection:'38',gotoNote:'38',gotoMark:'38',gotoComment:'38',viewMarkup:'38',viewCompare:'38',viewGrid:'38',eqDrag:'38',viewTableGrid:'38',viewPanes:'38',viewTone:'38',imagePaperDims:'38',imagePaperFlip:'38',imagePaperMasks:'38',imagePaperInsert:'38',scopeSelect:'38',scopeFrame:'38',scopeMatch:'38',scopePicture:'38',scopeTable:'38',scopePane:'38',imagePaperTransfer:'38',flowPopup:'38',flowSpaces:'38',flowBreaks:'38',flowIndent:'38',flowHang:'38',flowClean:'38',flowDelete:'38',flowInsert:'38',flowSeparate:'38',flowConvert:'38',flowExpand:'38',flowGroup:'38',flowAlign:'38',flowRotate:'38',flowWrap:'38',flowLayers:'38',eqNumber:'38',imagePaperMotion:'38',imagePaperCallout:'38',flowRemoveLines:'38',flowTrim:'38',flowInline:'38',imagePaperOutline:'38',flowChoose:'38',flowSpin:'38',flowStack:'38',boxPaperCreate:'38',boxPaperLeft:'38',boxPaperRight:'38',boxPaperWide:'38',boxPaperTall:'38',boxPaperSelect:'38',boxPaperFlow:'38',boxPaperNext:'38',boxPaperMove:'38',boxPaperTurn:'38',boxPaperLink:'38',boxPaperVertical:'38',pwInitials:'38',pwColumns:'38',pwOdd:'38',pwLines:'38',pwBorders:'38',pwHints:'38',pwCover:'38',pwTheme:'38',pwSymbols:'38',qtAdvance:'38',qtCount:'38',qsCheck:'38',qsCombo:'38',qsDrop:'38',qsDate:'38',qsRepeat:'38',qsPrompt:'38',qrFormatCaret:'38',qrInputBreak:'38',qrStopTest:'38',qrStopOpen:'38',qrRanges:'38',qrForms:'38',qrTracking:'38',qrReadOnly:'38',qcSameNotes:'38',qcLongNote:'38',qcHeader:'38',qcEdges:'38',qcAutoFit:'38',qcResize:'38',qcFloat:'38',npFile:'38',npTools:'38',npQuick:'38',npMixed:'38',npNormal:'38',npRange:'38',npJob:'38',npZoom:'38',npCurrent:'38',npSelect:'38',npInk:'38',npSettings:'38',npComments:'38',npLinks:'38',npQuality:'38',npMarkup:'38',npNotes:'38',npEndnotes:'38',npExternal:'38',npRead:'38',npQueue:'38',npRename:'38',npInfo:'38',npStyles:'38',npLevels:'38',npRefresh:'38',npAlpha:'38',npSkip:'38',npCustom:'38',npNamed:'38',nlPaper:'38',nlLayout:'38',nlLayoutLinked:'38',nlBorders:'38',nlChapter:'38',nlChapterToc:'38',nlDeleteOnly:'38',nlDeleteSections:'38',nlHandles:'38',nlGrid:'38',nlColumns:'38',nlBordersFirst:'38',nlBordersRest:'38',nlBackground:'38',nlWatermark:'38',nlImageWatermark:'38',nlClearWatermark:'38',nlManuscript:'38',nlLineNos:'38',nlLineExceptions:'38',nlTheme:'38',nlContents:'38',nlLineHeight:'38',nlCompact:'38',nlOutline:'38',nlTextFlow:'38',bulletCards:'38',numberCards:'38',listRemove:'38',listHierarchy:'38',listCustom:'38',styleCards:'38',styleCreate:'38',styleClear:'38',namedPane:'38',namedUpdate:'38',boxPaperMulti:'38',panelGrid:'38',panelMatrix:'38',panelMore:'38',panelConvert:'38',panelRecent:'38',panelUnit:'38',panelGreek:'38',panelMarks:'38',panelBoxes:'38',panelSymbol:'38',panelNumber:'38',panelStatic:'38',panelDynamic:'38',panelFixed:'38',panelWindow:'38',panelContents:'38',panelSubset:'38',styleSets:'38',boxPaperToken:'38',boxPaperHosts:'38',listAuto:'38',panelLink:'38',panelWrite:'38',panelMark:'38',panelDate:'38',panelComment:'38',listOffline:'38',panelPicture:'38',panelGallery:'38',panelDateField:'38',panelCodes:'38',panelCountBox:'38',panelCountFoot:'38',panelCountEnd:'38',panelCountBody:'38',panelCountTable:'38',ooShape:'38',ooWire:'38',ooJoin:'38',ooChart:'38',ooLegend:'38',ooPoint:'38',ooDiagram:'38',ooTree:'38',ooLocal:'38',ooArrow:'38',ooPath:'38',ooLayer:'38',ooCanvas:'38',goHome:'38',goCaptions:'38',goNarrow:'38',ooArt:'38',goBackdrop:'38',goSweep:'38',goFocus:'38',goSides:'38',localMenus:'38',localLinks:'38',staleSpelling:'38',goThemeRange:'38',goEdges:'38',goPaint:'38',goReflow:'38',goOverlay:'38',fileDetails:'38',fileHistory:'38',filePassword:'38',tableEdgeSources:'38',tableNestedWidths:'38',toolHandoff:'38',mathNarrowFlow:'38',mathObjectWindow:'38',pageWindowAnchors:'38',floatAnchors:'38',headerNumbersTidal:'38',headerNumbersBook:'38',headerNumbersMixed:'38',headerSwitchBook:'38',headerSwitchMixed:'38',coreTypeMetrics:'38',coreParagraphMetrics:'38',coreBidiFlow:'38',coreNoteFlow:'38',corePageNumbers:'38',coreLedgerNumbers:'38',corePaperUnits:'38',coreFloatUnits:'38',coreWidths:'38',corePunctuation:'38',coreVisualDiff:'38',coreDetachedPages:'38',coreLineBreaks:'38',localCjk:'38',localCjkBreaks:'38',localAutoFitWidths:'38',
      paperCleanup:'38',paperCaretBoundaries:'38',paperAnchorReflow:'38',paperLigature:'38',paperSectionColumns:'38',
      localUnequalColumns:'38',coreColumns:'38',coreClusters:'38',coreTextBoxEdges:'38',
      paperExistingBox:'38',textboxes:'41',nativeNotes:'42',localNoteScope:'38',
      localScope:'42',assistance:'42',handover:'42',topCount:'38',topSpellCheck:'38',
      topSizeInputD011:'38',topSizeMenuD008:'38',
      topSizeSteps:'38',topSizeMenu:'38',
      topFoldD015:'38',
      topFontEffectsD027:'38',
      coreKeepRules:'42',corePageMarkers:'42',coreBreakCommands:'42',coreMergeDetach:'42',coreFieldFormats:'42',
      coreNoteOccupancy:'42',coreNoteTall:'42',coreNoteScopes:'42',
      topLineColor:'38',topUnderline:'38',topEffects:'38',topFont:'38',
      topCharacterSpacing:'38',topGlyph:'38',topReturn:'38',topShade:'38',
      topParagraph:'38',
      topStyles:'38',topPanels:'38',topFindOptions:'38',
      paperSelectionRace:'38',
      paperContextClipboard:'38',
      sourceLexicals:'44',pagination:'42',
      localProofing:'38',topReview:'38',t300Developer:'38',t417Agent:'38',
      paperManualBoundary:'42',paperListReturn:'42',paperDelayedLanding:'42',paperSelectionReturn:'42',
      paperThemeFocus:'42',paperTransferDrag:'42',paperCrossGap:'42',paperKeepLineLanding:'42',
      paperColumnSteps:'42',paperSectionSteps:'42',tablePageFlow:'42',selection:'42',
      paperCutRange:'42',paperStyleTransfer:'42',paperStyleDestinations:'42',paperPasteSwitch:'42',
      paperSpecialCancel:'42',paperLocalStyleReuse:'42',paperStyleOverrides:'42',paperRegionTransfer:'42',paperHeaderReturn:'42',
      paperCardFollow:'42',paperTrackViews:'42',paperTrackSteps:'42',
      paperMoveComment:'42',paperNoteFlow:'42',
      paperCardResolve:'42',paperTrackFilter:'42',paperNoteLocate:'42',
      paperNoteNumber:'42',paperHeadingAfter:'42',paperHeadingHidden:'42',
      paperOverlapCopy:'42',
      paperPromptAnswer:'42',paperBrokenRef:'42',paperMergeReset:'42',
      paperTripleDrag:'42',paperBandEdge:'42',paperCancelDrag:'42',
      paperHeaderDefault:'42',paperFieldReference:'42',paperEmptyFooter:'42',paperFooterSearch:'42',
      paperFormChoices:'42',paperFormBreak:'42',paperFormDate:'42',paperControlEdges:'42',paperFormGuard:'42'};
    const requested=new Set(process.argv.slice(3));
    if(requested.has('coreMacIme') && process.env.MOKREW_DOCX_MACOS_IME_HELPER)scenarios.coreMacIme='42';
    for (const name of ['nativeReplacement','nativeStyled','nativeZoom','nativeVertical','nativeRegions','nativeModeReturn','nativeReflow','t410Input','t411Commands','t412Reflow'])
      if(requested.has(name) && process.env.MOKREW_DOCX_MACOS_IME_HELPER)scenarios[name]='38';
    for(const name of requested)if(!Object.hasOwn(scenarios,name))throw new Error('Unknown DOCX desktop scenario '+name);
    for(const [name,group] of Object.entries(scenarios))
      if(!requested.size||requested.has(name))await run(name,group);
  }
}
record('status.json',results);
const problems=[];
if (!results.length) problems.push('No DOCX suites ran');
for(const [name,status] of results)if(status)problems.push(name+' exited '+status);
for(const [name,sha] of Object.entries(hashes))if(hash(join(testRoot,docx,name))!==sha)problems.push('Original changed '+name);
const operations={},reads={};
for(const [name] of results){
  const path=join(out,existsSync(join(out,'desktop',name))?'desktop':'',name,'trace');
  if(!existsSync(path))continue;
  for(const file of readdirSync(path).filter(f=>f.endsWith('.json'))){
    const data=read(join(path,file));
    if(data.unbalanced||data.missingProbe||data.violations.length)problems.push('Boundary violation '+name+'/'+file);
    for(const [kind,stat] of Object.entries(data.reads??{}))reads[kind]=(reads[kind]??0)+stat.calls;
    for(const [kind,stat] of Object.entries(data.commands)) {
      const row=operations[kind]??={changed:0,native:0,tests:{}};
      row.changed+=stat['command-changed']??0;
      row.tests[name]=(row.tests[name]??0)+stat.calls;
    }
    for(const [kind,callers] of Object.entries(data.native??{})){
      const row=operations[kind]??={changed:0,native:0,tests:{}};
      row.native+=Object.values(callers).reduce((a,b)=>a+b,0);
      row.tests[name]??=0;
    }
  }
}
if (full && !focused.length && !problems.length) {
  const catalog=read(join(out,'command-catalog/artifacts/commands.json'));
  for(const {kind,route} of catalog){
    if(route==='internal'&&!operations[kind]?.native)problems.push('Untested internal plan '+kind);
    if(['command','comparison-only'].includes(route)&&!operations[kind]?.changed)problems.push('No changed case for '+kind);
  }
  for(const kind of Object.keys(operations))if(kind!=='word.unsupportedEdit'&&!catalog.some(r=>r.kind===kind))problems.push('Unclassified '+kind);
}
if(desktop&&skipped.some(item=>item.suite==='desktop'))problems.push('Desktop profile requires Electron');
if(replay){
  const evidence=[];
  const verified=new Set();
  for(const [name] of results){
    const folder=join(out,name,'replays');
    if(!existsSync(folder))continue;
    for(const file of readdirSync(folder).filter(f=>f.endsWith('.json'))){
      for(const row of read(join(folder,file))){
        evidence.push({...row,test:name});
        if(row.ok)for(const command of row.commands)verified.add(command);
        else problems.push(name+' '+row.commands.join(',')+' '+row.step+' '+(row.reason??row.error));
      }
    }
  }
  for(const [kind,operation] of Object.entries(operations)){
    if(operation.changed && !verified.has(kind))problems.push('Missing replay '+kind);
  }
  if (!evidence.length || !verified.size) problems.push('No commands were replayed');
  if (process.env.MOKREW_DOCX_REFERENCE_TREE) {
    const commands=read(join(out,'command-catalog/artifacts/commands.json'));
    const families=new Map(commands.map(({kind,family})=>[kind,family]));
    const summary={};
    for (const row of evidence) {
      const pass=row.ok && row.comparison?.difference===null && row.comparison.source===row.sourceHash;
      if (!pass) problems.push('Reference comparison failed '+row.test+' '+row.commands.join(','));
      for (const family of new Set(row.commands.map(kind=>families.get(kind)))) {
        if (!family) problems.push('No family for '+row.commands.join(','));
        const group=summary[family]??={matched:0,failed:0};
        group[pass?'matched':'failed']++;
      }
    }
    record('comparison.json',summary);
  }
  record('results.json',evidence);
}
if (['smoke','ranges','full','replay'].includes(profile) && !Object.keys(operations).length)
  problems.push('No command trace captured');
documentRunEvidence(out,{build:buildId(),scripts:records,problems,idPattern:/(DOCX-K-)(\d{3}(?:\/\d{3})*)/gu});
record('summary.json',{build:buildId(),profile,focused,results,operations,reads,skipped,problems});
console.log('Completed',results.length,'skipped groups',skipped.length,'issues',problems);
if(problems.length)process.exitCode=1;
