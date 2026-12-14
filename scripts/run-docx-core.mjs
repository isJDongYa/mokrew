// After npm run build, set MOKREW_TEST1_DIR and run:
// node scripts/run-docx-core.mjs [smoke|objects|ranges|stress|desktop|full|replay]
// "ranges" runs after changing shared range, story or hit-testing code.
// Optional desktop scenario names limit only the Electron portion, e.g.
// node scripts/run-docx-core.mjs ranges coreColumns coreClusters
import { spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root=fileURLToPath(new URL('../',import.meta.url));
const testRoot=process.env.MOKREW_TEST1_DIR;
const profile=process.argv[2] ?? 'smoke';
const smoke='agent-read boundary command-catalog core direct-ast layer-dependencies shared-command versions'.split(' ');
const ranges='agent-read boundaries comment-ast control-design core direct-ast field-pagination page-stories-ast positions projection-edges story-edges structure-edges text-boxes'.split(' ');
const groups={smoke, ranges, stress:['core','corpus'], objects:[], desktop:[], full:[], replay:[]};
if(!Object.hasOwn(groups,profile)) throw new Error('Choose '+Object.keys(groups).join(', '));
if(!testRoot) throw new Error('Set MOKREW_TEST1_DIR to your local test1 directory');
const tree=join(root,'dist/tree');
if(!existsSync(join(tree,'node_modules/@mokrew/growth.document.docx/dist'))) throw new Error('Build this worktree with npm run build first');
const area=join(root,'tmp/docx-core');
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
const scripts=readdirSync(join(root,'scripts')).filter(f=>/^check-docx-.*\.mjs$/u.test(f)&&!f.endsWith('-desktop.mjs'))
  .map(f=>f.slice(11,-4)).sort();
const selected=full?scripts:profile==='objects'?scripts.filter(n=>!smoke.includes(n)&&n!=='corpus'):groups[profile];
if(profile!=='desktop')selected.push('docx-local.test');
if(full)selected.push('cross-suite');
const skipped=[
  {suite:'system-ime',reason:'Needs a configured macOS input source and IME helper'},
  {suite:'external-reference',reason:'Requires a local reference application and print environment'},
];
if(!desktop)skipped.push({suite:'desktop',reason:'Run the desktop profile separately with an isolated Electron binary'});
const env={...process.env,MOKREW_TEST1_DIR:resolve(testRoot),MOKREW_DOCUMENT_TREE:tree,MOKREW_DOCX_VERIFY_AST:'1'};
const results=[];
const run=async(name,checklist)=>{
  const dest=join(out,checklist?'desktop':'',name);
  const artifacts=join(dest,'artifacts'),tmp=join(dest,'tmp');
  for(const folder of [artifacts,tmp])mkdirSync(folder,{recursive:true});
  const source=name==='cross-suite'?'scripts/check-document-checklists.mjs':
    checklist?'scripts/check-desktop.mjs':name==='docx-local.test'?'tests/docx-local.test.mjs':'scripts/check-docx-'+name+'.mjs';
  const line=readFileSync(join(root,source),'utf8').split('\n').find(l=>l.includes('process.argv[2]'));
  const input=line?.includes('test1/__echoink_document_fixtures__/docx')?join(samples,docx):samples;
  const args=checklist?['.']:source.startsWith('tests/')?[]:[input,artifacts];
  // Instrument the driver, keeping Node preloads out of Electron subprocesses.
  const params=[...(checklist?['--import','./scripts/docx-command-trace.mjs']:[]),...(name==='cross-suite'?['--test-name-pattern=DOCX|[Ww]ordprocessingML']:[]),source,...args];
  const isolated=checklist?{MOKREW_DOCUMENT_CHECKLIST:checklist,MOKREW_DOCX_SCENARIO:name,
    MOKREW_DOCX_SCENARIO_ONLY:'1',MOKREW_CHECKLIST_SAVED:artifacts,MOKREW_TEST_SCREENSHOTS:artifacts}:{};
  const start=Date.now();
  const child=spawn(process.execPath,params,{cwd:root,timeout:replay?600000:300000,env:{...env,...isolated,TMPDIR:tmp,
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
  console.log(name,status,Date.now()-start+'ms');
  if(name==='cross-suite')return;
  return item;
};
const queue=[...selected];
async function worker(){while(queue.length)await run(queue.shift())}
await Promise.all(Array.from({length:profile==='stress'?1:3},worker));
record('status.json',results.filter(([name])=>name!=='cross-suite'));
if(desktop){
  const electron=env.MOKREW_ELECTRON;
  if(!electron||!existsSync(electron))skipped.push({suite:'desktop',reason:'Missing MOKREW_ELECTRON for this worktree'});
  else {
    const scenarios={coreRoundtrip:'42',coreHistory:'42',coreComposition:'42',coreReflow:'42',coreDependencies:'42',sharedCommand:'42',paperInput:'38',paperCellEditing:'38',
      paperContentWidgets:'38',paperBox:'38',paperCommentCards:'38',paperReflow:'38',localImeReflow:'38',paperGraphemes:'38',
      coreActors:'38',coreNested:'38',localSplit:'38',paperInputLoad:'38',protectedCommands:'42',paperRepeatedHeader:'38',
      coreInputBurst:'38',corePageTyping:'38',corePageAnchor:'38',paperGlyphHits:'38',
      paperPlaceholder:'38',paperTrackedEditing:'38',localFooterLinks:'38',auxiliary:'38',paperAuthoredTheme:'38',
      localControlBoundaries:'38',localFontSources:'38',corePageStories:'38',corePictureGeometry:'38',
      watermark:'41',compatibility:'42',paperPathPoints:'38',shapeGuides:'43',tableBorders:'41',localDrag:'38',paperLinkedBox:'38',nativeGrouping:'44',printFields:'45',paperShapeTransform:'38',paperShapeAdjustment:'38',paperWritingDirections:'38',localCellDirections:'38',localTransferEdges:'38',localClipboardList:'38',localImport:'38',paperTableBorderTool:'38',localTablePen:'38',paperInlineEquation:'38',localEquation:'38',localContentsPreview:'38',localReferences:'38',localCaptionOrder:'38',paperTextDrag:'38',paperPasteSplit:'38',
      themes:'41',numbering:'41',controls:'41',paperList:'38',
      coreOverlayTargets:'38',coreThemePrint:'38',coreScaling:'38',coreDecimal:'38',coreLineTrace:'38',coreCollected:'38',coreRelocate:'38',coreOffscreen:'38',coreBand:'38',coreNavigation:'38',coreGridPitch:'38',coreInitial:'38',coreFloatClearance:'38',coreBookTargets:'38',coreReturnToBody:'38',coreLines:'38',coreFrames:'38',coreLegacyFlags:'38',coreFormula:'38',coreJobRange:'38',coreJobBooklet:'38',coreJobReview:'38',coreJobDevice:'38',coreTransfer:'38',coreStoryChain:'38',coreSpoken:'38',coreCellEdges:'38',coreVertical:'38',coreComposite:'38',coreMatrix:'38',coreContentsWidth:'38',coreWindowCycles:'38',coreTableZoom:'38',corePageAssets:'38',coreImposition:'38',coreMixedBaseline:'38',coreNoteShift:'38',coreNoteNotice:'38',coreSearchablePdf:'38',paperOverlayTheme:'38',localPagePaint:'38',localOverlayModes:'38',coreSectionInstances:'38',corePageLimits:'38',coreTableFlow:'38',coreFloatingFlow:'38',coreHeaderFlow:'38',coreTypeMetrics:'38',coreParagraphMetrics:'38',coreBidiFlow:'38',coreNoteFlow:'38',corePageNumbers:'38',coreLedgerNumbers:'38',corePaperUnits:'38',coreFloatUnits:'38',coreWidths:'38',corePunctuation:'38',coreVisualDiff:'38',coreDetachedPages:'38',coreLineBreaks:'38',localCjk:'38',localCjkBreaks:'38',localAutoFitWidths:'38',
      paperCleanup:'38',paperCaretBoundaries:'38',paperAnchorReflow:'38',paperLigature:'38',paperSectionColumns:'38',
      localUnequalColumns:'38',coreColumns:'38',coreClusters:'38',coreTextBoxEdges:'38',
      paperExistingBox:'38',textboxes:'41',nativeNotes:'42',localNoteScope:'38'};
    const requested=new Set(process.argv.slice(3));
    if(requested.has('coreMacIme') && process.env.MOKREW_DOCX_MACOS_IME_HELPER)scenarios.coreMacIme='42';
    for(const name of requested)if(!Object.hasOwn(scenarios,name))throw new Error('Unknown DOCX desktop scenario '+name);
    for(const [name,group] of Object.entries(scenarios))
      if(!requested.size||requested.has(name))await run(name,group);
  }
}
const problems=[];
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
if(full){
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
  record('results.json',evidence);
}
record('summary.json',{profile,results,operations,reads,skipped,problems});
console.log('Completed',results.length,'skipped groups',skipped.length,'issues',problems);
if(problems.length)process.exitCode=1;
