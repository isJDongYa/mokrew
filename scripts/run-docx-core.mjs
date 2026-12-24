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
import { documentRunEvidence } from './document-run-evidence.mjs';
import { docxRunCompleted, docxSuites, followups, schemaChecks } from './docx-suites.mjs';
import { docxDesktopPlan } from './docx-desktop-scenarios.mjs';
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
if (process.argv.slice(2).includes('--help')) {
  console.log([
    'Usage: node scripts/run-docx-core.mjs [' + Object.keys(groups).join('|') + '] [names...]',
    'No arguments runs smoke: ' + smoke.join(' ') + ' docx-local',
    'desktop and ranges run the default desktop set unless names are given. For ranges, names limit only the desktop portion.',
    'Use a name such as storyDirection or a batch-qualified name such as 38.localWriting. Qualify ambiguous names.',
    'replay accepts native suite names. Other profiles take no names.',
    'Set MOKREW_TEST1_DIR and use MOKREW_DOCUMENT_TREE to select a combined or DOCX-only installation.',
    'Desktop runs need MOKREW_ELECTRON or MOKREW_DOCX_APP. Native input, printers and VoiceOver need their own helpers.',
  ].join('\n'));
  process.exit(0);
}
if(!Object.hasOwn(groups,profile)) throw new Error('Choose '+Object.keys(groups).join(', '));
const replay=profile==='replay';
const full=profile==='full'||replay;
const desktop=profile==='desktop'||profile==='ranges';
const requested = process.argv.slice(3);
if (requested.length && !desktop && !replay) throw new Error(profile + ' does not accept suite or scenario names');
const desktopCases = desktop ? docxDesktopPlan(requested) : [];
const suites=docxSuites();
const focused=replay ? requested : [];
const selected=focused.length ? [...new Set(['command-catalog', ...focused])] :
  full ? [...suites.keys()] : profile==='objects' ? [...suites.keys()].filter(n=>!smoke.includes(n)&&n!=='corpus'&&n!=='cross-suite') :
  [...groups[profile]];
if (!full && profile!=='desktop' && !selected.includes('docx-local')) selected.push('docx-local');
for (const name of selected) if (!suites.has(name)) throw new Error('Unknown DOCX suite ' + name);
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
if(profile!=='desktop'){
  const folders=[docx,'files','__echoink_docx_e2e__'];
  if(full) folders.push(...['xlsx','pptx','pdf'].map(f=>join(fixture,f)));
  for(const part of folders)cpSync(join(testRoot,part),join(samples,part),{recursive:true,dereference:true});
}
record('plan.json',{build:buildId(),profile,focused,desktopCases,selected:Object.fromEntries(selected.map(name=>[name,suites.get(name)]))});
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
  const isolated=checklist?{MOKREW_DOCUMENT_CHECKLIST:checklist.batch,MOKREW_DOCX_SCENARIO:checklist.name,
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
  const status=code || (docxRunCompleted(output,checklist,artifacts) ? 0 : 1);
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
  else for (const entry of desktopCases) await run(entry.key, entry);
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
