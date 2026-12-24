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
import { unsafeSaveFixtures } from './xlsx-differential.mjs';
import project from '../package.json' with {type:'json'};
import corpus from './xlsx-corpus.json' with {type:'json'};
import { installed } from './document-check.mjs';
import { fixtureFiles, fixtureTools } from './document-service-fixture.mjs';
// Additional independent document-service replays for synthetic test books.
// Run with --import on the XLSX check scripts only. The same test input is
// sent to the local API, document.command, and the prepared document_edit tool.
import {observeXlsxCalls} from './xlsx-evaluation-observer.mjs';
import {registerHooks} from 'node:module';
import * as fs from 'node:fs';
import {basename,join,extname} from 'node:path';
import {tmpdir} from 'node:os';
import {createHash} from 'node:crypto';
import {isDeepStrictEqual} from 'node:util';
const out=process.env.XLSX_REPLAYS;
const script=basename(process.argv[1]??'');
const cases=new Map(),controls=[],functions=new Map();
let comparing=false,environment;
const canonical=ast=>createHash('sha256').update(JSON.stringify([
  ast.workbook.properties.dateSystem,ast.workbook.definedNames.map(n=>[n.name,n.formula]),
  ast.workbook.sheets.map(tab=>{
    const model=ast.worksheets.get(tab.id);
    const values=model?.cells.map(c=>[c.reference,c.content?.kind,c.content?.kind==='inlineString'?c.content.value.text:
      c.content?.kind==='sharedString'?ast.sharedStrings[c.content.index].text:
      c.content?.value??c.content?.code??c.content?.iso,c.formula?.text]);
    return [tab.name,tab.kind,tab.state,values,model?.mergedRanges.map(m=>m.reference),
      model?.tables?.map(t=>[t.name,t.reference]),model?.drawings?.map(d=>[d.kind,d.name])];
  }),
])).digest('hex');
async function run(test,actor,api){
  const {input,command,extension}=test;
  const name='local'+extension;
  const {open,create,Documents,Store,atomicWrite,atomicWriteNew}=api;
  if(actor==='session'){
    let authorized=false;
    const session=open(name,input,{authorize:()=>authorized});
    try {
      const initial=session.state();
      const rejects=(command,code,expected)=>{
        try {session.apply(command,expected);} catch(reason){if(reason.code===code)return;throw reason;}
        throw Object.assign(new Error(),{code:'MISSING_REJECTION'});
      };
      rejects(command,'XLSX_FORBIDDEN');
      authorized=true;
      rejects({...command,requires:['unsupported-feature']},'XLSX_UNSUPPORTED_PROTOCOL');
      if (!isDeepStrictEqual(initial,session.state())) throw Object.assign(new Error(),{code:'FAILED_MUTATION'});
      const result=session.apply(command);
      const state=session.state();
      rejects(command,'XLSX_STALE_REVISION',initial);
      let repeated;
      try {
        const plan=session.prepare(command);
        repeated=plan.summary.changed ? 'repeat-edit':'noop';
        session.cancel(plan.token);
      } catch (reason) {
        repeated=reason.code ?? reason.name;
      }
      if(!isDeepStrictEqual(state,session.state()))throw Object.assign(new Error(),{code:'PREVIEW_MUTATION'});
      test.branches={permission:'denied',invalid:'rejected',stale:'rejected',repeated};
      const hash=canonical(session.ast());
      const undo=session.undo();
      const restored=undo && Buffer.from(session.serialize()).equals(input);
      const redo=session.redo();
      if(!restored || !redo || canonical(session.ast())!==hash) throw Object.assign(new Error(),{code:'HISTORY'});
      // Save after the same edit/undo/redo sequence as the two service routes.
      // A preview serialization omits the manual workbook's calculate-on-save step.
      let saved;
      const beforeSave=session.state();
      try { saved=session.save(); }
      catch (error) {
        if (!test.control) throw error;
        return { code:error.code, issues:error.issues, unchanged:isDeepStrictEqual(beforeSave,session.state()) &&
          canonical(session.ast())===hash && session.undo() && Buffer.from(session.serialize()).equals(input) };
      }
      const copy=open(name,saved);
      try{return {hash:canonical(copy.ast()),parts:result.summary.partCount,nodes:result.summary.nodeCount};}
      finally{copy.close();}
    }finally{session.close();}
  }
  const root=fs.mkdtempSync(join(tmpdir(),'mokrew-xlsx-replay-'));
  const path=join(root,name);
  fs.writeFileSync(path,input,{mode:0o600,flag:'wx'});
  const store=new Store(join(root,'app'));
  const provider=create(),context={session:{id:'audit',workspaceId:'local',turns:[]},signal:new AbortController().signal};
  let access=true;
  const docs=new Documents(store,{},{plan:(_,r,execute)=>({execute}),
    path:(_,authorized)=>{if(!access||authorized!==path)throw new Error('Access');return authorized;},
  },fixtureFiles({...fs,atomicWrite,atomicWriteNew}),{},()=>provider,()=>context);
  const tools = fixtureTools(docs, 'xlsx');
  try{
    const {id}=await docs.open({path},context);
    const submit=async(args,via=actor)=>via==='agent'
      ? (await tools.get('document_edit').prepare({id,...args},context)).execute()
      : docs.command(id,args);
    const branches={};
    const reject=async(key,args)=>{
      const {revision,cursor}=docs.get(id);
      try{await submit(args);}catch(e){
        if(docs.get(id).revision!==revision||docs.get(id).cursor!==cursor)throw Object.assign(new Error(),{code:'REJECT_MUTATION'});
        branches[key]=e.cause?.code??e.code??e.name;
        return;
      }
      throw Object.assign(new Error(),{code:'MISSING_REJECTION_'+key});
    };
    access=false;
    await reject('permission',{command,revision:docs.get(id).revision});
    access=true;
    await docs.mode(id,true);
    const revision=docs.get(id).revision;
    const args={command,revision,requestId:'audit-request'};
    await reject('invalid',{...args,command:{...command,requires:['audit.unsupported']}});
    await reject('stale',{...args,revision:revision+1000});
    await submit(args);
    await submit(args);
    if(docs.get(id).revision!==revision+1)throw Object.assign(new Error(),{code:'REVISION'});
    branches.retry='one-edit';
    await reject('reuse',{...args,command:{...command,requires:[]}});
    const {nodes,parts}=docs.workbookAuditTrail(id).find(row=>row.changed||row.nodes||row.parts)??docs.workbookAuditTrail(id).at(-1);
    const other=actor==='human'?'agent':'human';
    await submit({direction:'undo',revision:revision+1},other);
    if(docs.get(id).cursor!==0)throw Object.assign(new Error(),{code:'UNDO'});
    await submit({direction:'redo',revision:revision+2},other);
    if(docs.get(id).cursor!==1)throw Object.assign(new Error(),{code:'REDO'});
    branches.history=other;
    test.branches[actor]=branches;
    try {
      if(actor==='agent')await (await tools.get('document_save').prepare({id,revision:revision+3},context)).execute();
      else await docs.save(id);
    } catch (error) {
      if (!test.control) throw error;
      const cause=error.cause??error;
      const current=docs.get(id);
      return { code:cause.code, issues:cause.issues, unchanged:current.revision===revision+3 && current.cursor===1 &&
        fs.readFileSync(path).equals(input) };
    }
    const copy=open(name,fs.readFileSync(path));
    try{return {hash:canonical(copy.ast()),parts,nodes};}finally{copy.close();}
  }finally{await docs.close();store.close();fs.rmSync(root,{recursive:true,force:true});}
}
async function replay(){
  comparing=true;
  const {createXlsxDocumentSession:open}=await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const {create}=await installed('growth.document.xlsx/dist/format.js');
  const {Documents}=await installed('growth.documents/dist/documents.js');
  const {Store,atomicWrite,atomicWriteNew}=await installed('storage/dist/index.js');
  const api={open,create,Documents,Store,atomicWrite,atomicWriteNew};
  for(const row of [...controls,...new Set(cases.values())]){
    environment=row.environment;
    const result={script,kinds:row.kinds};
    for(const actor of ['session','human','agent']){
      try{result[actor]=await run(row,actor,api);}
      catch(e){result[actor]={code:e.cause?.code??e.code??e.name};}
    }
    result.branches=row.branches;
    if(row.control)result.control=row.control;
    else result.passed=!!result.session.hash && isDeepStrictEqual(result.session,result.human) && isDeepStrictEqual(result.session,result.agent);
    fs.appendFileSync(out,JSON.stringify(result)+'\n');
  }
}
const invoked = process.argv[1]?.replaceAll('\\','/');
if(out && (script==='check-xlsx-dual-routes.mjs' || Object.values(corpus).some(entry => invoked?.endsWith('/'+entry.script)))){
  globalThis.xlsxSample={
    dual:script==='check-xlsx-dual-routes.mjs',
    need(command,session){
      if(comparing || !command || command.kind==='workbook.importWorksheet')return false;
      return unsafeSaveFixtures.has(session) || [command,...(Array.isArray(command.commands)?command.commands:[])].some(c=>c?.kind && !cases.has(c.kind));
    },
    environment(options) {
      if (!comparing) return options;
      // Replay the captured load policy as well as its clock, metrics and
      // formula context. Full recalculation on open can consume an edit.
      return {...options,...environment};
    },
    remember(command,source,output,filePath,options,session){
      if(!source || !output?.changed || source.length>4*1024*1024)return;
      const kinds=[...new Set([command,...(command.commands??[])].map(c=>c.kind))].filter(k=>!cases.has(k));
      const row={kinds,input:Buffer.from(source),command:structuredClone(command),extension:extname(filePath),
        environment:{calculateOnOpen:options.calculateOnOpen??false,
          ...(this.dual&&command.kind==='sheet.sortRange'?{paged:options.paged}:{}),clock:options.clock??{now:()=>new Date(2026,11,13,12)},random:options.random??(()=>0.5),
          formulaEnvironment:options.formulaEnvironment??{documentPath:filePath,openWorksheetCount:()=>1,release:project.version},
          layoutMetrics:options.layoutMetrics}};
      if(unsafeSaveFixtures.has(session))controls.push({...row,kinds:[command.kind],control:'unsafe-relationship'});
      else for(const kind of kinds)cases.set(kind,row);
    },
  };
  observeXlsxCalls((ast,value)=>{
    if (comparing || value?.kind==='error') return;
    const key=[script,ast.name,ast.arguments.length,ast.arguments.map(a=>a.kind).join(','),value.kind].join('\t');
    functions.set(key,(functions.get(key)??0)+1);
  });
  registerHooks({load(url,context,next){
    const source=next(url,context);
    if(!url.endsWith('/engine/xlsxRuntime/session.js')||source.format!=='module')return source;
    return {...source,source:Buffer.from(source.source).toString().replace('function openSession(filePath, originalBytes, options) {',
      'function openSession(filePath, originalBytes, options) { options=globalThis.xlsxSample.environment(options);')
      .replace('return Object.freeze(session);',`
      const apply=session.apply;
      session.apply=(command,expected)=>{
        let source;
        if(!encryptedSource && (!documentAst?.paged||globalThis.xlsxSample.dual) && globalThis.xlsxSample.need(command,session)){
          try{source=serializePackage();}catch{}
        }
        const result=apply(command,expected);
        if(source)globalThis.xlsxSample.remember(command,source,result,filePath,options,session);
        return result;
      };
      return Object.freeze(session);`)};
  }});
  process.once('beforeExit',async()=>{
    if(functions.size)fs.appendFileSync(out+'.tsv',[...functions].map(([k,n])=>k+'\t'+n+'\n').join(''));
    await replay();
  });
}
