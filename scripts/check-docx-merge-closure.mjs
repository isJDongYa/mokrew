// WC-170..174. In-memory inputs, isolated local document copies and DOCX files
// only. No email, printer, network or desktop workflows are used here.
import assert from 'node:assert/strict';
import {before,after,test} from 'node:test';
import {createHash} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {unzipSync,zipSync} from 'fflate';
import {RunningTree} from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import {createDocxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import {prepareDocxCommand} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/editor/commands.js';
import {editDocxParts} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/editor/transaction.js';
import {readOoxmlArchive} from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';
import {mailMergeFixtures} from './docx-mail-merge-cases.mjs';
import {recipientRuleFixtures} from './docx-recipient-rules-cases.mjs';

const root=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const out=resolve(process.argv[3]??'dist/test-results/docx-merge-closure');
const [letters,protectedLetters,csv]=mailMergeFixtures;
const [dispatch,,register]=recipientRuleFixtures;
const sha=data=>createHash('sha256').update(data).digest('hex');
const read=name=>readFileSync(join(root,name));
const fixtures=Object.fromEntries([letters,protectedLetters,dispatch,csv,register].map(name=>[name,sha(read(name))]));
const log={tree:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),fixtures,edits:[],refused:[],stale:[],files:[]};
const dir=realpathSync(mkdtempSync(join(tmpdir(),'docx-local-merge-')));
const project=join(dir,'copies');
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
let runtime,workspace;
before(async()=>{
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(dir,'workspace');
  mkdirSync(project);mkdirSync(out,{recursive:true});
  runtime=new RunningTree(join(dir,'runtime'));
  workspace=(await runtime.dispatch('workspace.add',{path:project,name:'Local merge copies'})).id;
});
after(async()=>{
  try{
    for(const [name,digest] of Object.entries(fixtures))assert.equal(sha(read(name)),digest);
    writeFileSync(join(out,'merge.json'),JSON.stringify(log,null,2)+'\n');
  }finally{
    await runtime?.close();
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
    rmSync(dir,{recursive:true,force:true});
  }
});
const main='word/document.xml',settings='word/settings.xml';
const load=(name,bytes=read(name))=>({kind:'word.setMailMergeSource',sourceName:name,dataBase64:bytes.toString('base64')});
const include=(ordinal,value)=>({kind:'word.setMailMergeRecipientIncluded',ordinal,include:value});
const map=mappings=>({kind:'word.setMailMergeMappings',mappings});
const assignments={'First Name':'Given','Last Name':'Family'};
const body=w=>w.blocks.map(p=>p.text);
const fields=w=>w.fields.map(f=>[f.instruction,f.result]);
const digest=data=>sha(JSON.stringify(data));
const ensureBytes=(a,b)=>{
  const unpacked=unzipSync(b),prior=unzipSync(a);
  const changed=[...new Set([...Object.keys(prior),...Object.keys(unpacked)])]
    .filter(k=>!prior[k]||!unpacked[k]||sha(prior[k])!==sha(unpacked[k])).sort();
  assert.deepEqual(unpacked[main],prior[main]);
  assert.ok(changed.length);
  return changed;
};
function template(withMapping){
  const s=open(letters,read(letters));
  try{
    const data=withMapping?read(csv):Buffer.from(read(csv).toString().replace('Asha Lane,Asha,Lane,','Asha Lane,Asha,,'));
    s.apply(load(csv,data));
    if(withMapping)s.apply(map({...s.ast().word.mailMergeSource.mappings,...assignments}));
    return s.save();
  }finally{s.close()}
}

async function exercise(key,input,task){
  for(const actor of ['editor','agent']){
    const path=join(project,key+'-'+actor+'.docx');
    writeFileSync(path,input);
    const call=(action,args)=>runtime.dispatch('document.'+action,{workspace,...args});
    let id;
    const attach=async()=>{
      ({id}=await call('open',{path,editor:true}));
      await call('mode',{id,edit:true});
    };
    const native=()=>runtime.tree.startById('mokrew.document.docx').get(id).native;
    const status=()=>call('status',{id});
    const invoke=async(name,args)=>{
      let reply=await runtime.dispatch('tool.invoke',{workspace,name,input:{id,...args}});
      if(reply.detailResource)reply=JSON.parse(runtime.resources.bytes(reply.detailResource).toString());
      if(!reply.ok)throw new Error(reply.text);
      return JSON.parse(reply.text);
    };
    const query=async(scope)=>{
      const obj=await invoke('document_read',{word:{scope,limit:100}});
      assert.deepEqual(obj.source,{kind:'session',id,revision:(await status()).revision});
      return obj.content.word;
    };
    const edit=(command,revision)=>actor==='agent'
      ?invoke('document_edit',{command,revision}):call('command',{id,command,revision});
    const reject=async(command,pattern,revision)=>{
      const before=await status(),ast=native().ast(),disk=sha(readFileSync(path));
      await assert.rejects(edit(command,revision??before.revision),error=>{
        assert.match(error.message,pattern);
        log.refused.push({actor,key,kind:command.kind,reason:error.message.slice(0,120)});
        return true;
      });
      assert.strictEqual(native().ast(),ast);
      assert.deepEqual(await status(),before);
      assert.equal(sha(readFileSync(path)),disk);
    };
    const states=[];
    const inspect=async label=>{
      const state=await status(),ast=native().ast(),w=ast.word,src=w.mailMergeSource;
      const preview=await call('preview',{id});
      assert.equal(preview.document.revision,state.revision);
      assert.deepEqual(body(preview.content.word),body(w));
      assert.equal(digest(preview.content.word.mailMergeSource),digest(src));
      const agent=await query('fields'),agentSource=agent.mailMergeSource;
      assert.deepEqual(agentSource,{kind:src.kind,sourceName:src.sourceName,columnCount:src.columns.length,recordCount:src.records.length});
      assert.deepEqual(agent.items.map(f=>f.instruction),w.fields.map(f=>f.instruction));
      const paragraphs=await query('body');
      assert.deepEqual(paragraphs.items.map(p=>p.id),w.blocks.map(p=>p.id));
      assert.strictEqual(native().ast(),ast);
      assert.equal(native().state().legacyFallbackCount,0);
      states.push({label,revision:state.revision,cursor:state.cursor,dirty:state.dirty,agentSource,
        source:digest(src),excluded:src.excludedRecords??[],template:digest([body(w),fields(w)])});
      return src;
    };
    const cycle=async(label,command,verify)=>{
      states.length=0;
      const prior=readFileSync(path),initial=await status(),before=native().ast();
      const old=await inspect('initial');
      const result=await edit(command,initial.revision);
      const live=await status(),changed=native().ast();
      assert.equal(result.change.origin,actor);
      assert.equal(live.cursor,initial.cursor+1);
      assert.equal(live.revision,initial.revision+1);
      assert.equal(live.dirty,true);
      const current=await inspect('edited');
      assert.deepEqual(body(changed.word),body(before.word));
      assert.deepEqual(fields(changed.word),fields(before.word));
      await reject(command,/版本|revision|过期/iu,initial.revision);
      const undo=await call('command',{id,direction:'undo',revision:live.revision});
      assert.strictEqual(native().ast(),before);
      assert.equal(undo.dirty,false);
      assert.equal(sha(native().serialize()),sha(prior));
      assert.deepEqual(await inspect('undo'),old);
      const redo=await call('command',{id,direction:'redo',revision:undo.revision});
      assert.strictEqual(native().ast(),changed);
      assert.deepEqual(await inspect('redo'),current);
      assert.equal(sha(readFileSync(path)),sha(prior));
      const saved=await call('save',{id,revision:redo.revision});
      const bytes=readFileSync(path);
      assert.equal(saved.version,sha(bytes));
      const parts=ensureBytes(prior,bytes);
      await call('discard',{id});id=undefined;
      await attach();
      assert.notStrictEqual(native().ast(),changed);
      assert.deepEqual(await inspect('reopened'),current);
      assert.ok(states.every(s=>s.template===states[0].template));
      assert.equal(states.at(-1).dirty,false);
      const detail=verify({old,current,native:native(),bytes,parts,warnings:result.change.warnings});
      log.edits.push({actor,key,label,kind:command.kind,input:sha(prior),output:sha(bytes),states:[...states],parts,detail});
    };
    await attach();
    try{await task({actor,cycle,reject,native})}finally{if(id)await call('discard',{id})}
  }
}

test('WC-170 switch local sources, isolate prior records and warn about stale mappings',()=>exercise('WC-170',template(true),async({reject,cycle})=>{
  await reject(load('../other.csv',read(register)),/CSV or TSV/iu);
  await reject(load('duplicate.csv',Buffer.from('First,first\nA,B\n')),/unique named columns/iu);
  await cycle('replace',load(register),({old,current,native,bytes,warnings})=>{
    assert.equal(old.sourceName,csv);
    assert.equal(current.sourceName,register);
    assert.deepEqual(current.columns,['Record ID','Recipient','Division']);
    assert.deepEqual({...current.mappings},{Unique:'Record ID'});
    assert.equal(old.mappings['First Name'],'Given');
    assert.deepEqual(warnings.map(d=>d.role).sort(),Object.keys(old.mappings).sort());
    assert.ok(warnings.every(d=>d.reason==='merge-mapping-reset'&&Object.keys(d).length===2));
    const files=unzipSync(bytes);
    assert.ok(!files[old.partPath]);
    assert.equal(sha(files[current.partPath]),fixtures[register]);
    for(const part of Object.values(files))assert.ok(!Buffer.from(part).includes('Deliver Monday, before noon.'));
    assert.ok(!Buffer.from(files['word/_rels/settings.xml.rels']).includes(old.sourceName));
    const active=native.previewMailMerge({index:0}).mailMergePreview;
    assert.ok(active.unresolvedFields.length>0);
    assert.deepEqual(Object.keys(active.values),current.columns);
    return {warnings,unresolved:active.unresolvedFields.length,sourceSha:sha(files[current.partPath])};
  });
}));

test('WC-171 explicit mappings, absent names, duplicate headers, blank mapping and empty cell',()=>exercise('WC-171',template(false),async({native,cycle,reject})=>{
  const prior=native().ast().word.mailMergeSource;
  assert.equal(prior.records[0][prior.columns.indexOf('Family')],'');
  await reject(map({'Last Name':'NotAColumn'}),/field mapping/iu);
  await reject(map({UnknownRole:'Given'}),/field mapping/iu);
  await reject(load('duplicate.csv',Buffer.from('Team, Team \nEast,West\n')),/unique named columns/iu);
  const mappings={...prior.mappings,...assignments,'E-mail Address':''};
  await cycle('map and clear',map(mappings),({current,old,native,parts,bytes})=>{
    assert.deepEqual(parts,[settings]);
    assert.equal(current.mappings['First Name'],'Given');
    assert.equal(current.mappings['Last Name'],'Family');
    assert.equal(current.mappings['E-mail Address'],undefined);
    assert.equal(old.mappings['E-mail Address'],'Email');
    assert.equal(current.records[0][current.columns.indexOf('Family')],'');
    const first=native.previewMailMerge({index:0});
    assert.ok(body(first.word).includes('Greeting: Dear Asha,'));
    assert.ok(!body(first.word).includes('Greeting: Dear Asha Lane,'));
    const xml=Buffer.from(unzipSync(bytes)[settings]).toString();
    assert.match(xml,/w:name w:val="Given"/u);
    assert.match(xml,/w:name w:val="Family"/u);
    return {set:Object.keys(assignments),cleared:'E-mail Address',emptyCell:true};
  });
}));

function merged(s,expected,key,unrelated=false){
  const ast=s.ast(),prior=sha(s.serialize()),state=s.state(),src=ast.word.mailMergeSource;
  const files=unzipSync(Buffer.from(s.exportMailMerge({destination:'separate'}).base64,'base64'));
  assert.equal(Object.keys(files).length,expected.length);
  for(const [sequence,[name,data]] of Object.entries(files).entries()){
    const ordinal=expected[sequence],source=src.records[ordinal];
    const path=join(out,key+'-'+(ordinal+1)+'.docx');
    writeFileSync(path,data);
    const cold=open(name,readFileSync(path));
    try{
      const w=cold.ast().word,lines=body(w);
      assert.ok(lines.includes('Recipient: '+source[1]));
      assert.ok(lines.includes('Division: '+source[2]));
      assert.ok(lines.includes('Source number: '+(ordinal+1)));
      assert.ok(lines.includes('Sequence number: '+(sequence+1)));
      assert.equal(w.mailMergeSource,undefined);
      const entries=unzipSync(data);
      assert.ok(!Object.keys(entries).some(path=>path.includes('/mailMerge/')||path.includes('recipientData')));
      const xml=Buffer.from(entries[main]).toString();
      assert.doesNotMatch(xml,/MERGEFIELD|MERGEREC|MERGESEQ/u);
      if(unrelated){
        assert.deepEqual(fields(w),[['PAGE','7'],['SEQ Check','42']]);
        assert.match(xml,/w:fldSimple w:instr="PAGE"/u);
        assert.match(xml,/w:instrText[^>]*> SEQ Check /u);
      }
      log.files.push({key,source:ordinal+1,sequence:sequence+1,fields:fields(w),sha:sha(data)});
    }finally{cold.close()}
  }
  assert.strictEqual(s.ast(),ast);
  assert.equal(sha(s.serialize()),prior);
  assert.deepEqual(s.state(),state);
}

test('WC-172/173 remove then restore the same recipient and verify actual output ordering',()=>exercise('WC-172',read(dispatch),async({actor,cycle,reject,native})=>{
  assert.deepEqual(native().ast().word.mailMergeSource.excludedRecords,[1]);
  await reject(include(4,false),/select a recipient/iu);
  await reject(include(1,'yes'),/select a recipient/iu);
  await reject({kind:'word.writeMailMergeRecipientRules',excluded:[0]},/inclusion state|unsupported|不支持|未开放/iu);
  await reject({kind:'word.flattenMailMergeFields',edits:[]},/export DOCX|unsupported|不支持|未开放/iu);
  for(const includeAgain of [false,true]){
    const expected=includeAgain?[0,2,3]:[0,3],label=includeAgain?'restore':'exclude';
    await cycle(label,include(2,includeAgain),({current,native,bytes})=>{
      assert.deepEqual(current.excludedRecords,includeAgain?[1]:[1,2]);
      const keys=current.recipientRules.map(r=>Buffer.from(r.tag,'base64').toString());
      assert.deepEqual(keys,includeAgain?['D-2B']:['D-2B','D-3C']);
      assert.equal(sha(unzipSync(bytes)[current.partPath]),fixtures[register]);
      merged(native,expected,actor+'-'+label);
      return {keys,sourceOrdinals:expected.map(x=>x+1)};
    });
  }
}));

test('WC-173 keyed exclusions follow reordered records, stale and detached plans cannot be replayed',()=>{
  const original=read(dispatch),s=open(dispatch,original);
  const [header,a,b,c,d]=read(register).toString().trimEnd().split('\r\n');
  const reordered=Buffer.from([header,c,d,a,b].join('\r\n')+'\r\n');
  const prior=s.ast(),operation=include(2,false);
  try{
    const plan=prepareDocxCommand(prior,operation).writeCommand;
    assert.equal(plan.kind,'word.writeMailMergeRecipientRules');
    assert.deepEqual(plan.excluded,[1,2]);
    const reject=(cmd,label)=>{
      const snapshot=s.ast(),state=s.state(),before=s.serialize();
      assert.throws(()=>editDocxParts(snapshot,readOoxmlArchive(before),cmd),/merge plan is stale or invalid/u);
      assert.strictEqual(s.ast(),snapshot);
      assert.deepEqual(s.state(),state);
      assert.equal(sha(s.serialize()),sha(before));
      log.stale.push({label,revision:state.revision,template:sha(before)});
    };
    reject(structuredClone(plan),'detached');
    s.apply(include(1,true));
    reject(plan,'changed inclusion on same source');
    assert.ok(s.undo()&&s.ast()===prior);
    s.apply(load(register,reordered));
    const next=s.ast();
    assert.notStrictEqual(next,prior);
    assert.deepEqual(next.word.mailMergeSource.columns,prior.word.mailMergeSource.columns);
    assert.deepEqual(next.word.mailMergeSource.records.map(r=>r[0]),['D-3C','D-4D','D-1A','D-2B']);
    assert.deepEqual(next.word.mailMergeSource.excludedRecords??[],[]);
    reject(plan,'same columns but replaced source');
    assert.ok(s.undo()&&s.ast()===prior);
    assert.ok(s.redo()&&s.ast()===next);
    const target=next.word.mailMergeSource.records.findIndex(r=>r[0]==='D-3C');
    s.apply(include(target,false));
    const final=s.ast();
    assert.deepEqual(final.word.mailMergeSource.excludedRecords,[0]);
    assert.ok(s.undo()&&s.ast()===next);
    assert.ok(s.redo()&&s.ast()===final);
    const saved=s.save();
    const cold=open(dispatch,saved);
    try{
      assert.deepEqual(cold.ast().word.mailMergeSource.excludedRecords,[0]);
      merged(cold,[1,2,3],'replaced');
      const zip=unzipSync(saved);
      zip[cold.ast().word.mailMergeSource.partPath]=read(register);
      const restored=open(dispatch,zipSync(zip));
      try{
        assert.deepEqual(restored.ast().word.mailMergeSource.excludedRecords,[2]);
        merged(restored,[0,1,3],'reordered');
      }finally{restored.close()}
    }finally{cold.close()}
  }finally{s.close()}
});

function independentFields(){
  const zip=unzipSync(read(dispatch));
  const unmerged='<w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>7</w:t></w:r></w:fldSimple></w:p>'+
    '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'+
    '<w:r><w:instrText xml:space="preserve"> SEQ Check </w:instrText></w:r>'+
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>42</w:t></w:r>'+
    '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
  const xml=Buffer.from(zip[main]).toString();
  assert.ok(xml.includes('<w:body>'));
  zip[main]=Buffer.from(xml.replace('<w:body>','<w:body>'+unmerged));
  return Buffer.from(zipSync(zip,{mtime:new Date(2001,0,1)}));
}

test('WC-174 per-recipient flattening keeps independent simple and complex fields',()=>exercise('WC-174',independentFields(),async({actor,cycle})=>{
  await cycle('include all, then export local DOCX copies',include(1,true),({current,native})=>{
    assert.deepEqual(current.excludedRecords??[],[]);
    const template=native.ast(),before=native.state();
    assert.deepEqual(fields(template.word).slice(0,2),[['PAGE','7'],['SEQ Check','42']]);
    assert.equal(fields(template.word).length,6);
    assert.throws(()=>native.exportMailMerge({destination:'separate',rows:[1,1]}),/recipient selection/u);
    assert.strictEqual(native.ast(),template);
    assert.deepEqual(native.state(),before);
    merged(native,[0,1,2,3],actor+'-independent',true);
    const combined=native.exportMailMerge({destination:'combined'});
    assert.equal(combined.count,4);
    const bytes=Buffer.from(combined.base64,'base64');
    const cold=open(combined.name,bytes);
    try{
      assert.deepEqual(fields(cold.ast().word),Array.from({length:4},()=>[['PAGE','7'],['SEQ Check','42']]).flat());
      const lines=body(cold.ast().word);
      assert.deepEqual(lines.filter(t=>t.startsWith('Recipient: ')),current.records.map(row=>'Recipient: '+row[1]));
      assert.equal(cold.ast().word.mailMergeSource,undefined);
      assert.strictEqual(native.ast(),template);
      assert.deepEqual(native.state(),before);
    }finally{cold.close()}
    return {mergedSections:combined.count,combined:sha(bytes),retainedFields:8};
  });
}));

test('WC-170/171/172 protected templates refuse recipient data and mapping edits without changing state',()=>{
  const s=open(protectedLetters,read(protectedLetters));
  try{
    const ast=s.ast(),before=s.state();
    for(const command of [load(csv),map(assignments),include(0,false)]){
      assert.throws(()=>s.apply(command),error=>{
        assert.match(error.message,/protected|只读保护|保护/iu);
        log.refused.push({key:'protected',actor:'session',kind:command.kind,reason:'protected'});
        return true;
      });
      assert.strictEqual(s.ast(),ast);
      assert.deepEqual(s.state(),before);
      assert.equal(sha(s.serialize()),fixtures[protectedLetters]);
    }
  }finally{s.close()}
});
