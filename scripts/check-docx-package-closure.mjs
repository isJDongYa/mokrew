// WC-165, WC-178, WC-179. Isolated DOCX package operations and transactional history.
import {SaxesParser} from 'saxes';
import assert from 'node:assert/strict';
import {before,after,test} from 'node:test';
import {createHash} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {unzipSync,zipSync} from 'fflate';
import {RunningTree} from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import {createDocxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
const root=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const out=resolve(process.argv[3]??'dist/test-results/docx-package-closure');
const original='docx-39-west-reach-calibration-release.docx',signed='docx-41-signed-ledger.docx';
const sha=data=>createHash('sha256').update(data).digest('hex');
const read=name=>readFileSync(join(root,name));
const fixtures=Object.fromEntries([original,signed].map(name=>[name,sha(read(name))]));
const log={tree:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),fixtures,edits:[],refused:[],atomic:[]};
const dir=realpathSync(mkdtempSync(join(tmpdir(),'docx-package-')));
const project=join(dir,'copies');
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
let runtime,workspace;
before(async()=>{
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(dir,'workspace');
  mkdirSync(project);mkdirSync(out,{recursive:true});
  runtime=new RunningTree(join(dir,'runtime'));
  workspace=(await runtime.dispatch('workspace.add',{path:project,name:'Package copies'})).id;
});
after(async()=>{
  try{
    for(const [name,digest] of Object.entries(fixtures))assert.equal(sha(read(name)),digest);
    writeFileSync(join(out,'package.json'),JSON.stringify(log,null,2)+'\n');
  }finally{
    await runtime?.close();
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
    rmSync(dir,{recursive:true,force:true});
  }
});

const main='word/document.xml',rels='word/_rels/document.xml.rels',payload='word/afchunk/release-note.html';
const roots='_rels/.rels',types='[Content_Types].xml';
const signatures=['_xmlsignatures/origin.sigs','_xmlsignatures/sig1.xml','_xmlsignatures/cert.cer',
  '_xmlsignatures/_rels/origin.sigs.rels','_xmlsignatures/_rels/sig1.xml.rels'];
const unseal={kind:'document.removeDigitalSignatures'};
const cut=altChunkId=>({kind:'word.deleteAltChunk',altChunkId});
const batch=(...commands)=>({kind:'document.batch',commands});
const insert=paragraphId=>({kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:0,text:'Verified '});
const chunks=s=>s.ast().word.blocks.filter(b=>b.type==='alt-chunk');
const title=s=>s.ast().word.blocks.find(b=>b.type==='paragraph');
const changed=(prior,after)=>[...new Set([...Object.keys(prior),...Object.keys(after)])]
  .filter(k=>!prior[k]||!after[k]||sha(prior[k])!==sha(after[k])).sort();
function elements(pkg,part,tag){
  const data=[],parser=new SaxesParser({xmlns:true});
  parser.on('opentag',node=>{
    if(!tag||node.local===tag)data.push({name:node.local,ns:node.uri,...Object.fromEntries(
      Object.values(node.attributes).map(attr=>[attr.local,attr.value]))});
  });
  parser.write(Buffer.from(pkg[part]).toString()).close();
  return data;
}
function generate(type){
  const pkg=unzipSync(read(original)), id=type==='distinct'?'rSeparate':'rAlternate';
  const alternate='<w:altChunk r:id="'+id+'"><w:altChunkPr><w:matchSrc/></w:altChunkPr></w:altChunk>';
  const mc='<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:f="urn:future">'+
    '<mc:Choice Requires="f">'+alternate+'</mc:Choice><mc:Fallback><w:p w14:paraId="391000F1"/></mc:Fallback></mc:AlternateContent>';
  const extra='<w:p><w:r><w:t>Separate</w:t></w:r></w:p>'+(type==='inactive'?mc:alternate);
  pkg[main]=Buffer.from(Buffer.from(pkg[main]).toString().replace('<w:altChunk r:id="rAlternate"/>',s=>s+extra));
  if(type==='distinct')pkg[rels]=Buffer.from(Buffer.from(pkg[rels]).toString()
    .replace(/<Relationship Id="rAlternate"[^>]*>/u,s=>s+s.replace('rAlternate',id)));
  return zipSync(pkg);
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
      const before=await status(),ast=native().ast(),disk=sha(readFileSync(path)),live=sha(native().serialize());
      await assert.rejects(edit(command,revision??before.revision),error=>{
        assert.match(error.message,pattern);
        log.refused.push({actor,key,kind:command.kind,reason:error.message.slice(0,120)});
        return true;
      });
      assert.strictEqual(native().ast(),ast);
      assert.deepEqual(await status(),before);
      assert.equal(sha(readFileSync(path)),disk);
      assert.equal(sha(native().serialize()),live);
    };
    const cycle=async(label,command,expected,verify,afterUndo)=>{
      const prior=readFileSync(path),initial=await status(),before=native().ast(),states=[];
      const inspect=async stage=>{
        const ast=native().ast(),w=ast.word,s=native().state();
        const body=await query('body'),parts=await query('package');
        const ids=blocks=>blocks.filter(b=>['paragraph','alt-chunk'].includes(b.type)).map(b=>b.id);
        assert.deepEqual(ids(body.items),ids(w.blocks));
        assert.deepEqual(parts.items.map(x=>x.path).sort(),ast.container.parts.map(p=>p.path).sort());
        assert.deepEqual(ast.container.missingTargets,[]);
        assert.equal(s.legacyFallbackCount,0);
        assert.strictEqual(native().ast(),ast);
        states.push([stage,s.revision,s.cursor,s.dirty,s.canUndo,s.canRedo]);
        return {chunks:chunks(native()).map(b=>[b.id,b.matchSource]),signed:ast.container.signatureInspection.signatures.length,
          parts:parts.items.map(x=>x.path).sort(),title:title(native()).text};
      };
      const old=await inspect('initial');
      const result=await edit(command,initial.revision);
      const live=await status(),updated=native().ast(),current=await inspect('edited');
      assert.equal(result.change.origin,actor);
      assert.equal(live.cursor,initial.cursor+1);
      assert.equal(live.revision,initial.revision+1);
      assert.equal(live.dirty,true);
      const compiled=unzipSync(native().serialize());
      assert.deepEqual(changed(unzipSync(prior),compiled),[...expected].sort());
      const undo=await call('command',{id,direction:'undo',revision:live.revision});
      assert.strictEqual(native().ast(),before);
      assert.equal(undo.dirty,false);
      assert.equal(sha(native().serialize()),sha(prior));
      assert.deepEqual(await inspect('undo'),old);
      if(afterUndo)await afterUndo(reject);
      const redo=await call('command',{id,direction:'redo',revision:undo.revision});
      assert.strictEqual(native().ast(),updated);
      assert.deepEqual(await inspect('redo'),current);
      assert.deepEqual(unzipSync(native().serialize()),compiled);
      assert.equal(sha(readFileSync(path)),sha(prior));
      const saved=await call('save',{id,revision:redo.revision});
      const bytes=readFileSync(path);
      assert.equal(saved.version,sha(bytes));
      assert.deepEqual(unzipSync(bytes),compiled);
      await call('discard',{id});id=undefined;
      await attach();
      assert.notStrictEqual(native().ast(),updated);
      assert.deepEqual(await inspect('reopened'),current);
      assert.equal((await status()).dirty,false);
      const detail=verify({old,current,native:native(),prior:unzipSync(prior),compiled});
      log.edits.push({actor,key,label,kind:command.kind,input:sha(prior),output:sha(bytes),states,parts:expected,detail});
    };
    await attach();
    try{await task({actor,cycle,reject,native})}finally{if(id)await call('discard',{id})}
  }
}

test('WC-178 second target error restores the original session, success creates one history entry',async()=>{
  const input=read(original),s=open(original,input),first=cut('word:alt-chunk:rAlternate');
  const bad=batch(first,insert('MISSING')),reason=/batch command 2 .*word.editTextSelection.*paragraph was not found/iu;
  try{
    const ast=s.ast(),state=s.state();
    assert.throws(()=>s.apply(bad),e=>{
      assert.equal(e.commandIndex,1);assert.equal(e.commandKind,'word.editTextSelection');
      assert.equal(e.target.paragraphId,'MISSING');assert.match(e.message,reason);
      log.atomic.push({index:e.commandIndex,command:e.commandKind,target:e.target,code:e.code});
      return true;
    });
    assert.strictEqual(s.ast(),ast);assert.deepEqual(s.state(),state);
    assert.equal(sha(s.serialize()),sha(input));
  }finally{s.close()}
  await exercise('WC-178',input,async({native,cycle,reject})=>{
    await reject(bad,reason);
    await reject(batch(first,unseal),/explicit standalone/iu);
    await cycle('two steps',batch(first,insert(title(native()).id)),[main,rels,payload],({old,current,compiled})=>{
      assert.equal(current.title,'Verified '+old.title);
      assert.equal(old.chunks.length,1);assert.equal(current.chunks.length,0);
      assert.ok(!compiled[payload]);assert.equal(elements(compiled,main,'altChunk').length,0);
      return {titlePrefix:true,remaining:0};
    },reject=>reject(bad,reason));
  });
});

test('WC-179 explicit removal clears the full signature chain, preserves unrelated parts and reopens unsigned',
  ()=>exercise('WC-179',read(signed),async({native,cycle,reject})=>{
    const initial=native().ast().container;
    assert.deepEqual(initial.signatureInspection.origins,[signatures[0]]);
    assert.deepEqual(initial.signatureInspection.signatures.map(s=>s.part),[signatures[1]]);
    const chain=['',...signatures.slice(0,2)].map((source,i)=>{
      const set=initial.relationshipSets.find(s=>s.sourcePart===source);
      const link=set.relationships.find(r=>r.resolvedTarget===signatures[i]);
      assert.ok(link.type.includes('/digital-signature/'));
      return link.id;
    });
    assert.deepEqual(chain,['signatureOrigin','signatureRecord','signatureCertificate']);
    const edit=insert(title(native()).id);
    await reject(edit,/digitally signed/iu);
    await reject(batch(unseal,edit),/digitally signed|explicit standalone/iu);
    await cycle('explicit',unseal,[types,roots,...signatures],({old,current,native,prior,compiled})=>{
      const container=native.ast().container;
      assert.equal(old.signed,1);assert.equal(current.signed,0);
      assert.deepEqual(container.signatureInspection,{origins:[],signatures:[]});
      assert.deepEqual(current.parts,old.parts.filter(part=>!signatures.includes(part)));
      assert.deepEqual(container.relationshipSets,initial.relationshipSets.filter(set=>!signatures.includes(set.sourcePart))
        .map(set=>set.sourcePart?set:{...set,relationships:set.relationships.filter(r=>r.id!=='signatureOrigin')}));
      for(const part of signatures)assert.ok(prior[part]&&!compiled[part]);
      const beforeLinks=elements(prior,roots,'Relationship'),beforeTypes=elements(prior,types);
      const links=beforeLinks.filter(r=>r.Id!=='signatureOrigin');
      const registrations=beforeTypes.filter(t=>!signatures.includes(t.PartName?.slice(1)));
      assert.equal(beforeLinks.length-links.length,1);assert.equal(beforeTypes.length-registrations.length,3);
      assert.deepEqual(elements(compiled,roots,'Relationship'),links);
      assert.deepEqual(elements(compiled,types),registrations);
      for(const part of [roots,types])assert.doesNotMatch(Buffer.from(compiled[part]).toString(),/digital-signature|_xmlsignatures/iu);
      return {chain,removedRegistrations:3,preservedParts:Object.keys(compiled).length-2};
    },reject=>reject(edit,/digitally signed/iu));
    const current=open(signed,native().serialize());
    try{
      const state=current.state(),original=current.ast();
      assert.deepEqual(current.apply(unseal).changedParts,[]);
      assert.strictEqual(current.ast(),original);
      assert.deepEqual(current.state(),state);
      current.apply(insert(title(current).id));
      assert.ok(title(current).text.startsWith('Verified '));
      assert.ok(current.undo());
      assert.strictEqual(current.ast(),original);
    }finally{current.close()}
  }));

for(const type of ['distinct','shared','inactive']){
  test('WC-165 retained payload: '+type,()=>exercise('WC-165-'+type,generate(type),async({native,cycle,reject})=>{
    const initial=chunks(native()),distinct=type==='distinct',inactive=type==='inactive';
    assert.equal(initial.length,inactive?1:2);
    assert.equal(new Set(initial.map(x=>x.id)).size,initial.length);
    assert.ok(initial.every(x=>x.partPath===payload));
    assert.deepEqual(initial.map(x=>x.matchSource),inactive?[false]:[false,true]);
    if(!distinct)await reject(cut('word:alt-chunk:rAlternate'),/does not exist or is not unique/iu);
    if(inactive)await reject(cut('word:alt-chunk-occurrence:2:rAlternate'),/does not exist or is not unique/iu);
    const picked=initial[distinct?1:0];
    await cycle('retain',cut(picked.id),distinct?[main,rels]:[main],({current,prior,compiled})=>{
      const links=elements(compiled,rels,'Relationship').filter(link=>link.Target==='afchunk/release-note.html');
      assert.deepEqual(links.map(r=>r.Id),['rAlternate']);
      assert.equal(elements(compiled,main,'altChunk').length,1);
      assert.equal(elements(compiled,main,'matchSrc').length,distinct?0:1);
      assert.deepEqual(compiled[payload],prior[payload]);
      assert.deepEqual(current.chunks,inactive?[]:[['word:alt-chunk:rAlternate',!distinct]]);
      if(inactive){
        const branch=pkg=>Buffer.from(pkg[main]).toString().match(/<mc:AlternateContent[\s\S]*?<\/mc:AlternateContent>/u)?.[0];
        assert.ok(branch(prior));
        assert.equal(branch(compiled),branch(prior));
      }
      return {retained:sha(compiled[payload]),visible:current.chunks.length,inactive};
    });
    await reject(cut(picked.id),/does not exist or is not unique/iu);
    if(inactive){
      await reject(cut('word:alt-chunk:rAlternate'),/does not exist or is not unique/iu);
      return;
    }
    const [remaining]=chunks(native());
    assert.ok(remaining.blocks.some(b=>b.text?.includes('supplemental note')));
    await cycle('last reference',cut(remaining.id),[main,rels,payload],({current,compiled})=>{
      assert.deepEqual(current.chunks,[]);
      assert.ok(!compiled[payload]);
      assert.equal(elements(compiled,main,'altChunk').length,0);
      assert.ok(!elements(compiled,rels,'Relationship').some(link=>link.Target==='afchunk/release-note.html'));
      return {remaining:0};
    });
  }));
}

test('WC-165 materialize one selected occurrence and retain the other reference',()=>{
  const s=open(original,generate('shared'));
  try{
    const initial=s.ast(),target=chunks(s)[1];
    s.apply({kind:'word.materializeAltChunk',altChunkId:target.id});
    assert.deepEqual(chunks(s).map(b=>b.matchSource),[false]);
    assert.ok(s.ast().word.blocks.some(b=>b.text?.includes('supplemental note')));
    assert.deepEqual(unzipSync(s.serialize())[payload],unzipSync(read(original))[payload]);
    assert.ok(s.undo());assert.strictEqual(s.ast(),initial);
    assert.ok(s.redo());
    const cold=open(original,s.save());
    try{
      assert.deepEqual(chunks(cold).map(b=>b.matchSource),[false]);
      assert.ok(cold.ast().word.blocks.some(b=>b.text?.includes('supplemental note')));
    }finally{cold.close()}
  }finally{s.close()}
});
