// Run on a built tree and the test1 root. Exercise the two public edit
// callers on independent source copies and inspect the persisted XML as well.
import assert from 'node:assert/strict';
import {before,after,test} from 'node:test';
import {createHash} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {unzipSync,zipSync} from 'fflate';
import {RunningTree} from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import {createDocxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
const docs={D038:'docx-27-spillway-relay-comment-threads.docx'};
const fixtures=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const src=key=>readFileSync(join(fixtures,docs[key]));
const sha=x=>createHash('sha256').update(x).digest('hex');
const main='word/document.xml';
const results={tree:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),
  sources:Object.fromEntries(Object.entries(docs).map(([key,name])=>[key,{name,sha256:sha(src(key))}])),edits:[],rejections:[]};
const root=realpathSync(mkdtempSync(join(tmpdir(),'docx-comment-threads-')));
const project=join(root,'project');
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
let tree,workspace;
before(async()=>{
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'default');
  tree=new RunningTree(join(root,'runtime'));
  workspace=(await tree.dispatch('workspace.add',{path:project,name:'Comment threads'})).id;
});
after(async()=>{
  try{
    for(const [key,item] of Object.entries(results.sources))assert.equal(sha(src(key)),item.sha256);
    if(process.argv[3]){
      const out=resolve(process.argv[3]);
      mkdirSync(out,{recursive:true});
      writeFileSync(join(out,'comments.json'),JSON.stringify(results,null,2)+'\n');
    }
  }finally{
    await tree?.close();
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
    rmSync(root,{recursive:true,force:true});
  }
});

const rels='word/_rels/document.xml.rels',types='[Content_Types].xml';
const comments='word/comments.xml',extended='word/commentsExtended.xml',ids='word/commentsIds.xml';
const people='word/review/users.xml',extra='word/review/details.xml';
const xml=(parts,path)=>Buffer.from(parts[path]).toString();
const initial=src('D038');
function variant(bytes,patch) {
  const parts=unzipSync(bytes);
  const change=(part,f)=>{
    const old=xml(parts,part),s=f(old);
    assert.notEqual(old,s,part);
    parts[part]=Buffer.from(s);
  };
  patch(parts,change);
  return Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
}
const durable={'90':'7D27005A','42':'7D27002A','43':'7D27002B','44':'7D27002C','14':'7D27000E','18':'7D270012','7':'7D270007'};
const when='2026-08-28T18:23:45Z';
const complete=variant(initial,(parts,change)=>{
  const person=(author,user)=>'<w15:person w15:author="'+author+'">'+(user?'<w15:presenceInfo w15:providerId="AD" w15:userId="'+user+'"/>':'')+'</w15:person>';
  const extension=(id,key)=>'<w16cex:commentExtensible w16cex:durableId="'+id+'" w16cex:dateUtc="'+when+'">'+
    '<w16cex:extLst><w16:ext uri="urn:private:test"><x:meta x:case="'+key+'"/></w16:ext></w16cex:extLst></w16cex:commentExtensible>';
  const add=(path,id,role,version,payload)=>{
    parts[path]=Buffer.from(payload);
    change(rels,x=>x.replace('</Relationships>','<Relationship Id="'+id+'" Type="http://schemas.microsoft.com/office/'+version+'/relationships/'+role+'" Target="'+path.slice(5)+'"/></Relationships>'));
    change(types,x=>x.replace('</Types>','<Override PartName="/'+path+'" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.'+role+'+xml"/></Types>'));
  };
  add(people,'rP','people','2011','<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">'+
    person('Dara Voss','dv-1')+person('Dara Voss','dv-2')+person('Miles Hart')+person('Jules Patel','jp-3')+'</w15:people>');
  add(extra,'rE','commentsExtensible','2018/08','<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex" xmlns:w16="http://schemas.microsoft.com/office/word/2018/wordml" xmlns:x="urn:test">'+
    Object.entries(durable).map(([key,id])=>extension(id,key)).join('')+'</w16cex:commentsExtensible>');
});
const missing=variant(initial,(parts,change)=>{
  for(const part of [ids,extended]){
    delete parts[part];
    change(types,x=>x.replace(/<Override [^>]*\/>/gu,s=>s.includes('/'+part+'"')?'':s));
    change(rels,x=>x.replace(/<Relationship [^>]*\/>/gu,s=>s.includes(part.slice(5)+'"')?'':s));
  }
});
const renumbered=variant(complete,(_,change)=>{
  for(const path of [main,comments])change(path,x=>x.replace(/(<w:comment(?:RangeStart|RangeEnd|Reference)?\b[^>]*?w:id=")42"/gu,'$1'+'420"'));
  change(extended,x=>x.replace('w15:paraIdParent="2700B2A1"','w15:paraIdParent="2700B2C0"'));
});
const byId=(w,id)=>w.comments.find(c=>c.id===id);
const summary=c=>[c.id,c.replyToCommentId,c.resolved??false,c.durableId,c.commentParagraphId,c.author,c.date,c.dateUtc,c.text];
const projectWord=w=>[w.comments.map(summary),w.blocks.map(b=>b.text),w.people?.records];
const projection=w=>sha(JSON.stringify(projectWord(w))).slice(0,16);
const changedParts=(a,b)=>[...new Set([...Object.keys(a),...Object.keys(b)])]
  .filter(path=>!(a[path]&&b[path]&&sha(a[path])===sha(b[path]))).sort();
const cascade=id=>({kind:'word.deleteComment',commentId:id});
async function cycle(key,doc,bytes,scenario){
  for(const actor of ['editor','agent']){
    const path=join(project,key+'-'+actor+'.docx');
    writeFileSync(path,bytes);
    const call=(action,args)=>tree.dispatch('document.'+action,{...args,workspace});
    const {id}=await call('open',{path,editor:true});
    const status=()=>call('status',{id});
    const native=()=>tree.tree.startById('mokrew.document.docx').get(id).native;
    const invoke=async(name,args)=>{
      let reply=await tree.dispatch('tool.invoke',{workspace,name,input:{id,...args}});
      if(reply.detailResource)reply=JSON.parse(tree.resources.bytes(reply.detailResource).toString());
      if(!reply.ok)throw new Error(reply.text);
      return JSON.parse(reply.text);
    };
    const read=async word=>{
      const data=await invoke('document_read',{word});
      assert.deepEqual(data.source,{kind:'session',id,revision:(await status()).revision});
      return data.content.word;
    };
    const edit=(command,revision)=>actor==='agent'?invoke('document_edit',{command,revision}):call('command',{id,command,revision});
    const reject=async(command,pattern,revision)=>{
      const before=await status(),ast=native().ast();
      let message;
      await assert.rejects(edit(command,revision??before.revision),error=>{
        message=error.message;
        assert.match(message,pattern);
        return true;
      });
      assert.strictEqual(native().ast(),ast);
      assert.deepEqual(await status(),before);
      assert.equal(sha(readFileSync(path)),sha(bytes));
      results.rejections.push({key,actor,kind:command.kind,message});
    };
    const views=[];
    const check=async()=>{
      const preview=await call('preview',{id});
      const {revision,cursor,dirty}=await status();
      const w=native().ast().word;
      assert.equal(preview.document.revision,revision);
      assert.equal(projection(preview.content.word),projection(w));

      const list=(await read({scope:'comments'})).items;
      assert.deepEqual(list.map(summary),w.comments.filter(c=>!c.replyToCommentId).map(summary));
      const seen=new Set();
      for(const row of w.comments){
        if(!row.replyToCommentId||seen.has(row.replyToCommentId))continue;
        seen.add(row.replyToCommentId);
        const data=await read({scope:'comments',id:row.replyToCommentId});
        assert.deepEqual(summary(data.comment),summary(byId(w,row.replyToCommentId)));
        assert.deepEqual(data.items.map(summary),w.comments.filter(c=>c.replyToCommentId===row.replyToCommentId).map(summary));
      }
      assert.equal(sha(readFileSync(path)),sha(bytes));
      views.push({revision,cursor,dirty,hash:projection(w)});
      return list;
    };
    await call('mode',{id,edit:true});
    const first=await status(),original=native().ast();
    const list=await check();
    const plan=await scenario({read,list,reject,word:original.word});
    const {command,verify}=plan;
    const receipt=await edit(command,first.revision);
    const changed=native().ast(),updated=await status();
    assert.equal(updated.revision,first.revision+1);
    assert.equal(updated.cursor,first.cursor+1);
    assert.equal(updated.dirty,true);
    assert.equal(receipt.change.origin,actor);
    assert.equal(receipt.change.baseRevision,first.revision);

    const inspect=w=>{
      assert.deepEqual(w.blocks.map(b=>b.text),original.word.blocks.map(b=>b.text));
      assert.deepEqual(w.people,original.word.people);
      return verify(w);
    };
    await check();
    const detail=inspect(changed.word);
    await reject(command,/版本|revision|过期/iu,first.revision);
    const undo=await call('command',{id,direction:'undo',revision:updated.revision});
    assert.strictEqual(native().ast(),original);
    assert.equal(undo.dirty,false);
    assert.equal(sha(native().serialize()),sha(bytes));
    await check();
    const redo=await call('command',{id,direction:'redo',revision:undo.revision});
    assert.strictEqual(native().ast(),changed);
    assert.deepEqual(inspect(native().ast().word),detail);
    await check();
    assert.notEqual(views[0].hash,views[1].hash);
    assert.equal(views[0].hash,views[2].hash);
    assert.equal(views[1].hash,views[3].hash);
    const saved=await call('save',{id,revision:redo.revision});
    const disk=readFileSync(path);
    assert.equal(saved.version,sha(disk));
    assert.equal(saved.dirty,false);
    const originalParts=unzipSync(bytes),savedParts=unzipSync(disk);
    const parts=changedParts(originalParts,savedParts);
    assert.deepEqual([...receipt.change.changedParts].sort(),parts);
    assert.deepEqual(parts,plan.parts.sort());
    plan.xml(savedParts,originalParts);
    await call('discard',{id});
    const cold=open(docs[doc],readFileSync(path));
    try{
      assert.deepEqual(inspect(cold.ast().word),detail);
      assert.equal(projection(cold.ast().word),projection(changed.word));
      assert.equal(sha(cold.serialize()),sha(disk));
      results.edits.push({key,doc,actor,kind:command.kind,source:sha(bytes).slice(0,16),saved:sha(disk).slice(0,16),
        views,parts,detail,reopened:projection(cold.ast().word)});
    }finally{cold.close()}
  }
}

for(const [key,bytes,target,removed] of [
  ['source',initial,'42',['42','43','44']],
  ['complete',complete,'42',['42','43','44']],
  ['renumbered',renumbered,'420',['420','43','44']],
  ['reply',complete,'43',['43']],
])test('WC-149 delete '+key+' without redirecting replies',()=>cycle(key,'D038',bytes,async({list,word,read,reject})=>{
  const source=target==='43'?(await read({scope:'comments',id:'42'})).items:list;
  const row=source.find(c=>c.id===target);
  assert.equal(row.durableId,durable[target==='420'?'42':target]);
  assert.equal(byId(word,'43').replyToCommentId,key==='renumbered'?'44':'42');
  assert.equal(byId(word,'18').replyToCommentId,'14');
  assert.equal(byId(word,'14').resolved,true);
  await reject(cascade('852'),/not found/iu);
  const parts=[comments,extended,ids,...(key==='source'?[]:[extra]),main];
  return {command:cascade(row.id),parts,verify(w){
    assert.deepEqual(w.comments.map(summary),word.comments.filter(c=>!removed.includes(c.id)).map(summary));
    assert.ok(w.comments.every(c=>!c.replyToCommentId||byId(w,c.replyToCommentId)));
    if(key!=='source') {
      assert.equal(byId(w,'90').dateUtc,when);
      assert.equal(byId(w,'90').date,'2026-08-28T18:20:00Z');
      assert.equal(byId(w,'90').extensiblePartPath,extra);
    }
    return {removed,retained:w.comments.map(c=>[c.id,c.replyToCommentId??null,c.durableId])};
  },xml(after,before){
    for(const c of word.comments){
      const keep=!removed.includes(c.id);
      assert.equal(xml(after,ids).includes(c.durableId),keep);
      assert.equal(xml(after,extended).includes('w15:paraId="'+c.commentParagraphId+'"'),keep);
      if(!keep)assert.ok(!xml(after,main).includes('w:id="'+c.id+'"'));
      if(key==='source')continue;
      const oldId=c.id==='420'?'42':c.id;
      assert.equal(xml(after,extra).includes('x:case="'+oldId+'"'),keep);
      assert.equal(xml(after,extra).includes(c.durableId),keep);
    }
    if(key!=='source')assert.deepEqual(after[people],before[people]);
  }};
}));

results.companions=[];
function roundtrip(key,bytes,command,verify){
  const s=open(docs.D038,bytes);
  const before=s.ast(),w=before.word;
  try{
    const edit=s.apply(command);
    assert.equal(edit.changed,true);
    const changed=s.ast();
    const detail=verify(changed.word,w);
    assert.ok(s.undo());
    assert.strictEqual(s.ast(),before);
    assert.equal(sha(s.serialize()),sha(bytes));
    assert.ok(s.redo());
    assert.strictEqual(s.ast(),changed);
    const disk=s.save(),parts=unzipSync(disk);
    const paths=changedParts(unzipSync(bytes),parts);
    assert.deepEqual(paths,[...edit.changedParts].sort());
    const cold=open(docs.D038,disk);
    try{
      assert.deepEqual(verify(cold.ast().word,w),detail);
      assert.equal(projection(cold.ast().word),projection(changed.word));
      assert.equal(sha(cold.serialize()),sha(disk));
    }finally{cold.close()}
    results.companions.push({key,kind:command.kind,paths,detail});
    return parts;
  }finally{s.close()}
}
for(const [key,bytes] of [['standard',missing],['partial',initial],['full',complete]])test('EX-02 HX-03 '+key+' ordinary comment saves',()=>{
  const ordinary='Checked the previous relay revision.';
  const parts=roundtrip(key,bytes,{kind:'word.updateComment',commentId:'90',text:ordinary},(w,was)=>{
    const current=byId(w,'90');
    assert.equal(current.text,ordinary);
    assert.deepEqual(w.comments.map(c=>summary(c).slice(0,-1)),was.comments.map(c=>summary(c).slice(0,-1)));
    assert.deepEqual(w.people,was.people);
    assert.equal(byId(w,'14').resolved,key==='standard'?undefined:true);
    assert.equal(byId(w,'43').replyToCommentId,key==='standard'?undefined:'42');
    assert.equal(current.durableId,key==='standard'?undefined:durable['90']);
    assert.equal(current.dateUtc,key==='full'?when:undefined);
    if(key==='full'){
      const peopleFor=id=>w.people.records.filter(p=>p.author===byId(w,id).author);
      assert.deepEqual(peopleFor('42').map(p=>p.presence.userId),['dv-1','dv-2']);
      assert.deepEqual(peopleFor('43'),[{author:'Miles Hart'}]);
      assert.equal(peopleFor('90')[0].presence.userId,'jp-3');
    }
    return {count:w.comments.length,authorRows:w.people?.records.length??0,extensions:!!current.durableId};
  });
  const original=unzipSync(bytes);
  for(const path of [extended,ids,extra,people])assert.deepEqual(parts[path],original[path]);
});

test('HX-02 MX-005 edit the anchor in a resolved thread and preserve nested parents',()=>{
  const bytes=variant(renumbered,(_,change)=>change(extended,x=>x.replace('w15:done="0"','w15:done="1"')));
  const input=open(docs.D038,bytes);
  const anchor=byId(input.ast().word,'420');
  const paragraphId=anchor.startParagraphId;
  input.close();
  const parts=roundtrip('resolved-thread',bytes,{kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:0,expectedText:'',text:'AB'},(w,was)=>{
    assert.equal(byId(w,'420').commentParagraphId,'2700B2A1');
    assert.equal(byId(w,'420').resolved,true);
    assert.equal(byId(w,'44').replyToCommentId,'420');
    assert.equal(byId(w,'43').replyToCommentId,'44');
    assert.deepEqual(w.comments.map(summary),was.comments.map(summary));
    assert.equal(w.blocks.find(b=>b.id===paragraphId).text,'AB'+was.blocks.find(b=>b.id===paragraphId).text);
    return {parentChain:['43','44','420'],resolved:true,paragraphId};
  });
  for(const path of [comments,extended,ids,extra,people])assert.deepEqual(parts[path],unzipSync(bytes)[path]);
});
test('HX-04 HX-05 HX-18 renumbering preserves surviving binding, detached extensions reported',()=>{
  const bytes=variant(renumbered,(_,change)=>{
    change(extra,x=>x.replace('</w16cex:commentsExtensible>','<w16cex:commentExtensible w16cex:durableId="0F0F0F0F" w16cex:dateUtc="'+when+'"/></w16cex:commentsExtensible>'));
    change(extended,x=>x.replace('w15:paraIdParent="2700B0E0"','w15:paraIdParent="2700DEAD"'));
  });
  const parts=roundtrip('orphan',bytes,cascade('43'),(w,was)=>{
    const issue=w.partDiagnostics.find(d=>d.code==='missing-comment-parent');
    assert.equal(issue.id,'18');
    assert.equal(issue.parentParagraphId,'2700DEAD');
    assert.equal(byId(w,'18').replyToCommentId,undefined);
    assert.ok(w.partDiagnostics.some(d=>d.code==='orphan-comment-extensible'&&d.durableId==='0F0F0F0F'));
    assert.equal(byId(w,'420').durableId,durable['42']);
    assert.equal(byId(w,'420').dateUtc,when);
    assert.deepEqual(w.comments.map(summary),was.comments.filter(c=>c.id!=='43').map(summary));
    return {retained:'420',durableId:durable['42'],issues:w.partDiagnostics.map(d=>d.code)};
  });
  assert.match(xml(parts,extra),/0F0F0F0F/u);
  assert.doesNotMatch(xml(parts,extra),/7D27002B/u);
  assert.match(xml(parts,extra),/x:case="42"/u);
});
test('Reject ambiguous ownership without silently merging two threads',()=>{
  const cases=[
    [ids,x=>x.replace('7D27005A','7D27002A'),'duplicate-comment-durable-id'],
    [comments,x=>x.replace('2700B5A0','2700B2A1'),'ambiguous-comment-paragraph'],
    [extended,x=>x.replace('</w15:commentsEx>','<w15:commentEx w15:paraId="2700B2B0" w15:paraIdParent="2700B5A0"/></w15:commentsEx>'),'duplicate-comment-extension'],
  ];
  for(const [path,mutate,diagnostic] of cases){
    const bytes=variant(complete,(_,change)=>change(path,mutate));
    const s=open(docs.D038,bytes);
    try {
      const original=s.ast();
      assert.ok(original.word.partDiagnostics.some(d=>d.code===diagnostic));
      assert.throws(()=>s.apply(cascade('42')),/Ambiguous DOCX comment/u);
      assert.strictEqual(s.ast(),original);
      assert.equal(sha(s.serialize()),sha(bytes));
      results.rejections.push({key:'ambiguous',kind:'word.deleteComment',message:diagnostic});
    }finally{s.close()}
  }
});
