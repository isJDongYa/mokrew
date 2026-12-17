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
import {wordFootnoteCounter,pageNumberText} from '../dist/tree/node_modules/@mokrew/document/dist/docx/note-numbering.js';
const docs={D023:'docx-12-footnotes-across-pages.docx',D033:'docx-22-relay-cabinet-stories.docx',D136:'docx-90-spillway-separate-stories.docx'};
const fixtures=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const src=key=>readFileSync(join(fixtures,docs[key]));
const sha=x=>createHash('sha256').update(x).digest('hex');
const main='word/document.xml';
const results={tree:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),
  sources:Object.fromEntries(Object.entries(docs).map(([key,name])=>[key,{name,sha256:sha(src(key))}])),edits:[],rejections:[]};
const root=realpathSync(mkdtempSync(join(tmpdir(),'docx-stories-')));
const project=join(root,'project');
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
let tree,workspace;
before(async()=>{
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'default');
  tree=new RunningTree(join(root,'runtime'));
  workspace=(await tree.dispatch('workspace.add',{path:project,name:'Story closure'})).id;
});
after(async()=>{
  try{
    for(const [key,item] of Object.entries(results.sources))assert.equal(sha(src(key)),item.sha256);
    if(process.argv[3]){
      const out=resolve(process.argv[3]);
      mkdirSync(out,{recursive:true});
      writeFileSync(join(out,'stories.json'),JSON.stringify(results,null,2)+'\n');
    }
  }finally{
    await tree?.close();
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
    rmSync(root,{recursive:true,force:true});
  }
});

const rels='word/_rels/document.xml.rels',settings='word/settings.xml',foot='word/footnotes.xml';
const xml=(parts,path)=>Buffer.from(parts[path]).toString();
const modify=(doc,patch)=>{
  const parts=unzipSync(src(doc));
  const update=(path,change)=>{
    const before=xml(parts,path),after=change(before);
    assert.notEqual(before,after);
    parts[path]=Buffer.from(after);
  };
  patch(update);
  return Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
};
const changedParts=(a,b)=>[...new Set([...Object.keys(a),...Object.keys(b)])]
  .filter(path=>!(a[path]&&b[path]&&sha(a[path])===sha(b[path]))).sort();
const stories=w=>[
  ...['footnote','endnote'].flatMap(t=>w[t+'s'].map(n=>['word:story:'+t+':'+n.id,n.blocks])),
  ...w.noteSpecialStories.map(n=>['word:story:note-separator:'+n.noteType+':'+n.kind+':'+n.id,n.blocks]),
];
const pages=s=>['headers','footers'].map(k=>(s[k]??[]).map(h=>[h.type,h.partPath,h.inherited===true]));
const noteRefs=w=>w.blocks.flatMap((b,i)=>(b.runs??[]).filter(r=>r.noteReference).map(r=>[i,r.noteReference.noteType,r.noteReference.noteId]));
const text=blocks=>blocks.map(p=>p.text);
const pageText=w=>w.sections.map(s=>[pages(s),...[...(s.headers??[]),...(s.footers??[])].map(h=>text(h.blocks))]);
const notes=w=>stories(w).map(([id,blocks])=>[id,text(blocks)]);
const projection=w=>sha(JSON.stringify([text(w.blocks),pageText(w),noteRefs(w),notes(w)])).slice(0,16);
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
      const list=(await read({scope:'stories',limit:100})).items;
      if(doc==='D033'){
        for(const section of w.sections){
          const page=(await read({scope:'section',id:section.id})).section;
          assert.deepEqual(pages(page),pages(section));
          for(const story of [...section.headers,...section.footers]){
            const item=list.find(t=>t.partPath===story.partPath);
            assert.equal(item.references.find(ref=>ref.sectionId===section.id).inherited,story.inherited);
            const target=await read({scope:'stories',id:item.id});
            assert.equal(target.items[0].preview,story.blocks[0].text);
          }
        }
        const paths=w.sections.flatMap(s=>[...s.headers,...s.footers].map(h=>h.partPath));
        assert.deepEqual(list.filter(t=>['header','footer'].includes(t.kind)).map(t=>t.partPath).sort(),[...new Set(paths)].sort());
      }else{
        const expected=stories(w);
        assert.deepEqual(list.filter(t=>['note-separator','footnote','endnote'].includes(t.kind)).map(t=>t.id).sort(),
          expected.map(([id])=>id).sort());
        for(const [target,blocks] of expected){
          const result=await read({scope:'stories',id:target});
          assert.deepEqual(result.items.map(p=>[p.preview,p.length]),blocks.map(({text})=>[text.length>160?text.slice(0,160)+'…':text,text.length]));
        }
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
      assert.deepEqual(text(w.blocks),text(original.word.blocks));
      if(doc!=='D033')assert.deepEqual(pageText(w),pageText(original.word));
      if(doc!=='D023')assert.deepEqual(noteRefs(w),noteRefs(original.word));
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

const aliasFooter=modify('D033',update=>{
  update(main,x=>x.replace('r:id="rId11"/>','r:id="rId11"/><w:footerReference w:type="default" r:id="rShared"/>'));
  update(rels,x=>x.replace('</Relationships>','<Relationship Id="rShared" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="FOOTER1.XML"/></Relationships>'));
});
for(const story of ['header','footer'])test('WC-131 delete second-section '+story+' override and inherit first',()=>cycle(
  'WC-131-'+story,'D033',story==='header'?src('D033'):aliasFooter,async({read,word,reject})=>{
    const page=(await read({scope:'section',id:'word:section:1'})).section;
    const slot=story+'s';
    assert.equal(page[slot][0].inherited,false);
    const command={kind:'word.deleteHeaderFooter',sectionId:page.id,story,type:'default'};
    await reject({...command,type:'first'},/not exist|not found/iu);
    await reject({...command,sectionId:'word:section:99'},/section/iu);
    const removingHeader=story==='header';
    const parts=removingHeader?[main,rels,'[Content_Types].xml','word/header2.xml']:[main,rels];
    return {command,parts,verify(w){
      const [first,second]=w.sections;
      const inherited=second[slot][0];
      assert.equal(inherited.inherited,true);
      assert.equal(inherited.partPath,first[slot][0].partPath);
      assert.deepEqual(text(inherited.blocks),text(first[slot][0].blocks));
      assert.deepEqual(pages(first),pages(word.sections[0]));
      const other=removingHeader?'footers':'headers';
      assert.deepEqual(text(second[other][0].blocks),text(word.sections[1][other][0].blocks));
      return {story,path:inherited.partPath,inherited:true};
    },xml(after,before){
      const id=removingHeader?'rId11':'rShared';
      assert.ok(!xml(after,main).includes('r:id="'+id+'"'));
      assert.ok(!xml(after,rels).includes('Id="'+id+'"'));
      for(const path of ['word/header1.xml','word/footer1.xml'])assert.deepEqual(after[path],before[path]);
      assert.match(xml(after,rels),/Id="rId10"[^>]*Target="footer1.xml"/u);
      if(removingHeader)assert.equal(after['word/header2.xml'],undefined);
    }};
  }));

// Put one independent reference in a preceding section. The original two
// references now belong to a section which restarts at Roman VII.
const restarted=modify('D023',update=>{
  update(main,x=>x.replace(/(<w:sectPr\b[^>]*>(?:<w:(?:header|footer)Reference\b[^>]*\/>)+)/u,
    '$1<w:footnotePr><w:numFmt w:val="upperRoman"/><w:numStart w:val="7"/><w:numRestart w:val="eachSect"/></w:footnotePr>')
    .replace('<w:body>','<w:body><w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Previous</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r></w:p>'));
  update(foot,x=>x.replace('</w:footnotes>','<w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>Previous note</w:t></w:r></w:p></w:footnote></w:footnotes>'));
});
function labels(w){
  const count=wordFootnoteCounter(w);
  return noteRefs(w).map(([index,kind,id])=>{
    assert.equal(kind,'footnote');
    const section=w.sections.findLast(s=>s.startBlockIndex<=index);
    const {value,format}=count({section});
    return [id,pageNumberText(value,format)];
  });
}
const noteXML=(a,path,type,id)=>xml(a,path).match(new RegExp('<w:'+type+'\\b[^>]*w:id="'+id+'"[^>]*>[\\s\\S]*?</w:'+type+'>','u'))?.[0];
for(const restart of [false,true])test('WC-137 remove the first short note, restart '+restart,()=>cycle(
  restart?'WC-137-restart':'WC-137-source','D023',restart?restarted:src('D023'),async({list,word,reject})=>{
    const target=list.find(t=>t.id==='word:story:footnote:1');
    const command={kind:'word.deleteNote',noteType:target.kind,noteId:target.id.split(':').at(-1)};
    const before=labels(word);
    assert.deepEqual(before,restart?[['3','1'],['1','VII'],['2','VIII']]:[['1','1'],['2','2']]);
    for(const noteId of ['-1','0','99'])await reject({...command,noteId},/not found/iu);
    const specials=notes(word).filter(([id])=>id.includes('note-separator'));
    assert.equal(specials.length,2);
    return {command,parts:[main,foot],verify(w){
      const after=labels(w);
      assert.deepEqual(after,restart?[['3','1'],['2','VII']]:[['2','1']]);
      assert.deepEqual(notes(w),notes(word).filter(([id])=>id!==target.id));
      assert.deepEqual(noteRefs(w),noteRefs(word).filter(([, ,id])=>id!=='1'));
      return {before,after,specials:specials.map(([id])=>id)};
    },xml(saved,original){
      assert.doesNotMatch(xml(saved,main),/<w:footnoteReference\b[^>]*w:id="1"/u);
      assert.equal(noteXML(saved,foot,'footnote','1'),undefined);
      for(const id of ['-1','0','2']){
        const old=noteXML(original,foot,'footnote',id);
        assert.ok(old);
        assert.equal(noteXML(saved,foot,'footnote',id),old);
      }
    }};
  }));

const custom={footnote:'word/annotations/field-notes.xml',endnote:'word/notes/closing-record.xml'};
for(const noteType of ['footnote','endnote'])for(const mode of ['separator','add-notice','edit-notice']){
  const path=custom[noteType];
  const storyKind=mode==='separator'?mode:'continuation-notice';
  const storyId=mode==='separator'?'-1':mode==='add-notice'?'-2':'-8';
  const noteId=noteType==='footnote'?'9':'11';
  const id='word:story:note-separator:'+noteType+':'+storyKind+':'+storyId;
  const input=mode==='edit-notice'?modify('D136',update=>{
    update(path,x=>x.replace('</w:'+noteType+'s>','<w:'+noteType+' w:type="continuationNotice" w:id="-8"><w:p><w:r><w:rPr><w:i/><w:sz w:val="19"/></w:rPr><w:t>Previous</w:t></w:r></w:p></w:'+noteType+'></w:'+noteType+'s>'));
  }):src('D136');
  test('WC-138 '+noteType+' '+mode,()=>cycle('WC-138-'+noteType+'-'+mode,'D136',input,async({list,word,reject})=>{
    const value=noteType+' '+(storyKind==='separator'?'分隔说明':'下页续注');
    const command={kind:'word.updateNoteSpecialStory',noteType,storyKind,text:value};
    assert.equal(list.some(n=>n.id===id),mode!=='add-notice');
    await reject({...command,storyKind:'body'},/kind|invalid/iu);
    await reject({...command,noteType:'invalid'},/type|footnote|endnote/iu);
    const untouched=w=>notes(w).filter(([key])=>key!==id);
    return {command,parts:[path,main,settings],verify(w){
      const target=stories(w).filter(([key])=>key===id);
      assert.equal(target.length,1);
      assert.deepEqual(text(target[0][1]),[value]);
      assert.deepEqual(untouched(w),untouched(word));
      if(mode==='edit-notice')assert.equal(target[0][1][0].runs[0].italic,true);
      return {noteType,mode,storyId,ordinaryNote:noteId,labels:w.noteSpecialStories.map(n=>[n.noteType,n.kind,n.id])};
    },xml(saved,original){
      const ordinary=noteXML(original,path,noteType,noteId);
      assert.ok(ordinary);
      assert.equal(noteXML(saved,path,noteType,noteId),ordinary);
      const updated=noteXML(saved,path,noteType,storyId);
      assert.ok(updated.includes(value));
      assert.ok(noteXML(saved,path,noteType,'-1').includes('<w:separator/>'));
      if(mode==='edit-notice')assert.match(updated,/<w:i\/><w:sz w:val="19"\/>/u);
      for(const key of new Set([storyId,'-1']))assert.ok(xml(saved,settings).includes('<w:'+noteType+' w:id="'+key+'"/>'));
      assert.equal(saved['word/'+noteType+'s.xml'],undefined);
    }};
  }));
}
