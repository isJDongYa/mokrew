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
const docs={D011:'docx-04-multilingual-formatting.docx',D015:'docx-08-long-document-breaks.docx'};
const fixtures=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const src=key=>readFileSync(join(fixtures,docs[key]));
const sha=x=>createHash('sha256').update(x).digest('hex');
const main='word/document.xml';
const results={tree:readFileSync('dist/tree/tree-lock.sha256','utf8').trim(),
  sources:Object.fromEntries(Object.entries(docs).map(([key,name])=>[key,{name,sha256:sha(src(key))}])),edits:[],rejections:[]};
const root=realpathSync(mkdtempSync(join(tmpdir(),'docx-text-')));
const project=join(root,'project');
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
let tree,workspace;
before(async()=>{
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'default');
  tree=new RunningTree(join(root,'runtime'));
  workspace=(await tree.dispatch('workspace.add',{path:project,name:'Text closure'})).id;
});
after(async()=>{
  try{
    for(const [key,item] of Object.entries(results.sources))assert.equal(sha(src(key)),item.sha256);
    if(process.argv[3]){
      const out=resolve(process.argv[3]);
      mkdirSync(out,{recursive:true});
      writeFileSync(join(out,'text.json'),JSON.stringify(results,null,2)+'\n');
    }
  }finally{
    await tree?.close();
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
    rmSync(root,{recursive:true,force:true});
  }
});
const run=(text,props='')=>'<w:r>'+(props?'<w:rPr>'+props+'</w:rPr>':'')+'<w:t>'+text+'</w:t></w:r>';
const p=body=>'<w:p>'+body+'</w:p>';
const mark='<w:bookmarkStart w:id="344" w:name="Spot"/>';
const end='<w:bookmarkEnd w:id="344"/>';
const prepend=extra=>{
  const parts=unzipSync(src('D011'));
  const xml=Buffer.from(parts[main]).toString();
  assert.ok(xml.includes('<w:body>'));
  parts[main]=Buffer.from(xml.replace('<w:body>','<w:body>'+extra));
  return Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
};
const signature=b=>[b.id,b.text,b.runs?.map(r=>[r.text,r.bold,r.italic,r.underline,r.color,r.symbol?.codePoint,r.break?.kind,r.hardBreakOrdinal])];
const projection=w=>sha(JSON.stringify(w.blocks.map(signature)));
const fingerprint=bytes=>Object.entries(unzipSync(bytes)).map(([key,data])=>key+':'+sha(data)).sort();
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
    const check=async ids=>{
      const preview=await call('preview',{id});
      const {revision,cursor,dirty}=await status();
      const w=native().ast().word;
      assert.equal(preview.document.revision,revision);
      assert.equal(projection(preview.content.word),projection(w));
      for(const target of ids) {
        const b=w.blocks.find(p=>p.id===target);
        const agent=await read({scope:'paragraph',id:target});
        assert.equal(agent.text,b.text);
      }
      assert.equal(sha(readFileSync(path)),sha(bytes));
      views.push({revision,cursor,dirty,hash:projection(w).slice(0,16)});
    };
    await call('mode',{id,edit:true});
    const first=await status();
    const ids=(actor==='editor'?(await call('preview',{id})).content.word.blocks:(await read({scope:'body',limit:8})).items).map(p=>p.id);
    const plan=await scenario({ids,read,reject,edit,check,first,word:()=>native().ast().word});
    const {command,targets,verify}=plan;
    const before=await status(),original=native().ast();
    await check(targets);
    const receipt=await edit(command,before.revision);
    const changed=native().ast(),updated=await status();
    assert.equal(updated.revision,before.revision+1);
    assert.equal(updated.cursor,before.cursor+1);
    assert.equal(updated.dirty,true);
    assert.equal(receipt.change.origin,actor);
    assert.equal(receipt.change.baseRevision,before.revision);
    const inspect=w=>{
      assert.deepEqual(w.blocks.filter(b=>!targets.includes(b.id)).map(signature),
        original.word.blocks.filter(b=>!targets.includes(b.id)).map(signature));
      return verify(w);
    };
    await check(targets);
    const detail=inspect(changed.word);
    await reject(command,/版本|revision|过期/iu,before.revision);
    const undo=await call('command',{id,direction:'undo',revision:updated.revision});
    assert.strictEqual(native().ast(),original);
    assert.equal(undo.dirty,before.dirty);
    if(!before.dirty)assert.equal(sha(native().serialize()),sha(bytes));
    await check(targets);
    const redo=await call('command',{id,direction:'redo',revision:undo.revision});
    assert.strictEqual(native().ast(),changed);
    assert.deepEqual(inspect(native().ast().word),detail);
    await check(targets);
    const saved=await call('save',{id,revision:redo.revision});
    const disk=readFileSync(path);
    assert.equal(saved.version,sha(disk));
    assert.equal(saved.dirty,false);
    const parts=fingerprint(bytes).filter(x=>!x.startsWith(main+':'));
    assert.deepEqual(fingerprint(disk).filter(x=>!x.startsWith(main+':')),parts);
    assert.deepEqual([...receipt.change.changedParts],[main]);
    const xml=Buffer.from(unzipSync(disk)[main]).toString();
    assert.notEqual(xml,Buffer.from(unzipSync(bytes)[main]).toString());
    plan.xml?.(xml);
    await call('discard',{id});
    const cold=open(docs[doc],readFileSync(path));
    try{
      assert.deepEqual(inspect(cold.ast().word),detail);
      assert.equal(projection(cold.ast().word),projection(changed.word));
      assert.equal(sha(cold.serialize()),sha(disk));
      results.edits.push({key,doc,actor,kind:command.kind,source:sha(bytes).slice(0,16),saved:sha(disk).slice(0,16),
        views,part:main,detail,reopened:projection(cold.ast().word).slice(0,16)});
    }finally{cold.close()}
  }
}

const token=run('核','<w:b/>')+run('验','<w:i/>')+run('表','<w:u w:val="single"/>');
const sep=run('|','<w:color w:val="CC0000"/>');
for(const all of [false,true])test('WC-015 '+(all?'all matches in two paragraphs':'first of three matches'),()=>cycle(
  all?'WC-015-all':'WC-015-first','D011',prepend(p(token+sep+token)+p(token)),async({ids,read,reject})=>{
    const command={kind:'word.replaceText',search:'核验表',replacement:'登记清册',all};
    const hits=(await read({scope:'search',query:command.search})).items;
    assert.deepEqual(hits.map(h=>[h.paragraphId,h.startOffset,h.endOffset]),[[ids[0],0,3],[ids[0],4,7],[ids[1],0,3]]);
    await reject({...command,search:''},/search|empty/iu);
    const keep=[['核','b'],['验','i'],['表','u']],written=[['登记清册','b']];
    const right=all?written:keep;
    return {command,targets:ids.slice(0,2),verify(w){
      const rows=w.blocks.slice(0,2).map(b=>b.runs.map(r=>[r.text,r.bold?'b':r.italic?'i':r.underline?'u':r.color]));
      assert.deepEqual(rows,[[...written,['|','#CC0000'],...right],right]);
      const texts=w.blocks.slice(0,2).map(b=>b.text);
      assert.deepEqual(texts,all?['登记清册|登记清册','登记清册']:['登记清册|核验表','核验表']);
      return {all,texts,matches:hits.length,replaced:all?3:1};
    },xml(xml){assert.equal(xml.match(/登记清册/gu)?.length,all?3:1)}};
  }));

test('WC-016 reject old search offsets even on current revision and refresh from AST',()=>cycle(
  'WC-016','D015',src('D015'),async({ids,word,read,reject,edit,check,first})=>{
    const paragraphId=ids[3],query='核对站点编号';
    const search=async()=>{
      const hit=(await read({scope:'search',query})).items.find(h=>h.paragraphId===paragraphId);
      assert.equal(hit.replacementCandidate,true);
      const {startOffset,endOffset,expectedText}=hit;
      assert.equal(expectedText,query);
      return {paragraphId,startOffset,endOffset,expectedText};
    };
    const stale=await search(),before=word().blocks[3].text,insert='复查';
    await check([paragraphId]);
    await edit({kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:0,text:insert,expectedText:''},first.revision);
    assert.equal(word().blocks[3].text,insert+before);
    const command={kind:'word.replaceFoundRanges',ranges:[stale],replacement:'确认设备编号'};
    await reject(command,/版本|revision|过期/iu,first.revision);
    await reject(command,/selection text changed|stale/iu);
    const fresh=await search();
    assert.equal(fresh.startOffset,stale.startOffset+insert.length);
    assert.equal(fresh.endOffset,stale.endOffset+insert.length);
    await reject({...command,ranges:[fresh,fresh]},/overlapping/iu);
    await reject({...command,ranges:[fresh,stale]},/selection text changed|stale/iu);
    return {command:{...command,ranges:[fresh]},targets:[paragraphId],verify(w){
      assert.equal(w.blocks[3].text,insert+before.replace(query,command.replacement));
      assert.ok(w.blocks[3].runs[0].bold);
      return {stale:[stale.startOffset,stale.endOffset],fresh:[fresh.startOffset,fresh.endOffset],insert,replacement:command.replacement};
    }};
  }));

const left=run('甲','<w:b/><w:color w:val="CC0000"/>');
const right=run('乙','<w:i/><w:color w:val="007733"/>');
const symbol='<w:sym w:font="Wingdings" w:char="F0FC"/>';
function checkEdges(b){
  const first=b.runs.at(0),last=b.runs.at(-1);
  assert.equal(first.text,'甲');
  assert.equal(first.bold,true);
  assert.equal(first.color,'#CC0000');
  assert.equal(last.text,'乙');
  assert.equal(last.italic,true);
  assert.equal(last.color,'#007733');
  assert.notEqual(first.italic,true);
  assert.notEqual(last.bold,true);
}
for(const shared of [false,true])test('WC-020 distinct styled neighbours, symbol in '+(shared?'left run':'own run'),()=>cycle(
  shared?'WC-020-shared':'WC-020-own','D011',prepend(p((shared?left.replace('</w:r>',symbol+'</w:r>'):left+'<w:r>'+symbol+'</w:r>')+right)),
  async({ids,word,reject})=>{
    const command={kind:'word.deleteSymbol',paragraphId:ids[0],offset:1};
    assert.equal(word().blocks[0].text,'甲\uF0FC乙');
    await reject({...command,offset:0},/symbol.*not found/iu);
    await reject({...command,offset:4},/offset/iu);
    return {command,targets:[ids[0]],verify(w){
      const b=w.blocks[0];
      assert.equal(b.text,'甲乙');
      assert.equal(b.runs.length,2);
      assert.ok(!b.runs.some(r=>r.symbol));
      checkEdges(b);
      return {shared,text:b.text,styles:['bold red','italic green']};
    },xml(xml){assert.doesNotMatch(xml,/w:char="F0FC"/u)}};
  }));

// Distinguish adjacent same-type breaks by their authored run colours, even
// though their visible text is identical. The bookmark encloses all breaks.
const colors=['AA0123','BB0456','CC0789'];
const types=['page','page','column'];
const breaks=types.map((kind,i)=>'<w:r><w:rPr><w:color w:val="'+colors[i]+'"/></w:rPr><w:br w:type="'+kind+'"/></w:r>').join('');
for(const ordinal of [0,1,2])test('WC-033 remove only break '+ordinal+' inside bookmark',()=>cycle(
  'WC-033-'+ordinal,'D011',prepend(p(left+mark+breaks+end+right)),async({ids,word,reject})=>{
    const command={kind:'word.deleteHardBreak',paragraphId:ids[0],ordinal,breakType:types[ordinal]};
    const bookmark=w=>{
      const b=w.bookmarks.find(a=>a.name==='Spot');
      assert.equal(b.startParagraphId,ids[0]);
      assert.equal(b.endParagraphId,ids[0]);
      return [b.startOffset,b.endOffset];
    };
    assert.deepEqual(bookmark(word()),[1,4]);
    await reject({...command,ordinal:3},/break/iu);
    await reject({...command,breakType:ordinal===2?'page':'column'},/break/iu);
    const remaining=types.map((kind,i)=>[kind,'#'+colors[i]]).filter((_,i)=>i!==ordinal);
    return {command,targets:[ids[0]],verify(w){
      const b=w.blocks[0];
      checkEdges(b);
      const runs=b.runs.filter(r=>r.break);
      assert.equal(b.text,'甲\n\n乙');
      assert.deepEqual(runs.map(r=>[r.break.kind,r.color]),remaining);
      assert.deepEqual(runs.map(r=>r.hardBreakOrdinal),[0,1]);
      assert.deepEqual(bookmark(w),[1,3]);
      return {ordinal,remaining,bookmark:bookmark(w)};
    },xml(xml){
      const span=xml.match(/<w:bookmarkStart\b[^>]*w:name="Spot"[^>]*\/>[\s\S]*?<w:bookmarkEnd\b[^>]*w:id="344"[^>]*\/>/u)?.[0];
      assert.ok(span);
      assert.deepEqual(Array.from(span.matchAll(/<w:br w:type="(page|column)"/gu),m=>m[1]),remaining.map(([kind])=>kind));
      assert.ok(!span.includes(colors[ordinal]+'"/></w:rPr><w:br'));
    }};
  }));

// Use the existing styles in D011. Explicit IDs let us distinguish a real
// subtree move from reconstructing headings with identical display text.
test('WC-012 move chapter with a nested heading and table, reject targets inside it', async()=>{
  const id=n=>'word:para:1216000'+n;
  const block=(n,title,level)=>'<w:p w14:paraId="1216000'+n+'">'+
    (level?'<w:pPr><w:pStyle w:val="Heading'+level+'"/></w:pPr>':'')+run(title)+'</w:p>';
  const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2500"/></w:tblGrid><w:tr><w:tc>'+
    '<w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr>'+block(4,'Calibration cell')+'</w:tc></w:tr></w:tbl>';
  const bytes=prepend(block(1,'Field checks',1)+block(2,'First section')+block(3,'Meter range',2)+table+
    block(5,'Meter reading')+block(6,'Operator duties',1)+block(7,'Sign and file')+block(8,'Follow up',1));
  await cycle('WC-012','D011',bytes,async({read,reject,word})=>{
    const fields=[1,2,3,5,6,7,8].map(id);
    const order=(w)=>w.blocks.slice(0,8).map(p=>p.type==='table'?p.rows[0].cells[0].blocks[0].text:p.text);
    const first=order(word());
    assert.deepEqual(first,['Field checks','First section','Meter range','Calibration cell','Meter reading','Operator duties','Sign and file','Follow up']);
    const source=await read({scope:'paragraph',id:id(1)}),target=await read({scope:'paragraph',id:id(6)});
    assert.equal(source.text,first[0]);
    assert.equal(target.text,first[5]);
    const command={kind:'word.moveChapter',sourceHeadingId:id(1),targetHeadingId:id(6),position:'after'};
    for(const n of [1,3,4,5])await reject({...command,targetHeadingId:id(n)},/chapter|heading|level|位置|标题/iu);
    return {command,targets:fields,verify(w){
      const expected=[...first.slice(5,7),...first.slice(0,5),first[7]];
      assert.deepEqual(order(w),expected);
      assert.equal(w.blocks[5].rows[0].cells[0].blocks[0].id,id(4));
      const hierarchy=w.outline.slice(0,4).map(h=>[h.paragraphId,h.level]);
      assert.deepEqual(hierarchy,[[id(6),0],[id(1),0],[id(3),1],[id(8),0]]);
      return {order:expected,hierarchy};
    },xml(value){
      const chapter=value.slice(value.indexOf('Field checks'),value.indexOf('Follow up'));
      assert.ok(value.indexOf('Sign and file')<value.indexOf('Field checks'));
      assert.match(chapter,/Meter range[\s\S]*<w:tbl\b[^>]*>[\s\S]*Calibration cell[\s\S]*<\/w:tbl>[\s\S]*Meter reading/u);
    }};
  });
});
