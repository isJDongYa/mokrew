import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {registerHooks} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {performance} from 'node:perf_hooks';

const dir=resolve(process.argv[2]),output=resolve(process.argv[3]);
mkdirSync(output,{recursive:true});
const root=join(resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree'),'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=module=>import(pathToFileURL(join(root,module+'.js')));
const probes={parsePdfDocumentModel:'buffer.byteLength',compilePdfDocumentAst:'ast.revision',
  interpretPdfPage:'page.pageNumber',decodeContentAst:'[nodeId,stream.data.byteLength]',
  createDocumentSnapshot:'1',decodePdfStreamDataWithDiagnostics:'data.byteLength'};
const matched=new Set();
let current={};
globalThis[Symbol.for('mokrew.locality')]=(key,item)=>{(current[key]??=[]).push(item)};
const hooks=registerHooks({
  load(url,context,next) {
    const result=next(url,context);
    if (!url.includes('/growth.document.pdf/dist/engine/pdfRuntime/') || result.format!=='module') return result;
    const pattern=new RegExp('^((?:export )?function ('+Object.keys(probes).join('|')+')\\(.*?\\) \\{)$','gm');
    const source=Buffer.from(result.source).toString().replace(pattern,(line,_,key)=>{
      matched.add(key);
      return line+' globalThis[Symbol.for("mokrew.locality")]("'+key+'",'+probes[key]+');';
    });
    return {...result,source};
  },
});
const {createPdf2DocumentSession:open}=await load('editing/pdfDocumentSession');
const {readPdfAgentAst:read}=await load('document/pdfAgentAst');
const {createPdfPreviewDocumentSourceFromAst:preview}=await load('pdfEngine');
const {compilePdfDocumentAst:compile}=await load('document/pdfDocumentCompiler');
const samples=[
  ['pdf-50-canal-native-links-bookmarks-and-text.pdf',1,'RED','RED TIDE','EDIT'],
  ['pdf-07-long-document-search.pdf',1,'Observation','Observation log','Report'],
  ['pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf',731,'0731','Parcel 0731','0732'],
];
const sha=b=>createHash('sha256').update(b).digest('hex');
const ms=value=>Math.round(value*1000)/1000;
const run=async invoke=>{
  current={};
  const begin=performance.now(),value=await invoke();
  return {value,record:{ms:ms(performance.now()-begin),rss:process.memoryUsage().rss,...current}};
};
const stats=values=>{
  const sorted=values.toSorted((a,b)=>a-b);
  const q=x=>sorted[Math.ceil(sorted.length*x)-1];
  return {n:values.length,median:q(.5),p95:q(.95),max:q(1)};
};
test('PDF-K-172/211/212/215 a single page query and local edits do not compile, parse or draw the rest of the book',async()=>{
  const records=[];
  try {
    assert.deepEqual(matched,new Set(Object.keys(probes)));
    for (const [name,page,token,needle,replacement] of samples) {
      const bytes=readFileSync(join(dir,name));
      const opened=await run(()=>open(name,bytes)),s=opened.value;
      const query=term=>read(s.ast(),{scope:'search',page,query:term});
      const entry={name,page,bytes:bytes.length,source:sha(bytes),pages:s.ast().pages.length,open:opened.record,iterations:[]};
      records.push(entry);
      const first=await run(()=>query(needle));
      entry.first=first.record;
      assert.equal(first.value.items.length,1);
      assert.deepEqual(first.record.interpretPdfPage,[page]);
      assert.equal(first.record.createDocumentSnapshot,undefined);
      const firstPage=s.ast().pages[page-1];
      const refs=s.ast().model.resolve(firstPage.dict.entries.Contents);
      const sources=(Array.isArray(refs)?refs:[firstPage.dict.entries.Contents]).map(o=>'pdf:content:'+o.objectNumber+':'+o.generationNumber+':');
      for (const [id] of first.record.decodeContentAst??[]) assert.ok(sources.some(key=>id.startsWith(key)),id);
      if (entry.pages===1000) {
        assert.equal((opened.record.decodeContentAst??[]).length,0);
        assert.equal(first.record.decodeContentAst.length,1);
      }
      let term=token;
      for(let i=0;i<10;i++) {
        const current=await run(()=>query(term));
        const part=current.value.items[0].parts[0];
        const next=replacement+i;
        const change=await run(()=>s.apply({operation:'replaceText',pageNumber:page,target:part.editTarget,
          replacements:[{start:part.start,end:part.end,text:next}]}));
        assert.equal(change.value.changed,true);
        const readback=await run(()=>query(next));
        assert.equal(readback.value.items.length,1);
        const active=s.ast();
        const view=await run(()=>preview(name,active).createPreviewSnapshot(String,{pageOffset:page-1,pageLimit:1,textGeometry:'layout'}));
        assert.ok(view.value.pages[0].textItems.some(t=>t.text.includes(next)));
        const evidence={lookup:current.record,edit:change.record,read:readback.record,render:view.record};
        for(const record of Object.values(evidence)) {
          assert.equal(record.compilePdfDocumentAst,undefined);
          assert.equal(record.parsePdfDocumentModel,undefined);
          assert.ok((record.interpretPdfPage??[]).every(n=>n===page));
          for (const [id] of record.decodeContentAst??[]) assert.ok(sources.some(key=>id.startsWith(key)),id);
        }
        entry.iterations.push(evidence);
        term=next;
      }
      entry.summary=Object.fromEntries(['lookup','edit','read','render'].map(key=>[key,stats(entry.iterations.map(r=>r[key].ms))]));
      const saved=await run(()=>compile(s.ast()));
      assert.deepEqual(saved.record.compilePdfDocumentAst,[s.ast().revision]);
      assert.deepEqual(saved.value.subarray(0,bytes.length),bytes);
      entry.output={revision:s.ast().revision,sha256:sha(saved.value),bytes:saved.value.length,...saved.record};
      const file=join(output,name);
      writeFileSync(file,saved.value);
      const restarted=open(name,readFileSync(file));
      assert.equal(read(restarted.ast(),{scope:'search',page,query:term}).items.length,1);
      assert.equal(sha(readFileSync(join(dir,name))),entry.source);
      restarted.close();s.close();
      console.log(JSON.stringify({pages:entry.pages,first:entry.first,stats:entry.summary}));
    }
  } finally {
    writeFileSync(join(output,'locality.json'),JSON.stringify(records,null,2));
    hooks.deregister();
  }
});
