import {test} from 'node:test';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import assert from 'node:assert/strict';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';
if (!globalThis.gc) {
  const child=spawnSync(process.execPath,['--expose-gc',...process.argv.slice(1)],{stdio:'inherit'});
  process.exit(child.status??1);
}
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const engine=path=>import(pathToFileURL(join(tree,path+'.js')));
const {parsePdfDocumentAst:parse,compilePdfDocumentAst:compile}=await engine('document/pdfDocumentAst');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {createPdfPreviewDocumentSourceFromAst:reader}=await engine('pdfEngine');
const {readPdfAgentAst:read}=await engine('document/pdfAgentAst');
const {evictPdfContentCache:clear,pdfContentCacheUsage:usage}=await engine('document/pdfDocumentContentAst');
const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
mkdirSync(out,{recursive:true});
const hash=b=>createHash('sha256').update(b).digest('hex');
const get=name=>readFileSync(join(fixtures,name));
const write=(file,data)=>writeFileSync(join(out,file+'.json'),JSON.stringify(data,null,2));
const MiB=1024**2;
const tick=()=>new Promise(resolve=>setImmediate(resolve));
async function collected() {
  for(let n=0;n<3;n++) { await tick();globalThis.gc() }
  return process.memoryUsage();
}

test('PDF-K-001/002/009/110/213 evict and rebuild derived content while history and native operation identities remain intact',()=>{
  const name='pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf';
  const source=get(name),session=open(name,source);
  const text=(a,page)=>read(a,{scope:'text',page}).items[0];
  const original=session.ast(),first=text(original,1);
  const s=read(original,{scope:'search',query:'Parcel 1000'});
  assert.equal(s.visited.length,1000);
  assert.equal(s.items[0].page,1000);
  const peak=usage(original.model);
  assert.ok(peak.evicted>=872 && peak.entries<=128 && peak.estimatedBytes<=32*MiB);
  assert.deepEqual(text(original,1),first);
  session.apply({operation:'replaceText',pageNumber:1,target:first.editTarget,text:'Parcel 7001'});
  const edited=session.ast();
  const expected=text(edited,1);
  const saved=compile(edited);
  clear(edited.model);
  const empty=usage(edited.model);
  assert.equal(empty.editedStreams,1);
  assert.equal(empty.entries,0);
  assert.deepEqual(compile(edited),saved);
  assert.equal(text(edited,1).text,'Parcel 7001');
  assert.equal(text(original,1).text,'Parcel 0001');
  session.undo();
  clear(original.model);
  assert.deepEqual(text(session.ast(),1),first);
  session.redo();
  clear(edited.model);
  assert.deepEqual(text(session.ast(),1),expected);
  assert.equal(text(parse(saved),1).text,'Parcel 7001');
  assert.deepEqual(source,get(name));
  session.close();
  assert.equal(session.history.length,0);
  assert.equal(session.ast(),undefined);
  write('eviction',{name,source:hash(source),output:hash(saved),peak,empty});
});

const cases=[
  ['comparison-45-cal-poly-cerebellum-10-pdfvt1.pdf',Array.from({length:10},(_,i)=>2+i*13)],
  ['pdf-20-scanned-registration-and-ocr.pdf',[1,2,3]],
  ['pdf-69-native-large-raster-tiles.pdf',[1]],
];
async function cycle(name,pages) {
  const source=get(name),ast=parse(source),view=reader(name,ast);
  const signatures=new Map(),rss=[];
  let retained,backward;
  for (const page of [...pages,...pages.toReversed()]) {
    const snapshot=await view.createPreviewSnapshot((_,id)=>id,{pageOffset:page-1,pageLimit:1});
    const item=snapshot.pages[0];
    const target=item.images.find(i=>i.intrinsicWidth*i.intrinsicHeight>=1500000);
    assert.ok(target,'No large image on '+name+' p'+page);
    const resource=target.resourceId;
    const active=view.readImageResourceBuffer(resource);
    assert.equal(view.readImageResourceBuffer(resource),active);
    const bytes=(await active).buffer;
    const signature={image:hash(bytes),ops:hash(JSON.stringify(item.renderOps)),resource,bytes:bytes.length};
    if (!retained) retained=bytes;
    const prior=signatures.get(page);
    if (prior) {
      assert.deepEqual(signature,prior);
      backward=bytes;
    } else signatures.set(page,signature);
    const info=view.resourceUsage();
    assert.ok(info.images.entries<=8 && info.images.bytes<=64*MiB);
    rss.push(process.memoryUsage().rss);
  }
  const peak=view.resourceUsage(),contents=usage(ast.model);
  if (pages.length>8) assert.ok(peak.images.evictions>0);
  view.clearResources();
  clear(ast.model);
  const empty=view.resourceUsage();
  assert.equal(empty.fonts.bytes+empty.images.bytes+empty.glyphs+empty.images.entries+empty.fonts.entries,0);
  assert.equal(hash(retained),hash(backward));
  const reload=await view.readImageResourceBuffer(signatures.get(pages[0]).resource);
  assert.equal(hash(reload.buffer),hash(retained));
  view.clearResources();
  return {name,source:hash(source),count:pages.length*2,peak,contents,rss:Math.max(...rss),checks:[...signatures.values()]};
}
test('PDF-K-213/228 six forward and reverse large-image passes with GC and explicit resource release',async()=>{
  const rounds=[];
  for (let round=0;round<6;round++) {
    const files=[];
    for (const [name,pages] of cases) files.push(await cycle(name,pages));
    const before=process.memoryUsage();
    const after=await collected();
    if (round) assert.deepEqual(files.map(f=>f.checks),rounds[0].files.map(f=>f.checks));
    rounds.push({round,before,after,files});
  }
  const peak=Math.max(process.resourceUsage().maxRSS*1024,...rounds.flatMap(r=>r.files.map(f=>f.rss)));
  const growth=Object.fromEntries(['heapUsed','arrayBuffers','external','rss'].map(k=>[k,rounds.at(-1).after[k]-rounds[0].after[k]]));
  write('memory',{peak,growth,rounds});
  console.log('Measured',JSON.stringify({peak,growth}));
  assert.ok(peak<=768*MiB);
  assert.ok(growth.heapUsed<=64*MiB && growth.arrayBuffers<=32*MiB);
});

test('PDF-K-059 release partial object graphs after repeated cancellation',async()=>{
  const bytes=get('pdf-core-mokrew-k212-1000-pages-20261214-d4be.pdf');
  function interrupt(){
    const c=new AbortController();
    let checks=0;
    assert.throws(()=>parse(bytes,{signal:{throwIfAborted(){
      if(++checks===1500)c.abort();
      c.signal.throwIfAborted();
    }}}),{code:'PDF_PARSE_CANCELLED',stage:'indirect-object'});
  }
  for(let i=0;i<5;i++)interrupt();
  const before=await collected();
  for(let i=0;i<50;i++)interrupt();
  const after=await collected();
  const ast=parse(bytes);
  assert.equal(ast.pages.length,1000);
  assert.equal(read(ast,{scope:'text',page:731}).items[0].text,'Parcel 0731');
  const retained=after.heapUsed-before.heapUsed+after.arrayBuffers-before.arrayBuffers;
  write('cancelled',{before,after,retained,iterations:50,checks:1500,reopened:ast.pages.length});
  assert.ok(retained<8*MiB,'retained heap and buffers after 50 partial parses '+retained);
});

test('PDF-K-213 active resources, detached queries and undo checkpoints have separate lifetimes',async()=>{
  const fontCase='pdf-60-native-cid-vertical-and-cff-fonts.pdf',fontId='pdf-font:15:0:OpenType';
  const fontBytes=get(fontCase),fontView=reader(fontCase,parse(fontBytes));
  const pending=fontView.readFontResourceBuffer(fontId);
  assert.equal(pending,fontView.readFontResourceBuffer(fontId));
  fontView.clearResources();
  const retained=await pending;
  assert.equal(fontView.resourceUsage().fonts.bytes,0);
  const first=await fontView.readFontResourceBuffer(fontId);
  const loaded=fontView.resourceUsage();
  assert.ok(loaded.fonts.bytes>0);
  assert.equal(loaded.fonts.bytes,first.buffer.length);
  assert.equal(loaded.fonts.entries,1);
  assert.deepEqual(first.buffer,retained.buffer);
  assert.ok(loaded.fonts.bytes<=32*MiB && loaded.fonts.maxEntries===32);
  fontView.clearResources();
  const name='pdf-50-canal-native-links-bookmarks-and-text.pdf',session=open(name,get(name));
  const query=()=>read(session.ast(),{scope:'text',page:1});
  const one=query(),initial=session.resourceUsage();
  assert.equal(initial.queries.lastBytes,Buffer.byteLength(JSON.stringify(one)));
  assert.equal(initial.queries.retainedBytes,0);
  const original=one.items[0].text;
  one.items[0].text='Detached only';
  assert.equal(query().items[0].text,original);
  session.releaseDerivedResources();
  assert.equal(session.resourceUsage().decoded.entries,0);
  assert.equal(query().items[0].text,original);
  const edit=text=>session.apply({operation:'replaceText',pageNumber:1,target:query().items[0].editTarget,text});
  edit('A');query();
  edit('B');query();
  const saved=session.serialize(),both=session.resourceUsage();
  assert.equal(both.history.entries,2);
  assert.ok(both.history.replayBytes>0 && both.history.editedStreams>0 && both.queries.completed>0);
  session.releaseDerivedResources();
  await collected();
  session.undo();
  assert.equal(query().items[0].text,'A');
  assert.equal(session.resourceUsage().history.redo,1);
  session.redo();
  assert.equal(query().items[0].text,'B');
  assert.deepEqual(session.serialize(),saved);
  session.undo();
  edit('C');
  const branch=session.resourceUsage();
  assert.equal(branch.history.redo,0);
  assert.equal(branch.history.entries,2);
  assert.equal(session.redo(),false);
  assert.equal(query().items[0].text,'C');
  const caller=session.ast();
  session.close();
  const empty=session.resourceUsage();
  assert.equal(empty.history.entries+empty.history.replayBytes+empty.history.checkpoints+empty.queries.lastBytes+
    empty.ocr.entries+empty.decoded.entries+empty.sourceBytes+fontView.resourceUsage().fonts.entries,0);
  assert.equal(read(caller,{scope:'text',page:1}).items[0].text,'C');
  assert.equal(hash(retained.buffer),hash(first.buffer));
  write('ownership',{name,fontCase,resource:hash(first.buffer),loaded,initial,both,branch,empty});
});
