// Paired page rendering trials run outside the Electron UI worker.
// Usage: node scripts/check-pptx-render-performance.mjs OLD NEW FIXTURES OUTPUT [rounds] [pattern] [--diagnostic]
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { appendFileSync,existsSync,mkdirSync,readdirSync,readFileSync,writeFileSync } from 'node:fs';
import { resolve,join } from 'node:path';
import { fileURLToPath,pathToFileURL } from 'node:url';
import { spawnSync } from 'node:child_process';
import { Worker } from 'node:worker_threads';
import { once } from 'node:events';
import { setImmediate } from 'node:timers/promises';
import { arch,cpus,release,totalmem } from 'node:os';
import { createCanvas } from '@napi-rs/canvas';
import { unzipSync,zipSync } from 'fflate';
import { changeSeries } from './pptx-agent-bench-reads.mjs';

const [old,next,fixtures,out,rounds='4',pattern='^R-',...flags]=process.argv.slice(2);
const lock=tree=>readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const diagnostic=flags.includes('--diagnostic');
const trials=join(out,'render-trials.jsonl');
async function runPairs(){
  const variants=[resolve(old),resolve(next)].map((tree,i)=>({tree,lock:lock(tree),version:i?'candidate':'baseline'}));
  assert.notEqual(variants[0].lock,variants[1].lock);
  assert(Number.isSafeInteger(+rounds)&&+rounds>0);
  assert(!existsSync(trials));mkdirSync(out,{recursive:true});
  const report={started:new Date().toISOString(),rounds:+rounds,pattern,diagnostic,node:process.version,machine:cpus()[0].model,
    cores:cpus().length,ram:totalmem(),os:release(),arch:arch(),variants:variants.map(({version,lock})=>({version,lock})),workers:[]};
  for(let round=1;round<=+rounds;round++)for(const variant of round%2?variants:[...variants].reverse()){
    const result=spawnSync(process.execPath,['--expose-gc',fileURLToPath(import.meta.url),...process.argv.slice(2)],{
      stdio:'inherit',timeout:900000,env:{...process.env,MOKREW_DOCUMENT_TREE:variant.tree,MOKREW_RENDER_TRIAL:JSON.stringify({...variant,round})}});
    report.workers.push({round,version:variant.version,code:result.status,signal:result.signal,error:result.error?.message});
    if(result.status!==0)process.exitCode=1;
    writeFileSync(join(out,'render-run.json'),JSON.stringify(report,null,2)+'\n');
  }
}
const hash=data=>createHash('sha256').update(data).digest('hex');
const now=()=>performance.now();
const command=(op,slideId,shapeId,fields)=>({kind:'presentation.'+op,slideId,shapeId,...fields});
const elements=slide=>slide.elements.flatMap(function flat(shape){return [shape,...(shape.children??[]).flatMap(flat)]});
const find=(slide,id)=>elements(slide).find(e=>e.id===id);
const select=(doc,selector)=>doc.preview({view:'pptx-agent-ast',selector}).pptx;
const probe=async()=>diagnostic?await import('./pptx-agent-bench-diagnostics.mjs'):undefined;
async function runWorker(input){
  const {tree,...identity}=input;
  assert.equal(identity.lock,lock(tree));
  const match=new RegExp(pattern),profiler=await probe();
  const runtime=join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(runtime,'session.js')));
  const {renderPage}=await import(pathToFileURL(join(runtime,'render/pageRaster.js')));
  const {createPptxPageCache}=await import(pathToFileURL(join(runtime,'render/pageCache.js')));
  const paths={P051:'06',P063:'17',P070:'23',P073:'26',P076:'29',P078:'31',P082:'35',P087:'40',P092:'45',P093:'46',
    P096:'49',P101:'55',P110:'65',P111:'66',P115:'70',P120:'75',P124:'79',P127:'82',P130:'85',P131:'86'};
  const files=readdirSync(fixtures);
  const usage=new BigInt64Array(new SharedArrayBuffer(8));
  const sampler=new Worker(`const {parentPort,workerData}=require('node:worker_threads');
    setInterval(()=>{const n=BigInt(process.memoryUsage.rss());if(n>Atomics.load(workerData,0))Atomics.store(workerData,0,n)},5);
    parentPort.postMessage(true)`,{eval:true,workerData:usage});
  await once(sampler,'message');
  async function test(id,key,variant,body,adjust){
    if(!match.test(id))return;
    await setImmediate();global.gc();
    const file=files.find(name=>name.startsWith('pptx-'+paths[key]+'-')&&name.endsWith('.pptx'));
    assert(file,key);
    const source=readFileSync(join(fixtures,file));
    const bytes=adjust?adjust(source):source;
    const row={...identity,id,key,variant,file,source:hash(source),input:hash(bytes),bytes:bytes.length,steps:[],checks:{}};
    const start=now();row.rssStart=process.memoryUsage.rss();Atomics.store(usage,0,BigInt(row.rssStart));
    const measure=(action,fn,meta={})=>{
      profiler?.take();const at=now();let ok=false;
      try{const value=fn();ok=true;return value}
      finally{row.steps.push({action,ms:now()-at,ok,...meta,probes:profiler?.take()})}
    };
    let doc;
    try{
      doc=measure('open',()=>open(file,bytes));
      const page=n=>doc.ast().presentation.slides[n-1];
      const target=(n,id)=>find(page(n),id);
      row.pages=doc.ast().presentation.slides.length;
      row.drawings=doc.ast().presentation.slides.reduce((n,s)=>n+elements(s).length,0);
      row.resources=doc.ast().resourcePaths.length;
      doc.clearPageCache({fonts:true});
      const draw=(label,n,width=480,extra={})=>{
        const selector={page:n,width,...extra};
        const before=doc.pageCacheStats(),revision=doc.state().revision;
        const {metadata:m,bytes}=measure(label,()=>doc.preview({view:'pptx-agent-page',selector}),{page:n,width,revision});
        const after=doc.pageCacheStats();
        assert.equal(m.slideId,page(n).id);assert.equal(m.sha256,hash(bytes));
        assert.equal(doc.state().revision,revision);assert.equal(m.width,width);
        const image={slideId:m.slideId,layout:m.layoutHash,sha:m.sha256,bytes:bytes.length,objects:m.drawingCount,
          lines:m.lineCount,fonts:m.fontHash,incomplete:m.incomplete,failures:m.failures.map(i=>i.reason),
          hits:after.hits-before.hits,misses:after.misses-before.misses,entries:after.count,cacheBytes:after.bytes};
        Object.assign(row.steps.at(-1),image);
        return image;
      };
      const edit=(label,cmd)=>{
        const before=doc.ast().presentation.slides;
        const result=measure(label,()=>doc.apply(cmd),{kind:cmd.kind});
        assert(result.changed);assert.equal(doc.state().legacyFallbackCount,0);
        const changed=doc.ast().presentation.slides.flatMap((s,i)=>s===before[i]?[]:[i+1]);
        Object.assign(row.steps.at(-1),{changed,retained:before.length-changed});
        return changed;
      };
      const ctx={page,target,doc,measure,draw,edit,bytes,checks:row.checks};
      await body(ctx);
      row.ok=true;
    }catch(e){row.ok=false;process.exitCode=1;row.error={message:e.message.slice(0,520),
      source:e.stack.split('\n').find(s=>s.includes('check-pptx-render-performance.mjs'))?.split('/').at(-1)};
      console.error(id,key,variant,row.error)}
    finally{
      if(doc){measure('close',()=>doc.close());assert(Object.values(doc.retainedState()).every(n=>n===0))}
      row.wall=now()-start;row.rssPeak=Math.max(Number(Atomics.load(usage,0)),process.memoryUsage.rss());
      row.processPeak=process.resourceUsage().maxRSS*1024;
      appendFileSync(trials,JSON.stringify(row)+'\n');
      console.log(row.version,row.round,id,key,variant,row.ok,Math.round(row.wall)+'ms');
    }
  }
  try{
    await test('R-02','P101','page-cache',({draw,checks})=>{
      const cold=draw('cold',1,960),warm=draw('warm',1,960);
      const thumb=draw('thumbnail',1,240,{output:'thumbnail'});
      const repeat=draw('thumbnail-repeat',1,240,{output:'thumbnail'});
      assert.equal(cold.incomplete,false);assert.equal(thumb.incomplete,false);
      assert.equal(cold.sha,warm.sha);assert.equal(thumb.sha,repeat.sha);
      assert.equal(cold.layout,thumb.layout);assert.equal(cold.layout,warm.layout);
      assert.deepEqual([cold.misses,warm.hits,thumb.misses,repeat.hits],[1,1,1,1]);
      checks.layout=cold.layout;
    });
    for(const mode of ['name','text'])await test('R-04','P115',mode,({draw,page,edit,target,checks})=>{
      const pages=[1,80,81,82,160];
      const originals=pages.map(n=>draw('before',n,240));
      const slideId=page(81).id;
      const cmd=mode==='name'?command('setShapeName',slideId,'2',{name:'Middle revision'}):
        command('setShapeText',slideId,'2',{paragraphs:[{runs:[{text:'Middle revision'}]}]});
      assert.deepEqual(edit('edit',cmd),[81]);
      assert.equal(target(81,'2')[mode],'Middle revision');
      for(const [i,n] of pages.entries()){
        const next=draw('review',n,240);
        if(n===81){assert.equal(next.sha!==originals[i].sha,mode==='text');assert.equal(next.misses,1)}
        else {assert.equal(next.sha,originals[i].sha);assert.equal(next.hits,1)}
      }
      checks.invalidated=1;
    });
    for(const key of ['P063','P087','P120'])await test('R-05',key,'master-palette',({draw,page,doc,edit,checks})=>{
      const before=doc.ast().presentation.slides,masterPartPath=before[0].master.partPath;
      const sampled=before.map((_,i)=>draw('cold',i+1,240));
      const affected=edit('theme',{kind:'presentation.setSlideMasterPalette',masterPartPath,colors:{accent2:'#A24636'}});
      const effective=[],unrelated=[],redrawn=[];
      for(let n=1;n<=before.length;n++){
        const result=draw('inherited',n,240);
        if(page(n).master.partPath!==masterPartPath){
          assert(!affected.includes(n));assert.equal(result.sha,sampled[n-1].sha);
          unrelated.push(n);if(!result.hits)redrawn.push(n);
        }
        if(page(n).theme.colors.accent2==='#A24636')effective.push(n);
      }
      assert(effective.length>0);assert(effective.every(n=>affected.includes(n)));
      Object.assign(checks,{affected,effective,unrelated,redrawn});
      if(identity.version==='candidate'&&!flags.includes('--inspect-baseline'))assert.deepEqual(redrawn,[]);
    });
    await test('R-05','P076','table-dependency',({doc,page,target,checks,measure})=>{
      // Synthetic dependency guard. Preserve slide identity while varying
      // only the theme lookup. This is a render fixture, never serialized.
      const source={ast:doc.ast(),entries:doc.entries(),snapshot:'table-a'};
      const deck=source.ast.presentation,table=target(1,'6');
      const themes=structuredClone(deck.tableStyles.themes),styles=themes[page(1).tableStyleThemeKey];
      const alternate=Object.keys(styles).find(k=>k!==table.styleId);assert(alternate);
      styles[table.styleId]=styles[alternate];
      const altered={...source,snapshot:'table-b',ast:{...source.ast,presentation:{...deck,tableStyles:{...deck.tableStyles,themes}}}};
      const cache=createPptxPageCache(),render=s=>cache.render(s,source,{page:1,width:240}).metadata.sha256;
      const a=measure('original',()=>render(source)),b=measure('new-style',()=>render(altered));
      assert.notEqual(a,b);assert.equal(cache.stats().misses,2);
      assert.equal(measure('repeat',()=>render(altered)),b);assert.equal(cache.stats().hits,1);
      assert.equal(measure('original-again',()=>render(source)),a);
      assert.deepEqual([cache.stats().hits,cache.stats().misses],[2,2]);
      Object.assign(checks,{a,b,hits:cache.stats().hits,misses:cache.stats().misses});
    });
    for(const [key,mode] of [['P092','width'],['P093','font'],['P096','math']])await test('R-06',key,mode,
    ({page,draw,target,edit,measure,doc,checks})=>{
      const shape=target(1,'4');
      const before=draw('cold',1,960);
      const fields={shapeId:'4',slideId:page(1).id};
      const update=mode==='width'?command('setShapeTransform','256','4',{bounds:{...shape.bounds,width:Math.floor(shape.bounds.width*.72)}}):
        mode==='font'?command('formatTextRange','256','4',{range:{start:0,end:shape.textBody.paragraphs[0].runs[0].text.length},style:{fontFamily:'Verdana'}}):
        command('setMathSlot','256','4',{paragraph:0,equation:0,address:'0.0.1.0.2',expected:'4',text:'19'});
      edit(mode,update);const after=draw('after',1,960);
      assert.notEqual(after.sha,before.sha);
      const snapshot=doc.preview({view:'pptx-agent-ast',selector:{scope:'overview'}}).snapshot;
      const layout=measure('layout',()=>select(doc,{scope:'layout',...fields,snapshot,limit:100,detail:true}));
      assert(layout.lineCount>0);checks.lineCount=layout.lineCount;
      const box=layout.boxes.items.at(-1),last=box.lines.at(-1);
      assert(last&&box.lastBaseline.length===2);
      Object.assign(checks,{lastBaseline:box.lastBaseline,lines:box.lineCount,scale:box.scale,fonts:box.fonts,overflow:box.overflow});
      if(mode==='math'){
        const glyphs=last.equations[0].glyphs;
        assert(glyphs.length>1&&glyphs.every(g=>g.polygon.length===4));
        checks.formula=glyphs.map(g=>({role:g.role,polygon:g.polygon}));
      }
      if(mode==='math')assert.equal(select(doc,{scope:'math',...fields,paragraph:0,equation:0,address:'0.0.1.0.2'}).node.text,'19');
    });
    for(const key of ['P130','P131'])await test('R-07',key,'group-and-child',({doc,page,draw,edit,target,measure,checks})=>{
      const lines=()=>elements(page(3)).filter(e=>e.type==='connector').map(e=>[e.id,e.startConnection.shapeId,e.endConnection.shapeId]);
      const before=draw('cold',3,960),order=elements(page(3)).map(s=>s.id);
      const group=target(3,'79');
      edit('drag',command('setShapeTransform','258','79',{bounds:{...group.bounds,x:group.bounds.x+800000}}));
      const moved=draw('group-moved',3,960);assert.notEqual(moved.sha,before.sha);
      edit('rotate',command('setShapeTransform','258','71',{bounds:target(3,'71').bounds,rotation:27}));
      const rotated=draw('child-rotated',3,960);assert.notEqual(rotated.sha,moved.sha);
      assert.deepEqual(elements(page(3)).map(s=>s.id),order);
      assert.deepEqual(lines(),[['73','71','72'],['77','72','75']]);
      const diff=measure('redraw-area',()=>doc.preview({view:'pptx-agent-page',
        selector:{page:3,width:960,compareSaved:true}}).metadata.comparison);
      assert(diff.changedPixels>0);checks.changedPixels=diff.changedPixels;
      const snapshot=doc.preview({view:'pptx-agent-ast',selector:{scope:'overview'}}).snapshot;
      const hit=measure('hit',()=>select(doc,{scope:'region',page:3,snapshot,region:{x:0,y:0,...doc.ast().presentation.slideSize}}));
      assert.deepEqual(hit.hits.items.find(i=>i.shapeId==='71').groupPath,['79','78']);
      Object.assign(checks,{order,links:lines(),hits:hit.hits.total});
    });
    for(const [key,id,sibling] of [['P070','5','6'],['P073','6','9'],['P082','4','5']])
      await test('R-08',key,'shared-image',({draw,edit,target,doc,checks})=>{
        const resource=target(1,sibling).resourceId;
        assert.equal(target(1,id).resourceId,resource);
        const before=draw('cold',1,960),warm=draw('warm',1,960);
        assert.equal(warm.sha,before.sha);
        const media=()=>hash(doc.readPreviewResource(resource).bytes);
        const initial=media(),other=target(1,sibling).crop;
        edit('crop',command('setImageCrop','256',id,{crop:{left:25,right:8,top:5,bottom:7}}));
        const after=draw('changed',1,960);
        assert.notEqual(before.sha,after.sha);assert.deepEqual(target(1,sibling).crop,other);
        assert.equal(target(1,id).crop.left,25);assert.equal(media(),initial);
        Object.assign(checks,{resource,digest:initial,other});
      });
    for(const [key,id] of [['P076','6'],['P078','6'],['P124','5']])await test('R-09',key,key==='P076'?'table':'series',
    ({doc,page,draw,edit,measure,checks})=>{
      const table=key==='P076',n=table?1:key==='P124'?3:2,slideId=page(n).id;
      const before=draw('cold',n,960);
      const target={slideId,shapeId:id};
      const op=table?command('setTableColumnWidth',slideId,id,{columnId:'6:column:0',width:1580000}):
        measure('bind-series',()=>changeSeries({ast:doc.ast().presentation},target));
      edit('edit',op);
      const after=draw('after',n,960);assert.notEqual(after.sha,before.sha);
      const q=measure('read-source',()=>select(doc,{scope:table?'table':'chart',...target,seriesIndex:0,pointIndex:1}));
      if(table){
        assert.equal(q.columns,6);checks.width=find(page(n),id).columns[0].width;assert.equal(checks.width,1580000);assert.equal(q.cells.total,30);
      }else{
        checks.value=q.chart.series.selectedPoint.value;assert.equal(checks.value,71);
        assert(q.chart.pointSource.matchesCache);assert.equal(q.chart.pointSource.value,71);
      }
    });
    for(const key of ['P110','P111'])await test('R-10',key,'diagram',({page,target,draw,edit,doc,checks})=>{
      const n=key==='P110'?2:1,figure=()=>target(n,'31').diagram;
      if(key==='P111')edit('retain-shared-copy',command('duplicateSlide',page(n).id,undefined,{position:1,name:'Resource witness'}));
      const initial=figure(),node=initial.nodes.find(v=>v.editable&&v.text===(n===1?'Compare sensors':'Gauge audit'));
      const image=initial.drawing.find(o=>o.fill?.resourceId)?.fill.resourceId;
      const before=draw('cold',n,960);
      edit('label',command('setDiagramNodeText',page(n).id,'31',{nodeId:node.id,text:'Revised meter'}));
      const changed=draw('repaint',n,960);
      assert.notEqual(before.sha,changed.sha);
      assert.equal(figure().nodes.filter(t=>t.text==='Revised meter').length,1);
      checks.nodes=figure().nodes.length;
      checks.newNodes=figure().nodes.filter(item=>!initial.nodes.includes(item)).length;
      checks.rebuilt=figure().drawing.filter(item=>!initial.drawing.includes(item)).length;
      if(image){
        const before=hash(doc.readPreviewResource(image).bytes);
        const other=draw('shared-before',2,960);
        edit('split',command('splitDiagramShapes',page(n).id,'31'));
        const group=target(n,'31'),picture=group.children.find(o=>o.fill?.resourceId===image);
        assert(group.type==='group'&&!group.diagram);assert(picture);
        checks.picture=picture.id;
        const split=draw('split-fallback',n,960);
        const canvas=createCanvas(100,100),ctx=canvas.getContext('2d');
        ctx.fillStyle='#c77d1d';ctx.fillRect(0,0,100,100);
        edit('replace-shared',command('setShapePictureFill',page(n).id,picture.id,{fill:{mode:'stretch',mimeType:'image/png',
          dataBase64:canvas.toBuffer('image/png').toString('base64')}}));
        const replaced=draw('replace-fallback',n,960);
        assert.notEqual(replaced.sha,split.sha);assert.equal(hash(doc.readPreviewResource(image).bytes),before);
        assert.equal(other.sha,draw('shared-after',2,960).sha);
      }
    });
    for(const count of [250000,250001])await test('R-14','P127','segments-'+count,({page,doc,checks,measure,bytes})=>{
      const slide=page(1);
      const drawing={...slide.elements[0],geometry:{paths:[{d:'M0 0 '+'L1 1 '.repeat(count-1)}]}};
      const snapshot={ast:doc.ast(),entries:doc.entries(),snapshot:'budget'};
      const derived={...slide,inheritedElements:[],elements:[drawing]};
      checks.pathHash=hash(drawing.geometry.paths[0].d);
      const {ctx,metadata}=measure('segments',()=>renderPage(snapshot,derived,{width:240}));
      checks.pixels=hash(ctx.getImageData(0,0,ctx.canvas.width,ctx.canvas.height).data);
      checks.layout=metadata.layoutHash;
      // Keep process/renderer initialization and repeated rasterization distinct.
      // Both paths still construct the full Path2D at the allowed limit.
      for(let turn=0;turn<3;turn++){
        const again=measure('segments-repeat',()=>renderPage(snapshot,derived,{width:240}),{turn});
        assert.deepEqual(again.metadata,metadata);
        assert.equal(hash(again.ctx.getImageData(0,0,ctx.canvas.width,ctx.canvas.height).data),checks.pixels);
      }
      assert.equal(hash(doc.serialize()),hash(bytes));
      assert.equal(metadata.incomplete,count>250000);
      const failure=metadata.failures[0]?.reason;if(metadata.incomplete)assert.equal(failure,'geometry-budget');
      Object.assign(checks,{incomplete:metadata.incomplete,failure,count});
    });
    for(const width of [4096,4097])await test('R-14','P051','image-'+width,({draw,doc,checks,bytes})=>{
      const frame=draw('image',1);
      assert.equal(frame.incomplete,width>4096);
      if(frame.incomplete)assert.equal(frame.failures[0],'image-budget');
      assert.equal(draw('next-page',2).incomplete,false);assert.equal(hash(doc.serialize()),hash(bytes));
      Object.assign(checks,{incomplete:frame.incomplete,width,failure:frame.failures[0]});
    },source=>{
      const entries=unzipSync(source);entries['ppt/media/image.png']=createCanvas(width,256).toBuffer('image/png');
      return zipSync(entries,{level:1,mtime:new Date(2026,11,16,10,23,14)});
    });
  }finally{await sampler.terminate();profiler?.stop()}
}
if(process.env.MOKREW_RENDER_TRIAL)await runWorker(JSON.parse(process.env.MOKREW_RENDER_TRIAL));
else await runPairs();
