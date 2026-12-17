// Schedule a cancellation on the host event loop while the real driver is
// working. The probes only observe progress and enqueue the event. They never
// yield, change budgets, or invoke the parser's cancellation checkpoints.
import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import { appendFileSync, existsSync, readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { setImmediate as nextTurn } from 'node:timers/promises';

const [old, next, inputs, output, rounds = '4'] = process.argv.slice(2);
const now = () => performance.now();
const hash = data => createHash('sha256').update(data).digest('hex');
const memory = () => ({ ...process.memoryUsage(), peakKiB:process.resourceUsage().maxRSS });
if (!process.env.MOKREW_PPTX_CANCEL_PASS) {
  assert(!existsSync(output));
  for (let round=0; round<Number(rounds); round++) {
    for (const candidate of round%2 ? [true,false] : [false,true]) {
      const child=spawnSync(process.execPath,['--expose-gc',fileURLToPath(import.meta.url),...process.argv.slice(2)],
        {stdio:'inherit',timeout:180000,env:{...process.env,MOKREW_PPTX_CANCEL_PASS:JSON.stringify({round,candidate})}});
      assert.equal(child.status,0);
    }
  }
} else {
  const {round,candidate}=JSON.parse(process.env.MOKREW_PPTX_CANCEL_PASS);
  const tree=resolve(candidate?next:old);
  const fingerprint=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  registerHooks({load(url,context,nextLoad) {
    const result=nextLoad(url,context);
    const points=url.endsWith('/opc/readBudget.js')?[
      ['expand(part, size) {','globalThis.__pptxStage?.("expand",part);'],
      ['element(part, depth, number) {','if(number===1&&/^ppt\\/slides\\/slide\\d+\\.xml$/u.test(part))globalThis.__pptxStage?.("parse",part);']
    ]:url.endsWith('/render/pageRaster.js')?[
      ['for (const shape of shapes ?? []) {','globalThis.__pptxStage?.("paint",shape.id);']
    ]:[];
    if (!points.length) return result;
    let source=Buffer.from(result.source).toString();
    for (const [anchor,probe] of points) {
      assert.equal(source.split(anchor).length,2);
      source=source.replace(anchor,anchor+probe);
    }
    return {...result,source};
  }});
  const api=pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/format.js'));
  const engine=(await import(api)).create();
  const id='same-session', page={view:'pptx-agent-page',selector:{page:1,width:320}};
  const load=name=>({id,name,history:[],cursor:0,cleanCursor:0,bytes:readFileSync(join(inputs,name))});
  const deck=load('B300.pptx'), retry=load('P046.pptx');
  const closed=()=>assert.rejects(engine.project(id,page),/文档未打开/u);
  for (const [stage,target] of [['expand',100],['parse',25],['paint',1]]) {
    global.gc();
    const signal=new AbortController();
    const sample={stage,target,round,candidate,fingerprint,source:hash(deck.bytes),other:hash(retry.bytes),memory:{start:memory()}};
    let count=0, event;
    globalThis.__pptxStage=(kind,part)=>{
      if (kind!==stage||++count!==target) return;
      sample.trigger=part;
      sample.queued=now();
      sample.memory.queued=memory();
      event=nextTurn().then(()=>{
        sample.handled=now();sample.handledCount=count;sample.memory.handled=memory();
        signal.abort();
      });
    };
    try {
      sample.start=now();
      let opened=false;
      try {
        await engine.open(deck,signal.signal);
        opened=true;
        if (stage==='paint') await engine.project(id,{view:'pptx-agent-page',selector:{page:150,width:960}},signal.signal);
        sample.completed=now();
      } catch (error) {
        sample.rejected=now();
        assert.strictEqual(error,signal.signal.reason);
        assert.equal(error.name,'AbortError');
      }
      assert(event,'stage not reached');
      await event;
      sample.stopped=now();sample.stoppedCount=count;sample.memory.stopped=memory();
      assert.equal(count,sample.handledCount);
      if (candidate) {
        assert.ok(sample.rejected,'cancel was delivered too late');
        assert.equal(opened,stage==='paint');
        if (stage==='paint') assert.ok(count<=8,'did not pause inside the first drawing batch');
        else assert.ok(count<(stage==='expand'?639:300),'entire document visited');
      }
      if (opened) engine.close(id);
      await closed();
      await nextTurn();
      assert.equal(count,sample.stoppedCount);
      delete globalThis.__pptxStage;
      sample.reopening=now();
      await engine.open(retry,new AbortController().signal);
      const first=await engine.project(id,{view:'pptx-agent-ast',selector:{scope:'slide',page:1}});
      const rendered=await engine.project(id,page,new AbortController().signal);
      sample.usable=now();
      assert.equal(first.revision,0);
      assert.equal(first.pptx.slide.slideId,rendered.metadata.slideId);
      assert.equal(rendered.metadata.sha256,hash(rendered.bytes));
      sample.first=rendered.metadata.sha256;
      sample.memory.active=memory();
      assert.equal(hash(await engine.serialize(id,true)),sample.other);
      assert.equal(hash(deck.bytes),sample.source);
      engine.close(id);await closed();global.gc();sample.memory.final=memory();
      sample.ok=true;
    } catch (error) {
      sample.ok=false;sample.error=error.stack;process.exitCode=1;console.error(error);
    } finally {
      delete globalThis.__pptxStage;
      engine.close(id);
      appendFileSync(output,JSON.stringify(sample)+'\n');
      console.log(round,candidate?'after':'before',stage,sample.stoppedCount,Math.round(sample.handled-sample.queued),'ms',sample.ok);
    }
  }
}
