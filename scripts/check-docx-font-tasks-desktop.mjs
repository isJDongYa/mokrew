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
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

export const fontTaskFiles=['docx-14-embedded-font-and-paragraph-flow.docx','docx-15-paragraph-pagination.docx'];
const family='Echo Ink Fixture Metric',id='word:para:E0000003';
const key='.document-body p[data-paragraph="'+id+'"]';
const hash=b=>createHash('sha256').update(b).digest('hex');

// Generate a second revision of the test font, with exactly the same glyph
// metrics and name. Update both checksums required by the sfnt container.
function newRevision(parts,font){
  const b=Buffer.from(parts[font.partPath]);
  const mask=Buffer.from(font.fontKey.replace(/[{}-]/gu,''),'hex').reverse();
  const xor=()=>{for(let i=0;i<32;i++)b[i]^=mask[i%16]};
  const sum=(from,to)=>{
    let n=0;
    for(let off=from;off<to;off+=4)n=(n+b.readUInt32BE(off))>>>0;
    return n;
  };
  const sfntSum=0xb1b0afba;
  assert.equal(hash(b),font.sha256);
  xor();
  assert.equal(sum(0,b.length),sfntSum);
  const header=Array.from({length:b.readUInt16BE(4)},(_,i)=>12+i*16).find(at=>b.toString('ascii',at,at+4)==='head');
  const offset=b.readUInt32BE(header+8),length=b.readUInt32BE(header+12);
  const before=b.readUInt32BE(offset+4);
  b.writeUInt32BE(before+1,offset+4);
  b.writeUInt32BE(0,offset+8);
  b.writeUInt32BE(sum(offset,offset+length),header+4);
  b.writeUInt32BE((sfntSum-sum(0,b.length))>>>0,offset+8);
  assert.equal(sum(0,b.length),sfntSum);
  xor();
  parts[font.partPath]=b;
  return {before,after:before+1,part:font.partPath,source:font.sha256,modified:hash(b)};
}

function intercept(){
  const native=window.fetch;
  const state=window.fontTasks={phase:'first'};
  window.fetch=async function(url,opts){
    if(url!=='/api/action'||typeof opts?.body!=='string')return native.call(this,url,opts);
    const {action,args}=JSON.parse(opts.body);
    if(action!=='document.preview'||args.view!=='word-paper-positions'||!args.pages.length)return native.call(this,url,opts);
    if(state.phase==='first')state.first=args;
    if(state.phase==='wait'&&args.selection?.end.offset===7){
      state.old=args;
      state.phase='pending';
      await new Promise(resolve=>state.release=resolve);
      try{
        const response=await native.call(this,url,opts);
        state.result={status:response.status,body:(await response.clone().text()).slice(0,512)};
        return response;
      }catch(error){state.result={error:error.message};throw error}
    }
    return native.call(this,url,opts);
  };
  state.restore=()=>{window.fetch=native;state.release?.()};
}

export async function checkFontTasks(ctx){
  const {evaluate,activeDocument,tree,project,shot,until,host,toggleMax,reopenSavedOffice,passed}=ctx;
  const [name,copyName]=fontTaskFiles,source=assertTestCopy(project,name),modified=assertTestCopy(project,copyName);
  const a=probe(ctx,name),b=probe(ctx,copyName),d=localDocxDriver(ctx);
  const log={name,copyName,source:source.hash,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),stages:[]};
  const record=()=>a.report('font-tasks',log);
  const capture=async(test,label)=>{
    await evaluate('document.fonts.ready.then(()=>true)');
    const page=(await test.pages(label))[0];
    const {revision,cursor}=await d.status();
    const font=(await test.read({scope:'fonts',id:family})).item;
    const data=await evaluate(`(()=>{
      const p=document.querySelector('${key}'),r=p.querySelector('.word-run'),style=getComputedStyle(r);
      const range=new Range();range.selectNodeContents(r);
      return {fonts:[...document.fonts].filter(f=>style.fontFamily.includes(f.family)).map(f=>[f.style,f.weight,f.status]),
        weight:style.fontWeight,language:r.lang,locale:navigator.language,scale:devicePixelRatio,
        advances:Array.from(range.getClientRects(),s=>s.width),family:style.fontFamily};
    })()`);
    const snap={label,revision,cursor,layoutId:page.layoutId,serial:page.layoutSerial,environment:page.environment,
      key:page.environment.split('/').at(-1),face:font.embeddings[0],data};
    log.stages.push(snap);record();
    assert.equal(font.name,family);
    assert.equal(data.fonts.length,4);
    assert.ok(data.fonts.every(f=>f[2]==='loaded'));
    assert.equal(new Set(data.fonts.map(f=>f[1])).size,2);
    assert.match(snap.key,/^[a-f0-9]{64}$/u);
    return snap;
  };
  await evaluate('('+intercept.toString()+')()');
  try{
    await a.open();
    const first=await capture(a,'a');
    await evaluate('fontTasks.phase="second"');
    await toggleMax(false);
    writeFileSync(join(project,copyName),readFileSync(join(project,name)));
    b.prepare((xml,parts)=>{log.font=newRevision(parts,first.face);return xml});
    log.input=modified.check();
    await b.open();
    const second=await capture(b,'b');
    assert.equal(second.face.sha256,log.font.modified);
    assert.notEqual(first.face.sha256,second.face.sha256);
    assert.deepEqual(second.data.advances,first.data.advances);
    assert.notEqual(first.key,second.key);
    const stale=await evaluate('fontTasks.first');
    assert.ok(stale.serial<second.serial&&stale.revision===second.revision);
    await host.runtime.dispatch('document.preview',{...stale,id:await activeDocument()});
    const guarded=await capture(b,'late-font');
    assert.equal(guarded.layoutId,second.layoutId);
    assert.equal(guarded.key,second.key);
    const before=(await b.read({scope:'paragraph',id})).text;
    await evaluate('fontTasks.phase="wait"');
    assert.equal(await d.select(key,key,1,7),before.slice(1,7));
    await until(()=>evaluate('!!fontTasks.release'),'hold old revision and selection');
    log.old=await evaluate('fontTasks.old');
    const added='After revision ',expected=added+before;
    await b.edit({kind:'word.editTextSelection',paragraphId:id,startOffset:0,endOffset:0,text:added});
    await d.expect(key,expected);
    const current=await capture(b,'new');
    assert.ok(current.revision>log.old.revision&&current.serial>log.old.serial);
    const selection=async()=>{
      assert.equal(await d.select(key,key,2,11),expected.slice(2,11));
      const data=await until(async()=>{
        const selected=await b.read({scope:'selection'}).catch(()=>undefined);
        return selected?.items[0]?.text===expected.slice(2,11)&&selected;
      },'Agent sees current selection');
      assert.equal(data.start.offset,2);
      assert.equal(data.end.offset,11);
      return data;
    };
    log.latest=await selection();
    await evaluate('fontTasks.release()');
    log.delayed=await until(()=>evaluate('fontTasks.result'),'deliver held positions to active document');
    log.after=await b.read({scope:'selection'});
    assert.equal(log.latest.layoutId,log.after.layoutId);
    assert.deepEqual(log.latest.items,log.after.items);
    assert.equal(await evaluate('getSelection().toString()'),expected.slice(2,11));
    const late=await capture(b,'late-revision');
    assert.equal(late.layoutId,current.layoutId);
    await d.clickGlyph(key,11);
    log.hit=await d.cursor();
    assert.deepEqual([log.hit.id,log.hit.offset],[id,11]);
    await shot('current-font-after-delayed-result');
    await d.history('撤销');
    await d.expect(key,before);
    await capture(b,'undo');
    await d.history('重做');
    await d.expect(key,expected);
    await capture(b,'redo');
    await b.reopen();
    log.saved=modified.check();
    assert.notEqual(log.saved,log.input);
    assert.equal((await b.read({scope:'paragraph',id})).text,expected);
    const cold=await capture(b,'cold');
    assert.equal(cold.key,second.key);
    await toggleMax(false);
    await ctx.hit('original tab','.tab button.title[aria-label="'+name+'"]');
    await reopenSavedOffice(name,'.office-page');
    const last=await capture(a,'a-again');
    assert.equal(last.key,first.key);
    assert.equal(source.check(),source.hash);
    await shot('original-font-reloaded');
    record();
  }finally{await evaluate('fontTasks.restore()')}
  passed('DOCX-07-ST-03','DOCX-07-PG-06','DOCX-07-BD-12');
}
