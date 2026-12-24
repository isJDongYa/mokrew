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
import {spawn} from 'node:child_process';
import { documentHelper } from './document-macos.mjs';
import {once} from 'node:events';
import {createInterface} from 'node:readline';
import {join,posix} from 'node:path';
import {pathToFileURL} from 'node:url';
import {readFileSync,writeFileSync,copyFileSync} from 'node:fs';
import {insertLocalPicture} from './pptx-ui-bench-content.mjs';

const tab='.document-ribbon:not([hidden]) [role=tab][aria-label="开始"]';
const tool=caption=>'.document-ribbon:not([hidden]) button[aria-label="'+caption+'"]:not(:disabled)';
const picker='dialog.path-picker[open]';
const nameField=picker+' .path-picker-details input[type=text]';
const accept=picker+' .path-picker-accept:not(:disabled)';
const replace='.pptx-replace-target[open]';
const thumb='.office-nav [data-slide-number="1"]';
const plain='甲乙ok';
const object=d=>d.slides[0].elements.find(s=>s.id==='2');
const text=d=>object(d).textBody.paragraphs.flatMap(p=>p.runs.map(r=>r.text)).join('');

// Optional diagnostics in the isolated test host. Keep the original actions,
// return values and promises. Record no file names, text or RPC payloads.
async function observeReopen(b,step,open){
  const {host:{runtime}}=b.context;
  const actions=step.host=[];
  const restore=[];
  function watch(owner,prefix,names){
    for(const name of names){
      const original=owner[name],property=Object.getOwnPropertyDescriptor(owner,name);
      if(typeof original!=='function'||property?.writable===false)continue;
      owner[name]=function(...args){
        const item={name:prefix+name,at:b.now()};
        if(prefix==='files.'&&['release','retain'].includes(name)){
          const p=args[0];
          item.kind=p?.kind;
          item.project=p?.path===b.context.project;
          item.scope=p?.path?.startsWith(b.context.project+'/')?'inside':item.project?'project':'outside';
          if(p?.kind==='file')item.app=p.path===b.context.tree;
          if(p?.group)item.group={size:p.group.paths.size,recursive:p.group.recursive,refs:p.refs};
        }
        actions.push(item);
        const end=()=>{item.end=b.now()};
        try{
          const value=original.apply(this,args);
          if(value instanceof Promise)value.then(end,end);
          else end();
          return value;
        }catch(error){end();throw error}
      };
      restore.push(()=>{if(property)Object.defineProperty(owner,name,property);else delete owner[name]});
    }
  }
  const gaps=step.hostGaps=[];
  let last=b.now();
  const ticker=setInterval(()=>{
    const now=b.now();
    if(now-last>25)gaps.push({at:last,end:now});
    last=now;
  },8);
  try{
    watch(runtime.store,'store.',['write']);
    watch(runtime.tree.startById('mokrew.files'),'files.',['observe','resolvePath','stamp','retain','arm','release','drop','snapshot']);
    watch(runtime.tree.startById('mokrew.documents'),'documents.',['discard','mode','open','preview','status']);
    await open();
    if(b.run.launch?.emptyLaunch){
      for(const name of ['files.release','files.retain']){
        const scopes=actions.filter(a=>a.name===name);
        assert.ok(scopes.some(s=>s.kind==='file'&&s.scope==='inside'));
        assert.ok(scopes.some(s=>s.kind==='directory'&&s.scope==='project'));
        assert.ok(scopes.every(s=>!s.app));
      }
    }
  }finally{
    clearInterval(ticker);
    for(const undo of restore.reverse())undo();
  }
}

async function useNativePanel(b,helper,step,filename,action){
  const {context:{project,desktopPid},now,until,click,evaluate,ui,shown}=b;
  const button=picker+' .path-picker-native-save:not(:disabled)';
  await shown(button);
  assert.equal(await evaluate(ui(picker+' .path-picker-toolbar input')+'.value'),project);
  assert.equal(await evaluate(ui(nameField)+'.value'),filename);
  const driver=spawn(helper,[String(desktopPid),filename,action],{stdio:['ignore','pipe','pipe']});
  const messages=[];
  let error='';
  driver.stderr.on('data',chunk=>{error+=chunk});
  const done=once(driver,'exit');
  const lines=createInterface({input:driver.stdout});
  lines.on('line',line=>messages.push(line));
  try{
    await until(()=>messages[0]||driver.exitCode!==null,'targeted save panel driver ready',4500);
    assert.equal(messages[0],'ready',error);
    step.panelRequest=now();
    await click(button);
    const [code]=await done;
    assert.equal(code,0,error);
    for(const line of messages.slice(1)){
      const [label,value]=line.split(' ');
      assert.ok(['sheet','confirmed','replaced','nestedResponse'].includes(label));
      step[label]=Number(value);
    }
    assert.ok(step.sheet>=step.panelRequest&&step.confirmed>=step.sheet,JSON.stringify(messages));
    if(action==='conflict')assert.ok(step.replaced>=step.confirmed);
  }finally{
    if(driver.exitCode===null)driver.kill();
    lines.close();
  }
}

async function saveCopy(b){
  const {id,status,enter,select,type,commit,context:{project,valueOf,tree},run,initial,evaluate,ui,now,sha,
    shown,click,present,path,measure,until,frames}=b;
  const native=b.scenario==='nativeAs',move=b.scenario==='as'||native;
  const helper=native ? documentHelper(b.context, 'save-panel') : undefined;
  const stem=native?'pptx-native-'+b.context.desktopPid+'-'+Date.now():'pptx-benchmark';
  const exists=stem+'-existing.pptx',name=move?stem+'-new.pptx':exists;
  const target=join(project,name),conflict=join(project,exists);
  writeFileSync(conflict,readFileSync(path),{flag:'wx'});
  const readTarget=deck=>b.fieldText(deck.slides[b.page-1].elements.find(s=>s.id===b.shapeId));
  const original=readTarget(initial);
  assert.ok(original?.length);
  run.target={slide:initial.slides[b.page-1].id,shapeId:b.shapeId,page:b.page,initial:original};
  if(b.page!==1)await b.go(b.page);
  const expected='v'+original;
  await enter('f2');await select(0);await type('v');await commit('copy',expected);
  if(native){
    const before=await status();
    assert.ok(before.dirty);
    assert.equal(before.path,path);
    assert.ok(Number.isInteger(before.revision));
    run.nativeSource={revision:before.revision,sha256:run.source,collision:sha(readFileSync(conflict))};
  }
  const open=()=>measure('openPicker',async step=>{
    await click('.document-ribbon:not([hidden]) .office-file-menu');
    await click('[role=menuitem][aria-label="'+(move?'另存为':'保存演示文稿副本')+'"]');step.chosen=now();
    await shown(nameField);await frames();
    step.kind=await evaluate(ui(picker)+'.className');
  });
  const confirm=async()=>{
    await valueOf(nameField,name);
    await measure('conflict',async()=>{await click(accept);await shown(replace);await frames()});
    assert.equal(sha(readFileSync(target)),run.source);
  };
  await open();
  if(native){
    await valueOf(nameField,name);
    await measure('cancelNative',async step=>{
      await useNativePanel(b,helper,step,name,'cancel');
      await shown(picker+' .path-picker-native-save:not(:disabled)');
      assert.equal(await evaluate(ui(nameField)+'.value'),name);
      assert.equal((await status()).dirty,true);
      assert.equal((await status()).path,path);
      assert.equal((await status()).revision,run.nativeSource.revision);
      assert.equal(readTarget(await b.ast()),expected);
      assert.throws(()=>readFileSync(target),{code:'ENOENT'});
      assert.equal(sha(readFileSync(path)),run.source);
    });
  }
  await measure('cancelPicker',async()=>{
    await b.keypress('Escape',27);
    await until(async()=>!await present(picker),'cancel picker',3500);
  });
  await open();
  if(move){
    await valueOf(nameField,exists);
    await measure('conflict',async step=>{
      if(native)await useNativePanel(b,helper,step,exists,'conflict');
      else {await click(accept);step.confirmed=now()}
      const error=picker+' .path-picker-error:not([hidden])';
      await until(async()=>await present(error)||!await present(picker),'conflicting destination',6000);
      step.reason=await evaluate(ui(error)+'?.textContent');
      assert.equal(sha(readFileSync(conflict)),run.source);
      assert.ok(step.reason);
      if(native)assert.match(step.reason,/另存目标已存在/u);
    });
    assert.equal((await status()).dirty,true);
    if(native){
      const after=await status();
      assert.equal(after.revision,run.nativeSource.revision);
      assert.equal(after.path,path);
      assert.equal(sha(readFileSync(path)),run.source);
      assert.equal(readTarget(await b.ast()),expected);
      run.nativeSource.afterConflict=sha(readFileSync(conflict));
    }
    await valueOf(nameField,name);
    await measure('saveAs',async step=>{
      if(native)await useNativePanel(b,helper,step,name,'save');
      else {await click(accept);step.confirmed=now()}
      const destination='.tab[data-active=true] button.title[aria-label="'+name+'"]';
      await until(async()=>{
        try{if(!step.readable&&readFileSync(target).length)step.readable=now()}
        catch(e){if(e.code!=='ENOENT')throw e}
        if(!step.title&&await present(destination))step.title=now();
        return step.readable&&step.title&&!await present(picker);
      },'new path, title and file',7000);await frames();
    });
    assert.equal((await status()).dirty,false);
    assert.equal((await status()).path,target);
    if(native){
      assert.equal(sha(readFileSync(conflict)),run.source);
      run.nativeSource.savedAs=sha(readFileSync(target));
      assert.notEqual(run.nativeSource.savedAs,run.source);
    }
    run.checks.push('Save As cancel, collision, new name and active file path');
    if(native)run.checks.push('PID-scoped macOS Save panel, cancel and retry, OS replace confirmed but host refuses collision');
  }else{
    await confirm();
    await measure('declineReplace',async()=>{
      await click(replace+' button[aria-label="取消"]');await until(async()=>!await present(replace),'decline overwrite',3500);
    });
    assert.equal(sha(readFileSync(target)),run.source);
    await confirm();
    await measure('replaceCopy',async step=>{
      await click(replace+' button[aria-label="替换"]');step.confirmed=now();
      await until(async()=>{
        if(!step.readable&&sha(readFileSync(target))!==run.source)step.readable=now();
        return step.readable&&!await present(picker);
      },'replacement written',5000);
      await frames();
      step.title=await evaluate('document.querySelector(".tab[data-active=true] button.title")?.getAttribute("aria-label")');
    });
    assert.equal((await status()).dirty,true);
  }
  assert.equal(sha(readFileSync(path)),run.source);assert.equal(await id(),run.documentId);
  const bytes=readFileSync(target);
  const {createPptxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const cold=createPptxDocumentSession(target,bytes);
  try{
    assert.equal(readTarget(cold.ast().presentation),expected);
    run.saved=sha(bytes);
    copyFileSync(target,join(process.env.MOKREW_UI_OUTPUT,'saved.pptx'));
  }finally{cold.close()}
  if(move){
    await measure('reopen',async step=>{
      const open=async()=>{await b.context.reopenSavedOffice(name,b.canvas(b.page));await frames()};
      if(process.env.MOKREW_UI_SAVE_REOPEN_PROBE==='1')await observeReopen(b,step,open);
      else await open();
    });
    assert.equal(readTarget(await b.ast()),expected);assert.notEqual(await id(),run.documentId);
    return;
  }
  run.checks.push('custom picker cancelled, replacement declined then confirmed, independent file persists live AST, original remains dirty');
  run.limit='Save presentation copy does not change the current tab to the new identity. No native Save As dialog.';
}

async function withClipboard(b,write,paste){
  const log=b.run.clipboard=[];
  const helper=documentHelper(b.context, 'slide-clipboard');
  const native=spawn(helper,[String(b.context.desktopPid)],{stdio:['pipe','pipe','inherit']});
  const ended=once(native,'exit');
  const lines=createInterface({input:native.stdout});
  lines.on('line',entry=>log.push(entry));
  try{
    await b.until(()=>log.includes('ready'),'inspect clipboard locally',4000);
    if(b.run.visible){
      await b.call('Page.bringToFront');
      await b.until(()=>b.evaluate('document.hasFocus() && document.visibilityState==="visible"'),'target window focus',3000);
    }
    native.stdin.write('prepare\n');
    await b.until(()=>log.includes('unchanged'),'clipboard did not change during setup',3000);
    if(b.run.visible)assert.ok(await b.evaluate('document.hasFocus()'));
    await write();
    native.stdin.write(b.scenario==='paste'?'published-text\n':'published\n');
    await b.until(()=>log.includes('owned'),'preserve clipboard snapshot',4000);
    await paste();
  }finally{
    native.stdin.end('stop\n');
    const [code]=await ended;
    lines.close();assert.equal(code,0);
    assert.ok(log.includes('restored')||log.includes('untouched'));
  }
}

// Install only after the helper has acknowledged ownership. Never make an
// extra clipboard request, read a Blob twice or copy a token into the trace.
function observePasteReads(plain,selector){
  const perf=window.__pptxUiPerf,restore=[];
  const stamp=()=>performance.timeOrigin+performance.now();
  const reads=[],paint={};
  const items=new WeakSet(),blobs=new WeakMap();
  const marker='web application/x-mokrew-presentation-selection';
  const cleanup=()=>{for(const fn of restore.reverse())fn()};
  function watch(owner,key,identify,accept){
    const descriptor=Object.getOwnPropertyDescriptor(owner,key);
    const original=descriptor.value;
    function watched(...args){
      const api=identify(this,args);
      if(!api)return original.apply(this,args);
      const item={api};reads.push(item);
      function finish(value){
        item.end=stamp();
        item.ms=item.end-item.at;
        accept?.(value,api);
      }
      function fail(){item.error=true;item.end=stamp()}
      item.at=stamp();
      try{
        const result=original.apply(this,args);
        if(result instanceof Promise)result.then(finish,fail);
        else finish(result);
        return result;
      }catch(error){fail();throw error}
    }
    Object.defineProperty(owner,key,{...descriptor,value:watched});
    restore.push(()=>{if(owner[key]===watched)Object.defineProperty(owner,key,descriptor)});
  }
  try{
    if(plain){
      const editor=document.querySelector(selector);
      const transfers=new WeakSet();
      const capture=event=>{
        if(!event.isTrusted||!event.clipboardData||!editor.contains(event.target))return;
        paint.pasteEvent=stamp();
        transfers.add(event.clipboardData);
      };
      window.addEventListener('paste',capture,true);
      restore.push(()=>window.removeEventListener('paste',capture,true));
      watch(DataTransfer.prototype,'getData',(data,[mime])=>transfers.has(data)&&
        ['text/plain','text/html'].includes(mime)&&'getData:'+mime);
      const observer=new MutationObserver(()=>{
        if(paint.pasteEvent&&!paint.draftMutation)paint.draftMutation=stamp();
      });
      observer.observe(editor,{childList:true,characterData:true,subtree:true});
      restore.push(()=>observer.disconnect());
    }else{
      watch(Object.getPrototypeOf(navigator.clipboard),'read',()=>'Clipboard.read',
        value=>{for(const item of value)items.add(item)});
      watch(ClipboardItem.prototype,'getType',(item,[mime])=>{
        if(items.has(item))return 'getType:'+(mime===marker?'token':mime==='text/plain'?'plain':'other');
      },(blob,api)=>blobs.set(blob,api.slice(8)));
      watch(Blob.prototype,'text',blob=>blobs.has(blob)&&blobs.get(blob)+'.text');
    }
    // Use the benchmark's existing rAF loop. The first paint opportunity and
    // two adjacent fully decoded frames are different milestones. The node
    // and its document revision must be unchanged between the latter two.
    let previous;
    perf.pasteFrame=at=>{
      if(plain?!paint.draftMutation:!reads.length)return;
      const node=document.querySelector(selector);
      if(!node){previous=undefined;return}
      const revision=plain?undefined:node.dataset.documentRevision;
      if(!plain&&!revision){previous=undefined;return}
      if(revision!==paint.revision){
        paint.revision=revision;
        delete paint.firstFrame;delete paint.readyFrame;delete paint.stable;
        previous=undefined;
      }
      paint.firstFrame??=at;
      const images=plain?[]:[...node.querySelectorAll('.slide-picture-frame > img')];
      if(!plain&&(!images.length||images.some(img=>!img.complete||!img.naturalWidth||!img.naturalHeight))){
        previous=undefined;delete paint.readyFrame;delete paint.stable;return;
      }
      if(node!==previous){paint.readyFrame=at;previous=node;delete paint.stable}
      else paint.stable??=at;
    };
    perf.pasteStable=()=>!!paint.stable;
    restore.push(()=>{delete perf.pasteFrame;delete perf.pasteStable;delete perf.endPaste});
    perf.endPaste=()=>{cleanup();return {reads,paint}};
    return true;
  }catch(error){cleanup();throw error}
}

async function measurePaste(b,plain,action){
  const label=plain?'pastePlain':'pasteRich';
  const selector=plain?b.editor:b.canvas(2);
  await b.evaluate('('+observePasteReads.toString()+')('+plain+','+JSON.stringify(selector)+')');
  let step;
  try{
    await b.measure(label,async item=>{step=item;await action(item)});
    // Preserve the original end time even if decode finishes after frameReady.
    await b.until(()=>b.evaluate('Boolean(window.__pptxUiPerf.pasteStable?.())'),'settled paste frames',5000);
  }finally{
    const trace=await b.evaluate('window.__pptxUiPerf.endPaste()');
    if(step)Object.assign(step,trace);
  }
  const {reads,paint}=step;
  const expected=plain?['getData:text/plain','getData:text/html']:['Clipboard.read','getType:token','token.text'];
  for(const api of expected)assert.ok(reads.some(x=>x.api===api&&x.ms>=0&&!x.error),api);
  assert.ok(paint.firstFrame<=paint.readyFrame&&paint.readyFrame<paint.stable);
  if(plain){
    const html=reads.find(r=>r.api==='getData:text/html');
    assert.ok(paint.pasteEvent<=html.at&&html.end<=paint.draftMutation&&paint.draftMutation<=paint.firstFrame);
    paint.draftToFrameMs=paint.firstFrame-paint.draftMutation;
  }else assert.equal(paint.revision,String(step.revision));
  paint.toFirstFrameMs=paint.firstFrame-step.start;
  paint.toStableMs=paint.stable-step.start;
}

// Bond captures the format methods before the document opens. They still
// resolve the active session on every call. Observe that lookup only during a
// measured operation, leaving the frozen session and its live record intact.
async function observePasteSession(b,action){
  const provider=b.context.host.runtime.tree.startById('mokrew.document.pptx');
  const descriptor=Object.getOwnPropertyDescriptor(provider,'get');
  const get=provider.get,live=get.call(provider,b.run.documentId);
  const session=live.native,observed=Object.create(session);
  for(const key of ['preview','apply','undo','redo']){
    const original=session[key];
    assert.equal(typeof original,'function',key);
    function timed(...args){
      const current=b.run.steps.at(-1),arg=args[0];
      if(key==='preview'&&arg?.view!=='slide-clipboard')return original.apply(session,args);
      const item={op:key};
      if(key==='apply')item.kind=arg.kind;
      (current.native??=[]).push(item);
      let result;
      item.at=b.now();
      try{result=original.apply(session,args)}
      finally{item.end=b.now();item.ms=item.end-item.at}
      if(key==='preview'){
        item.view='slide-clipboard';
        item.sameDocument=arg.sameDocument===true;
        item.native=arg.native===true;
        item.sameAst=Array.isArray(result?.duplicateIds);
        item.references=result?.duplicateIds?.length;
        item.exported=!!(result?.dataBase64||result?.parts||result?.clipboardToken);
        item.astRevision=result?.revision;
      }else item.changed=key==='apply'?result?.changed:result===true;
      return result;
    }
    Object.defineProperty(observed,key,{value:timed});
  }
  const measured={...live,native:Object.freeze(observed)};
  function lookup(...args){
    const value=get.apply(this,args),step=b.run.steps.at(-1);
    return value===live&&step?.end===undefined&&['pasteRich','commit','undo','redo'].includes(step?.label)
      ?measured:value;
  }
  provider.get=lookup;
  try{await action(b)}
  finally{
    if(provider.get===lookup){
      if(descriptor)Object.defineProperty(provider,'get',descriptor);
      else delete provider.get;
    }
  }
  const find=label=>{
    const step=b.run.steps.find(item=>item.label===label);
    assert.ok(step?.native?.length,'missing native session observation for '+label);
    return step;
  };
  for(const label of ['undo','redo'])assert.ok(find(label).native.some(item=>item.op===label&&item.changed));
  if(b.scenario==='paste')assert.ok(find('commit').native.some(item=>item.op==='apply'&&item.changed));
  else{
    const {native,paint}=find('pasteRich');
    const plan=native.find(item=>item.op==='preview');
    const edit=native.find(item=>item.kind==='presentation.duplicateSlide');
    assert.ok(plan?.sameDocument&&plan.native&&plan.sameAst&&plan.references===1&&!plan.exported);
    assert.ok(edit?.changed&&edit.at>=plan.end);
    paint.astToFrameMs=paint.firstFrame-edit.end;
    paint.astToStableMs=paint.stable-edit.end;
  }
}

async function history(b,check){
  for(const [cmd,label] of [['撤销','undo'],['重做','redo']]){
    await b.measure(label,async step=>{
      await b.click(b.quick(cmd));step.clicked=b.now();
      await b.until(async()=>check(await b.ast(),label==='redo'),label,6000);
      step.accepted=b.now();await b.frames();
    });
  }
}

async function pasteText(b){
  const {initial,enter,select,until,evaluate,readInput,call,now,frames,commit,save,verifyDisk,reopen}=b;
  const expected=plain+text(initial);
  await enter('f2');await select(0);
  await withClipboard(b,()=>evaluate('navigator.clipboard.writeText('+JSON.stringify(plain)+')'),()=>measurePaste(b,true,async step=>{
    const args={key:'v',code:'KeyV',windowsVirtualKeyCode:86,modifiers:4};
    await call('Input.dispatchKeyEvent',{...args,type:'rawKeyDown',commands:['Paste']});
    await call('Input.dispatchKeyEvent',{...args,type:'keyUp'});step.sent=now();
    await until(async()=>await readInput()===expected,'plain clipboard text',4000);step.inserted=now();
    await frames();
    assert.ok(await evaluate('window.__pptxUiPerf.events.some(e=>e.kind==="paste"&&e.trusted)'));
  }));
  await commit('plain',expected);
  await history(b,(d,redo)=>text(d)===(redo?expected:text(initial)));
  await save('button');await verifyDisk(expected);await reopen(expected);
}

// Validate the saved package, not just the repeated resourceId in the live
// projection. Follow each p:pic to a:blip and its own slide relationship.
async function verifySharedImage(b,deck,image){
  const load=file=>import(pathToFileURL(join(b.context.tree,'node_modules/@mokrew/document/dist/opc',file)));
  const {readOoxmlArchive}=await load('opc/package.js');
  const {parseOoxmlXml,decodeOoxmlXmlSource,findOoxmlElements:elements,getOoxmlAttribute:attr}=await load('ooxml/xmlAst.js');
  const bytes=readFileSync(b.path);
  assert.equal(b.sha(bytes),b.run.saved);
  const parts=readOoxmlArchive(bytes);
  const png=readFileSync(join(b.context.project,'pptx-55-replacement-poster.png'));
  const matching=[...parts].filter(([,data])=>data.length===png.length&&png.equals(data)).map(([part])=>part);
  assert.deepEqual(matching,[image.resourceId]);
  const xml=part=>parseOoxmlXml(decodeOoxmlXmlSource(parts.get(part)),part);
  const p='http://schemas.openxmlformats.org/presentationml/2006/main';
  const a='http://schemas.openxmlformats.org/drawingml/2006/main';
  const r='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const rels='http://schemas.openxmlformats.org/package/2006/relationships';
  const links=deck.slides.slice(0,2).map(slide=>{
    const part=slide.partPath;
    const pictures=elements(xml(part),p,'pic');
    assert.equal(pictures.length,1);
    const blips=elements(pictures[0],a,'blip');
    assert.equal(blips.length,1);
    const rid=attr(blips[0],r,'embed');
    assert.ok(rid&&!attr(blips[0],r,'link'));
    const rel=posix.join(posix.dirname(part),'_rels',posix.basename(part)+'.rels');
    const matches=elements(xml(rel),rels,'Relationship').filter(e=>attr(e,undefined,'Id')===rid);
    assert.equal(matches.length,1);
    const target=attr(matches[0],undefined,'Target');
    assert.equal(attr(matches[0],undefined,'Type'),r+'/image');
    assert.equal(attr(matches[0],undefined,'TargetMode')??'Internal','Internal');
    assert.equal(posix.resolve('/',posix.dirname(part),target),'/'+image.resourceId);
    assert.equal(slide.elements.find(e=>e.resourceId===image.resourceId).relationshipId,rid);
    return {part,rid,target};
  });
  assert.equal(new Set(links.map(link=>link.part)).size,2);
  b.run.sharedPng={part:image.resourceId,sha256:b.sha(png),copies:matching.length,links};
}

async function pasteRich(b){
  const {run,click,ast,evaluate,ui,status,until,now,save,verifyDisk,reopen}=b;
  const image=await insertLocalPicture(b);
  await click(tab);await click(thumb);
  const authored=await ast(),count=authored.slides.length;
  const source=authored.slides[0];
  const signature=s=>s.elements.map(e=>({type:e.type,resourceId:e.resourceId,
    text:e.textBody?.paragraphs,table:e.rows?.map(row=>row.cells.map(c=>({text:c.text,fill:c.fill}))),bounds:e.bounds}));
  assert.ok(source.elements.some(e=>e.rows)&&source.elements.some(e=>e.resourceId===image.resourceId));
  const marker=()=>evaluate('navigator.clipboard.read().then(items=>items.some(i=>i.types.includes("web application/x-mokrew-presentation-selection")))');
  await withClipboard(b,async()=>{
    await evaluate(ui(thumb)+'.focus({preventScroll:true})');
    await click(tool('复制'));await until(marker,'native selection marker',4500);
  },()=>measurePaste(b,false,async step=>{
    await click(tool('粘贴'));step.sent=now();
    await until(async()=>(await ast()).slides.length===count+1,'compound paste',9000);
    step.inserted=now();step.revision=(await status()).revision;
    await b.frameReady(2,step.revision);
    step.resources=await evaluate(ui(b.canvas(2))+'.querySelectorAll("img").length');
  }));
  const compare=deck=>{
    const duplicate=deck.slides[1];
    assert.notEqual(duplicate.id,source.id);
    assert.deepEqual(signature(duplicate),signature(source));
    assert.equal(duplicate.elements.find(e=>e.resourceId)?.resourceId,image.resourceId);
  };
  compare(await ast());
  await history(b,(deck,redo)=>deck.slides.length===count+Number(redo));
  await save('button');
  const disk=await verifyDisk();
  compare(disk);compare(await reopen(null,2));
  await verifySharedImage(b,disk,image);
  run.checks.push('full native page includes table, formatted runs and image, shared media reused, undo, redo');
}

export async function transfer(b){
  if(b.scenario==='recovery'){
    const {context:{desktopPid,restartUiDesktop},run,enter,select,type,commit,initial,measure,now,evaluate,observe,
      canvas,present,click,name,shown,frames,status,ast,save,verifyDisk,reopen,path,sha,readOnly,edit}=b;
    const expected='v'+text(initial);
    await enter('f2');await select(0);await type('v');await commit('unsaved',expected);
    const before=await status();
    assert.ok(before.dirty);assert.equal(sha(readFileSync(path)),run.source);
    run.beforeCrash={desktopPid,revision:before.revision,cursor:before.cursor};
    writeFileSync(join(process.env.MOKREW_UI_OUTPUT,'before-exit.json'),JSON.stringify(await evaluate('window.__pptxUiPerf')));
    await measure('restartDesktop',async step=>{
      step.restartedPid=await restartUiDesktop();assert.notEqual(step.restartedPid,desktopPid);
      step.runtime=now();await observe();
      step.display=await evaluate('({width:innerWidth,height:innerHeight,visibility:document.visibilityState,scale:visualViewport.scale,dpr:devicePixelRatio})');
      if(run.visible)assert.equal(step.display.visibility,'visible');
      const file='.file-row[aria-label="'+name+'"]';
      if(!await present(canvas(1))){
        if(!await present(file))await click('#activity [data-rail-view="files"]');
        await click(file);
      }
      await shown(canvas(1));await frames();step.painted=now();
      if(await present(edit))await click(edit);
      await shown(readOnly);
      if(!await evaluate('document.querySelectorAll(".dock").length===1'))await b.context.toggleMax(true);
      await frames();
    });
    const after=await status();
    run.afterCrash={revision:after.revision,dirty:after.dirty,cursor:after.cursor};
    assert.equal(text(await ast()),expected);
    assert.ok(after.dirty);assert.equal(after.revision,before.revision);
    assert.equal(sha(readFileSync(path)),run.source);
    await enter('f2');await select(0);await type('f');await save('button');
    await verifyDisk('f'+expected);await reopen('f'+expected);
    run.checks.push('Electron abrupt exit, persistent Host rejoined at exact unsaved revision, resumed typing');
    run.limit='The isolated runtime stayed alive throughout. This does not exercise a simultaneous Host crash.';
    return;
  }
  if(['copy','as','nativeAs'].includes(b.scenario))return saveCopy(b);
  if(b.scenario==='paste')return observePasteSession(b,pasteText);
  if(b.scenario==='rich')return observePasteSession(b,pasteRich);
  throw new Error('Unknown transfer scenario '+b.scenario);
}
