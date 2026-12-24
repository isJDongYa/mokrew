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
import { createHash } from 'node:crypto';
import { execFile,spawn } from 'node:child_process';
import { once } from 'node:events';
import { copyFileSync,existsSync,mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createInterface } from 'node:readline';
import { promisify } from 'node:util';

const file='pdf-87-native-replacement-font.pdf';
const displayProfiles={pdfImeWide:'wide',pdfImeCompact:'compact'};
const profile=displayProfiles[process.env.MOKREW_PDF_SCENARIO];
const font='HarborFixtureEditable.ttf';
const dialog='.pdf-embedded-font[open]';
const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
const editor=dialog+' textarea';
const apply=dialog+' button[aria-label="应用替换字体"]';
const ribbon='.document-ribbon:not([hidden])';
const picker='.path-picker[open]';
const peer='pdf-09-page-organization.pdf';
const switchComposition=profile && process.env.MOKREW_PDF_IME_SWITCH==='1';
export const pdfImeFixtures=switchComposition?[file,peer]:[file];
export const pdfToolbarImeFixtures=[file,'pdf-01-operations-report.pdf'];
const sha256=bytes=>createHash('sha256').update(bytes).digest('hex');
function worktreeIdentity(){
  const root=process.env.MOKREW_DOCUMENT_TREE??'dist/tree';
  const tree=sha256(readFileSync(join(root,'tree-lock.json')));
  assert.equal(tree,readFileSync(join(root,'tree-lock.sha256'),'utf8').trim());
  const module=sha256(readFileSync(join(root,'node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-embedded-font.js')));
  return {tree,module};
}

export async function useMacInput(executable,pid,run) {
  const child=spawn(executable,[String(pid)],{stdio:['pipe','pipe','pipe']});
  const messages=[];
  let ended=false;
  let stderr='';
  child.stderr.setEncoding('utf8').on('data',part=>{stderr+=part});
  const lines=createInterface({input:child.stdout});
  lines.on('line',line=>messages.push(line));
  child.once('close',()=>{ended=true});
  const wait=async prefix=>{
    for(let attempt=0;attempt<80;attempt++){
      const matching=messages.find(line=>line.startsWith(prefix));
      if(matching) return matching.slice(prefix.length);
      if(ended) break;
      await new Promise(resolve=>setTimeout(resolve,100));
    }
    throw new Error('Native IME helper did not report '+prefix+': '+JSON.stringify({messages,stderr}));
  };
  let source;
  try {
    source=await wait('ready ');
    await run(async command=>{
      child.stdin.write(command+'\n');
      const prefix='done '+command;
      const data=await wait(prefix);
      messages.splice(messages.findIndex(line=>line.startsWith(prefix)),1);
      return data.trim();
    },source);
  } finally {
    if(!ended){
      child.stdin.end('stop\n');
      const [code]=await once(child,'close');
      assert.equal(code,0,JSON.stringify({messages,stderr}));
    }
    if(source!==undefined) assert.equal(await wait('restored '),source,'restore the original macOS input source');
  }
  return source;
}

const systemEvents=promisify(execFile);

export async function checkPdfToolbarImeDesktop(context) {
  const {activeDocument,call,desktopPid,evaluate,hit,host,mouseClick,
    openOffice,project,resize,shot,toggleMax,ui,until}=context;
  const helper=process.env.MOKREW_PDF_MACOS_IME_HELPER;
  assert.ok(process.platform==='darwin' && helper && existsSync(helper),'the actual native Pinyin helper is available');
  const form='.form-popover';
  const input=form+' input[aria-label="字色（#RRGGBB）"]';
  const {exposePdfRibbonCommand}=await import('./check-pdf-local-desktop.mjs');
  const original=readFileSync(join(project,file));
  const retained=()=>evaluate(`Array.from(CSS.highlights.get('mokrew-pdf-retained-selection') ?? [],
    entry=>entry.toString()).join('')`);
  await resize(1220,790);
  await openOffice(file,canvas);
  await hit('fit the native label before entering editing','button[aria-label="适应整页"]');
  await hit('enter the editable PDF tab','button.document-mode[aria-label="编辑"]');
  await hit('show the relevant text properties',ribbon+' [role=tab][aria-label="编辑"]');
  const [start,end]=await until(()=>evaluate(`(() => {
    const span=[...document.querySelectorAll('[data-pdf-inline-text-target]')].find(item=>item.textContent.includes('RED TIDE'));
    if (!span?.firstChild) return;
    span.scrollIntoView({block:'nearest',inline:'nearest'});
    const range=document.createRange(), data=span.firstChild;
    const points=[0,data.length-1].map((offset,index)=>{
      range.setStart(data,offset);range.setEnd(data,offset+1);
      const b=range.getBoundingClientRect();
      return {x:b.left+b.width*(index ? .97 : .10),y:b.top+b.height*.5};
    });
    if(points.every(({x,y})=>span.contains(document.elementFromPoint(x,y)))) return points;
  })()`),'hit both ends of the actual native text range');
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
  const selected=await until(()=>evaluate('getSelection().toString().includes("RED TIDE") && getSelection().toString()'),
    'keep the requested native characters selected');
  await shot('pdf-toolbar-native-selection');
  await mouseClick(await exposePdfRibbonCommand(context,'所选文字格式'));
  await until(()=>evaluate('Boolean('+ui(input)+')'),'open the real formatting input');
  await mouseClick(input);
  await call('Input.insertText',{text:'#124a78'});
  await evaluate(`(() => {
    const target=${ui(input)};
    target.setSelectionRange(1,7);
    window.pdfToolbarComposition=[];
    for(const event of ['compositionstart','compositionupdate','compositionend','keydown']) target.addEventListener(event,entry=>
      window.pdfToolbarComposition.push({event,trusted:entry.isTrusted,composing:entry.isComposing,key:entry.key,data:entry.data}));
  })()`);
  assert.equal(await retained(),selected);
  await useMacInput(helper,desktopPid,async send=>{
    await send('compose');
    await until(()=>evaluate('window.pdfToolbarComposition.some(entry=>entry.event==="compositionupdate" && entry.trusted)'),
      'receive an actual macOS composition update in the property input');
    await send('cancel');
    await until(()=>evaluate(`document.activeElement===${ui(input)}
      && window.pdfToolbarComposition.some(entry=>entry.key==='Escape' && entry.trusted && entry.composing)`),
      'let the system Escape cancel composition while the formatting panel keeps focus');
    assert.equal(await retained(),selected);
    await evaluate(ui(input)+'.setSelectionRange(1,'+ui(input)+'.value.length)');
    await send('compose');
    await until(()=>evaluate('window.pdfToolbarComposition.filter(entry=>entry.event==="compositionstart" && entry.trusted).length>=2'),
      'begin the second native composition in the same property input');
    await send('confirm');
    await until(()=>evaluate(`window.pdfToolbarComposition.some(entry=>entry.event==='compositionend'
      && /\\p{Script=Han}/u.test(entry.data) && ${ui(input)}.value.includes(entry.data)
      && window.pdfToolbarComposition.some(update=>update.event==='compositionupdate' && update.trusted && update.data===entry.data))`),
      'confirm the native Han candidate in the existing property input').catch(async error=>{
      const state=await evaluate(`({value:${ui(input)}?.value,focused:document.activeElement===${ui(input)},
        events:window.pdfToolbarComposition})`);
      throw new Error(error.message+' · '+JSON.stringify(state),{cause:error});
    });
    assert.equal(await retained(),selected);
    await shot('pdf-toolbar-native-composition-with-retained-page-selection');
  });
  const cancel={key:'Escape',code:'Escape',windowsVirtualKeyCode:27};
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,...cancel});
  await until(()=>evaluate(`!${ui(form)} && document.activeElement===${ui('.document-body.pdf-document')}
    && getSelection().toString()===${JSON.stringify(selected)}`),'return focus and the range to the original page after cancelling the property editor');
  assert.equal(await retained(),'');
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor,0);
  await shot('pdf-toolbar-native-selection-restored');
  assert.deepEqual(readFileSync(join(project,file)),original);
  await toggleMax(false);
  await openOffice('pdf-01-operations-report.pdf',canvas);
  assert.equal(await retained(),'');
  assert.ok(!(await evaluate('getSelection().toString()')).includes('RED TIDE'));
}

async function chooseInputMenu(source) {
  const script=`on run argv
    set requested to item 1 of argv
    tell application id "com.apple.systemevents"
      tell (first application process whose bundle identifier is "com.apple.TextInputMenuAgent")
        click menu bar item 1 of menu bar 2
        delay 0.2
        repeat with choice in menu items of menu 1 of menu bar item 1 of menu bar 2
          set labelText to name of choice
          if labelText is not missing value then
            if (requested is "ABC" and labelText is "ABC") or (requested is "Pinyin" and (labelText contains "拼音" or labelText contains "Pinyin")) then
              click choice
              return labelText
            end if
          end if
        end repeat
      end tell
      key code 53
    end tell
    error "The requested source was unavailable in the macOS Input menu."
  end run`;
  return (await systemEvents('/usr/bin/osascript',['-e',script,source],{timeout:8000})).stdout.trim();
}

// Observe the public tool at the exact UI checkpoints. The IME draft
// belongs to the renderer and cannot become part of an agent response.
async function witnessIme(context) {
  if(process.env.MOKREW_PDF_CORE_WITNESS!=='1')return async()=>{};
  const {owner,tool}=await import('./check-pdf-core-metrics-desktop.mjs');
  await owner(context);
  const rows=[];
  return async(label,expected)=>{
    const id=await context.activeDocument();
    const {content}=await tool(context,'document_read',{id,pdf:{scope:'text',page:1,order:'drawing'}});
    const text=content.items.map(run=>run.text).join('');
    const {cursor,dirty}=await context.host.runtime.dispatch('document.status',{id});
    assert.equal(text,expected,label);
    rows.push({label,id,revision:content.revision,cursor,dirty,text});
    if(context.savedChecklistSamples)writeFileSync(join(context.savedChecklistSamples,'ime-ast.json'),JSON.stringify(rows,null,2));
  };
}
async function witnessHistory(context,witness,before,after) {
  if(process.env.MOKREW_PDF_CORE_WITNESS!=='1')return;
  const id=await context.activeDocument();
  for(const direction of ['undo','redo']){
    await context.host.runtime.dispatch('document.command',{id,workspace:context.workspace.id,session:context.firstChat.id,direction});
    await witness(direction,direction==='undo'?before:after);
  }
}

export async function checkPdfImeDesktop(context) {
  const {activeDocument,call,desktopPid,evaluate,hit,host,mediaFixture,openOffice,passed,project,
    reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}=context;
  const helper=process.env.MOKREW_PDF_MACOS_IME_HELPER;
  const replay=context.cancelReplay;
  const transactionReplay=context.commitReplay === true;
  const capture=transactionReplay ? 'checklist-pdf-ime-chromium' : replay ? 'checklist-pdf-ime-cancel-replay' : 'checklist-pdf-ime-native';
  const focusDir=process.env.MOKREW_PDF_MACOS_IME_FOCUS_DIR;
  const manual=Boolean(focusDir && process.env.MOKREW_PDF_MACOS_IME_MANUAL==='1');
  if(!replay && !transactionReplay) assert.ok(process.platform==='darwin' && (manual || helper && existsSync(helper)),
    'real Pinyin testing needs an interactive test window or the compiled macOS helper');
  const localFont=join(project,font);
  copyFileSync(join(mediaFixture,'__echoink_document_fixtures__','pdf','font-87',font),localFont);
  const source=join(project,file);
  const original=readFileSync(source);
  const cancelOnly=Boolean(replay) || process.env.MOKREW_PDF_MACOS_IME_CANCEL_ONLY==='1';
  if(replay) assert.equal(sha256(original),replay.fixtureSha256);
  const state=async command=>host.runtime.dispatch('document.'+command,{id:await activeDocument(),page:1});
  const beforeCursor=async()=>(await state('status')).cursor;
  const nativeText=async()=>(await state('preview')).content.pages[0].textItems.map(run=>run.text).join('');
  if(profile)await resize(1460,980);
  else await resize(1440,950);
  const witnessAst=await witnessIme(context);
  await openOffice(file,canvas);
  await hit('enter the PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('open PDF text controls',ribbon+' [role=tab][aria-label="编辑"]');
  const witness='LEFT RED TIDE RIGHT';
  const originalText=witness+'Unchanged footer';
  const committedText='LEFT 中文 RIGHTUnchanged footer';
  await until(()=>evaluate(`[...document.querySelectorAll('[data-office-pdf-text]')].some(run=>run.textContent===${JSON.stringify(witness)})`),
    'mount native source text');
  await evaluate(`(() => {
    const span=[...document.querySelectorAll('[data-office-pdf-text]')].find(run=>run.textContent===${JSON.stringify(witness)});
    const range=document.createRange(); range.setStart(span.firstChild,5); range.setEnd(span.firstChild,13);
    getSelection().removeAllRanges(); getSelection().addRange(range);
    const r=range.getBoundingClientRect();
    span.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:r.left+4,clientY:r.top+r.height/2}));
  })()`);
  await hit('choose a licensed TrueType replacement',ribbon+' button[aria-label="用替换字体编辑"]:not(:disabled)');
  await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-list[aria-busy=false]')+')'),'open the local font picker');
  await evaluate(`(() => {
    const toolbar=${ui(picker+' .path-picker-toolbar')};
    toolbar.querySelector('input').value=${JSON.stringify(localFont)};
    toolbar.requestSubmit();
  })()`);
  await until(()=>evaluate(`Boolean(${ui(picker+' .path-picker-row[aria-selected=true][data-path='+JSON.stringify(localFont)+']')})`),
    'choose the PDF fixture font');
  await hit('use the licensed replacement font',picker+' button[aria-label="确认"]:not(:disabled)');
  // The placeholder may not fit in the selected font. Wait for an editable field and
  // a completed measurement, then require a valid fit for the actual IME candidate.
  const metrics=dialog+' .pdf-replacement-font-width';
  await until(()=>evaluate(`${ui(editor)}?.disabled===false && ${ui(editor)}.value==='RED TIDE' &&
    ['true','false'].includes(${ui(metrics)}?.dataset.fits) &&
    ${ui(apply)}.disabled===(${ui(metrics)}.dataset.fits==='false')`),'open the licensed native text input',30000).catch(async error=>{
    await shot('pdf-ime-replacement-diagnostic');
    throw new Error(error.message+' '+JSON.stringify(await evaluate('({dialog:'+ui(dialog)+'?.innerText.slice(0,300),file:'+ui(picker)+'?.innerText.slice(0,180),notice:'+ui('#notice')+'?.textContent})')));
  });
  console.log('Initial replacement measurement',await evaluate(ui(metrics)+'.textContent'));
  const cursor=await beforeCursor();
  assert.equal(await nativeText(),originalText);
  await evaluate(`(() => {
    const input=${ui(editor)};
    globalThis.pdfImeEvidence=[];
    for(const type of ['compositionstart','compositionupdate','compositionend','beforeinput','input','keydown']) {
      input.addEventListener(type,event=>pdfImeEvidence.push({type,data:event.data??null,trusted:event.isTrusted,
        composing:event.isComposing??null,inputType:event.inputType??null,key:event.key??null,value:input.value}));
    }
    input.focus();
    input.setSelectionRange(input.value.length,input.value.length);
  })()`);
  let evidence;
  const diagnostics=()=>evaluate(`({focus:document.hasFocus(),editor:document.activeElement?.outerHTML,
    value:${ui(editor)}?.value,events:pdfImeEvidence})`);
  const focusDocument=async()=>{
    await call('Page.bringToFront');
    await systemEvents('/usr/bin/osascript', [
      '-e', 'tell application id "com.apple.systemevents" to set frontmost of (first application process whose unix id is '+desktopPid+') to true',
    ], {timeout:8000});
    await until(()=>evaluate(`document.hasFocus() && document.activeElement===${ui(editor)}`),'focus only the isolated native PDF editor');
  };
  if(!replay && !transactionReplay){
    if(focusDir){
      mkdirSync(focusDir,{recursive:true});
      writeFileSync(join(focusDir,'ready.json'),JSON.stringify({desktopPid,fixture:file,editor:'replacement text'})+'\n');
      if(!manual) await until(()=>existsSync(join(focusDir,'focused')), 'physically focus the isolated PDF editor',120_000);
      await until(()=>evaluate(`document.hasFocus() && document.activeElement===${ui(editor)}`),
        'verify the physically focused PDF input',120_000);
    } else await focusDocument();
  }
  const action=async input=>{
    await input('compose');
    try {
      await until(()=>evaluate(`pdfImeEvidence.some(item=>item.type==='compositionupdate' && item.trusted)
        && ${ui(apply)}?.disabled===true`),'observe actual Pinyin preedit as trusted AppKit input');
    } catch(error) {
      throw new Error(`${error.message}: ${JSON.stringify(await diagnostics())}`,{cause:error});
    }
    assert.equal(await beforeCursor(),cursor);
    assert.equal(await nativeText(),originalText);
    await witnessAst('preedit',originalText);
    await input('cancel');
    try {
      await until(()=>evaluate(`(${Boolean(replay) || transactionReplay} || pdfImeEvidence.some(item=>item.type==='keydown' && item.key==='Escape' && item.trusted && item.composing))
        && pdfImeEvidence.some(item=>item.type==='compositionupdate' && item.trusted && item.data==='')
        && pdfImeEvidence.some(item=>item.type==='input' && item.trusted && item.composing && item.value==='RED TIDE')
        && pdfImeEvidence.some(item=>item.type==='compositionend' && item.data==='')
        && ${ui(editor)}?.value==='RED TIDE'`),'cancel the actual Pinyin composition and preserve original text');
    } catch(error) {
      throw new Error(`${error.message}: ${JSON.stringify(await diagnostics())}`,{cause:error});
    }
    assert.equal(await beforeCursor(),cursor);
    assert.equal(await nativeText(),originalText);
    await witnessAst('cancel',originalText);
    await shot(capture+'-cancel');
    if(!replay && !transactionReplay && savedChecklistSamples && process.env.MOKREW_PDF_MACOS_IME_HELPER){
      const state=await evaluate('({domEvents:pdfImeEvidence,editorValueAfterEscape:'+ui(editor)+
        '.value,editorStillFocusedAfterEscape:document.activeElement==='+ui(editor)+'})');
      assert.equal(state.editorStillFocusedAfterEscape,true);
      mkdirSync(savedChecklistSamples,{recursive:true});
      writeFileSync(join(savedChecklistSamples,'mac-pinyin-worktree-witness.json'),
        JSON.stringify({method:'mac-pinyin',fixtureSha256:sha256(original),...worktreeIdentity(),...state},null,2));
    }
    if(cancelOnly){
      evidence=await evaluate('pdfImeEvidence');
      return;
    }
    await evaluate(`${ui(editor)}.focus(); ${ui(editor)}.select()`);
    await input('compose');
    await until(()=>evaluate(`pdfImeEvidence.filter(item=>item.type==='compositionstart' && item.trusted).length===2
      && ${ui(apply)}.disabled===true`),'start a second native composition without an edit transaction');
    assert.equal(await beforeCursor(),cursor);
    await input('confirm');
    await until(()=>evaluate(`(${transactionReplay} || pdfImeEvidence.some(item=>item.type==='keydown' && item.key===' ' && item.trusted && item.composing))
      && pdfImeEvidence.some(item=>item.type==='input' && item.trusted && item.data==='中文')
      && pdfImeEvidence.some(item=>item.type==='compositionend' && item.data==='中文')
      && ${ui(editor)}?.value==='中文' && ${ui(apply)}?.disabled===false`),'confirm the actual Chinese candidate');
    assert.equal(await beforeCursor(),cursor);
    assert.equal(await nativeText(),originalText);
    evidence=await evaluate('pdfImeEvidence');
    await witnessAst('candidate',originalText);
    await shot(capture+'-confirm');
  };
  let restoredInputSource;
  if(replay || transactionReplay) await action(step=>{
    if(step==='confirm') return call('Input.insertText',{text:'中文'});
    const text=step==='compose' ? replay?.preedit ?? 'zhong wen' : '';
    return call('Input.imeSetComposition',{text,selectionStart:text.length,selectionEnd:text.length});
  });
  else if(manual) {
    let sequence=0;
    await action(async step=>{
      const id=++sequence;
      writeFileSync(join(focusDir,'step.json'),JSON.stringify({id,step,desktopPid})+'\n');
      await until(()=>existsSync(join(focusDir,'done-'+id)), 'complete the actual Pinyin action '+step,120_000);
    });
  } else restoredInputSource=await useMacInput(helper,desktopPid,async (input,originalInput)=>{
    if(process.env.MOKREW_PDF_MACOS_IME_INPUT_MENU==='1' && originalInput==='com.apple.keylayout.ABC'){
      const latin=await chooseInputMenu('ABC');
      const pinyin=await chooseInputMenu('Pinyin');
      console.log('macOS Input menu selected '+latin+' then '+pinyin);
      if(!focusDir) await focusDocument();
    }
    await evaluate(`(() => {
      const control=${ui(editor)};
      control.blur();
      control.focus();
      control.setSelectionRange(control.value.length,control.value.length);
    })()`);
    await new Promise(resolve=>setTimeout(resolve,800));
    await action(input);
  });
  if(cancelOnly){
    await hit('close the unchanged PDF input',dialog+' button[aria-label="关闭"]');
    assert.equal(await beforeCursor(),cursor);
    assert.deepEqual(readFileSync(source),original);
    await reopenSavedOffice(file,canvas);
    assert.equal(await nativeText(),originalText);
    if(savedChecklistSamples){
      mkdirSync(savedChecklistSamples,{recursive:true});
      writeFileSync(join(savedChecklistSamples,'pdf-87-native-ime-cancel-reopened.pdf'),original);
      writeFileSync(join(savedChecklistSamples,'pdf-87-native-ime-cancel-events.json'),
        JSON.stringify({restoredInputSource,cursor,events:evidence,
          ...(replay ? {method:'Chromium composition replay after recorded macOS Pinyin cancellation',nativeWitness:replay.path} : {})},null,2)+'\n');
    }
    passed('PDF-E016');
    return;
  }
  await hit('commit the confirmed composition as one native PDF transaction',apply+':not(:disabled)');
  await until(async()=>await nativeText()===committedText,'render the confirmed Chinese PDF text');
  assert.equal(await beforeCursor(),cursor+1);
  await witnessAst('commit',committedText);
  await witnessHistory(context,witnessAst,originalText,committedText);
  assert.deepEqual(readFileSync(source),original);
  await saveDocument();
  const bytes=readFileSync(source);
  assert.deepEqual(bytes.subarray(0,original.length),original);
  for(const key of ['/ToUnicode','<0001> <4E2D>','<0002> <6587>']) assert.ok(bytes.includes(key));
  await reopenSavedOffice(file,canvas);
  assert.equal(await nativeText(),committedText);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    const method=transactionReplay ? 'chromium-ime-transaction' : 'native-ime';
    writeFileSync(join(savedChecklistSamples,'pdf-87-'+method+'-saved-reopened.pdf'),bytes);
    writeFileSync(join(savedChecklistSamples,'pdf-87-'+method+'-trusted-events.json'),
      JSON.stringify({method,restoredInputSource,cursor,events:evidence},null,2)+'\n');
  }
  await witnessAst('reopen',committedText);
  await shot(capture+'-reopened');
  if (context.inlineIme) await checkInlineComposition(context, helper, source, committedText,witnessAst);
  if(transactionReplay) console.log('Chromium composition confirmation produced one native PDF transaction and reopened successfully');
  else passed('PDF-E015','PDF-E016');
}

async function checkInlineComposition(context, helper, source, previousText,witnessAst) {
  const { activeDocument, call, desktopPid, evaluate, hit, host, reopenSavedOffice, savedChecklistSamples,
    saveDocument, shot, ui, until } = context;
  const inline = '.pdf-stage[data-page="1"] .pdf-inline-text-input';
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const native = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), page: 1,
  })).content.pages[0].textItems.map(run => run.text).join('');
  const press = async (key, code, windowsVirtualKeyCode, modifiers = 0) => {
    const event = { key, code, windowsVirtualKeyCode, modifiers };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...event });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...event });
  };
  const shortProbe=process.env.MOKREW_PDF_IME_CARET_PROBE==='1';
  if(shortProbe){
    // At 54% one 27 pt ideograph of this fixture is 18.86 DIP. Keep both
    // preedits in the visible range so horizontal input scrolling is excluded.
    await context.valueOf('.document-reading-controls:not([hidden]) input[data-zoom]','54');
    await until(()=>evaluate(ui('.pdf-zoom-status')+'?.textContent==="54%"'),'set a measured glyph advance');
  }
  await hit('reenter native editing on the saved test font', 'button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate(`Boolean(${ui('button.document-mode[aria-label="只读"]:not([aria-busy])')}
    && ${ui('.pdf-stage[data-page="1"] [data-pdf-inline-text-target]')})`),'finish opening the native editable view');
  await hit('turn the PDF workbench view clockwise without rotating the document', 'button[aria-label="顺时针旋转视图"]');
  const surface='.pdf-stage[data-page="1"] .pdf-surface';
  await until(()=>evaluate(`${ui(surface)}?.style.transform.includes('90deg')`),'show the rotated view on the same PDF page');
  let evidence;
  if(profile){
    const {record,checkSize}=(await import('./pdf-desktop-workbench.mjs')).profile(context,profile==='compact');
    await checkSize();
    evidence=record;
  }
  await until(() => evaluate(`(() => {
    const target = [...document.querySelectorAll('[data-pdf-inline-text-target]')].find(node => node.textContent.includes('中文'));
    if (!target) return false;
    target.scrollIntoView({ block: 'center' });
    target.focus();
    return document.activeElement === target;
  })()`), 'focus the native embedded-font run on the page');
  await press('F2', 'F2', 113);
  await until(() => evaluate('document.activeElement === ' + ui(inline)), 'open the PDF inline editor for the real input method');
  const projection=await evaluate(`(() => {
    const input=${ui(inline)},rect=input.getBoundingClientRect(),parent=input.closest('.pdf-surface');
    const target=[...parent.querySelectorAll('[data-pdf-inline-text-target]')].find(node=>node.textContent.includes('中文'));
    const source=target.getBoundingClientRect();
    const matrix=new DOMMatrixReadOnly(getComputedStyle(parent).transform);
    return {x:rect.left,y:rect.top,width:rect.width,height:rect.height,source:{x:source.left,y:source.top,
      w:source.width,h:source.height},matrix:[matrix.a,matrix.b,matrix.c,matrix.d]};
  })()`);
  assert.deepEqual(projection.matrix,[0,1,-1,0]);
  assert.ok(projection.width>0 && projection.height>0);
  assert.ok(projection.x<projection.source.x+projection.source.w && projection.x+projection.width>projection.source.x
    && projection.y<projection.source.y+projection.source.h && projection.y+projection.height>projection.source.y,
    'the rotated native input covers the source run '+JSON.stringify(projection));
  const baseline = (await status()).cursor;
  const inputValue = await evaluate(ui(inline) + '.value');
  await evaluate(`(() => {
    const input = ${ui(inline)};
    window.pdfInlineImeEvents = [];
    for (const type of ['compositionupdate', 'compositionend', 'beforeinput','input','keydown']) {
      input.addEventListener(type, event => pdfInlineImeEvents.push({type, key:event.key, text:event.data,
        trusted:event.isTrusted, composing:event.isComposing, value:input.value}));
    }
    const offset = input.value.indexOf('中文') + 2;
    input.setSelectionRange(offset, offset);
  })()`);
  await call('Page.bringToFront');
  const measure=process.env.MOKREW_PDF_MACOS_IME_GEOMETRY==='1';
  const geometry={};
  let screenRect;
  const nativeShot=async phase=>{
    if (!screenRect || !savedChecklistSamples) return;
    await systemEvents('/usr/sbin/screencapture',['-x','-R'+screenRect.join(','),join(savedChecklistSamples,'pdf-ime-native-region-'+phase+'.png')],{timeout:6000});
  };
  await useMacInput(helper, desktopPid, async method => {
    if(measure) {
      if(shortProbe){
        await method('caretLeft');
        await until(()=>evaluate(ui(inline)+'.selectionStart===1'),'place the caret between ideographs');
        await new Promise(resolve=>setTimeout(resolve,220));
      }
      geometry.before=JSON.parse(await method('pdfGeometry'));
      const {window,caret}=geometry.before;
      if(window && caret && process.env.MOKREW_PDF_MACOS_IME_GEOMETRY_CAPTURE==='1') {
        const x=Math.ceil(Math.max(window.x,caret.x-140)),y=Math.ceil(Math.max(window.y,caret.y-155));
        const right=Math.floor(Math.min(window.x+window.width,caret.x+caret.width+345));
        const bottom=Math.floor(Math.min(window.y+window.height,caret.y+240));
        assert.ok(right-x>50 && bottom-y>50,'the caret is inside the isolated native test window');
        screenRect=[x,y,right-x,bottom-y];
        geometry.capture=screenRect;
        await nativeShot('before');
      }
    }
    await method(shortProbe?'shortProbe':'compose');
    await until(() => evaluate('pdfInlineImeEvents.some(event => event.type === "compositionupdate" && event.trusted && event.text)'),
      'observe native Pinyin preedit inside the PDF page');
    await shot('pdf-inline-native-ime-preedit');
    if(measure) {
      geometry.first=JSON.parse(await method('pdfGeometry'));
      await nativeShot('first');
      if(switchComposition){
        // The first Page Down expands the native candidate panel. Advance
        // once more so the witness distinguishes expansion from paging.
        for(const [command,phase] of [['candidateNextPage','expanded'],['candidateNextPage','nextPage'],
          ['candidatePriorPage','priorPage'],['candidatePriorPage','collapsed']]){
          await method(command);
          await new Promise(resolve=>setTimeout(resolve,260));
          geometry[phase]=JSON.parse(await method('pdfGeometry'));
          await nativeShot(phase);
          assert.equal((await status()).cursor,baseline);
          assert.ok(await evaluate('document.activeElement==='+ui(inline)+' && pdfInlineImeEvents.at(-1)?.composing===true'));
          await witnessAst(phase,previousText);
          await evidence(phase,undefined,{geometry:geometry[phase]});
        }
      }
    }
    assert.equal((await status()).cursor, baseline);
    await witnessAst('inline-preedit',previousText);
    await method('cancel');
    await until(() => evaluate(`document.activeElement === ${ui(inline)} && ${ui(inline)}.value === ${JSON.stringify(inputValue)}`),
      'cancel native Pinyin and keep the PDF caret in its input');
    assert.equal(await native(), previousText);
    await witnessAst('inline-cancel',previousText);
    if(measure) {
      const target=shortProbe?0:1;
      if(shortProbe) {
        await method('caretLeft');
        await until(()=>evaluate(ui(inline)+'.selectionStart===0'),'move one ideograph with a trusted arrow');
      } else await evaluate(`${ui(inline)}.setSelectionRange(${target},${target})`);
      await new Promise(resolve=>setTimeout(resolve,220));
      geometry.moved=JSON.parse(await method('pdfGeometry'));
      await nativeShot('moved');
      await method(shortProbe?'shortProbe':'compose');
      if(shortProbe)await new Promise(resolve=>setTimeout(resolve,220));
      geometry.second=JSON.parse(await method('pdfGeometry'));
      await nativeShot('second');
      await method('cancel');
      await evaluate(`(() => {const input=${ui(inline)},offset=input.value.indexOf('中文')+2;input.setSelectionRange(offset,offset);})()`);
    }
    await method('compose');
    if(evidence){
      const arrows=[];
      for (const command of ['candidateDown','candidateUp']){
        await method(command);
        const state=await evaluate(`({value:${ui(inline)}.value,active:document.activeElement===${ui(inline)},
          event:pdfInlineImeEvents.findLast(e=>e.type==="keydown")})`);
        assert.ok(state.active && state.event.trusted && state.event.composing,JSON.stringify(state));
        arrows.push({command,...state});
        assert.equal((await status()).cursor,baseline);
      }
      await evidence('candidate-keys',undefined,{arrows});
      await witnessAst('inline-arrows',previousText);
    }
    await method('confirm');
    await until(() => evaluate(`${ui(inline)}?.value.includes('中文中文')`), 'confirm a new Chinese word at the original page caret');
    await until(() => evaluate('Boolean(document.querySelector(".pdf-inline-page-preview"))'), 'paint the native Chinese glyphs before committing');
    await witnessAst('inline-candidate',previousText);
    await shot('pdf-inline-native-ime-candidate-confirmed');
    if(evidence){
      const draft=await evaluate(ui(inline)+'.value');
      await method('compose');
      await until(()=>evaluate(ui(inline)+'.value!=='+JSON.stringify(draft)),'new composition after the uncommitted candidate');
      await method('cancel');
      await until(()=>evaluate(`document.activeElement===${ui(inline)} && ${ui(inline)}.value===${JSON.stringify(draft)}`),'Escape keeps the draft');
      assert.ok(await evaluate('pdfInlineImeEvents.some(e=>e.trusted && e.composing && e.key==="Escape")'));
      await evidence('cancel-after-draft',undefined,{draft});
      await witnessAst('inline-draft-after-cancel',previousText);
    }
  });
  assert.equal((await status()).cursor, baseline);
  const events = await evaluate('pdfInlineImeEvents');
  await call('Page.bringToFront');
  await evaluate(ui(inline) + '?.focus({preventScroll:true})');
  await press('Enter', 'Enter', 13, 4);
  const changed = previousText.replace('中文', '中文中文');
  await until(async () => (await status()).cursor === baseline + 1 && await native() === changed,
    'commit the entire inline composition as one native change').catch(async error => {
    const state = await evaluate(`({ value:${ui(inline)}?.value, focused:document.activeElement===${ui(inline)},
      issue:document.querySelector('.pdf-inline-text-error:not([hidden])')?.textContent })`);
    throw new Error(error.message + ' ' + JSON.stringify({ state, cursor:(await status()).cursor, native:await native(), changed }), { cause:error });
  });
  await witnessAst('inline-commit',changed);
  await witnessHistory(context,witnessAst,previousText,changed);
  await saveDocument();
  if (savedChecklistSamples) {
    copyFileSync(source, join(savedChecklistSamples, 'pdf-87-native-inline-ime-saved.pdf'));
    writeFileSync(join(savedChecklistSamples, 'pdf-87-native-inline-ime-events.json'), JSON.stringify({ baseline, projection, events,
      ...(measure ? {geometry} : {}) }, null, 2));
  }
  await reopenSavedOffice(file, canvas);
  assert.equal(await native(), changed);
  await witnessAst('inline-reopen',changed);
  await shot('pdf-inline-native-ime-reopened');
  if(switchComposition){
    const tab=name=>'.tab button.title[aria-label='+JSON.stringify(name)+']';
    const {tool}=await import('./check-pdf-core-metrics-desktop.mjs');
    const read=async id=>(await tool(context,'document_read',{id,pdf:{scope:'text',page:1,order:'drawing'}})).content;
    const activate=async(name,id)=>{
      await context.mouseClick(tab(name));
      if(name===peer){
        await new Promise(resolve=>setTimeout(resolve,500));
        const current=await evaluate(`({events:imeSwitchEvents,active:document.querySelector('.tab[data-active=true] .title')?.getAttribute('aria-label'),
          draft:${ui(inline)}?.value,message:document.querySelector('.pdf-inline-text-error:not([hidden])')?.innerText,
          dialog:document.querySelector('dialog[open]')?.innerText})`);
        console.log('ime-switch',JSON.stringify(current));
        await evidence('tab-clicked',undefined,{current});
      }
      await until(async()=>await activeDocument()===id && await evaluate('!!'+ui(canvas)),'switch to '+name);
    };
    const original=await activeDocument();
    await context.toggleMax(false);
    await context.openOffice(peer,canvas);
    const other=await activeDocument();
    const second=await read(other);
    assert.notEqual(original,other);
    const {checkSize}= (await import('./pdf-desktop-workbench.mjs')).profile(context,profile==='compact');
    await checkSize();
    await activate(file,original);
    await hit('enter edited document for native composition','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate(`(() => {
      const node=[...document.querySelectorAll('[data-pdf-inline-text-target]')].find(n=>n.textContent.includes('中文'));
      if(!node) return false;
      node.scrollIntoView({block:'center'});node.focus();
      return document.activeElement===node;
    })()`),'select the current Chinese text');
    await press('F2','F2',113);
    await until(()=>evaluate('document.activeElement==='+ui(inline)),'reenter inline text');
    const initial=await evaluate(ui(inline)+'.value');
    const first=await read(original);
    assert.equal(first.items.map(n=>n.text).join(''),changed);
    await evaluate(`window.imeSwitchEvents=[];for (const kind of ['compositionstart','compositionupdate','compositionend','input']) {
      document.addEventListener(kind,e=>imeSwitchEvents.push({type:e.type,value:e.data,trusted:e.isTrusted,
        tab:document.querySelector('.tab[data-active=true] .title')?.getAttribute('aria-label')}),true);
    }`);
    await evidence('tab-before-composition');
    await useMacInput(helper, desktopPid, async method=>{
      await method('compose');
      await until(()=>evaluate('imeSwitchEvents.some(e=>e.trusted && e.type==="compositionupdate" && e.value)'),'live Pinyin preedit');
      await evidence('tab-composing');
      await activate(peer,other);
      await evidence('tab-peer');
      assert.equal(await evaluate('!!'+ui(inline)),false);
      assert.deepEqual(await read(other),second);
      await activate(file,original);
      await evidence('tab-return');
    });
    const end=await evaluate('({draft:'+ui(inline)+'?.value,events:imeSwitchEvents})');
    assert.ok(end.events.every(n=>n.tab!==peer),JSON.stringify(end));
    assert.ok(end.draft===undefined || end.draft===initial,JSON.stringify(end));
    assert.deepEqual(await read(original),first);
    assert.deepEqual(await read(other),second);
    writeFileSync(join(savedChecklistSamples,'ime-tab-switch.json'),JSON.stringify({initial,end,original,other,
      before:[first,second],after:[await read(original),await read(other)]},null,2));
  }
}

export const checkPdfImeCommitReplay = context => checkPdfImeDesktop({...context,commitReplay:true});
export const checkPdfInlineImeDesktop = context => checkPdfImeDesktop({...context,inlineIme:true});

export async function checkPdfImeCancellationReplay(context) {
  const path=process.env.MOKREW_PDF_PASSED_MAC_CANCEL_WITNESS;
  assert.ok(path,'A recorded real macOS Pinyin cancellation is required');
  const witness=JSON.parse(readFileSync(path,'utf8'));
  const originals=process.env.MOKREW_PDF_MAC_CANCEL_APP;
  const candidate=process.env.MOKREW_PDF_MAC_CANCEL_REPLAY_APP;
  if(witness.method==='mac-pinyin' && !originals && !candidate){
    // Independent worktrees run the locked tree directly. Require the exact
    // executed build, module, fixture and captured native cancellation events.
    assert.deepEqual({tree:witness.tree,module:witness.module},worktreeIdentity());
    assert.equal(readFileSync(join(path,'../exit-status.txt'),'utf8').trim(),'macIme 0');
    assert.equal(readFileSync(join(path,'../build.sha256'),'utf8').trim(),witness.tree);
  }else{
    assert.ok(originals && candidate);
    const modules='Contents/Resources/app/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-embedded-font.js';
    assert.equal(sha256(readFileSync(join(originals,'Contents/_CodeSignature/CodeResources'))),witness.bundleCodeResourcesSha256);
    assert.deepEqual(readFileSync(join(originals,modules)),readFileSync(join(candidate,modules)));
  }
  assert.equal(witness.editorValueAfterEscape,'RED TIDE');
  assert.equal(witness.editorStillFocusedAfterEscape,true);
  assert.ok(witness.domEvents.some(event=>event.key==='Escape' && event.trusted && event.composing));
  assert.ok(witness.domEvents.some(event=>event.type==='input' && event.trusted && event.composing && event.value==='RED TIDE'));
  const preedit=witness.domEvents.findLast(event=>event.type==='compositionupdate' && event.trusted && event.data)?.data;
  assert.ok(preedit && /^[a-z ]+$/u.test(preedit));
  await checkPdfImeDesktop({...context,cancelReplay:{...witness,preedit,path}});
}
