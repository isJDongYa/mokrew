import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { execFile,spawn } from 'node:child_process';
import { once } from 'node:events';
import { copyFileSync,existsSync,mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createInterface } from 'node:readline';
import { promisify } from 'node:util';

const file='pdf-87-native-replacement-font.pdf';
const font='HarborFixtureEditable.ttf';
const dialog='.pdf-embedded-font[open]';
const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
const editor=dialog+' textarea';
const apply=dialog+' button[aria-label="应用替换字体"]';
const ribbon='.document-ribbon:not([hidden])';
const picker='.path-picker[open]';
export const pdfImeFixtures=[file];
const sha256=bytes=>createHash('sha256').update(bytes).digest('hex');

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
      const reply=await wait(prefix);
      messages.splice(messages.indexOf(prefix+reply),1);
      return reply.trim();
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
  await resize(1440,950);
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
  await until(()=>evaluate(`Boolean(${ui(apply+':not(:disabled)')})`),'open the licensed native text input');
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
    await shot(capture+'-cancel');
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
  await shot(capture+'-reopened');
  if(transactionReplay) console.log('Chromium composition confirmation produced one native PDF transaction and reopened successfully');
  else passed('PDF-E015','PDF-E016');
}

export const checkPdfImeCommitReplay = context => checkPdfImeDesktop({...context,commitReplay:true});

export async function checkPdfImeCancellationReplay(context) {
  const path=process.env.MOKREW_PDF_PASSED_MAC_CANCEL_WITNESS;
  assert.ok(path,'A recorded real macOS Pinyin cancellation is required');
  const witness=JSON.parse(readFileSync(path,'utf8'));
  const originals=process.env.MOKREW_PDF_MAC_CANCEL_APP;
  const candidate=process.env.MOKREW_PDF_MAC_CANCEL_REPLAY_APP;
  assert.ok(originals && candidate);
  const modules='Contents/Resources/app/node_modules/@mokrew/growth.web/dist/ui/pdf-embedded-font.js';
  assert.equal(sha256(readFileSync(join(originals,'Contents/_CodeSignature/CodeResources'))),witness.bundleCodeResourcesSha256);
  assert.deepEqual(readFileSync(join(originals,modules)),readFileSync(join(candidate,modules)));
  assert.equal(witness.editorValueAfterEscape,'RED TIDE');
  assert.equal(witness.editorStillFocusedAfterEscape,true);
  assert.ok(witness.domEvents.some(event=>event.key==='Escape' && event.trusted && event.composing));
  assert.ok(witness.domEvents.some(event=>event.type==='input' && event.trusted && event.composing && event.value==='RED TIDE'));
  const preedit=witness.domEvents.findLast(event=>event.type==='compositionupdate' && event.trusted && event.data)?.data;
  assert.ok(preedit && /^[a-z ]+$/u.test(preedit));
  await checkPdfImeDesktop({...context,cancelReplay:{...witness,preedit,path}});
}
