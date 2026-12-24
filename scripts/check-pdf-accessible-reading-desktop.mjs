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
import { execFile,spawn } from 'node:child_process';
import { once } from 'node:events';
import { createInterface } from 'node:readline';
import { promisify } from 'node:util';
import { existsSync,mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas,loadImage } from '@napi-rs/canvas';
import { accessibleFixture,fieldName,savedFieldName,width,height,probes } from './pdf-accessible-reading-fixture.mjs';
import { readingFixture } from './pdf-reading-order-fixture.mjs';

const readingConfidenceFixture = 'pdf-61-accessible-reading-confidence-input.pdf';
export const pdfAccessibleReadingFixtures = [accessibleFixture,readingFixture,[readingFixture,readingConfidenceFixture]];
export const pdfAccessibleReadingIds=['PDF-R064','PDF-R065','PDF-R066','PDF-R067','PDF-V136'];

export async function checkPdfNativeAccessibilityDesktop(context) {
  const {call,desktopPid,evaluate,savedChecklistSamples,shot,ui,until}=context;
  const helper=process.env.MOKREW_PDF_MACOS_AX_HELPER;
  assert.ok(process.platform==='darwin' && helper && savedChecklistSamples);
  const execute=promisify(execFile);
  const os=async(...args)=>(await execute(helper,args,{timeout:5000})).stdout.trim();
  const previous=await os('--frontmost');
  const proof={};
  const observe=async (selector,name,role,expected)=>{
    await evaluate(`(() => {const elem=${ui(selector)};if(!elem.hasAttribute('tabindex'))elem.tabIndex=-1;
      elem.focus({preventScroll:true});})()`);
    const result=await until(async()=>{
      const value=JSON.parse(await os('--focused-accessibility',String(desktopPid)));
      proof[name]=value;
      return value.AXRole===role && Object.values(value).some(value=>value.includes(expected));
    },'expose '+name+' through the native accessibility API').catch(error=>{
      throw new Error(error.message+' '+JSON.stringify(proof),{cause:error});
    });
    assert.ok(result);
  };
  const clipboard=async selector=>{
    const text='940 kg';
    const sink=spawn(helper,['--test-clipboard',text],{stdio:['pipe','pipe','inherit']});
    const done=once(sink,'close');
    const reader=createInterface({input:sink.stdout})[Symbol.asyncIterator]();
    const read=()=>Promise.race([reader.next(),new Promise((_,reject)=>{
      setTimeout(()=>reject(new Error('The accessibility clipboard witness did not respond')),5000).unref();
    })]);
    try {
      assert.equal((await read()).value,'ready clipboard');
      assert.equal(await evaluate(`(() => {const cell=${ui(selector)},range=document.createRange();
        cell.tabIndex=-1;cell.focus({preventScroll:true});range.selectNodeContents(cell);
        getSelection().removeAllRanges();getSelection().addRange(range);return getSelection().toString();})()`),text);
      await os('--navigation-key',String(desktopPid),'8','4');
      await until(async()=>{sink.stdin.write(text+'\n');return (await read()).value==='matched clipboard'},
        'copy the selected tagged table cell through the actual macOS clipboard');
      proof.copied=text;
    } finally {
      sink.stdin.end('stop\n');
      const [exit]=await done;
      assert.equal(exit,0);
    }
  };
  try {
    assert.equal(await os('--activate',String(desktopPid)),String(desktopPid));
    await call('Accessibility.enable');
    await checkPdfAccessibleReadingDesktop({...context,pdfVoiceOver:{
      async paper() {
        const pane='.pdf-accessible-reading[open]';
        await observe(pane+' article h1','heading','AXHeading','Harbor shipment');
        await observe(pane+' .pdf-accessible-fields input[aria-label='+JSON.stringify(savedFieldName)+']','field','AXTextField',savedFieldName);
        await clipboard(pane+' article table td:last-child');
        await shot('pdf-native-accessibility-tagged-working-field-and-copy');
      },
      async workbench() {
        await observe('button[aria-label="辅助阅读"]','tool','AXPopUpButton','辅助阅读');
      },
    }});
  } finally {
    if (previous!=='0' && previous!==String(desktopPid)) await os('--activate',previous).catch(()=>undefined);
    writeFileSync(join(savedChecklistSamples,'pdf-native-accessibility-proof.json'),JSON.stringify(proof,null,2)+'\n');
  }
}

export async function checkPdfVoiceOverDesktop(context) {
  const {savedChecklistSamples,desktopPid,evaluate,until,shot,passed}=context;
  const manualForeground=process.env.MOKREW_VOICEOVER_PAUSE_READY==='1';
  const focusHelper=process.env.MOKREW_PDF_VOICEOVER_FOCUS_HELPER;
  const signalDirectory=process.env.MOKREW_VOICEOVER_SIGNAL_DIR;
  assert.equal(process.platform,'darwin');
  assert.ok(signalDirectory && savedChecklistSamples);
  assert.ok(Number.isSafeInteger(desktopPid));
  mkdirSync(savedChecklistSamples,{recursive:true});
  const script=join(savedChecklistSamples,'read-pdf-voiceover.applescript');
  if (!manualForeground) writeFileSync(script,`use framework "AppKit"
use scripting additions

on focusTestWindow(appPID)
  set testApp to current application's NSRunningApplication's runningApplicationWithProcessIdentifier:appPID
  if testApp is missing value then error "The isolated mokrew test application exited"
  repeat 8 times
    testApp's activateWithOptions:3
    tell application id "com.apple.systemevents"
      set testProcess to first application process whose unix id is appPID
      if name of testProcess is not "Electron" then error "Expected the isolated mokrew test application"
      if exists window 1 of testProcess then
        try
          perform action "AXRaise" of window 1 of testProcess
        end try
      end if
      set frontmost of testProcess to true
    end tell
    delay 0.22
    tell application id "com.apple.systemevents"
      set foregroundApp to first application process whose frontmost is true
      set foregroundPID to unix id of foregroundApp
      if foregroundPID is appPID then return
    end tell
  end repeat
  error "Isolated mokrew did not gain focus. Foreground PID: " & foregroundPID
end focusTestWindow

on run {pidText, stepName, activationMode}
  set appPID to pidText as integer
  with timeout of 15 seconds
    if activationMode is "automatic" then my focusTestWindow(appPID)
    if stepName is "activate" then return "activated"
    tell application id "com.apple.systemevents"
      set foregroundApp to first application process whose unix id is appPID
      if activationMode is "automatic" and frontmost of foregroundApp is false then error "The isolated PDF test lost focus"
      set axSummary to ""
      try
        set axItem to value of attribute "AXFocusedUIElement" of foregroundApp
        set axSummary to role of axItem & " / " & description of axItem
      end try
    end tell
    tell application id "com.apple.VoiceOver"
      tell commander to perform command "move voiceover cursor to keyboard focus"
      delay 0.4
      tell commander to perform command "describe item with keyboard focus"
      delay 0.6
      set said to content of last phrase
      if stepName is "heading" and said does not contain "Harbor shipment" then
        repeat 5 times
          tell commander to perform command "find next heading"
          delay 0.35
          tell commander to perform command "describe item in voiceover cursor"
          delay 0.5
          set said to said & linefeed & (content of last phrase)
          if said contains "Harbor shipment" then exit repeat
        end repeat
      end if
      return said & linefeed & "AX: " & axSummary
    end tell
  end timeout
end run
`);
  const read=promisify(execFile);
  const focus=async pid=>{
    if (focusHelper) {
      const result=await read(focusHelper,['--activate',String(pid)],{timeout:10000});
      assert.equal(result.stdout.trim(),String(pid));
    } else await read('/usr/bin/osascript',[script,String(pid),'activate','automatic'],{timeout:18000});
  };
  const frontend=async()=>Number((await read(focusHelper,['--frontmost'],{timeout:4000})).stdout.trim());
  const phrases={};
  const observe=async (stage,expected)=>{
    mkdirSync(signalDirectory,{recursive:true});
    const ready=join(signalDirectory,stage+'-ready.json');
    const evidence=join(signalDirectory,stage+'-observed.json');
    assert.ok(!existsSync(ready) && !existsSync(evidence),'Use a fresh directory for each VoiceOver run');
    writeFileSync(ready,JSON.stringify({desktopPid,document:accessibleFixture,stage,labels:Object.keys(expected)})+'\n');
    await until(()=>existsSync(evidence),'operator observes actual VoiceOver phrases for the '+stage,300_000);
    const proof=JSON.parse(readFileSync(evidence,'utf8'));
    assert.equal(proof.desktopPid,desktopPid);
    assert.equal(proof.reader,'macOS VoiceOver');
    for(const [key,pattern] of Object.entries(expected)){
      assert.equal(typeof proof.phrases?.[key],'string',key);
      assert.match(proof.phrases[key],pattern);
      phrases[key]=proof.phrases[key];
    }
    await shot('checklist-pdf-voiceover-'+stage);
  };
  const focused=async (selector,key,expected)=>{
    await focus(desktopPid);
    await until(()=>evaluate(`(() => { const focus=document.querySelector(${JSON.stringify(selector)});
      if(!focus) return false; if(!focus.hasAttribute('tabindex') && !focus.matches('input,button')) focus.tabIndex=-1;
      if(document.activeElement===focus) focus.blur();
      focus.focus({preventScroll:true}); return document.activeElement===focus; })()`),'focus the reopened PDF '+key);
    if (focusHelper) assert.equal(await frontend(),desktopPid);
    const {stdout}=await read('/usr/bin/osascript',[script,String(desktopPid),key,focusHelper?'swift':'automatic'],{timeout:18000});
    if (focusHelper) assert.equal(await frontend(),desktopPid);
    phrases[key]=stdout.trim();
    writeFileSync(join(savedChecklistSamples,'voiceover-phrases-in-progress.json'),JSON.stringify(phrases,null,2)+'\n');
    assert.match(phrases[key],expected);
    await shot('checklist-pdf-voiceover-'+key);
  };
  const previous=!manualForeground && focusHelper ? await frontend() : 0;
  const voiceOverRunning=async()=>read('/usr/bin/pgrep',['-x','VoiceOver'],{timeout:4000}).then(()=>true,()=>false);
  const startVoiceOver=!manualForeground && Boolean(focusHelper) && !await voiceOverRunning();
  try {
    if (startVoiceOver) {
      await read('/usr/bin/open',['-a','/System/Library/CoreServices/VoiceOver.app'],{timeout:8000});
      await until(voiceOverRunning,'start the actual macOS VoiceOver process');
    }
    await checkPdfAccessibleReadingDesktop({...context,pdfVoiceOver:{
    async paper() {
      if(manualForeground) {
        await observe('paper',{heading:/Harbor shipment/i,'table-heading':/Recorded mass/i,
          'table-cell':/(?:940|nine hundred (?:and )?forty)\s*(?:kg|kilograms?)/i,field:new RegExp(savedFieldName,'i')});
        return;
      }
      await focused('.pdf-accessible-reading[open] article h1','heading',/Harbor shipment/i);
      await focused('.pdf-accessible-reading[open] article table th:last-child','table-heading',/Recorded mass/i);
      await focused('.pdf-accessible-reading[open] article table td:last-child','table-cell',/940 kg/i);
      await focused('.pdf-accessible-reading[open] .pdf-accessible-fields input[aria-label='+JSON.stringify(savedFieldName)+']','field',new RegExp(savedFieldName,'i'));
    },
    async workbench() {
      if(manualForeground) {
        await observe('workbench',{tool:/辅助阅读/});
        return;
      }
      await focused('button[aria-label="辅助阅读"]','tool',/辅助阅读/);
    },
    }});
  } finally {
    if (startVoiceOver && await voiceOverRunning()) {
      await read('/usr/bin/osascript',['-e','tell application id "com.apple.VoiceOver" to quit'],{timeout:8000});
    }
    if (previous && previous!==desktopPid) await focus(previous).catch(()=>undefined);
  }
  writeFileSync(join(savedChecklistSamples,'voiceover-verification.json'),JSON.stringify({
    reader:'macOS VoiceOver',document:accessibleFixture,desktopPid,method:manualForeground ? 'operator observation' : 'VoiceOver phrase capture',phrases,
  },null,2)+'\n');
  passed('PDF-V120');
}

export async function checkPdfAccessibleReadingDesktop(context) {
  const {openOffice,reopenSavedOffice,saveDocument,project,savedChecklistSamples,evaluate,until,call,ui,hit,valueOf,waitForForm,shot,passed,resize,toggleMax,
    activeDocument,host,pressEnter}=context;
  const paper=page=>`.pdf-stage[data-page="${page}"]:not([hidden]) canvas.pdf-page`;
  const status='.pdf-inferred-reading-status';
  const trigger='button[aria-label="辅助阅读"]';
  const dialog='.pdf-accessible-reading[open]';
  const pageField='.document-reading-controls:not([hidden]) input[type=number]';
  const select=dialog+' select[aria-label="跳到标题或列表"]';
  const source=join(project,accessibleFixture);
  const original=readFileSync(source);

  async function verifyCanvas() {
    await until(()=>evaluate(`(() => {
      const canvas=${ui(paper(1))};
      if(!canvas?.width) return false;
      const cx=canvas.getContext('2d');
      return ${JSON.stringify(probes)}.every(([x,y,rgb])=>{
        const color=cx.getImageData(Math.round(x*canvas.width/${width}),Math.round((${height}-y)*canvas.height/${height}),1,1).data;
        return color[3]===255 && rgb.every((value,index)=>Math.abs(value-color[index])<=9);
      });
    })()`),'paint actual table and form fields on the PDF canvas');
  }
  async function showReading() {
    await hit('open accessible reading sidebar',trigger);
    await until(()=>evaluate(`Boolean(${ui(dialog+' article h1')})`),'the authored heading is mounted');
  }
  async function closeReading() {
    if (await evaluate(`Boolean(${ui(dialog)})`)) await hit('close accessible reading',dialog+' button[aria-label="关闭"]');
    await until(()=>evaluate(`!${ui(dialog)}`),'the accessible reading window closes');
    await until(()=>evaluate(`document.activeElement===${ui(trigger)}`),'restore the original workbench reading control focus');
  }
  async function verifySemantics(label) {
    await showReading();
    const {nodes}=await call('Accessibility.getFullAXTree');
    const readable=nodes.filter(node=>!node.ignored);
    const has=(role,name)=>readable.some(node=>node.role?.value===role && (name===undefined || node.name?.value===name));
    for(const [role,name] of [['heading','Harbor shipment'],['list'],['listitem'],['table'],['row'],['columnheader','Recorded mass'],['cell','940 kg'],['textbox',label]]) {
      assert.ok(has(role,name),`${role} ${name??''}`);
    }
    const semantics=await evaluate(`(() => {
      const panel=${ui(dialog)};
      const list=[...panel.querySelectorAll('ol>li')].map(item=>item.textContent);
      const mass=[...panel.querySelectorAll('td')].find(item=>item.textContent==='940 kg');
      return {list,heading:panel.querySelector('h1').textContent,parentHeading:document.getElementById(mass.headers)?.textContent};
    })()`);
    assert.deepEqual(semantics,{list:['1.Inspect arrival manifest','2.Weigh verified cargo'],heading:'Harbor shipment',parentHeading:'Recorded mass'});
    const choose=async (selector,target)=>{
      const index=await evaluate(`(() => [...${ui(select)}.options].find(option=>option.textContent.includes(${JSON.stringify(selector)})).value)()`);
      await valueOf(select,index);
      await until(()=>evaluate(`document.activeElement?.matches(${JSON.stringify(target)})`),'navigate to '+selector);
    };
    await choose('Harbor shipment',dialog+' article h1');
    await choose('Inspect arrival manifest',dialog+' article ol');
  }
  async function page(number,state) {
    await valueOf(pageField,String(number));
    await until(()=>evaluate(`Boolean(${ui(paper(number))})`),'paint page '+number);
    await until(()=>evaluate(`${ui(status)}?.hidden===false && ${ui(status)}?.dataset.state===${JSON.stringify(state)}`),'show inferred-text availability for page '+number);
  }
  let searchRound=0;
  async function verifyNestedHighlights() {
    const phase=++searchRound;
    const snapshot=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
    const structure=new Map(snapshot.logicalStructure.elements.map(node=>[node.id,node]));
    const listRuns=snapshot.pages[0].textItems.filter(item=>structure.get(item.structureElementId)?.effectiveRole.role==='LBody');
    assert.deepEqual(listRuns.map(({text,structureElementId})=>{
      const item=structure.get(structureElementId);
      const li=structure.get(item.treeParentId);
      const list=structure.get(li.treeParentId);
      return [text,list.effectiveRole.role,li.effectiveRole.role];
    }),[['Inspect arrival manifest','L','LI'],['Weigh verified cargo','L','LI']]);
    const rectangles=[];
    for(const {text} of listRuns) {
      await pressEnter('.document-reading-controls:not([hidden]) input[type=search]',text);
      const bounds=await until(()=>evaluate(`(() => {
        const chosen=window.getSelection();
        if(chosen.toString()!==${JSON.stringify(text)} || !chosen.anchorNode.parentElement.closest('.pdf-text')) return;
        const rect=chosen.getRangeAt(0).getBoundingClientRect();
        return {x:rect.left,y:rect.top,width:rect.width,height:rect.height};
      })()`),'the visible text layer locates '+text);
      rectangles.push(bounds);
    }
    assert.ok(rectangles[0].y<rectangles[1].y,'the authored list paint order is preserved on screen');
    let previous;
    const last=await until(async()=>{
      const frame=await evaluate(`(async()=>{
        await new Promise(resolve=>requestAnimationFrame(resolve));
        const r=getSelection().getRangeAt(0).getBoundingClientRect();
        const ink=document.querySelector('.pdf-active-search');
        if(!ink || !r.width || !r.height)return;
        return {x:r.left,y:r.top,width:r.width,height:r.height};
      })()`);
      const stable=frame && JSON.stringify(frame)===JSON.stringify(previous);
      previous=frame;
      return stable && frame;
    },'wait for the visible result and its final layout');
    const clip={x:Math.ceil(last.x),y:Math.ceil(last.y),width:Math.floor(last.width)-2,height:Math.floor(last.height)-2,scale:1};
    const capture=async state=>{
      const png=await call('Page.captureScreenshot',{format:'png',clip});
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'nested-search-'+phase+'-'+state+'.png'),Buffer.from(png.data,'base64'));
      const file=await loadImage(Buffer.from(png.data,'base64'));
      const canvas=createCanvas(file.width,file.height);
      const paint=canvas.getContext('2d');
      paint.drawImage(file,0,0);
      return paint.getImageData(0,0,canvas.width,canvas.height).data;
    };
    await shot('pdf-nested-search-'+phase+'-active');
    const active=await capture('active');
    await hit('clear the reader highlight','.pdf-find-navigation button[aria-label="清除 PDF 查找"]');
    await until(()=>evaluate('!'+ui('.pdf-active-search')+' && !window.getSelection().toString()'),'clear the persistent match and selected range');
    await shot('pdf-nested-search-'+phase+'-cleared');
    const idle=await capture('cleared');
    let tinted=0;
    for(let i=0;i<active.length;i+=4){
      if (idle[i]>246 && idle[i+1]>246 && idle[i+2]>246
        && [0,1,2].reduce((difference,channel)=>difference+Math.abs(idle[i+channel]-active[i+channel]),0)>40) tinted++;
    }
    console.log('nested matches',JSON.stringify({phase,rectangles,clip,tinted}));
    assert.ok(tinted>100,'actual composed viewport paints the selected nested text highlight');
  }

  await resize(1440,1000);
  await openOffice(accessibleFixture,paper(1));
  await verifyCanvas();
  assert.equal(await evaluate(`${ui(status)}.hidden`),true);
  await verifySemantics(fieldName);
  await shot('checklist-pdf-67-accessible-structure');
  await closeReading();
  await verifyNestedHighlights();
  await page(2,'unavailable');
  await valueOf(pageField,'1');
  await hit('enter PDF editing before changing a real field name','button.document-mode[aria-label="编辑"]');
  await hit('open field commands','.document-ribbon [role=tab][aria-label="填写并签名"]');
  await hit('edit the real field alternate name','.document-ribbon button[aria-label="编辑字段说明"]:not(:disabled)');
  await hit('choose the manifest field','[role=menuitem][aria-label="manifestRef"]');
  await valueOf('.form-popover input[aria-label="字段说明"]',savedFieldName);
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  const saved=readFileSync(source);
  assert.ok(saved.length>original.length);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-67-accessible-field-desktop-reopened.pdf'),saved);
  }
  await reopenSavedOffice(accessibleFixture,paper(1));
  await verifyCanvas();
  await verifySemantics(savedFieldName);
  await context.pdfVoiceOver?.paper();
  await shot('checklist-pdf-67-accessible-structure-reopened');
  await closeReading();
  await context.pdfVoiceOver?.workbench();
  await verifyNestedHighlights();
  await showReading();
  await hit('navigate the accessible reader to the untagged page',dialog+' button[aria-label="下一页"]');
  await until(()=>evaluate(`${ui(dialog+' .pdf-reading-quality:not([hidden])')}?.textContent && !${ui(dialog)}.hasAttribute('aria-busy')`),
    'explain unavailable reading content on the requested second page');
  await closeReading();
  await until(()=>evaluate(`${ui('.pdf-page-status')}?.textContent.startsWith('2 /')`),
    'continue on the physical page reached through the accessible reader');
  await shot('pdf-accessible-dialog-closed-at-reading-page');
  await toggleMax(false);
  await openOffice(readingConfidenceFixture,paper(1));
  await page(2,'available');
  await page(4,'uncertain');
  await shot('checklist-pdf-67-untagged-layout-confidence');
  await toggleMax(false);
  await openOffice(readingFixture,paper(1));
  await hit('open reading of the authored figure alternative',trigger);
  await until(()=>evaluate(`${ui(dialog+' figure')}?.textContent.includes('Vector witness')`),
    'surface the original marked figure description without guessing from the illustration');
  await shot('pdf-accessible-reading-native-figure-description');
  await closeReading();
  passed(...pdfAccessibleReadingIds);
}

export const pdfCorePermissionsFixtures=[accessibleFixture];

export async function checkPdfCorePermissionsDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  resize,savedChecklistSamples,shot,toggleMax,ui,until,valueOf,workspace}) {
  const name='pdf-assistive-reader-181.pdf',path=join(project,name),canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const source=join(project,accessibleFixture),original=readFileSync(source);
  await resize(1500,970);
  await openOffice(accessibleFixture,canvas);
  const originalId=await activeDocument();
  const {revision}=await host.runtime.dispatch('document.status',{id:originalId});
  await host.runtime.dispatch('document.pdfProtect',{id:originalId,workspaceId:workspace.id,revision,path,
    userPassword:'local-test-reader-181',ownerPassword:'local-test-owner-181',permissions:['print'],encryptMetadata:true});
  await toggleMax(false);
  await hit('open a generated assistive-only file in the tree','.file-row[aria-label='+JSON.stringify(name)+']');
  const unlock='.pdf-unlock-dialog[open]';
  const password=unlock+' input[aria-label="打开密码"]';
  await until(()=>evaluate('Boolean('+ui(password)+')'),'request the test reader credential');
  await valueOf(password,'local-test-reader-181');
  await hit('open with the restricted identity',unlock+' button[aria-label="解锁"]:enabled');
  await until(()=>evaluate(`!${ui(unlock)} && Boolean(${ui(canvas)}) && Boolean(${ui('.tab[data-active=true] button[aria-label='+JSON.stringify(name)+']')})`),
    'paint the protected PDF copy');
  const id=await activeDocument();
  assert.notEqual(id,originalId);
  const view=async args=>(await host.runtime.dispatch('document.preview',{id,...args})).content;
  const {policy}=await view({view:'security',policy:true});
  assert.ok(policy.actions.assistive && !policy.actions.copy && !policy.actions.agentRead);
  assert.deepEqual((await view({page:1})).pages[0].textItems,[]);
  await assert.rejects(view({view:'pdf-agent-ast',selector:{scope:'text'}}),/权限/);
  const trigger='button[aria-label="辅助阅读"]';
  const dialog='.pdf-accessible-reading[open]';
  await toggleMax(true);
  await hit('open only the assistive projection',trigger);
  await until(()=>evaluate(`Boolean(${ui(dialog+' article h1')})`),'restricted local accessible reading shows the authored heading');
  const {nodes}=await call('Accessibility.getFullAXTree');
  const checks=[['heading','Harbor shipment'],['columnheader','Recorded mass'],['cell','940 kg'],['textbox',fieldName]];
  for(const [role,text] of checks)
    assert.ok(nodes.some(n=>!n.ignored && n.role?.value===role && n.name?.value===text),role+' '+text);
  const blocked=await evaluate(`(() => {
    const h=${ui(dialog+' article h1')};
    return ['copy','cut','dragstart','contextmenu'].map(type=>!h.dispatchEvent(new Event(type,{bubbles:true,cancelable:true})));
  })()`);
  assert.deepEqual(blocked,[true,true,true,true]);
  await shot('pdf-core-restricted-accessible-reading');
  await hit('close restricted reading',dialog+' button[aria-label="关闭"]');
  await until(()=>evaluate(`!${ui(dialog)} && document.activeElement===${ui(trigger)}`),'return to the reading button');
  assert.deepEqual(readFileSync(source),original);
  if(savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples,name),readFileSync(path));
    writeFileSync(join(savedChecklistSamples,'permissions.json'),JSON.stringify({name,checks,blocked,policy},null,2));
  }
}
