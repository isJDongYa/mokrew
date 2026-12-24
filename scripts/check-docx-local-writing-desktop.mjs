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
import { localReviewProvider } from './check-docx-review-assistance-desktop.mjs';
import { assertTestCopy } from './check-docx-t021-desktop.mjs';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const localWritingFixtures = ['docx-01-operations-handbook.docx', 'docx-46-cedar-well-input-clipboard.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const action = label => ribbon + ' button[aria-label="'+label+'"]';
const tab = name => ribbon + ' [data-office-tab="'+name+'"]';
const remote = /AI\s*(?:助手|工具)|AI\s*(助手|排版|伴写|写作|校对|阅读)|帮我写|帮我改|全文润色|续写|仿写|上传全文|请求建议|在线范文|AI writing/iu;

export async function monitorLocalWriting(evaluate) {
    await evaluate(`(()=>{
      const original=window.fetch;
      const trace=window.docxLocalWriting={actions:{},blocked:[],restore(){window.fetch=original}};
      window.fetch=async function(input,options){
        const url=new URL(input instanceof Request?input.url:input,location.href);
        if(url.origin!==location.origin && /^https?:$/.test(url.protocol)){
          trace.blocked.push('external'); throw Error('External writing request');
        }
        if(url.pathname==='/api/action' && typeof options?.body==='string'){
          const {action}=JSON.parse(options.body);
          trace.actions[action]=(trace.actions[action]||0)+1;
          if(/^(model\\.|provider\\.|chat\\.|agent\\.|conversation\\.)/.test(action)){
            trace.blocked.push(action);throw Error('Unexpected writing action');
          }
        }
        return original.call(this,input,options);
      };
    })()`);
}

export async function checkLocalWriting(context) {
  const { activeDocument, call, evaluate, host, passed, project, reopenSavedOffice, saveDocument, shot, toggleMax, until, workspace } = context;
  const [name,other] = localWritingFixtures;
  const copy = assertTestCopy(project,name), second = assertTestCopy(project,other);
  const mock = await localReviewProvider(host);
  const surfaces = {}, records = [];
  try {
    const { click, clickGlyph, exit, idle, line, name:opened, observe, p, press, record, roundtrip, scenario, select, status, word } =
      await setupWordRibbon(context,name);
    assert.equal(opened,name);
    const original = await word(), before = await status();
    const id = await activeDocument();
    const entry = host.runtime.store.read().documents.find(doc => doc.id===id);
    const scope = { workspace:entry.workspaceId ?? workspace.id, ...(entry.homeWorkspaceId?{homeWorkspace:entry.homeWorkspaceId}:{}),
      ...(entry.sessionId?{session:entry.sessionId}:{}) };
    const invoke = (name,input)=> host.runtime.dispatch('tool.invoke',{...scope,name,input});
    const paragraph = original.blocks[4];
    const read = async () => {
      let response=await invoke('document_read',{id,word:{scope:'paragraph',id:paragraph.id}});
      if(response.detailResource) response=JSON.parse(host.runtime.resources.bytes(response.detailResource).toString());
      assert.equal(response.ok,true);
      const current=JSON.parse(response.text);
      assert.equal(current.document.id,id);
      assert.equal(current.document.revision,(await status()).revision);
      assert.equal(current.content.word.text,paragraph.text);
      records.push({revision:current.document.revision,style:current.content.word.styleId,paragraph:current.content.word.id});
      return current;
    };
    await monitorLocalWriting(evaluate);
    const inspect = async surface => {
      await idle();
      const labels = await evaluate(`Array.from(new Set(Array.from(document.querySelectorAll(
        '.document-pane button,.document-pane [data-office-command],.overlay-layer button,.overlay-layer [role^="menuitem"],.word-selection-toolbar [aria-label],dialog[open] button'
      ),e=>e.getAttribute('aria-label')||e.dataset.officeCommand||e.title||e.innerText).filter(Boolean)))`);
      assert.ok(labels.length>12,surface);
      assert.deepEqual(labels.filter(label=>remote.test(label)),[],surface);
      surfaces[surface]=labels;
    };
    await click(tab('home'));
    await clickGlyph(p,2);
    await inspect('caret');
    const bridge=await evaluate('Object.keys(window.mokrew || {}).sort()');
    assert.deepEqual(bridge.filter(key=>/writeWithAI|generateText|smartRewrite|modelReview/i.test(key)),[]);
    for (const label of ['字体设置','段落设置']) {
      await click(action(label));
      await observe('dialog.word-settings[open]');
      await inspect(label);
      await exit('dialog.word-settings[open]');
      await until(()=>evaluate('!document.querySelector("dialog.word-settings")'),'settings close event');
      await idle();
    }
    assert.equal((await status()).revision,before.revision);
    await clickGlyph(p,2);
    const text=await select(p,p,0,6,true);
    assert.equal(text,paragraph.text.slice(0,6));
    assert.equal(await evaluate('getSelection().direction'),'backward');
    await inspect('selection');
    const point = await evaluate(`(()=>{const box=getSelection().getRangeAt(0).getBoundingClientRect();
      return {x:box.left+box.width/2,y:box.top+box.height/2}})()`);
    for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',
      {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    const copyItem = '.menu [role=menuitem][aria-label="复制"]';
    await observe(copyItem);
    await inspect('context');
    await shot('local-writing-context');
    await exit(copyItem);
    const title=line('E0000000');
    const heading=await select(title,title,2,9,true);
    assert.equal(heading,'观测站运行手册');
    await click(action('查找替换选项'));
    const finder='.menu [role=menuitem][aria-label="查找"]';
    await observe(finder);
    const menu=await evaluate(`Array.from(document.querySelectorAll('.menu [role=menuitem]'),b=>[b.ariaLabel,b.querySelector('kbd')?.textContent])`);
    const mac=process.platform==='darwin';
    assert.deepEqual(menu,[['查找',mac?'⌘F':'Ctrl+F'],['替换',mac?'⌃H':'Ctrl+H'],['定位',mac?'⌘G':'Ctrl+G']]);
    await click(finder);
    const find='dialog.word-advanced-find[open]';
    const query=find+' [aria-label="查找内容"]';
    await observe(query);
    assert.equal(await evaluate('document.querySelector('+JSON.stringify(query)+').value'),heading);
    const count=await until(()=>evaluate('Number(document.querySelector("[data-word-find-count]")?.dataset.wordFindCount)'),'count title matches');
    for (const label of ['下一处匹配','上一处匹配']) {
      await click(find+' button[aria-label="'+label+'"]');
      await observe(find+' .word-find-hit[aria-selected=true]');
    }
    await shot('local-writing-find-title');
    await exit(find);
    await until(()=>evaluate('!CSS.highlights.has("echo-word-find")&&!CSS.highlights.has("echo-word-find-all") && !document.querySelector(".word-find-hit")'),'clear title hits');
    const initial=await read();
    await select(p,p,0,6,true);
    await click(ribbon+' [data-word-style-tile="Heading1"]');
    const styled=w=>w.blocks[4].styleId==='Heading1' && w.blocks[4].outlineLevel===0;
    await until(async()=>styled(await word()),'local heading style');
    const after=await read();
    assert.ok(after.document.revision>initial.document.revision);
    assert.equal(copy.check(),copy.hash);
    const stale={id,revision:initial.document.revision,command:{kind:'word.setRunFormat',paragraphId:paragraph.id,
      startOffset:0,endOffset:6,format:{italic:true}}};
    await assert.rejects(invoke('document_edit',stale),/读取当前文档版本|文档版本已更改/u);
    assert.equal((await status()).revision,after.document.revision);
    await roundtrip(w=>w.blocks[4].styleId===paragraph.styleId,styled);
    await clickGlyph(p,2);
    await click(action('查找'));
    await observe(find);
    await inspect('find');
    await click(query);
    await call('Input.dispatchKeyEvent',{type:'keyDown',key:'a',code:'KeyA',modifiers:4,commands:['selectAll']});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',modifiers:4});
    await call('Input.insertText',{text:'设备交接'});
    assert.equal(await evaluate('document.querySelector('+JSON.stringify(query)+').value'),'设备交接');
    await observe(find+' button[aria-label="下一处匹配"]:enabled');
    await click(find+' button[aria-label="下一处匹配"]');
    records.push(await evaluate('({focused:document.activeElement.tagName,classes:document.activeElement.className,selected:getSelection().toString()})'));
    await shot('local-writing-find');
    await exit(find);
    await until(()=>evaluate('!CSS.highlights.has("echo-word-find")&&!CSS.highlights.has("echo-word-find-all")'),'close clears the transient highlights');
    await clickGlyph(p,2);
    await click(tab('review'));
    await inspect('review');
    await click(action('修订'));
    await until(async()=>!!(await word()).trackChanges,'tracking on');
    await roundtrip(w=>!w.trackChanges,w=>!!w.trackChanges);
    const edit={...stale,revision:(await read()).document.revision};
    const change=await invoke('document_edit',edit);
    assert.equal(change.ok,true);
    const combined=w=>styled(w) && w.trackChanges && w.blocks[4].runs[0].italic;
    await until(async()=>combined(await word()),'Agent formatting after local style');
    const latest=await read();
    assert.ok(latest.content.word.runs[0].italic);
    // The tool commits before the editor receives the external revision.
    // Exercise Undo from the revision actually displayed on the paper.
    const paperItalic=()=>evaluate(`(()=>{
      const node=document.querySelector(${JSON.stringify(p)});
      if(!node)return false;
      const text=document.createTreeWalker(node,NodeFilter.SHOW_TEXT);
      while(text.nextNode()){
        if(text.currentNode.data.includes(${JSON.stringify(paragraph.text[0])})
          && getComputedStyle(text.currentNode.parentElement).fontStyle==='italic')return true;
      }
      return false;
    })()`);
    await until(paperItalic,'Agent italics painted on the paper');
    await roundtrip(w=>styled(w) && !w.blocks[4].runs[0].italic,combined);
    await until(paperItalic,'redo displays Agent italics');
    await shot('local-writing-ast');
    await saveDocument();
    await reopenSavedOffice(name,p);
    assert.ok(combined(await word()));
    await until(paperItalic,'cold open displays Agent italics');
    assert.notEqual(copy.check(),copy.hash);
    await shot('local-writing-reopened');
    await toggleMax(false);
    await scenario(other);
    const q=line('00004602');
    await clickGlyph(q,2);
    await select(q,q,0,4,true);
    await inspect('other selection');
    await press('Escape','Escape',27);
    assert.equal(second.check(),second.hash);
    const monitor=await evaluate('({actions:window.docxLocalWriting.actions,blocked:window.docxLocalWriting.blocked})');
    assert.ok(monitor.actions['document.save'] && monitor.actions['document.command']);
    assert.deepEqual(monitor.blocked,[]);
    assert.deepEqual(mock.requests,[]);
    record('local-writing',name,{original:copy.hash,compiled:copy.check(),baseline:before.revision,
      second:second.hash,surfaces,monitor,providerRequests:mock.requests,records,bridge,menu,count,heading});
    passed('DOCX-local-writing D008/D071 ordinary styles, find, track changes and shared authorized AST, no provider calls');
  } finally {
    mock.close();
    await evaluate('window.docxLocalWriting?.restore();delete window.docxLocalWriting');
  }
}
