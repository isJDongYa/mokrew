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
import { readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t414Fixtures = ['docx-16-character-formatting.docx','docx-54-editable-ranges.docx'];
const digest = input => createHash('sha256').update(input).digest('hex');
const hash = path => digest(readFileSync(path));
const ribbon = '.document-ribbon:not([hidden])';
const action = label => ribbon+' button[aria-label="'+label+'"]';
const tab = name => ribbon+' [data-office-tab="'+name+'"]';
const search = '.office-command-search';
const popup = '.form-popover';
const reading = '.document-reading-controls:not([hidden])';
const openDialogs = 'dialog.word-settings[open],.form-popover';
const shortcut = process.platform==='darwin'?4:2;

export async function checkDocxT414(context) {
  const { evaluate, mediaFixture, passed, project, reopenSavedOffice, saveDocument, shot, toggleMax, ui, until } = context;
  const [mixedName,lockedName] = t414Fixtures;
  const sources = t414Fixtures.map(name=>join(mediaFixture,'__echoink_document_fixtures__','docx',name));
  const originals = sources.map(hash);
  for (const [i,name] of t414Fixtures.entries()) {
    const file = join(project,name), a = statSync(sources[i]), b = statSync(file);
    assert.ok(a.ino!==b.ino || a.dev!==b.dev);
    assert.equal(hash(file),originals[i]);
  }
  const clipboard = await installMemoryClipboard(context);
  try {
    const { click, clickGlyph, exit, history, idle, line, modal, observe, press, read, record, scenario, select, status, typing, word } =
      await setupWordRibbon(context,mixedName);
    const snapshots = [], controls = [];
    const exists = selector => evaluate('Boolean('+ui(selector)+')');
    const absent = selector => until(async()=>!await exists(selector),'dismiss '+selector);
    const snapshot = async () => {
      const {mode,revision,cursor,dirty,path} = await status();
      const {blocks,editableRanges,settings} = await word();
      return {mode,revision,cursor,dirty,hash:hash(path),ast:digest(JSON.stringify([blocks,editableRanges,settings]))};
    };
    const stable = async (phase,before,selection,settle=true) => {
      if (settle) await idle();
      assert.deepEqual(await snapshot(),before,phase+' must not change AST, history or file');
      assert.equal(await exists(openDialogs),false);
      snapshots.push({phase,selection,...before});
    };
    const shortcutCheck = async (phase,selection) => {
      const before = await snapshot();
      for (const key of ['b','i','u']) {
        if (phase==='16-reader') {
          assert.ok(await evaluate('!document.querySelector(".document-body").isContentEditable && Boolean(getSelection().anchorNode?.parentElement?.closest(".document-body"))'));
        } else assert.equal(await evaluate('document.activeElement.classList.contains("document-body")'),true);
        await press(key,'Key'+key.toUpperCase(),key.toUpperCase().charCodeAt(0),shortcut);
        await stable(phase+'-'+key,before,selection,key==='u');
      }
    };
    const details = async (phase,selector) => {
      const data = await evaluate(`(()=>{
        const button=${ui(selector)};
        return {disabled:button.disabled,label:button.ariaLabel,text:button.innerText,
          description:button.getAttribute('aria-description'),hint:button.dataset.hint,title:button.title};
      })()`);
      controls.push({phase,...data});
      return data;
    };
    const lookup = async (phase,label,blocked) => {
      await click(action('查找命令'));
      await observe(search+' input:focus');
      await typing(label);
      const result = search+' button[aria-label="'+label+'"]';
      await observe(result+(blocked?':disabled':':enabled'));
      const data = await details(phase+'-search',result);
      await press('ArrowDown','ArrowDown',40);
      const selected = await read(search+' input','getAttribute("aria-activedescendant")');
      if (blocked) {
        assert.equal(selected,null);
        await shot('t414-'+phase+'-search');
        await press('Enter','Enter',13);
        await idle();
        assert.ok(await exists(result+':disabled'));
        assert.equal(await exists(openDialogs),false);
        await click(result);
        assert.equal(await exists(openDialogs),false);
        await exit(search);
      } else {
        assert.ok(selected);
        await press('Enter','Enter',13);
        await absent(search);
      }
      return data;
    };
    const mixed = line('E0000004');
    await click(tab('home'));
    const mixedState = await snapshot();
    const mixedText = await select(mixed,mixed,0,21,true);
    assert.equal(mixedText,'START  alpha gauge om');
    await observe(action('加粗')+'[aria-pressed="mixed"]');
    await observe(action('斜体')+'[aria-pressed="mixed"]');
    await observe(action('字体设置')+':enabled');
    await shot('t414-16-mixed');
    await lookup('16-mixed','字体设置',false);
    await observe(modal+'[aria-label="字体设置"]');
    const fields = {};
    for (const key of ['face','asciiFont','fontSize']) fields[key]=await read(modal+' [name="'+key+'"]','value');
    assert.deepEqual(fields,{face:'',asciiFont:'',fontSize:''});
    await shot('t414-16-font-settings');
    await exit(modal);
    await stable('16-mixed-cancel',mixedState,mixedText);
    await click('button.document-mode[aria-label="只读"]');
    await observe(reading);
    await absent(ribbon);
    assert.equal(await exists(search),false);
    await clickGlyph(mixed,2);
    const readSelection = await select(mixed,mixed,0,21,true);
    assert.equal(readSelection,mixedText);
    await shortcutCheck('16-reader',readSelection);
    assert.equal(await exists(ribbon),false);
    assert.equal(await exists(search),false);
    await shot('t414-16-reader');
    assert.equal(hash(join(project,mixedName)),originals[0]);
    record('t414-16',mixedName,{mixedText,fields,snapshots:snapshots.filter(item=>item.phase.startsWith('16-'))});

    await toggleMax(false);
    await scenario(lockedName);
    const p = line('E0000006'), next = line('E0000007');
    const entry = doc => doc.blocks.find(item=>item.id==='word:para:E0000006');
    const initial = await word(), text = entry(initial).text;
    const start = text.indexOf('Flow'), end = text.indexOf('. Locked');
    assert.equal(text.slice(start,end),'Flow setting');
    assert.equal(initial.editableRanges.length,0);
    assert.ok(!initial.settings.documentProtection?.enforcement);
    const protectedDoc = doc => doc.settings.documentProtection?.enforcement===true;
    const checkHistory = async (cursor,ranges,locked) => {
      await until(async()=>{
        const doc = await word();
        return (await status()).cursor===cursor && doc.editableRanges.length===ranges && protectedDoc(doc)===locked;
      },'protection history '+[cursor,ranges,locked]);
      await idle();
      const data = await snapshot();
      assert.equal(data.hash,originals[1]);
      assert.equal(entry(await word()).text,text);
      snapshots.push({phase:'history',ranges,locked,...data});
    };
    const protect = async (phase,cursor,ranges) => {
      await click(action('设置保护')+':enabled');
      await observe(popup+' select');
      await evaluate('Promise.allSettled(document.querySelector(".form-popover").getAnimations().map(a=>a.finished))');
      assert.equal(await read(popup+' select','value'),'readOnly');
      await shot('t414-'+phase+'-protect');
      await click(popup+' button[type=submit]');
      await absent('.backdrop');
      await checkHistory(cursor,ranges,true);
      await observe(action('停止保护')+':enabled');
      const before = await snapshot();
      for (const label of ['设置保护','允许编辑选区','移除编辑区间']) {
        await observe(action(label)+':disabled');
        await details(phase,action(label));
      }
      await lookup(phase+'-protection','设置保护',true);
      await stable(phase+'-protected',before);
      record('t414-controls',null,controls);
    };
    const blocked = async (phase,from,to,target=p) => {
      const before = await snapshot();
      const selection = await select(p,target,from,to,true);
      assert.ok(selection.length);
      if (target===p) assert.equal(selection,text.slice(from,to));
      await observe(action('复制')+':enabled');
      assert.equal(await exists('.word-selection-toolbar'),false);
      for (const label of ['加粗','字体设置','段落设置']) {
        await observe(action(label)+':disabled');
        await details(phase,action(label));
      }
      await shortcutCheck(phase,selection);
      await shot('t414-'+phase);
      await click(action('字体设置')+':disabled');
      await stable(phase+'-launcher',before,selection);
      await lookup(phase+'-font','字体设置',true);
      if (phase==='54-full' || phase==='54-prefix') await lookup(phase+'-bold','加粗',true);
      await stable(phase+'-search',before,selection);
      record('t414-controls',null,controls);
    };

    // The source starts unprotected. Set a whole-document lock first, then undo it
    // and grant one exception on the copy through the same visible review controls.
    await clickGlyph(p,start);
    await click(tab('review'));
    await protect('54-full',1,0);
    await click(tab('home'));
    await blocked('54-full',start,end);
    await history('撤销'); await checkHistory(0,0,false);
    await history('重做'); await checkHistory(1,0,true);
    await history('撤销'); await checkHistory(0,0,false);
    await select(p,p,start,end,true);
    await click(tab('review'));
    await click(action('允许编辑选区')+':enabled');
    await checkHistory(1,1,false);
    await protect('54-range',2,1);
    await history('撤销'); await checkHistory(1,1,false);
    await history('撤销'); await checkHistory(0,0,false);
    await history('重做'); await checkHistory(1,1,false);
    await history('重做'); await checkHistory(2,1,true);
    await click(tab('home'));
    await blocked('54-locked',0,9);
    await blocked('54-prefix',start-2,start+4);
    await blocked('54-suffix',end-3,end+4);
    await blocked('54-cross',start+1,5,next);
    const selected = await select(p,p,start,end,true);
    await observe(action('加粗')+':enabled');
    await observe(action('字体设置')+':enabled');
    await observe(action('段落设置')+':disabled');
    const before = await snapshot();
    await lookup('54-editable','字体设置',false);
    await observe(modal+'[aria-label="字体设置"]');
    await shot('t414-54-editable');
    await exit(modal);
    await stable('54-editable-cancel',before,selected);
    await select(p,p,start,end,true);
    await press('b','KeyB',66,shortcut);
    const boldText = doc => entry(doc).runs.filter(run=>run.bold).map(run=>run.text).join('');
    await checkHistory(3,1,true);
    assert.equal(boldText(await word()),selected);
    await shot('t414-54-editable-bold');
    await history('撤销'); await checkHistory(2,1,true);
    assert.equal(boldText(await word()),'');
    await history('重做'); await checkHistory(3,1,true);
    assert.equal(boldText(await word()),selected);
    await saveDocument();
    await reopenSavedOffice(lockedName,p);
    const saved = await word(), range = saved.editableRanges[0];
    assert.deepEqual([range.start.offset,range.end.offset],[start,end]);
    assert.equal(saved.settings.documentProtection.edit,'readOnly');
    assert.ok(protectedDoc(saved));
    assert.equal(entry(saved).text,text);
    assert.equal(boldText(saved),selected);
    await shot('t414-54-reopen');
    record('t414-54',lockedName,{snapshots,controls,range,paragraph:entry(saved)});

    assert.deepEqual(await clipboard.read(),{});
    assert.deepEqual(sources.map(hash),originals);
    for (const info of controls.filter(item=>item.disabled)) {
      assert.match(info.description??'',/保护|只读/u,JSON.stringify(info));
      assert.match(info.phase.endsWith('-search') ? info.text : info.hint,/保护|只读/u);
    }
    passed('DOCX-T-414 protected ranges, mixed fonts, read-only mode, disabled command search and keyboard routes');
  } finally {
    await clipboard.dispose();
  }
}
