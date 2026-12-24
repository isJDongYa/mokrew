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
import { unzipSync } from 'fflate';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';

export const t417Fixtures = ['docx-16-character-formatting.docx'];
export const agentOriginals = t417Fixtures;
export const agentCopyName = 't417-agent-copy-character-formatting.docx';
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const fileHash = file => digest(readFileSync(file));
const parts = file => Object.fromEntries(Object.entries(unzipSync(readFileSync(file))).map(([name,value])=>[name,digest(value)]));
const ribbon = '.document-ribbon:not([hidden])';
const button = name => ribbon+' button[aria-label="'+name+'"]';
const paragraphId = 'word:para:E0000004';
const shape = ({changedParts,changedNodeIds,structuralChanges,positionChanges}) =>
  ({changedParts,changedNodeIds,structuralChanges,positionChanges});

export async function checkDocxT417(context) {
  const { activeDocument, evaluate, host, mediaFixture, passed, project, reopenSavedOffice, saveDocument, shot, toggleMax, until, workspace } = context;
  const [name] = t417Fixtures;
  const source = join(mediaFixture,'__echoink_document_fixtures__','docx',name);
  const files = [source,join(project,name),join(project,agentCopyName)];
  assert.equal(new Set(files.map(path=>{const {dev,ino}=statSync(path);return dev+'-'+ino})).size,3);
  const original = fileHash(source);
  for (const path of files) assert.equal(fileHash(path),original);

  const invoke = async (name,input) => {
    let reply = await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input});
    if (reply.detailResource) reply = JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
    assert.equal(reply.ok,true,reply.text);
    return JSON.parse(reply.text);
  };
  // Agent reads, including the selection used to construct the command, go through the AST tool.
  const read = async range => {
    const id = await activeDocument();
    const result = await invoke('document_read',{id,word:{scope:'paragraph',id:paragraphId,...range}});
    assert.equal(result.content.kind,'docx.ast-selection');
    assert.equal(result.source.revision,result.document.revision);
    // References are scoped to one document and revision. Compare stable node identities separately.
    const {nodeRef,nextCursor,...paragraph} = result.content.word;
    assert.match(nodeRef,/^[a-f0-9]{64}$/u);
    assert.equal(paragraph.id,paragraphId);
    assert.equal(paragraph.interval,'half-open');
    assert.equal(paragraph.offsetUnit,'utf-16');
    return {revision:result.source.revision,cursor:result.document.cursor,nodeRef,nextCursor,paragraph};
  };
  // Observe the actual renderer request and reply without changing or replaying either.
  const capture = async action => {
    await evaluate(`(()=>{
      const fetch=window.fetch;
      const trace=window.t417Trace={restore(){window.fetch=fetch}};
      window.fetch=async(url,options)=>{
        if(typeof options?.body!=='string'||!options.body.includes('"action":"document.command"'))return fetch(url,options);
        trace.restore();
        trace.args=JSON.parse(options.body).args;
        const reply=await fetch(url,options);
        const body=await reply.clone().json();
        trace.result={ok:reply.ok,error:body.error,change:body.result?.change};
        return reply;
      };
    })()`);
    try {
      await action();
      const {args,result} = await until(()=>evaluate('window.t417Trace.result && ({args:window.t417Trace.args,result:window.t417Trace.result})'),'T417 editor command response');
      assert.equal(result.ok,true,result.error);
      return {command:args.command,revision:args.revision,before:args.beforeSelection,change:result.change};
    } finally {
      await evaluate('window.t417Trace.restore();delete window.t417Trace');
    }
  };

  const run = async (actor,filename) => {
    const { click, fill, history, idle, modal, observe, p, record, select } = await setupWordRibbon(context,filename);
    const id = await activeDocument(), copy = join(project,filename);
    const steps = [], transactions = [];
    const state = async (phase,index) => {
      const current = await until(async()=>{
        const snapshot = await read();
        return snapshot.cursor===index && snapshot;
      },actor+' '+phase+' AST history');
      const {paragraph} = current;
      assert.equal(paragraph.text,'START  alpha gauge omega  END');
      assert.equal(paragraph.startOffset,0);
      assert.equal(paragraph.endOffset,paragraph.length);
      const expected = phase==='reopened' ? 2 : index;
      const {runs,paragraphFormat} = paragraph;
      assert.equal(runs[0].text,expected ? 'START' : 'START  alpha');
      assert.equal(Boolean(runs[0].bold),!expected);
      assert.equal(runs[0].startOffset,0);
      assert.equal(runs[0].endOffset,runs[0].text.length);
      if (expected) {
        assert.equal(runs[1].text,'  alpha');
        assert.equal(runs[1].bold,true);
      }
      assert.equal(paragraphFormat.alignment==='center',expected===2);
      assert.equal(paragraphFormat.spaceAfter===15,expected===2);
      if (phase!=='reopened') assert.equal(fileHash(copy),original);
      await idle();
      const view = await until(()=>evaluate(`(()=>{
        const p=document.querySelector(${JSON.stringify(p)});
        const runs=p?.querySelectorAll('.word-run');
        if(!runs?.length)return false;
        const first=runs[0], style=getComputedStyle(first), layout=getComputedStyle(p);
        if((Number(style.fontWeight)>=600)!==${!expected} || (layout.textAlign==='center')!==${expected===2})return false;
        return {text:p.textContent,weight:style.fontWeight,font:style.fontFamily,size:style.fontSize,align:layout.textAlign,margin:layout.marginBottom};
      })()`),actor+' '+phase+' painted formatting');
      assert.equal(view.text,paragraph.text);
      assert.equal(view.margin,expected===2 ? '20px' : '12px');
      steps.push({phase,cursor:current.cursor,revision:current.revision,paragraph,view});
      await shot('t417-'+actor+'-'+phase);
      return current;
    };
    const apply = async (snapshot,command,clickCommand) => {
      const {revision} = snapshot;
      const tx = actor==='editor' ? await capture(clickCommand) : {
        revision,command,nodeRef:snapshot.nodeRef,
        change:(await invoke('document_edit',{id,revision,command:{...command,nodeRef:snapshot.nodeRef}})).change,
      };
      assert.deepEqual(tx.command,command);
      assert.equal(tx.revision,revision);
      assert.equal(tx.change.origin,actor);
      assert.equal(tx.change.revision,revision+1);
      if (actor==='editor') assert.deepEqual(tx.before,{
        start:{paragraphId,offset:0},end:{paragraphId,offset:5},backward:true,
      });
      assert.deepEqual(tx.change.changedNodeIds,['docx:'+paragraphId]);
      assert.deepEqual(tx.change.changedParts,['word/document.xml']);
      transactions.push({...tx,change:shape(tx.change),origin:tx.change.origin,committed:tx.change.revision});
    };
    await click(ribbon+' [data-office-tab="home"]');
    const base = await state('initial',0);
    const selection = await read({offset:0,limit:5,nodeRef:base.nodeRef});
    assert.equal(selection.nodeRef,base.nodeRef);
    assert.equal(selection.paragraph.nextOffset,5);
    assert.match(selection.nextCursor,/^5\.[a-f0-9]{64}$/u);
    assert.equal(selection.revision,base.revision);
    const {id:target,startOffset,endOffset,text} = selection.paragraph;
    assert.deepEqual([startOffset,endOffset,text],[0,5,'START']);
    assert.equal(await select(p,p,startOffset,endOffset,true),text);
    await shot('t417-'+actor+'-selection');
    await apply(base,{kind:'word.setRunFormat',paragraphId:target,startOffset,endOffset,format:{bold:false}},
      ()=>click(button('加粗')+':enabled'));
    const character = await state('character',1);
    assert.deepEqual(character.paragraph.runs.slice(2),base.paragraph.runs.slice(1));
    assert.deepEqual(character.paragraph.paragraphFormat,base.paragraph.paragraphFormat);

    if (actor==='editor') {
      await click(button('段落设置')+':enabled');
      await fill('alignment','center');
      await fill('spaceAfter','15');
      await shot('t417-editor-paragraph-settings');
      assert.deepEqual(await read(),character);
    }
    await apply(character,{kind:'word.setParagraphFormat',paragraphId:target,
      paragraphFormat:{alignment:'center',spaceAfter:15,spaceAfterLines:null}},()=>click(modal+' button[type=submit]'));
    const paragraph = await state('paragraph',2);
    assert.deepEqual(paragraph.paragraph.runs,character.paragraph.runs);
    await observe(button('重做')+':disabled');
    for (const [phase,label,expected] of [
      ['undo-paragraph','撤销',character],['undo-character','撤销',base],
      ['redo-character','重做',character],['redo-paragraph','重做',paragraph],
    ]) {
      await history(label);
      const actual = await state(phase,expected.cursor);
      assert.deepEqual(actual.paragraph,expected.paragraph);
      if (!expected.cursor) await observe(button('撤销')+':disabled');
    }
    await observe(button('重做')+':disabled');
    await saveDocument();
    assert.notEqual(fileHash(copy),original);
    const savedParts = parts(copy), sourceParts = parts(source);
    assert.deepEqual(Object.keys(savedParts).sort(),Object.keys(sourceParts).sort());
    assert.deepEqual(Object.keys(savedParts).filter(name=>savedParts[name]!==sourceParts[name]),['word/document.xml']);
    await reopenSavedOffice(filename,p);
    const reopened = await state('reopened',0);
    assert.deepEqual(reopened.paragraph,paragraph.paragraph);
    const result = {id,filename,selection,transactions,steps,savedParts};
    record('t417-'+actor,filename,result);
    return result;
  };

  const clipboard = await installMemoryClipboard(context);
  try {
    const human = await run('editor',name);
    await toggleMax(false);
    const agent = await run('agent',agentCopyName);
    assert.notEqual(human.id,agent.id);
    assert.notEqual(agent.selection.nodeRef,human.selection.nodeRef);
    assert.notEqual(agent.selection.nextCursor,human.selection.nextCursor);
    assert.deepEqual(agent.selection.paragraph,human.selection.paragraph);
    const semantics = r => r.transactions.map(({command,change})=>({command,change}));
    assert.deepEqual(semantics(agent),semantics(human));
    assert.deepEqual(agent.steps,human.steps);
    assert.deepEqual(agent.savedParts,human.savedParts);
    assert.equal(fileHash(source),original);
    assert.deepEqual(await clipboard.read(),{});
    passed('DOCX-T-417 identical AST reads, format commands, rendered history and compiled parts via toolbar and agent tools');
  } finally {
    await clipboard.dispose();
  }
}
