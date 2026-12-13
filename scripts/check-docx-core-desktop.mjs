import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

export const coreFixtures = ['docx-04-multilingual-formatting.docx','docx-32-river-gate-asset-register.docx'];

export async function checkDocxCoreRoundtrip({
  host, workspace, project, openOffice, activeDocument, hit, evaluate, until, call, resize, toggleMax,
  saveDocument, reopenSavedOffice, shot, savedChecklistSamples, passed,
}) {
  const name = coreFixtures[0];
  const path = join(project, name);
  const original = readFileSync(path);
  const direct = open(name, original);
  const block = direct.ast().word.blocks.find(p => p.text?.startsWith('普通文字'));
  const paragraphId = block.id;
  const selector = '.document-body p[data-paragraph=' + JSON.stringify(paragraphId) + ']';
  const node = 'document.querySelector(' + JSON.stringify(selector) + ')';
  const expect = text => until(() => evaluate(node + '?.textContent === ' + JSON.stringify(text)), 'the current DOCX page reflects the committed AST');
  const invoke = async (name, input) => {
    let reply = await host.runtime.dispatch('tool.invoke', { workspace:workspace.id, name, input });
    if (reply.detailResource) reply = JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
    assert.equal(reply.ok, true);
    return JSON.parse(reply.text);
  };
  const revisions = [];
  let id;
  const read = async (saved = false) => {
    const reply = await invoke('document_read', { ...(saved ? {path} : {id}), word:{scope:'paragraph',id:paragraphId} });
    assert.equal(reply.source.kind, saved ? 'saved' : 'session');
    if (!saved) {
      assert.equal(reply.source.id, id);
      assert.equal(reply.source.revision, reply.document.revision);
      revisions.push(reply.document.revision);
    }
    return reply;
  };
  const editMode = () => hit('edit the file-tree copy', 'button.document-mode[aria-label="编辑"]');
  const history = direction => hit(direction, '.office-quick-actions button[aria-label="' + direction + '"]');
  const change = (text,offset) => ({ kind:'word.editTextSelection', paragraphId, startOffset:offset, endOffset:offset, text });
  await resize(1570,1010);
  const register = coreFixtures[1];
  await openOffice(register,'.office-page[data-document-page="1"] p[data-paragraph]');
  const registerId = await activeDocument();
  const queryPage = async (owner,page) => {
    let pending;
    const result = await until(async()=>{
      try {
        const answer = await invoke('document_read',{id:owner,word:{scope:'page',page,limit:100}});
        return answer.content.word;
      } catch (error) {
        pending=error;
        return false;
      }
    },'read a committed page via its AST addresses').catch(error=>{ throw pending ?? error });
    return result;
  };
  const firstPage = await queryPage(registerId,1);
  assert.ok(firstPage.pageCount>100);
  assert.ok(firstPage.paper.width>0 && firstPage.paper.height>0);
  assert.equal(firstPage.paper.unit,'css-px');
  const offscreen = '.office-page[data-document-page="'+firstPage.pageCount+'"]';
  const parked = () => evaluate('document.querySelector('+JSON.stringify(offscreen)+')?.querySelectorAll("p[data-paragraph]").length === 0');
  await until(parked,'last page is parked before reading');
  const distant = await queryPage(registerId,firstPage.pageCount);
  assert.equal(distant.layoutId,firstPage.layoutId);
  assert.ok(distant.items.length>0);
  const registerSource=open(register,readFileSync(join(project,register)));
  const last=registerSource.ast().word.blocks.findLast(b=>b.type==='paragraph' && b.text);
  assert.ok(distant.items.some(item=>item.paragraphId===last.id && item.text===last.text),last.id);
  assert.ok(await parked(),'reading did not unpark the last rendered page');
  registerSource.close();
  if(savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pages-32.json'),JSON.stringify({firstPage,distant},null,2));
  await toggleMax(false);
  await openOffice(name, selector);
  id = await activeDocument();
  await editMode();
  await until(() => evaluate(node + '?.isContentEditable'), 'the original mixed-format paragraph is editable');
  const initial = await read();
  const first = '甲' + block.text;
  const second = '甲乙' + block.text;
  await evaluate('(() => { const p = ' + node + '; p.scrollIntoView({block:"center"});'
    + 'p.closest("[contenteditable=true]").focus({preventScroll:true});'
    + 'const t = document.createTreeWalker(p,NodeFilter.SHOW_TEXT).nextNode(); getSelection().collapse(t,0); })()');
  await call('Input.insertText',{text:'甲'});
  await expect(first);
  const draft = await read();
  const livePage = await queryPage(id,1);
  assert.ok(livePage.items.some(p=>p.paragraphId===paragraphId && p.text===first));
  assert.equal(draft.document.revision, initial.document.revision + 1);
  assert.equal(draft.content.word.text, first);
  for (const selector of [undefined, {scope:'body'}, {scope:'search',query:'甲普通文字'}, {scope:'digest'}]) {
    const now = await invoke('document_read',{id,word:selector});
    assert.deepEqual(now.source,draft.source);
    const view = now.content.word;
    if (!selector) assert.equal(view.blocks.find(block=>block.id===paragraphId).text,first);
    else if (selector.scope==='body') assert.equal(view.items.find(block=>block.id===paragraphId).preview,first);
    else if (selector.scope==='search') {
      assert.equal(view.items[0].paragraphId,paragraphId);
      assert.equal(view.items[0].startOffset,0);
    } else {
      const saved = await invoke('document_read',{path,word:selector});
      assert.notEqual(view.text,saved.content.word.text);
    }
  }
  assert.equal((await read(true)).content.word.text, block.text);
  assert.ok(original.equals(readFileSync(path)));
  direct.apply(change('甲',0));
  const agent = {id, revision:draft.document.revision, command:change('乙',1)};
  await invoke('document_edit',agent);
  await expect(second);
  direct.apply(agent.command);
  const fresh = await read();
  assert.equal(fresh.content.word.text, second);
  assert.equal(fresh.document.revision, draft.document.revision + 1);
  await assert.rejects(invoke('document_edit',agent), /版本/u);
  assert.ok(original.equals(readFileSync(path)));
  await shot('docx-core-04-paper-agent');
  for (const [verb, value] of [['撤销',first],['撤销',block.text],['重做',first],['重做',second]]) {
    await history(verb);
    await expect(value);
    const result = await read();
    assert.equal(result.content.word.text,value);
    assert.equal(result.document.revision,revisions.at(-2)+1);
    assert.equal(verb === '撤销' ? direct.undo() : direct.redo(),true);
    assert.equal(direct.ast().word.blocks.find(p=>p.id===paragraphId).text,value);
  }
  await saveDocument();
  const saved = readFileSync(path);
  const compare = (left, right) => {
    const a = unzipSync(left), b = unzipSync(right);
    assert.deepEqual(Object.keys(a).sort(),Object.keys(b).sort());
    for (const key in a) assert.ok(Buffer.from(a[key]).equals(b[key]), key);
  };
  compare(saved,direct.save());
  assert.equal((await read(true)).content.word.text,second);
  const savedId = id;
  await reopenSavedOffice(name,selector);
  id = await activeDocument();
  assert.notEqual(id,savedId);
  await expect(second);
  await editMode();
  const reopened = await read();
  assert.deepEqual(reopened.content.word.runs,fresh.content.word.runs);
  await invoke('document_edit',{id,revision:reopened.document.revision,command:change('丙',2)});
  await expect('甲乙丙'+block.text);
  await saveDocument();
  direct.apply(change('丙',2));
  compare(readFileSync(path),direct.save());
  await reopenSavedOffice(name,selector);
  await expect('甲乙丙'+block.text);
  await shot('docx-core-04-reopened-twice');
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples,name),readFileSync(path));
    writeFileSync(join(savedChecklistSamples,'revisions.json'),JSON.stringify({name,paragraphId,revisions},null,2));
  }
  direct.close();
  passed('DOCX core 001 006 014 015 033 035 040 241 258');
}
