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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { planWordPaperEdit } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/ui/word-paper-edit.js';
import { wordParagraphSelection as range, wordBoxParagraphId, wordNoteParagraphId, pageStoryParagraphId }
  from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/ui/word-paragraphs.js';

function paper(...texts) {
  const blocks=texts.map((text,index)=>({type:'paragraph',id:String(index),text,runs:[{text}]}));
  const paragraphs={
    wordNodes:new Map(blocks.map(block=>[block.id,block])), wordControlParagraphs:new Map(),
    wordTextBoxParagraphs:new Map(), wordPageStoryParagraphs:new Map(), wordNoteParagraphs:new Map(),
  };
  const state={app:{language:'en'},word:{blocks},paragraphs,storyActive:false,inTable:false,markup:true,overtype:false};
  const edit=(selection,type,text='',target)=>planWordPaperEdit(state,{type,text,range:selection},selection,target);
  return {state,edit,...paragraphs};
}

test('overtype replaces one grapheme, retains the input range and restores the caret in UTF-16 units',()=>{
  const {edit,state}=paper('a👩‍💻b');
  state.overtype=true;
  const before=range('0',1,1);
  const {command,after}=edit(before,'insertText','好');
  assert.deepEqual([command.kind,command.startOffset,command.endOffset],['word.editTextSelection',1,6]);
  assert.deepEqual(before,range('0',1,1));
  assert.deepEqual(after,range('0',2,2));
  assert.equal(state.word.blocks[0].text,'a👩‍💻b');
});

test('editable range exceptions guard the final deletion, target range, insertion and paragraph join',()=>{
  const {edit,state}=paper('aBCD','next');
  state.word.settings={documentProtection:{enforcement:true,edit:'readOnly'}};
  state.word.editableRanges=[{group:'everyone',...range('0',1,4)}];
  for(const [selection,type,text,target] of [
    [range('0',1,1),'deleteContentBackward'],[range('0',0,0),'insertText','x'],
    [range('0',4,4),'deleteContentForward'],[range('0',3,3),'deleteWordBackward','',range('0',0,3)],
  ]) assert.throws(()=>edit(selection,type,text,target),/editable range/u);
  const permitted=edit(range('0',2,2),'deleteContentBackward');
  assert.equal(permitted.command.startOffset,1);
  assert.equal(permitted.command.endOffset,2);
});

test('a paragraph join stays in a single undo transaction and cannot cross a control',()=>{
  const {edit,wordControlParagraphs}=paper('one','two');
  const selection=range('1',0,0);
  const {command,after}=edit(selection,'deleteContentBackward');
  assert.equal(command.kind,'document.batch');
  assert.deepEqual(command.commands.map(c=>c.kind),['word.editTextSelection','word.editTextSelection','word.joinParagraphs']);
  assert.deepEqual(after,range('0',3,3));
  wordControlParagraphs.set('0',{type:'rich-text',contentControlId:'a'});
  // A boundary key with no selection must leave both paragraphs untouched.
  assert.equal(edit(selection,'deleteContentBackward'),undefined);
  assert.equal(edit(range('0',3,3),'deleteContentForward'),undefined);
  // An explicit cross-control selection still reports the rejected edit.
  const span={start:{paragraphId:'0',offset:2},end:{paragraphId:'1',offset:1}};
  for(const type of ['deleteContentBackward','deleteContentForward','insertText'])
    assert.throws(()=>edit(span,type,'x'),/content control/u);
  const change=edit(range('0',1,1),'insertParagraph');
  assert.equal(change.command.kind,'word.updateContentControl');
  assert.equal(change.command.range.text,'\n');
});

test('control boundaries protect both directions and a rich block split has a new caret target',()=>{
  const {state,edit,wordControlParagraphs}=paper('left','bounded','right');
  const control={type:'rich-text',level:'block',contentControlId:'cc',storyOffset:5};
  wordControlParagraphs.set('1',control);
  const before=structuredClone(state.word);
  for (const [id,offset,key] of [['0',4,'Forward'],['1',0,'Backward'],['1',7,'Forward'],['2',0,'Backward']])
    assert.equal(edit(range(id,offset,offset),'deleteContent'+key),undefined);
  assert.deepEqual(state.word,before);
  const {command,after}=edit(range('1',2,4),'insertParagraph');
  assert.equal(command.kind,'word.updateContentControl');
  assert.equal(command.contentControlId,'cc');
  const next=command.range.newParagraphId;
  assert.ok(next&&!state.paragraphs.wordNodes.has(next));
  assert.deepEqual(command.range,{startOffset:7,endOffset:9,newParagraphId:next});
  assert.deepEqual(after,range(next,0,0));
  wordControlParagraphs.set('1',{contentControlId:'cc',type:'plain-text',multiline:false});
  assert.equal(edit(range('1',3,3),'insertParagraph'),undefined);
});

test('split targets retain the logical story and paragraph identity',()=>{
  const selection=range('0',1,1);
  for(const [slot,metadata,kind,next] of [
    ['wordTextBoxParagraphs',{drawingId:'d',index:5},'word.editTextBoxParagraph',wordBoxParagraphId('d',6)],
    ['wordNoteParagraphs',{noteType:'footnote',noteId:'n',paragraph:2},'word.editNoteRange',wordNoteParagraphId('footnote','n',3)],
    ...['header','footer'].map(story=>{
      const target={story,sectionId:'sec',type:'first'};
      return ['wordPageStoryParagraphs',{target,index:3},'word.editPageStory',pageStoryParagraphId(target,4)];
    }),
  ]){
    const state=paper('abc');
    state[slot].set('0',metadata);
    const {command,after}=state.edit(selection,'insertParagraph');
    assert.equal(command.kind,kind);
    assert.equal(command.split,true);
    assert.deepEqual(after,range(next,0,0));
  }
});

test('the revision caret includes only deleted text retained before the new text',()=>{
  const {edit,state}=paper('apple');
  state.word.trackChanges=true;
  const {command,after}=edit(range('0',1,4),'insertText','pin');
  assert.equal(command.kind,'word.setParagraph');
  assert.equal(command.runs.map(run=>run.text).join(''),'apine');
  assert.deepEqual(after,range('0',6,6));
});
