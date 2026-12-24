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
import { optionalField } from '@mokrew/contracts/field-values';
import type { WordDocumentEditCommand, WordSessionSnapshot } from '../wordTypes.js';
import { graphemeBoundary } from '../ast/textPositions.js';
import { findParagraph } from '../ast/documentTree.js';

import type { WordRun } from '../parser/model.js';
type Note = WordSessionSnapshot['word']['footnotes'][number];
type NoteType = 'footnote' | 'endnote';

export function applyDocxNoteCommand(ast: WordSessionSnapshot, command: WordDocumentEditCommand) {
  if (command.kind!=='word.insertNote' && command.kind!=='word.updateNote' && command.kind!=='word.deleteNote') return;
  const type = command.noteType;
  if (type !== 'footnote' && type !== 'endnote') throw new TypeError('DOCX note type is invalid');
  const collection = type==='footnote' ? 'footnotes' : 'endnotes';
  const notes = ast.word[collection];
  const inserting = command.kind === 'word.insertNote';
  const deleting = command.kind === 'word.deleteNote';
  const before = inserting ? undefined : notes.find(note => note.id === command.noteId);
  if (!inserting && !before) throw new Error(`DOCX ${type} was not found: ${command.noteId}`);
  const paragraphId = inserting ? command.paragraphId : before?.paragraphId;
  const paragraph = paragraphId === undefined ? undefined : findParagraph(ast.word.blocks, paragraphId)?.paragraph;
  if (!paragraph && (inserting || deleting)) throw new Error('DOCX note requires a reference in the document body');
  const previousReference = (run: WordRun) => run.noteReference?.noteType === type && !inserting && run.noteReference.noteId === command.noteId;
  const markerIndex = paragraph?.runs.findIndex(previousReference) ?? -1;
  if (deleting && markerIndex < 0) throw new Error('DOCX note reference could not be found in its paragraph');
  if (command.kind === 'word.updateNote' && command.moveTo !== undefined) {
    const {paragraphId:targetId,offset} = command.moveTo ?? {};
    const target = typeof targetId === 'string' && findParagraph(ast.word.blocks,targetId)?.paragraph;
    if (!before || !paragraph || markerIndex < 0 || command.text !== undefined || !target || target.parentContentControlId
      || paragraph.parentContentControlId || !Number.isSafeInteger(offset) || offset<0 || offset>target.text.length
      || !graphemeBoundary(target.text,offset)) throw new Error('Invalid DOCX note destination');
    let position = 0;
    for (const run of target.runs) {
      const end = position + run.text.length;
      if (run.noteReference && position < offset && offset < end)
        throw new Error('Invalid DOCX note destination inside a note mark');
      position = end;
    }
    const origin = paragraph.runs.slice(0,markerIndex).reduce((n,r)=>n+r.text.length,0);
    // The requested coordinate belongs to the pre-move paragraph. Native
    // compilation removes a visible custom mark before inserting its run.
    const width = paragraph.runs[markerIndex]?.text.length ?? 0;
    const destination = targetId === paragraphId && offset > origin ? offset - width : offset;
    const nodeId = 'docx:'+type+':'+before.id;
    return Object.freeze({ast,changed:true,writeCommand:Object.freeze({...command,...optionalField('fromParagraphId',paragraphId),
      moveTo:Object.freeze({paragraphId:targetId,offset:destination})}),
      changedNodeIds:Object.freeze([...new Set([nodeId,paragraph.meta.nodeId,target.meta.nodeId])]),
      structuralChanges:Object.freeze([Object.freeze({kind:'move',nodeId,from:paragraphId,to:targetId,offset:destination})]),
      inverse:Object.freeze({kind:'word.updateNote',noteType:type,noteId:before.id,
        moveTo:Object.freeze({paragraphId,offset:targetId === paragraphId && destination < origin ? origin + width : origin})})});
  }
  // An empty note is a valid insertion point. Updating the text still requires a non-blank value.
  const noteText = deleting ? undefined : inserting && command.text === '' ? '' : validatedNoteText(command.text);
  const noteId = inserting ? nextNoteId(notes, ast.word.noteSpecialStories, type) : before?.id;
  if (noteId===undefined) throw new Error('Missing DOCX note id');
  if (before && !deleting && noteText!==undefined) {
    if (before.text === noteText) return Object.freeze({ast,changed:false,skipWrite:true,
      changedNodeIds:Object.freeze([]),structuralChanges:Object.freeze([])});
    const change = noteTextChange(before, noteText, type);
    if (change) {
      const nodeId = 'docx:' + type + ':' + noteId;
      return Object.freeze({ast, changed:true, reparseAfterWrite:true, writeCommand:change,
        changedNodeIds:Object.freeze([nodeId]),
        structuralChanges:Object.freeze([Object.freeze({kind:'replace',nodeId})]),
        inverse:Object.freeze({kind:'docx.internal.restore',commandKind:command.kind})});
    }
  }
  const after = deleting ? undefined : noteStory(noteId, noteText, paragraphId, type);

  if (inserting && paragraph) {
    const size = paragraph.runs.reduce((count, run) => count + run.text.length, 0);
    if (!Number.isSafeInteger(command.offset) || command.offset < 0 || command.offset > size) {
      throw new RangeError('DOCX note offset is outside the paragraph');
    }
  }
  const nodeId = `docx:${type}:${noteId}`;
  const changedNodeIds = Object.freeze(paragraph && (inserting || deleting) ? [nodeId, paragraph.meta.nodeId] : [nodeId]);
  const offset = deleting && paragraph ? paragraph.runs.slice(0, markerIndex).reduce((total, run) => total + run.text.length, 0) : inserting ? command.offset : undefined;
  const inverse = inserting ? { kind: 'word.deleteNote', noteType: type, noteId }
    : deleting ? { kind: 'word.insertNote', noteType: type, paragraphId, offset, text: before?.text }
      : { kind: 'word.updateNote', noteType: type, noteId, text: before?.text };
  return Object.freeze({
    ast,
    writeCommand: Object.freeze({ ...command, ...(inserting ? { noteId } : {}) }),
    changed: true,
    changedNodeIds,
    structuralChanges: Object.freeze([Object.freeze({ kind: inserting ? 'insert' : deleting ? 'delete' : 'replace', nodeId, before, after })]),
    inverse: Object.freeze(inverse),
  });
}

// An update supplies the note's plain text, without paragraph separators. If
// only a span in one paragraph changed, retain the original note and its rich
// runs. Only map offsets when the visible note and projected text agree.
function noteTextChange(note: Note, text: string, noteType: NoteType) {
  if (!note.blocks.length || !note.blocks.every(block=>block.type === 'paragraph')) return;
  const source = note.text;
  const visible = note.blocks.map(block=>block.text).join('');
  const shift = visible.length - source.length;
  if (visible !== source && visible !== '\t' + source) return;
  let start = 0, stop = source.length, next = text.length;
  while (start < stop && start < next && source[start] === text[start]) start++;
  while (stop > start && next > start && source[stop-1] === text[next-1]) { stop--; next--; }
  if (!graphemeBoundary(source,start) || !graphemeBoundary(text,start) ||
      !graphemeBoundary(source,stop) || !graphemeBoundary(text,next)) {
    // A common surrogate or combining mark may not be a whole grapheme.
    // Expand both sides equally so replacement never cuts a character.
    const cuts = (value: string) => new Set([value.length,...Array.from(
      new Intl.Segmenter(undefined,{granularity:'grapheme'}).segment(value),part=>part.index)]);
    const oldCuts = cuts(source), newCuts = cuts(text);
    while (start && !(oldCuts.has(start) && newCuts.has(start))) start--;
    while (stop < source.length && !(oldCuts.has(stop) && newCuts.has(next))) { stop++; next++; }
  }
  let base = -shift;
  for (const [paragraph,block] of note.blocks.entries()) {
    const edge = base + block.text.length;
    if (start >= base && stop <= edge) {
      if (start === stop && paragraph + 1 < note.blocks.length && edge === start)
        throw new Error('注释段落交界处请指定插入的段落和位置');
      return Object.freeze({kind:'word.editNoteRange',noteType,noteId:note.id,paragraph,
        startOffset:start-base,endOffset:stop-base,text:text.slice(start,next)});
    }
    base = edge;
  }
  if (start > 0 || stop < source.length)
    throw new Error('请分段更新注释，以保留段落格式和引用');
  return undefined;
}

function validatedNoteText(value: string | undefined) {
  if (typeof value !== 'string' || !value.trim() || value.length > 100_000) throw new TypeError('DOCX note text is invalid');
  return value;
}

function nextNoteId(notes: Note[], special: WordSessionSnapshot['word']['noteSpecialStories'], type: string) {
  const maximum = [...notes.map(note => note.id), ...special.filter(note => note.noteType === type).map(note => note.id)]
    .reduce((previous, value) => Number.isSafeInteger(Number(value)) ? Math.max(previous, Number(value)) : previous, 0);
  if (maximum >= 2_147_483_647) throw new RangeError('DOCX note identities have been exhausted');
  return String(maximum + 1);
}

function noteStory(id: string, text: string | undefined, paragraphId: string|undefined, type: string) {
  const styleId = type === 'footnote' ? 'FootnoteText' : 'EndnoteText';
  const block = Object.freeze({
    type: 'paragraph', text, styleId,
    runs: Object.freeze([Object.freeze({ text })]),
  });
  return Object.freeze({ id, text, ...(paragraphId ? { paragraphId } : {}), blocks: Object.freeze([block]) });
}
