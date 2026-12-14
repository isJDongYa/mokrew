// @ts-nocheck
import { graphemeBoundary } from '../ast/textPositions.js';
import { findParagraph } from '../ast/documentTree.js';

const operations = new Set(['word.insertNote', 'word.updateNote', 'word.deleteNote']);

export function applyDocxNoteCommand(ast, command) {
  if (!operations.has(command.kind)) return;
  const type = command.noteType;
  if (type !== 'footnote' && type !== 'endnote') throw new TypeError('DOCX note type is invalid');
  const collection = type + 's';
  const notes = ast.word[collection];
  const inserting = command.kind === 'word.insertNote';
  const deleting = command.kind === 'word.deleteNote';
  const before = inserting ? undefined : notes.find(note => note.id === command.noteId);
  if (!inserting && !before) throw new Error(`DOCX ${type} was not found: ${command.noteId}`);
  const paragraphId = inserting ? command.paragraphId : before.paragraphId;
  const paragraph = paragraphId && findParagraph(ast.word.blocks, paragraphId)?.paragraph;
  if (!paragraph && (inserting || deleting)) throw new Error('DOCX note requires a reference in the document body');
  const previousReference = run => run.noteReference?.noteType === type && run.noteReference.noteId === command.noteId;
  const markerIndex = paragraph?.runs.findIndex(previousReference) ?? -1;
  if (deleting && markerIndex < 0) throw new Error('DOCX note reference could not be found in its paragraph');
  if (command.kind === 'word.updateNote' && command.moveTo !== undefined) {
    const {paragraphId:targetId,offset} = command.moveTo ?? {};
    const target = typeof targetId === 'string' && findParagraph(ast.word.blocks,targetId)?.paragraph;
    if (!paragraph || markerIndex < 0 || command.text !== undefined || !target || target.parentContentControlId
      || paragraph.parentContentControlId || !Number.isSafeInteger(offset) || offset<0 || offset>target.text.length
      || !graphemeBoundary(target.text,offset)) throw new Error('Invalid DOCX note destination');
    const origin = paragraph.runs.slice(0,markerIndex).reduce((n,r)=>n+r.text.length,0);
    const nodeId = 'docx:'+type+':'+before.id;
    return Object.freeze({ast,changed:true,writeCommand:Object.freeze({...command,fromParagraphId:paragraphId}),
      changedNodeIds:Object.freeze([...new Set([nodeId,paragraph.meta.nodeId,target.meta.nodeId])]),
      structuralChanges:Object.freeze([Object.freeze({kind:'move',nodeId,from:paragraphId,to:targetId,offset})]),
      inverse:Object.freeze({kind:'word.updateNote',noteType:type,noteId:before.id,
        moveTo:Object.freeze({paragraphId,offset:origin})})});
  }
  // An empty note is a valid insertion point. Updating the text still requires a non-blank value.
  const noteText = deleting ? undefined : inserting && command.text === '' ? '' : validatedNoteText(command.text);
  const noteId = inserting ? nextNoteId(notes, ast.word.noteSpecialStories, type) : before.id;
  const after = deleting ? undefined : noteStory(noteId, noteText, paragraphId, type);

  if (inserting) {
    const size = paragraph.runs.reduce((count, run) => count + run.text.length, 0);
    if (!Number.isSafeInteger(command.offset) || command.offset < 0 || command.offset > size) {
      throw new RangeError('DOCX note offset is outside the paragraph');
    }
  }
  const nodeId = `docx:${type}:${noteId}`;
  const changedNodeIds = Object.freeze(paragraph && (inserting || deleting) ? [nodeId, paragraph.meta.nodeId] : [nodeId]);
  const offset = deleting ? paragraph.runs.slice(0, markerIndex).reduce((total, run) => total + run.text.length, 0) : command.offset;
  const inverse = inserting ? { kind: 'word.deleteNote', noteType: type, noteId }
    : deleting ? { kind: 'word.insertNote', noteType: type, paragraphId, offset, text: before.text }
      : { kind: 'word.updateNote', noteType: type, noteId, text: before.text };
  return Object.freeze({
    ast,
    writeCommand: Object.freeze({ ...command, ...(inserting ? { noteId } : {}) }),
    changed: true,
    changedNodeIds,
    structuralChanges: Object.freeze([Object.freeze({ kind: inserting ? 'insert' : deleting ? 'delete' : 'replace', nodeId, before, after })]),
    inverse: Object.freeze(inverse),
  });
}

function validatedNoteText(value) {
  if (typeof value !== 'string' || !value.trim() || value.length > 100_000) throw new TypeError('DOCX note text is invalid');
  return value;
}

function nextNoteId(notes, special, type) {
  const maximum = [...notes.map(note => note.id), ...special.filter(note => note.noteType === type).map(note => note.id)]
    .reduce((previous, value) => Number.isSafeInteger(Number(value)) ? Math.max(previous, Number(value)) : previous, 0);
  if (maximum >= 2_147_483_647) throw new RangeError('DOCX note identities have been exhausted');
  return String(maximum + 1);
}

function noteStory(id, text, paragraphId, type) {
  const styleId = type === 'footnote' ? 'FootnoteText' : 'EndnoteText';
  const block = Object.freeze({
    type: 'paragraph', text, styleId,
    runs: Object.freeze([Object.freeze({ text })]),
  });
  return Object.freeze({ id, text, ...(paragraphId ? { paragraphId } : {}), blocks: Object.freeze([block]) });
}
