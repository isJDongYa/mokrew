// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { findParagraph, replaceParagraph, stripBlockMetadata } from './documentTree.js';

const operations = new Set(['word.insertNote', 'word.updateNote', 'word.deleteNote']);
const dirty = meta => meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });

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
  const noteText = deleting ? undefined : validatedNoteText(command.text);
  const noteId = inserting ? nextNoteId(notes, ast.word.noteSpecialStories, type) : before.id;
  const after = deleting ? undefined : noteStory(noteId, noteText, paragraphId, type);

  let blocks = ast.word.blocks;
  if (inserting || deleting) {
    const runs = inserting ? insertReference(paragraph.runs, command.offset, type, noteId) : paragraph.runs.filter(run => !previousReference(run));
    blocks = replaceParagraph(blocks, paragraph.id, Object.freeze({ ...paragraph, runs: Object.freeze(runs), meta: dirty(paragraph.meta) }));
  }
  const stories = Object.freeze(inserting ? [...notes, after] : deleting ? notes.filter(note => note !== before)
    : notes.map(note => note === before ? after : note));
  const nodeId = `docx:${type}:${noteId}`;
  const changedNodeIds = Object.freeze(paragraph && (inserting || deleting) ? [nodeId, paragraph.meta.nodeId] : [nodeId]);
  const offset = deleting ? paragraph.runs.slice(0, markerIndex).reduce((total, run) => total + run.text.length, 0) : command.offset;
  const inverse = inserting ? { kind: 'word.deleteNote', noteType: type, noteId }
    : deleting ? { kind: 'word.insertNote', noteType: type, paragraphId, offset, text: before.text }
      : { kind: 'word.updateNote', noteType: type, noteId, text: before.text };
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta: dirty(ast.meta),
      word: Object.freeze({ ...ast.word, blocks, [collection]: stories }),
      projectionWord: Object.freeze({ ...ast.projectionWord, blocks: stripBlockMetadata(blocks), [collection]: stories }),
      noteEdits: Object.freeze([...ast.noteEdits, Object.freeze({ ...command, ...(inserting ? { noteId } : {}) })]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
    }),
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

function insertReference(runs, offset, noteType, noteId) {
  const size = runs.reduce((count, run) => count + run.text.length, 0);
  if (!Number.isSafeInteger(offset) || offset < 0 || offset > size) throw new RangeError('DOCX note offset is outside the paragraph');
  const marker = Object.freeze({ text: '', verticalAlign: 'superscript', noteReference: Object.freeze({ noteType, noteId }) });
  const result = [];
  let remaining = offset;
  let inserted = false;
  for (const run of runs) {
    const length = run.text.length;
    if (!inserted && length && remaining < length) {
      if (remaining) result.push(Object.freeze({ ...run, text: run.text.slice(0, remaining) }));
      result.push(marker, Object.freeze({ ...run, text: run.text.slice(remaining) }));
      inserted = true;
    } else result.push(run);
    remaining -= length;
  }
  if (!inserted) result.push(marker);
  return result;
}
