import type { WordDocumentEditCommand, WordSessionSnapshot } from '../wordTypes.js';
import { posix } from 'node:path';
import { fieldSourceStamp } from '../fieldCache.js';
import { docxStage } from '../diagnostics.js';
import { readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { parseDocxDocumentAst } from '../parser/document.js';
import { readWordLinkedField, readWordLinkedSource, wordLinkedPicture } from '../wordLinkedFields.js';

// Resolve an explicitly supplied linked source independently of the editing target.
function linkedDocument(bytes: Buffer<ArrayBuffer>, name: string) {
  docxStage('external-source-start');
  try { return parseDocxDocumentAst(readOoxmlArchive(bytes), name) }
  finally { docxStage('external-source-end') }
}

export function prepareWordLinkedFieldCache(ast: WordSessionSnapshot, command: WordDocumentEditCommand, filePath: string) {
  const field = ast.word.fields.find(item => item.id === command.fieldId && item.sourcePartPath === ast.container.documentPart);
  if (!field || field.locked || field.hiddenByParent || ast.word.trackChanges || ast.word.settings?.documentProtection?.enforcement) {
    throw new Error('Select an unlocked Word body field with editing permitted');
  }
  const item = readWordLinkedField(field.instruction);
  if (!item || item.mode === 'reference' || item.omitPictureCache) throw new Error('This DOCX linked field has no supported cached value');
  const bytes = readWordLinkedSource(item, command.sourceName, command.base64, command.sourceAddress);
  const start = { paragraphId: field.paragraphId, ordinal: field.ordinal, instruction: field.instruction,
    stamp:fieldSourceStamp(bytes,command.sourceName,command as Parameters<typeof fieldSourceStamp>[2],field.instruction) };
  if (item.mode === 'picture') {
    const image = wordLinkedPicture(bytes);
    if (!image.width || !image.height || image.width > 50_000 || image.height > 50_000) throw new Error('Invalid linked picture dimensions');
    const scale = Math.min(0.75, 320 / image.width, 320 / image.height);
    return { kind: 'word.writeLinkedFieldCache', ...start, picture: { base64: command.base64, mimeType: image.mimeType,
      fileName: item.name, alt: item.name, width: image.width * scale, height: image.height * scale } };
  }
  let runs;
  if (/\.txt$/iu.test(item.name)) {
    if (item.bookmark) throw new Error('Plain text sources cannot contain a Word bookmark');
    const value = new TextDecoder('utf-8', { fatal: true }).decode(bytes).replace(/\r\n?/gu, '\n');
    runs = [{ text: value }];
  } else {
    const source = linkedDocument(bytes, item.name);
    checkWordReferenceCycle(source as WordSessionSnapshot, filePath, item.source);
    runs = readWordLinkedRuns(source, item.bookmark!, item.mode === 'link');
  }
  if (!runs.length || runs.length > 2000 || runs.reduce((sum, run) => sum + run.text.length, 0) > 200_000
    || runs.some(run => /[\x00-\x08\x0b-\x1f]/u.test(run.text))) {
    throw new Error('The source is empty, oversized or contains unsupported text');
  }
  return { kind: 'word.writeLinkedFieldCache', ...start, runs };
}

function readWordLinkedRuns(source: Record<string, any>, name: string, plain: boolean) {
  const blocks = source.word.blocks;
  const bookmark = name && source.word.bookmarks.find((item: Record<string, any>) => item.name.toLowerCase() === name.toLowerCase());
  if (name && (!bookmark?.startParagraphId || !bookmark.endParagraphId)) throw new Error('The linked Word bookmark could not be resolved');
  const start = bookmark ? blocks.findIndex((block: Record<string, unknown>) => block.id === bookmark.startParagraphId) : 0;
  const end = bookmark ? blocks.findIndex((block: Record<string, unknown>) => block.id === bookmark.endParagraphId) : blocks.length - 1;
  if (start < 0 || end < start || end - start > 500) throw new Error('The linked Word bookmark is not a supported body range');
  const output = [];
  for (let index = start; index <= end; index++) {
    const block = blocks[index];
    if (block.type !== 'paragraph' || block.images?.length) throw new Error('Choose a Word text range without drawings or tables');
    if (index > start) output.push({ text: '\n' });
    const from = bookmark && index === start ? bookmark.startOffset : 0;
    const until = bookmark && index === end ? bookmark.endOffset : Infinity;
    let position = 0;
    for (const run of block.runs) {
      const value = run.text ?? '';
      const finish = position + value.length;
      const left = Math.max(0, from - position), right = Math.min(value.length, until - position);
      position = finish;
      if (left >= right || run.hidden) continue;
      if (run.noteReference || run.math || run.image || run.drawing || run.dynamicBlock || run.positionalTab) {
        throw new Error('The linked Word text range includes an unsupported inline object');
      }
      output.push({ text: value.slice(left, right), ...(!plain ? importedRunFormat(run) : {}) });
    }
  }
  return output;
}

function importedRunFormat(run: Record<string, unknown>) {
  const { bold, italic, underline, strike, doubleStrike, color, fontSize, fontFamily, highlight, verticalAlign } = run;
  return { bold, italic, underline, strike, doubleStrike, color, fontSize, fontFamily, highlight, verticalAlign };
}

function subDocuments(ast: WordSessionSnapshot) {
  // Only a subDoc anchor in the selected document content is a reference.
  // A spare relationship left in the package must not create a cycle or a preview.
  return (ast.container.auxiliary?.subdocuments ?? [])
    .filter((rel: Record<string, unknown>) => rel.targetMode === 'External' && rel.id && rel.target)
    .map((rel: Record<string, any>) => {
      let target;
      try { target = decodeURIComponent(rel.target) } catch { return }
      if (/["\x00-\x1f]/u.test(target)) return;
      const field = readWordLinkedField('RD "' + target.replaceAll('\\', '/') + '"');
      return field && { ...field, relationshipId: rel.id };
    }).filter(Boolean);
}

// Only inspect the supplied AST. Never follow a link or resolve a path on disk.
export function checkWordReferenceCycle(source: WordSessionSnapshot, destination: unknown, donor: string) {
  const address = (base: string,path: string) => {
    const value = String(path ?? '').replaceAll('\\','/').normalize('NFC');
    const resolved = posix.normalize(!base || posix.isAbsolute(value) || /^[a-z]:\//iu.test(value)
      ? value : posix.dirname(base)+'/'+value);
    return /^[a-z]:\//iu.test(resolved) ? resolved.toLowerCase() : resolved;
  };
  const parent = address('',destination as string), child = address(parent,donor);
  const cycle = (target: string) => new Error('DOCX 循环引用 ' + [posix.basename(parent),posix.basename(child),posix.basename(target)].join(' → '));
  if (destination && donor && parent===child) throw cycle(parent);
  const refs = [...subDocuments(source), ...source.word.fields.map((f: Record<string, any>) => readWordLinkedField(f.instruction))
    .filter((field) => field && field.mode !== 'picture')];
  for (const ref of refs) {
    const target = address(child,ref.source);
    if (target===parent || target===child) throw cycle(target);
  }
}

export function readWordReferencedDocument(ast: WordSessionSnapshot, command: WordDocumentEditCommand, filePath: string) {
  if (command.relationshipId) {
    const ref = subDocuments(ast).find((item: Record<string, unknown>) => item.relationshipId === command.relationshipId);
    if (!ref) throw new Error('Select a local DOCX subdocument relationship');
    const bytes = readWordLinkedSource(ref, command.sourceName, command.base64, command.sourceAddress);
    fieldSourceStamp(bytes,command.sourceName,command as Parameters<typeof fieldSourceStamp>[2]);
    const source = linkedDocument(bytes, ref.name);
    checkWordReferenceCycle(source as WordSessionSnapshot, filePath, ref.source);
    return source;
  }
  return readWordReferenceTarget(ast, command, filePath).document;
}

export function readWordReferenceTarget(ast: WordSessionSnapshot, command: WordDocumentEditCommand, filePath: string) {
  const field = ast.word.fields.find(item => item.id === command.fieldId && item.sourcePartPath === ast.container.documentPart);
  if (!field || field.locked || field.hiddenByParent) throw new Error('Select an available DOCX reference document field');
  const parsed = readWordLinkedField(field.instruction);
  if (!parsed || parsed.mode !== 'reference') throw new Error('Select a DOCX RD field');
  const source = readWordLinkedSource(parsed, command.sourceName, command.base64, command.sourceAddress);
  const stamp = fieldSourceStamp(source, command.sourceName, command as Parameters<typeof fieldSourceStamp>[2], field.instruction);
  const doc = linkedDocument(source, parsed.name);
  checkWordReferenceCycle(doc as WordSessionSnapshot, filePath, parsed.source);
  return { document: doc, reference: { stamp, paragraphId: field.paragraphId,
    ordinal: field.ordinal, instruction: field.instruction } };
}

import { wordContentsLevel } from '../wordContentsGroups.js';

export function wordReferencedHeadingRows(source: Record<string, any>, options: Record<string, any>, pagination: Record<string, any>) {
  const skip = new Set(source.word.contentsTables?.flatMap((item: Record<string, any>) => item.paragraphIds) ?? []);
  return source.word.blocks.flatMap((block: Record<string, any>) => {
    if (block.type !== 'paragraph' || skip.has(block.id)) return [];
    const level = wordContentsLevel(block,source.word.styles,options as Parameters<typeof wordContentsLevel>[2]);
    if (!level) return [];
    const text = block.runs.filter((run: Record<string, any>) => !run.hidden && !run.noteReference).map((run: Record<string, any>) => run.text).join('').replace(/\s+/gu, ' ').trim();
    if (!text) return [];
    const omit = options.omit && level >= options.omit[0] && level <= options.omit[1];
    const page = omit ? undefined : pagination?.paragraphs?.[block.id]?.label;
    if (!omit && (typeof page !== 'string' || !page.trim() || page.length > 30 || /[\x00-\x1f]/u.test(page))) {
      throw new Error('Paginate the reference DOCX before updating the table of contents');
    }
    return [{ referenced: true, text, level, page }];
  });
}
