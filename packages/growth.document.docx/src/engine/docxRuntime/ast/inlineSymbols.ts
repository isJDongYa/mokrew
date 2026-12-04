// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/ast/inlineSymbols.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { findParagraph, replaceParagraph, stripBlockMetadata } from './documentTree.js';

export function applyDocxInlineSymbolCommand(ast, command) {
  if (!['word.insertSymbol', 'word.updateSymbol', 'word.deleteSymbol'].includes(command.kind)) return undefined;
  const found = findParagraph(ast.word.blocks, command.paragraphId);
  if (!found) throw new Error(`DOCX paragraph was not found: ${command.paragraphId}`);
  if (!safeSymbolParagraph(found.paragraph)) return undefined;

  const paragraph = found.paragraph;
  let runs;
  let inverse;
  if (command.kind === 'word.insertSymbol') {
    const symbol = validatedSymbol(command.codePoint, command.fontFamily);
    runs = insertSymbol(paragraph.runs, command.offset, symbol);
    inverse = { kind: 'word.deleteSymbol', paragraphId: paragraph.id, offset: command.offset };
  } else {
    const located = symbolAtOffset(paragraph.runs, command.offset);
    if (!located) throw new Error(`DOCX symbol was not found at offset ${command.offset}`);
    const previous = located.run.symbol;
    if (command.kind === 'word.deleteSymbol') {
      runs = paragraph.runs.filter((_, index) => index !== located.index);
      inverse = {
        kind: 'word.insertSymbol', paragraphId: paragraph.id, offset: command.offset,
        codePoint: previous.codePoint, fontFamily: previous.fontFamily,
      };
    } else {
      const symbol = validatedSymbol(command.codePoint, command.fontFamily);
      runs = paragraph.runs.map((run, index) => index === located.index
        ? symbolRun(symbol, run)
        : run);
      inverse = {
        kind: 'word.updateSymbol', paragraphId: paragraph.id, offset: command.offset,
        codePoint: previous.codePoint, fontFamily: previous.fontFamily,
      };
    }
  }

  const frozenRuns = Object.freeze(runs.map((run) => Object.freeze(run)));
  if (JSON.stringify(frozenRuns) === JSON.stringify(paragraph.runs)) return noChange(ast);
  const replacement = Object.freeze({
    ...paragraph,
    text: frozenRuns.map(({ text = '' }) => text).join(''),
    runs: frozenRuns,
    meta: dirtyMeta(paragraph.meta),
  });
  const blocks = replaceParagraph(ast.word.blocks, paragraph.id, replacement);
  const editMap = new Map(ast.paragraphEdits.map((edit) => [edit.paragraphId.toLowerCase(), edit]));
  const pending = editMap.get(paragraph.id.toLowerCase());
  editMap.set(paragraph.id.toLowerCase(), Object.freeze({
    kind: 'word.setParagraph', paragraphId: paragraph.id, runs: frozenRuns,
    ...(pending?.paragraphFormat === undefined ? {} : { paragraphFormat: pending.paragraphFormat }),
  }));
  const nodeId = paragraph.meta.nodeId;
  const rootMeta = dirtyMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      word: Object.freeze({ ...ast.word, blocks }),
      projectionWord: Object.freeze({ ...ast.projectionWord, blocks: stripBlockMetadata(blocks) }),
      paragraphEdits: Object.freeze([...editMap.values()]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: command.kind === 'word.updateSymbol'
        ? 'property'
        : command.kind === 'word.insertSymbol' ? 'insert' : 'remove',
      nodeId,
      offset: command.offset,
    })]),
    inverse: Object.freeze(inverse),
  });
}

function insertSymbol(runs, offset, symbol) {
  const length = textLength(runs);
  if (!Number.isSafeInteger(offset) || offset < 0 || offset > length) {
    throw new TypeError(`DOCX symbol offset must be an integer between 0 and ${length}`);
  }
  const output = [];
  let cursor = 0;
  let inserted = false;
  for (const run of runs) {
    const end = cursor + run.text.length;
    if (!inserted && offset >= cursor && offset <= end) {
      const split = offset - cursor;
      if (split > 0) output.push(Object.freeze({ ...run, text: run.text.slice(0, split) }));
      output.push(symbolRun(symbol));
      if (split < run.text.length) output.push(Object.freeze({ ...run, text: run.text.slice(split) }));
      inserted = true;
    } else {
      output.push(run);
    }
    cursor = end;
  }
  if (!inserted) output.push(symbolRun(symbol));
  return output;
}

function symbolAtOffset(runs, offset) {
  const length = textLength(runs);
  if (!Number.isSafeInteger(offset) || offset < 0 || offset >= length) {
    throw new TypeError(`DOCX symbol offset must be an integer between 0 and ${Math.max(0, length - 1)}`);
  }
  let cursor = 0;
  for (const [index, run] of runs.entries()) {
    if (run.symbol && cursor === offset) return { index, run };
    cursor += run.text.length;
  }
  return undefined;
}

function textLength(runs) {
  return runs.reduce((total, run) => total + run.text.length, 0);
}

function symbolRun(symbol, template = {}) {
  return Object.freeze({
    ...template,
    text: symbol.character,
    fontFamily: symbol.fontFamily,
    symbol,
    directFormat: Object.freeze({ ...(template.directFormat ?? {}), fontFamily: symbol.fontFamily }),
  });
}

function validatedSymbol(codePoint, requestedFontFamily) {
  if (!Number.isSafeInteger(codePoint) || codePoint < 0 || codePoint > 0xFFFF
    || (codePoint >= 0xD800 && codePoint <= 0xDFFF)) {
    throw new TypeError('DOCX w:sym code point must be in the Unicode basic multilingual plane and outside the surrogate range');
  }
  const fontFamily = requestedFontFamily?.trim() || 'Segoe UI Symbol';
  if (fontFamily.length > 255) throw new TypeError('DOCX symbol font family is too long');
  return Object.freeze({ codePoint, character: String.fromCodePoint(codePoint), fontFamily });
}

function safeSymbolParagraph(paragraph) {
  return paragraph.runs.every((run) => !run.revision && !run.math && !run.noteReference
    && !run.storyReferenceMark && !run.noteSeparatorMark && !run.dynamicBlock
    && !run.lastRenderedPageBreak && !run.ruby && !run.break && !run.hyphen
    && !run.positionalTab && (!run.symbol || run.text === run.symbol.character));
}

function dirtyMeta(meta) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]) });
}
