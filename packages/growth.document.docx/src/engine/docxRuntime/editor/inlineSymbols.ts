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
import type { WordRun, WordParagraph } from '../parser/model.js';
import type { WordDocumentEditCommand, WordSessionSnapshot } from '../wordTypes.js';
import { findParagraph } from '../ast/documentTree.js';

export function applyDocxInlineSymbolCommand(ast: WordSessionSnapshot, command: WordDocumentEditCommand) {
  if (command.kind!=='word.insertSymbol' && command.kind!=='word.updateSymbol' && command.kind!=='word.deleteSymbol') return undefined;
  const found = findParagraph(ast.word.blocks, command.paragraphId);
  if (!found) throw new Error(`DOCX paragraph was not found: ${command.paragraphId}`);
  if (!safeSymbolParagraph(found.paragraph)) return undefined;

  const paragraph = found.paragraph;
  let runs: WordRun[];
  let inverse: { kind: string; paragraphId: string; offset: number; codePoint?: number; fontFamily?: string };
  if (command.kind === 'word.insertSymbol') {
    const symbol = validatedSymbol(command.codePoint, command.fontFamily);
    runs = insertSymbol(paragraph.runs, command.offset, symbol);
    inverse = { kind: 'word.deleteSymbol', paragraphId: paragraph.id, offset: command.offset };
  } else {
    const located = symbolAtOffset(paragraph.runs, command.offset);
    if (!located?.run.symbol) throw new Error(`DOCX symbol was not found at offset ${command.offset}`);
    const previous = located.run.symbol;
    if (command.kind === 'word.deleteSymbol') {
      runs = paragraph.runs.filter((_: unknown, index: number) => index !== located.index);
      inverse = {
        kind: 'word.insertSymbol', paragraphId: paragraph.id, offset: command.offset,
        ...optionalField('codePoint', previous.codePoint), ...optionalField('fontFamily', previous.fontFamily),
      };
    } else {
      const symbol = validatedSymbol(command.codePoint, command.fontFamily);
      runs = paragraph.runs.map((run, index) => index === located.index
        ? symbolRun(symbol, run)
        : run);
      inverse = {
        kind: 'word.updateSymbol', paragraphId: paragraph.id, offset: command.offset,
        ...optionalField('codePoint', previous.codePoint), ...optionalField('fontFamily', previous.fontFamily),
      };
    }
  }

  const frozenRuns = Object.freeze(runs.map(run => Object.freeze(run)));
  if (JSON.stringify(frozenRuns) === JSON.stringify(paragraph.runs)) return noChange(ast);
  const nodeId = paragraph.meta.nodeId;
  return Object.freeze({
    ast,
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

function insertSymbol(runs: readonly WordRun[], offset: number, symbol: ReturnType<typeof validatedSymbol>) {
  const length = textLength(runs);
  if (!Number.isSafeInteger(offset) || offset < 0 || offset > length) {
    throw new TypeError(`DOCX symbol offset must be an integer between 0 and ${length}`);
  }
  const output: WordRun[] = [];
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

function symbolAtOffset(runs: readonly WordRun[], offset: number) {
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

function textLength(runs: readonly WordRun[]) {
  return runs.reduce((total, run) => total + run.text.length, 0);
}

function symbolRun(symbol: ReturnType<typeof validatedSymbol>, template: Partial<WordRun> = {}) {
  return Object.freeze({
    ...template,
    text: symbol.character,
    fontFamily: symbol.fontFamily,
    symbol,
    directFormat: Object.freeze({ ...(template.directFormat ?? {}), fontFamily: symbol.fontFamily }),
  });
}

function validatedSymbol(codePoint: number, requestedFontFamily: string | undefined) {
  if (!Number.isSafeInteger(codePoint) || codePoint < 0 || codePoint > 0x10FFFF
    || (codePoint >= 0xD800 && codePoint <= 0xDFFF)) {
    throw new TypeError('DOCX symbol code point must be a Unicode scalar value outside the surrogate range');
  }
  const fontFamily = requestedFontFamily?.trim() || 'Segoe UI Symbol';
  if (fontFamily.length > 255) throw new TypeError('DOCX symbol font family is too long');
  return Object.freeze({ codePoint, character: String.fromCodePoint(codePoint), fontFamily });
}

function safeSymbolParagraph(paragraph: Pick<WordParagraph,'runs'>) {
  return paragraph.runs.every(run => !run.revision && !run.math && !run.noteReference
    && !run.storyReferenceMark && !run.noteSeparatorMark && !run.dynamicBlock
    && !run.lastRenderedPageBreak && !run.ruby && !run.break && !run.hyphen
    && !run.positionalTab && (!run.symbol || run.text === run.symbol.character));
}

function noChange(ast: WordSessionSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]), structuralChanges: Object.freeze([]) });
}
