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
import { optionalField, isList as isArrayValue } from '@mokrew/contracts/field-values';
import type { ListInstance, ListLevel } from '../parser/model.js';
import type { DocxParagraph, DocxBlock } from '../ast/documentAst.js';
import type { WordCommand, WordSessionSnapshot, WordListInstance, WordNumberingChange } from '../wordTypes.js';
import { findParagraphLocation } from '../ast/documentTree.js';
import { bindDerivedPlan } from './derivedPlan.js';

export function applyWordListCommand(ast: WordSessionSnapshot, command: WordCommand<'word.editList'>) {
  const { action, startParagraphId, endParagraphId = startParagraphId } = command;
  if (!['set', 'level', 'continue', 'restart'].includes(action)) throw new TypeError('Unknown DOCX list action');
  if (typeof startParagraphId !== 'string' || typeof endParagraphId !== 'string') throw new TypeError('DOCX list edits require paragraph endpoints');
  if (ast.word.trackChanges) throw new Error('Turn off change tracking before editing a DOCX list');
  const first = findParagraphLocation(ast.word.blocks, startParagraphId);
  const last = findParagraphLocation(ast.word.blocks, endParagraphId);
  if (!first || !last || first.container !== last.container) throw new Error('Select paragraphs in the same DOCX body or table cell');
  const blocks = first.container;
  const index = Math.min(first.index, last.index);
  const end = Math.max(first.index, last.index);
  let from = index, to = end;
  const numberingAt = (index:number) => {
    const block = blocks[index];
    return block?.type==='paragraph' ? block.numberingId : undefined;
  };
  const instance = numberingAt(index);
  if (action==='set' && instance && ['entire','following'].includes(command.scope??'')) {
    to = index;
    if (command.scope==='entire') while (from>0 && numberingAt(from-1)===instance) from--;
    while (numberingAt(to+1)===instance) to++;
  }
  const selection = blocks.slice(from, to + 1);
  if (!selection.every(block => block.type === 'paragraph')) throw new Error('Select a range consisting of DOCX paragraphs');
  const instances = new Map((ast.word.numbering?.instances ?? []).map(instance => [instance.id, instance]));
  const hasLevel = (id: string | undefined, level: number) => id!==undefined && instances.get(id)?.levels.some(item => item.index === level);
  const firstParagraph = selection[0];
  if (!firstParagraph) throw new Error('Select at least one DOCX paragraph');
  const source = firstParagraph.numberingId;
  const level = firstParagraph.numberingLevel ?? 0;
  let edits: WordNumberingChange[];
  let create:WordListInstance | undefined;
  let restarted: DocxParagraph[] | undefined;
  if (action === 'set') {
    if (!command.listType || !['bullet', 'number', 'none'].includes(command.listType)) throw new TypeError('Unknown DOCX list type');
    if (command.listType === 'none') {
      edits = selection.filter(block => block.numberingId).map(block => edit(block, '0'));
    } else if (command.levels) {
      const isList:boolean = isArrayValue(command.levels);
      if (!isList || command.levels.length!==9) throw new TypeError('A list needs nine level definitions');
      const formats = ['bullet','decimal','decimalEnclosedCircle','lowerLetter','upperLetter','lowerRoman','upperRoman','chineseCounting','chineseLegalSimplified'];
      const levels = command.levels.map((item,i)=>{
        const {format,pattern,start,restart,suffix,indent,hanging,font,styleId} = item;
        if (!formats.includes(format) || !['tab','space','nothing'].includes(suffix)
          || typeof pattern!=='string' || !pattern || pattern.length>80 || /[\x00-\x1f]/u.test(pattern)
          || !Number.isInteger(start) || start<0 || start>2147483647
          || !Number.isInteger(restart) || restart<0 || restart>i
          || !Number.isFinite(indent) || indent<0 || indent>720 || !Number.isFinite(hanging) || hanging<0 || hanging>indent
          || (styleId && !ast.word.styles.some(s=>s.id===styleId&&s.type==='paragraph'))
          || (font && (typeof font!=='string'||font.length>100))) throw new TypeError('Invalid DOCX list definition at level '+(i+1));
        return {format,pattern,start,restart,suffix,indent,hanging,...optionalField('font', font),...optionalField('styleId',styleId)};
      });
      create={listType:command.listType,levels};
      const { paragraphLevels } = command;
      const listOfLevels:boolean = isArrayValue(paragraphLevels);
      if (paragraphLevels !== undefined && (command.scope!=='selected' || !listOfLevels
        || paragraphLevels.length!==selection.length || paragraphLevels.some(level=>!Number.isInteger(level)||level<0||level>8))) {
        throw new TypeError('Invalid DOCX paragraph list levels');
      }
      edits=selection.map((block,index)=>{
        const linked = block.styleId ? levels.findIndex(level=>level.styleId===block.styleId) : -1;
        return edit(block,undefined,paragraphLevels?.[index]??block.numberingLevel??Math.max(0,linked));
      });
    } else if (source && selection.every(block => block.numberingId === source && block.listType === command.listType)) {
      edits = [];
    } else {
      create = { listType: command.listType };
      edits = selection.map(block => edit(block, undefined, block.listType === command.listType ? block.numberingLevel : 0));
    }
  } else if (action === 'level') {
    if (command.targetLevel !== undefined) {
      if (command.delta !== undefined || !Number.isInteger(command.targetLevel) || command.targetLevel<0 || command.targetLevel>8)
        throw new TypeError('Select a DOCX list level from 1 to 9');
    } else if (command.delta !== -1 && command.delta !== 1) throw new TypeError('DOCX list levels can move by one level');
    edits = selection.flatMap(block => {
      const currentLevel=block.numberingLevel ?? 0;
      const nextLevel = command.targetLevel ?? currentLevel + (command.delta ?? 0);
      const levels = block.numberingId ? instances.get(block.numberingId)?.levels ?? [] : [];
      const target = levels.find(item => item.index === nextLevel);
      if (!target || nextLevel === currentLevel) return [];
      const value: WordNumberingChange = edit(block, block.numberingId, nextLevel);
      // Move a linked heading with its list level without restyling paragraphs
      // whose style did not come from this list in the first place.
      const owner = levels.find(item => item.index === currentLevel)?.paragraphStyleId;
      if (owner && owner===block.styleId && target.paragraphStyleId &&
        ast.word.styles.some(s=>s.id===target.paragraphStyleId && s.type==='paragraph')) value.styleId=target.paragraphStyleId;
      return [value];
    });
  } else {
    if (firstParagraph.listType !== 'number' || !source
        || selection.some(block => block.numberingId !== source || (block.numberingLevel ?? 0) < level)) {
      throw new Error('Select a single DOCX numbered list sequence');
    }
    const sequence = [...selection];
    for (let position = end + 1; position < blocks.length; position += 1) {
      const block = blocks[position];
      if (block?.type !== 'paragraph' || block.numberingId !== source || (block.numberingLevel ?? 0) < level) break;
      sequence.push(block);
    }
    if (action === 'restart') {
      if (command.start===undefined || !Number.isSafeInteger(command.start) || command.start < 0 || command.start > 2_147_483_647) {
        throw new TypeError('DOCX numbering start must be an integer between 0 and 2147483647');
      }
      // A new numId starts all counters from their definitions. Retain the visible
      // parent prefix, while resetting the target level and its subordinate counters.
      const starts = { [level]: command.start };
      const counters = countersFor(firstParagraph);
      for (let i = 0; i < level; i++) {
        const count = counters?.[i];
        if (count!==undefined && Number.isSafeInteger(count)) starts[i] = count;
      }
      create = { source, starts };
      restarted = sequence;
      edits = sequence.map(block => edit(block));
    } else {
      const previous = blocks.slice(0, index).findLast(block => block.type === 'paragraph' && block.listType === 'number'
        && sequence.every(item => hasLevel(block.numberingId, item.numberingLevel ?? 0)));
      edits = previous?.type==='paragraph' && previous.numberingId !== source ? sequence.map(block => edit(block, previous.numberingId)) : [];
    }
  }
  if (!edits.length) return { ast, changed: false, skipWrite: true, changedNodeIds: [], structuralChanges: [] };
  const continuations = restarted || (create?.levels && command.scope)
    ? preserveFollowingCounters(ast.word.blocks, restarted ?? selection, instances, edits) : [];
  const changedNodeIds = Object.freeze(edits.map(({ nodeId }: { nodeId: string }) => nodeId));
  // The writer allocates numbering instances before editing the paragraphs.
  // Bind both the selected run and its following counters to this snapshot.
  if (create?.levels) freezeItems(create.levels);
  if (create?.starts) Object.freeze(create.starts);
  for (const item of continuations) Object.freeze(item.starts);
  const writeCommand = bindDerivedPlan(ast, { kind: 'word.applyListEdits',
    edits: freezeItems(edits), ...optionalField('create',create && Object.freeze(create)),
    continuations: freezeItems(continuations) });
  return Object.freeze({ ast, changed: true, reparseAfterWrite: true, changedNodeIds,
    structuralChanges: Object.freeze(changedNodeIds.map((nodeId: string) => Object.freeze({ kind: 'replace', nodeId }))),
    inverse: Object.freeze({ kind: 'docx.internal.restore', commandKind: command.kind }),
    writeCommand,
  });
}

function freezeItems<T>(items: readonly T[]) {
  for (const item of items) Object.freeze(item);
  return Object.freeze(items);
}

// Removing paragraphs from a numId changes later counters even across ordinary paragraphs.
// Reuse the old instance until a visible number would drift. At that point continue the
// original abstract definition with local starts, leaving other instances unmodified.
function preserveFollowingCounters(blocks: readonly DocxBlock[], selection: DocxParagraph[], instances: Map<string, ListInstance>, edits: WordNumberingChange[]) {
  const changed = new Set(selection.map(p => p.id));
  const sources = new Map<string, {definitions:Map<number,ListLevel>;counters:(number|undefined)[];
    starts:Record<number,number>;affected?:boolean;continuation?:number}>();
  for (const p of selection) {
    const instance = p.numberingId && instances.get(p.numberingId);
    if (instance && countersFor(p)) sources.set(instance.id, {
      definitions: new Map(instance.levels.map(def => [def.index, def])), counters: [], starts: {},
    });
  }
  const continuations: WordListInstance[] = [];
  if (!sources.size) return continuations;
  function visit(blocks: readonly DocxBlock[]) {
    for (const p of blocks) {
      if (p.type === 'table') {
        for (const row of p.rows) for (const cell of row.cells) visit(cell.blocks);
        continue;
      }
      if (p.type !== 'paragraph' || !p.numberingId) continue;
      const state = sources.get(p.numberingId);
      if (!state) continue;
      if (changed.has(p.id)) { state.affected = true; continue; }
      const expected = countersFor(p);
      if (!state.affected) {
        if (expected) state.counters = expected.slice();
        continue;
      }
      const level = p.numberingLevel ?? 0;
      const def = state.definitions.get(level);
      if (!def || !expected || def.format === 'bullet') continue;
      const counters = state.counters;
      const start = (index: number) => state.starts[index] ?? state.definitions.get(index)?.start ?? 1;
      for (let deeper = level + 1; deeper < counters.length; deeper++) {
        const restart = state.definitions.get(deeper)?.restartAfterLevel;
        if (restart !== null && level <= (restart ?? deeper - 1)) counters[deeper] = undefined;
      }
      counters[level] = (counters[level] ?? start(level) - 1) + 1;
      const references = [...def.levelText.matchAll(/%([1-9])/gu)].map(match => Number(match[1]) - 1);
      // Use the same implicit parent starts as the list marker renderer.
      for (const i of references) if (i < level && state.definitions.has(i)) counters[i] ??= start(i);
      if (references.some(i => (counters[i] ?? start(i)) !== (expected[i] ?? state.definitions.get(i)?.start ?? 1))) {
        const starts: Record<number, number> = {};
        for (let i = 0; i <= level; i++) {
          const count = expected[i];
          if (count!==undefined && Number.isSafeInteger(count) && count !== state.definitions.get(i)?.start) starts[i] = count;
        }
        state.starts = starts;
        state.counters = [];
        state.counters[level] = expected[level];
        for (const i of references) if (i < level && state.definitions.has(i)) state.counters[i] = start(i);
        state.continuation = continuations.length;
        continuations.push({ source: p.numberingId, starts });
      }
      if (state.continuation !== undefined) edits.push({ ...edit(p), continuation: state.continuation });
    }
  }
  visit(blocks);
  return continuations;
}

function countersFor(block:DocxParagraph) {
  return block.listMarker?.kind==='text' ? block.listMarker.fieldCounters : undefined;
}

function edit(block: DocxParagraph, numberingId?: string, level = block.numberingLevel ?? 0) {
  return { paragraphId: block.id, nodeId: block.meta.nodeId, ...optionalField('numberingId', numberingId), level };
}
