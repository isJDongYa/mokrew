// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/ast/paragraphLifecycle.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import {
  findParagraphLocation,
  replaceBlockContainer,
  stripBlockMetadata,
  stripSectionMetadata,
} from './documentTree.js';

export function applyDocxParagraphLifecycleCommand(ast, command) {
  // The XML writer preserves the insertion order when body content follows the final section properties.
  const lastSection = ast.word.sections.at(-1);
  if (lastSection && lastSection.endBlockIndex < ast.word.blocks.length) return undefined;
  if (command.kind === 'word.insertParagraph') return insertParagraph(ast, command);
  if (command.kind === 'word.deleteParagraph') return deleteParagraph(ast, command);
  return undefined;
}

function insertParagraph(ast, command) {
  if (typeof command.text !== 'string') throw new TypeError('DOCX paragraph text must be a string');
  if (command.text.length > 5_000_000) throw new RangeError('DOCX paragraph text is too long');
  const id = command.paragraphId === undefined
    ? nextParagraphId(ast.word.blocks)
    : validatedNewParagraphId(ast.word.blocks, command.paragraphId);
  const location = command.afterParagraphId === undefined
    ? undefined
    : findParagraphLocation(ast.word.blocks, command.afterParagraphId);
  if (command.afterParagraphId !== undefined && !location) {
    throw new Error(`DOCX paragraph was not found: ${command.afterParagraphId}`);
  }
  const style = command.styleId === undefined
    ? undefined
    : ast.word.styles.find(({ id: styleId }) => styleId === command.styleId);
  const runFormat = style?.run ?? {};
  const paragraphFormat = Object.freeze({ ...(style?.paragraph ?? {}), ...(command.styleId ? { styleId: command.styleId } : {}) });
  const directParagraphFormat = Object.freeze(command.styleId ? { styleId: command.styleId } : {});
  const runs = Object.freeze([Object.freeze({ text: command.text, ...runFormat })]);
  const paragraph = Object.freeze({
    type: 'paragraph', id, text: command.text, runs,
    paragraphFormat, directParagraphFormat,
    ...(command.styleId ? { styleId: command.styleId } : {}),
    meta: dirtyNodeMeta(id),
  });
  const container = location?.container ?? ast.word.blocks;
  const insertionIndex = location ? location.index + 1 : container.length;
  const nextContainer = Object.freeze([
    ...container.slice(0, insertionIndex), paragraph, ...container.slice(insertionIndex),
  ]);
  const blocks = replaceBlockContainer(ast.word.blocks, container, nextContainer);
  return lifecycleChange(ast, blocks, {
    command: Object.freeze({
      kind: command.kind,
      ...(location ? { afterParagraphId: location.paragraph.id } : {}),
      text: command.text,
      ...(command.styleId ? { styleId: command.styleId } : {}),
      paragraphId: id,
    }),
    nodeId: paragraph.meta.nodeId,
    structuralKind: 'insert',
    inverse: Object.freeze({ kind: 'word.deleteParagraph', paragraphId: id }),
    blockIndex: insertionIndex,
  });
}

function deleteParagraph(ast, command) {
  const location = findParagraphLocation(ast.word.blocks, command.paragraphId);
  if (!location) throw new Error(`DOCX paragraph was not found: ${command.paragraphId}`);
  if (paragraphCount(ast.word.blocks) <= 1) throw new Error('A DOCX document must retain at least one paragraph');
  if (!isSimpleParagraph(location.paragraph)) return undefined;
  // Deleting a section break changes the section metadata. Reparse the edited XML in that case.
  if (location.container === ast.word.blocks
    && ast.word.sections.slice(0, -1).some(section => section.endBlockIndex === location.index + 1)) return undefined;
  const previous = location.container[location.index - 1];
  if (previous && previous.type !== 'paragraph') return undefined;
  if (!previous && location.container !== ast.word.blocks) return undefined;

  const nextContainer = Object.freeze(location.container.filter((_, index) => index !== location.index));
  const blocks = replaceBlockContainer(ast.word.blocks, location.container, nextContainer);
  const paragraph = location.paragraph;
  const inverse = Object.freeze({
    kind: 'word.insertParagraph',
    ...(previous ? { afterParagraphId: previous.id } : {}),
    text: paragraph.text,
    ...(paragraph.styleId ? { styleId: paragraph.styleId } : {}),
    paragraphId: paragraph.id,
  });
  return lifecycleChange(ast, blocks, {
    command: Object.freeze({ kind: command.kind, paragraphId: paragraph.id }),
    nodeId: paragraph.meta.nodeId,
    structuralKind: 'remove',
    inverse,
    deletedParagraphId: paragraph.id,
    blockIndex: location.index,
  });
}

function lifecycleChange(ast, blocks, descriptor) {
  const rootMeta = dirtyMeta(ast.meta);
  const delta = blocks.length - ast.word.blocks.length;
  const sections = delta ? shiftSectionRanges(ast.word.sections, descriptor.blockIndex, delta) : ast.word.sections;
  const paragraphEdits = descriptor.deletedParagraphId === undefined
    ? ast.paragraphEdits
    : Object.freeze(ast.paragraphEdits.filter(({ paragraphId }) => (
      paragraphId.toLowerCase() !== descriptor.deletedParagraphId.toLowerCase()
    )));
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      word: Object.freeze({ ...ast.word, blocks, sections }),
      projectionWord: Object.freeze({
        ...ast.projectionWord,
        blocks: stripBlockMetadata(blocks),
        sections: delta ? stripSectionMetadata(sections) : ast.projectionWord.sections,
      }),
      paragraphEdits,
      blockStructureEdits: Object.freeze([...ast.blockStructureEdits, descriptor.command]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, descriptor.nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([descriptor.nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: descriptor.structuralKind, nodeId: descriptor.nodeId,
    })]),
    inverse: descriptor.inverse,
  });
}

function shiftSectionRanges(sections, blockIndex, delta) {
  const sectionIndex = sections.findIndex(item => blockIndex < item.endBlockIndex);
  const changedSection = sectionIndex === -1 ? sections.length - 1 : sectionIndex;
  return Object.freeze(sections.map((item, index) => index < changedSection ? item : Object.freeze({
    ...item,
    startBlockIndex: item.startBlockIndex + (index === changedSection ? 0 : delta),
    endBlockIndex: item.endBlockIndex + delta,
  })));
}

function isSimpleParagraph(paragraph) {
  if (paragraph.runs.length !== 1) return false;
  const run = paragraph.runs[0];
  return !run.revision && !run.math && !run.noteReference && !run.storyReferenceMark
    && !run.noteSeparatorMark && !run.dynamicBlock && !run.lastRenderedPageBreak
    && !run.symbol && !run.ruby && !run.break && !run.hyphen && !run.positionalTab
    && Object.keys(run.directFormat ?? {}).length === 0;
}

function paragraphCount(blocks) {
  let count = 0;
  for (const block of blocks) {
    if (block.type === 'paragraph') count += 1;
    else if (block.type === 'table') {
      for (const row of block.rows) for (const cell of row.cells) count += paragraphCount(cell.blocks);
    }
  }
  return count;
}

function nextParagraphId(blocks) {
  const used = paragraphIds(blocks);
  for (let value = 0xE1000000; value <= 0xFFFFFFFF; value += 1) {
    const candidate = value.toString(16).toUpperCase().padStart(8, '0');
    if (!used.has(candidate)) return `word:para:${candidate}`;
  }
  throw new Error('DOCX paragraph identifier space is exhausted');
}

function validatedNewParagraphId(blocks, value) {
  const match = /^word:para:([0-9a-f]{8})$/iu.exec(value);
  if (!match) throw new TypeError(`DOCX paragraph id is invalid: ${value}`);
  const normalized = match[1].toUpperCase();
  if (paragraphIds(blocks).has(normalized)) throw new Error(`DOCX paragraph id already exists: ${value}`);
  return `word:para:${normalized}`;
}

function paragraphIds(blocks, result = new Set()) {
  for (const block of blocks) {
    if (block.type === 'paragraph') result.add(block.id.slice('word:para:'.length).toUpperCase());
    else if (block.type === 'table') {
      for (const row of block.rows) for (const cell of row.cells) paragraphIds(cell.blocks, result);
    }
  }
  return result;
}

function dirtyNodeMeta(id) {
  return createNodeMeta({
    nodeId: `docx:${id}`,
    sourceAnchor: { containerId: 'docx-package', locator: 'word/document.xml' },
    extensionSlots: [],
    dirtyState: 'modified',
  });
}

function dirtyMeta(meta) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}
