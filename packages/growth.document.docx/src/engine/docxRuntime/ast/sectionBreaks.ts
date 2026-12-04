// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { findParagraphLocation, replaceParagraph, stripBlockMetadata, stripSectionMetadata } from './documentTree.js';

const sectionStarts = new Set(['continuous', 'nextPage', 'oddPage', 'evenPage']);

export function applyDocxSectionBreakCommand(ast, command) {
  if (command.kind === 'word.insertHardBreak') return insertHardBreak(ast, command);
  const insert = command.kind === 'word.insertSectionBreak';
  if (!insert && command.kind !== 'word.deleteSectionBreak') return;
  const { sections, blocks } = ast.word;
  let index;
  let replacement;
  let inverse;
  if (insert) {
    if (!sectionStarts.has(command.sectionStart)) throw new TypeError('Invalid DOCX section start');
    const paragraphId = command.paragraphId ?? command.afterParagraphId;
    const paragraphIndex = blocks.findIndex(block => block.type === 'paragraph' && block.id.toLowerCase() === paragraphId?.toLowerCase());
    if (paragraphIndex < 0) throw new Error('DOCX section breaks require a body paragraph');
    index = sections.findIndex(section => paragraphIndex >= section.startBlockIndex && paragraphIndex < section.endBlockIndex);
    const original = sections[index];
    const paragraph = blocks[paragraphIndex];
    const offset = command.offset;
    if (offset !== undefined && (!Number.isSafeInteger(offset) || offset < 0 || offset > paragraph.text.length)) {
      throw new RangeError('DOCX section break offset is outside the paragraph');
    }
    if (!original || index < sections.length - 1 && paragraphIndex + 1 === original.endBlockIndex && (offset === undefined || offset === paragraph.text.length)) {
      throw new Error('This paragraph already ends a DOCX section');
    }
    if (offset !== undefined) {
      const ids = Object.freeze([paragraph.meta.nodeId, original.meta.nodeId]);
      return Object.freeze({ changed: true, reparseAfterWrite: true, changedNodeIds: ids,
        structuralChanges: Object.freeze([Object.freeze({ kind: 'insert', nodeId: original.meta.nodeId, offset })]),
        inverse: Object.freeze({ kind: 'docx.internal.restore', commandKind: command.kind }),
        ast: Object.freeze({ ...ast, sectionBreakEdits: Object.freeze([Object.freeze({ ...command, paragraphId: paragraph.id })]) }),
      });
    }
    const end = paragraphIndex + 1;
    const { pageNumberStart: _start, ...followingLayout } = original.pageLayout;
    replacement = [Object.freeze({ ...original, endBlockIndex: end }), Object.freeze({
      ...original, startBlockIndex: end, pageLayout: Object.freeze({ ...followingLayout, sectionStart: command.sectionStart }),
    })];
    inverse = { kind: 'word.deleteSectionBreak', sectionId: original.id };
  } else {
    index = sections.findIndex(section => section.id.toLowerCase() === command.sectionId?.toLowerCase());
    if (index < 0 || index >= sections.length - 1) throw new Error('Select a removable DOCX section break');
    const previous = sections[index];
    const following = sections[index + 1];
    const retainStories = (stories, predecessors) => Object.freeze(stories.map(story => Object.freeze({ ...story,
      inherited: story.inherited && !predecessors.some(item => item.type === story.type && item.inherited === false),
    })));
    replacement = [Object.freeze({ ...following, startBlockIndex: previous.startBlockIndex,
      pageLayout: Object.freeze({ ...following.pageLayout, sectionStart: previous.pageLayout.sectionStart }),
      headers: retainStories(following.headers, previous.headers),
      footers: retainStories(following.footers, previous.footers),
    })];
    inverse = { kind: 'docx.internal.restore', commandKind: command.kind };
  }
  const updated = Object.freeze([...sections.slice(0, index), ...replacement, ...sections.slice(index + (insert ? 1 : 2))]
    .map((section, position) => position < index ? section : Object.freeze({ ...section, id: 'word:section:' + position,
      meta: createNodeMeta({ ...section.meta, nodeId: 'docx:word:section:' + position, dirtyState: 'modified' }),
    })));
  const ids = Object.freeze(updated.slice(index).map(section => section.meta.nodeId));
  const nodeId = 'docx:word:section:' + index;
  return Object.freeze({ changed: true, changedNodeIds: ids,
    structuralChanges: Object.freeze([Object.freeze({ kind: insert ? 'insert' : 'remove', nodeId })]), inverse: Object.freeze(inverse),
    ast: Object.freeze({ ...ast, meta: createNodeMeta({ ...ast.meta, dirtyState: 'modified' }),
      word: Object.freeze({ ...ast.word, sections: updated }),
      projectionWord: Object.freeze({ ...ast.projectionWord, sections: stripSectionMetadata(updated) }),
      sectionBreakEdits: Object.freeze([Object.freeze({ ...command })]), dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...ids])]),
    }),
  });
}

function insertHardBreak(ast, command) {
  const location = typeof command.paragraphId === 'string' ? findParagraphLocation(ast.word.blocks, command.paragraphId) : undefined;
  if (!location || location.container !== ast.word.blocks) throw new Error('DOCX page and column breaks require a body paragraph');
  const { paragraph, index } = location;
  const { offset } = command;
  if (!Number.isSafeInteger(offset) || offset < 0 || offset > paragraph.text.length) throw new RangeError('DOCX break offset is outside the paragraph');
  const breakType = command.breakType === 'blank' ? 'page' : command.breakType;
  if (breakType !== 'page' && breakType !== 'column') throw new TypeError('Invalid DOCX hard break');
  const count = command.breakType === 'blank' && (index < ast.word.blocks.length - 1 || offset < paragraph.text.length) ? 2 : 1;
  const markers = Array.from({ length: count }, () => Object.freeze({ text: '\n', break: Object.freeze({ kind: breakType, source: 'br' }) }));
  const runs = [];
  let position = 0;
  let inserted = false;
  for (const run of paragraph.runs) {
    const end = position + run.text.length;
    if (!inserted && offset < end) {
      if (offset > position && (run.field || run.math || run.drawing || run.ruby || run.revision)) {
        throw new Error('The break cannot split a protected DOCX inline object');
      }
      if (offset > position) runs.push(Object.freeze({ ...run, text: run.text.slice(0, offset - position) }));
      runs.push(...markers, Object.freeze({ ...run, text: run.text.slice(offset - position) }));
      inserted = true;
    } else runs.push(run);
    position = end;
  }
  if (!inserted) runs.push(...markers);
  const nodeId = paragraph.meta.nodeId;
  const blocks = replaceParagraph(ast.word.blocks, paragraph.id, Object.freeze({ ...paragraph,
    text: paragraph.text.slice(0, offset) + '\n'.repeat(count) + paragraph.text.slice(offset), runs: Object.freeze(runs),
    meta: createNodeMeta({ ...paragraph.meta, dirtyState: 'modified' }),
  }));
  const bookmarks = Object.freeze(ast.word.bookmarks.map(item => Object.freeze({ ...item,
    startOffset: item.startParagraphId === paragraph.id && item.startOffset > offset ? item.startOffset + count : item.startOffset,
    endOffset: item.endParagraphId === paragraph.id && item.endOffset > offset ? item.endOffset + count : item.endOffset,
  })));
  return Object.freeze({ changed: true, changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind: 'insert', nodeId, offset })]),
    inverse: Object.freeze({ kind: 'docx.internal.restore', commandKind: command.kind }),
    ast: Object.freeze({ ...ast, meta: createNodeMeta({ ...ast.meta, dirtyState: 'modified' }),
      word: Object.freeze({ ...ast.word, blocks, bookmarks }),
      projectionWord: Object.freeze({ ...ast.projectionWord, blocks: stripBlockMetadata(blocks), bookmarks }),
      sectionBreakEdits: Object.freeze([Object.freeze({ ...command, paragraphId: paragraph.id, breakType, count })]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
  });
}
