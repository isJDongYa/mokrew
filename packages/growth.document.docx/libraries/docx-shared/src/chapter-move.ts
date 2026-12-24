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
interface Block {
  type: string;
  id?: string;
  outlineLevel?: number;
  parentContentControlId?: string;
  rows?: readonly { cells: readonly { blocks: readonly Block[] }[] }[];
}
interface Section { startBlockIndex: number; endBlockIndex: number }
interface Marker { startParagraphId?: string; endParagraphId?: string; referenceParagraphId?: string }
interface Structure {
  blocks?: readonly Block[];
  sections?: readonly Section[];
  bookmarks?: readonly Marker[];
  comments?: readonly Marker[];
  trackChanges?: boolean;
  settings?: { documentProtection?: { enforcement?: boolean } };
}

type Position = 'before' | 'after';
const editable = 'Choose an editable DOCX chapter and a location in the same section';
const peer = 'Move a DOCX chapter next to a heading of the same level in its section';
const crossing = 'The selected chapter would split a DOCX bookmark or comment range';
const key = (id: string) => id.trim().toLowerCase();

// Resolve boundaries against a single snapshot. The view only submits public
// heading IDs. The editor recomputes the internal write anchors on its own AST.
export function chapterMoves(word: Structure) {
  const blocks = word.blocks ?? [];
  const locations = new Map<string, number>();
  function indexBlock(block: Block, index: number) {
    if (block.type === 'paragraph' && block.id) locations.set(key(block.id), index);
    if (block.type === 'table') for (const row of block.rows ?? []) for (const cell of row.cells)
      for (const child of cell.blocks) indexBlock(child, index);
  }
  blocks.forEach(indexBlock);
  const locked = word.trackChanges || word.settings?.documentProtection?.enforcement;
  const locate = (id?: string) => id ? locations.get(key(id)) : undefined;
  const marks = [...word.bookmarks ?? [], ...word.comments ?? []].map(mark =>
    [locate(mark.startParagraphId), locate(mark.endParagraphId), locate(mark.referenceParagraphId)] as const);
  function heading(id: string) {
    const index = locate(id);
    if (index === undefined) return;
    const block = blocks[index];
    if (!block?.id || block.type !== 'paragraph' || block.parentContentControlId || typeof block.outlineLevel !== 'number'
      || block.outlineLevel < 0 || block.outlineLevel > 8) return;
    const section = word.sections?.find(s => s.startBlockIndex <= index && index < s.endBlockIndex);
    if (section) return { index, section, id: block.id, level: block.outlineLevel };
    return undefined;
  }
  function endOf({ index, level, section }: NonNullable<ReturnType<typeof heading>>) {
    for (let at = index + 1; at < section.endBlockIndex; at++) {
      const next = blocks[at]?.outlineLevel;
      if (typeof next === 'number' && next <= level) return at;
    }
    return section.endBlockIndex;
  }
  function source(id: string) {
    if (locked) return { error: editable } as const;
    const start = heading(id);
    if (!start) return { error: peer } as const;
    const end = endOf(start);
    const includes = (index?: number) => index !== undefined && index >= start.index && index < end;
    for (const [from, to, reference] of marks) {
      if (includes(from) !== includes(to) || reference !== undefined && includes(from) !== includes(reference))
        return { error: crossing } as const;
    }
    return { ...start, end };
  }
  function plan(sourceId: string, targetId: string, position: Position) {
    if (position !== 'before' && position !== 'after') return { error: editable } as const;
    const chapter = source(sourceId);
    if ('error' in chapter) return { error: chapter.error };
    const destination = heading(targetId);
    if (!destination || chapter.level !== destination.level || chapter.index === destination.index
      || chapter.section !== destination.section) return { error: peer } as const;
    const insert = position === 'before' ? destination.index : endOf(destination);
    const { index: start, end, section } = chapter;
    if (insert >= start && insert <= end)
      return { error: 'The DOCX chapter is already at the requested position' } as const;
    for (const [from, to] of marks) {
      if (from !== undefined && to !== undefined && from < start && end <= to && (insert <= from || insert > to))
        return { error: crossing } as const;
    }
    return {
      command: { kind: 'word.moveChapter' as const, sourceHeadingId: chapter.id, targetHeadingId: destination.id, position },
      start, end, endBeforeId: end < section.endBlockIndex ? blocks[end]?.id : undefined,
      insertBeforeId: insert < section.endBlockIndex ? blocks[insert]?.id : undefined,
    };
  }
  function adjacent(id: string, step: -1 | 1) {
    const block = heading(id);
    if (!block || locked) return;
    const { section, index, level } = block;
    for (let at = index + step; at >= section.startBlockIndex && at < section.endBlockIndex; at += step) {
      const candidate = blocks[at];
      if (!candidate?.id || typeof candidate.outlineLevel !== 'number' || candidate.outlineLevel > level) continue;
      const result = plan(id, candidate.id, step > 0 ? 'after' : 'before');
      if ('command' in result) return result.command;
      return;
    }
    return undefined;
  }
  return { available: (id: string) => !('error' in source(id)), plan, adjacent };
}
