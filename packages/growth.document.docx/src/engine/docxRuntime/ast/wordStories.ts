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
type StoryKind = 'body' | 'header' | 'footer' | 'footnote' | 'endnote' | 'comment' | 'text-box' | 'note-separator';
type StoryUse = { sectionId: string; sourceSectionId?: string; slot: string; inherited: boolean };
type StoryFrame = { drawingId: string; paragraphId?: string; sequence?: number };
type WordStory = {
  id: string;
  kind: StoryKind;
  partPath: string;
  blockIds: string[];
  anchorParagraphId?: string;
  ownerStoryId?: string;
  references?: StoryUse[];
  frames?: StoryFrame[];
};

type Drawing = {
  type?:string;
  id?: string;
  drawingId?: string;
  drawingKind?: string;
  text?: string;
  box?: {
    story?: number;
    sequence?: number;
    paragraphs?: { nativeId?: string }[];
  };
};
export type StoryBlock = {
  nativeId?:string;
  type:string;
  id?: string;
  runs?: readonly { image?: Drawing; text?: string }[];
  rows?: readonly { cells?: readonly { blocks?: readonly StoryBlock[] }[] }[];
  blocks?: readonly StoryBlock[];
};
type SeparateStory = { id: string; blocks: StoryBlock[]; paragraphId?: string; startParagraphId?: string };
type PageStory = { partPath: string; type: string; inherited?: boolean; blocks: StoryBlock[] };
type Slot = Pick<PageStory, 'type' | 'inherited' | 'partPath'>;
type Sections = readonly {id:string; headers?:readonly Slot[]; footers?:readonly Slot[]}[];
const origins = new WeakMap<Sections, Map<string, string>>();

// A reused part can be explicitly selected again in a later section. Follow
// contiguous inherited slots only, keeping the current AST's sections as key.
export function storySource(sections: Sections, sectionId: string, kind: 'header' | 'footer', slot: string) {
  let owners = origins.get(sections);
  if (!owners) {
    owners = new Map<string, string>();
    let prior = new Map<string,string>();
    for (const section of sections) {
      const next = new Map<string,string>();
      for (const side of ['header','footer'] as const) {
        for (const use of (side==='header'?section.headers:section.footers) ?? []) {
          const id = side+':'+use.type+':'+use.partPath;
          const source = use.inherited ? prior.get(id) : section.id;
          if (!source) continue;
          owners.set(section.id+':'+side+':'+use.type,source);
          next.set(id,source);
        }
      }
      prior = next;
    }
    origins.set(sections,owners);
  }
  return owners.get(sectionId+':'+kind+':'+slot);
}

type Word = {
  blocks: readonly StoryBlock[];
  sections: readonly { id: string; headers: PageStory[]; footers: PageStory[] }[];
  footnotes: SeparateStory[];
  endnotes: SeparateStory[];
  comments: SeparateStory[];
  noteSpecialStories: (SeparateStory & { noteType: 'footnote' | 'endnote'; kind: string })[];
};
type Package = {
  documentPart: string;
  relationshipSets: readonly {
    sourcePart?: string;
    relationships: readonly { type: string; targetMode: string; resolvedTarget: string }[];
  }[];
};

export function wordStories(word: Word, container: Package, blocksByStory?: Map<string, StoryBlock[]>): WordStory[] {
  const result: WordStory[] = [];
  const pageStories = new Map<string, WordStory>();
  const shapeStories = new Map<string, WordStory>();
  const related = container.relationshipSets.find(set => set.sourcePart === container.documentPart)?.relationships ?? [];

  function indexBlocks(blocks: readonly StoryBlock[], story: WordStory): void {
    for (const block of blocks) {
      if (block.id) story.blockIds.push(block.id);
      else story.blockIds.push(story.id + ':block:' + story.blockIds.length);
      for (const run of block.runs ?? []) {
        const shape = run.image;
        if (shape?.drawingKind !== 'text-box') continue;
        const drawingId = shape.drawingId ?? shape.id;
        if (drawingId === undefined) continue;
        const box = shape.box;
        const chain = box?.story === undefined ? drawingId : 'thread:' + box.story;
        const id = story.id + ':text-box:' + chain;
        let child = shapeStories.get(id);
        if (!child) {
          child = { id, kind: 'text-box', partPath: story.partPath, ownerStoryId: story.id, blockIds: [], frames: [] };
          shapeStories.set(id, child);
          blocksByStory?.set(id, []);
        }
        (child.frames ??= []).push({ drawingId, ...optionalField('paragraphId', block.id), ...optionalField('sequence', box?.sequence) });
        if (box?.paragraphs?.length) {
          for (const [ordinal, paragraph] of box.paragraphs.entries()) {
            const baseId = id + ':paragraph:' + (paragraph.nativeId ?? ordinal);
            const paragraphId = child.blockIds.includes(baseId) ? baseId + ':frame:' + drawingId : baseId;
            child.blockIds.push(paragraphId);
            blocksByStory?.get(id)?.push(Object.assign({ type: 'paragraph', text: '', runs: [], drawingId, ordinal },
              paragraph, { id: paragraphId }));
          }
        } else if (!box && shape.text) {
          const paragraphId = id + ':paragraph:0';
          child.blockIds.push(paragraphId);
          blocksByStory?.get(id)?.push(Object.assign({ id: paragraphId }, { type: 'paragraph', text: shape.text,
            drawingId, ordinal: 0, runs: [{ text: shape.text }] }));
        }
      }
      if (block.blocks) indexBlocks(block.blocks, story);
      for (const row of block.rows ?? []) for (const cell of row.cells ?? []) indexBlocks(cell.blocks ?? [], story);
    }
  }

  function add(kind: StoryKind, key: string, partPath: string, blocks: readonly StoryBlock[], anchorParagraphId?: string): WordStory {
    const story = { id: 'word:story:' + kind + (key ? ':' + key : ''), kind, partPath, blockIds: [],
      ...(anchorParagraphId ? { anchorParagraphId } : {}) };
    blocksByStory?.set(story.id, [...blocks]);
    indexBlocks(blocks, story);
    result.push(story);
    return story;
  }
  function relatedPart(type: string): string {
    return related.find(item => item.targetMode === 'Internal' && item.type.endsWith('/' + type))?.resolvedTarget.split(/[?#]/u, 1)[0]
      ?? container.documentPart.replace(/[^/]+$/u, type + '.xml');
  }

  add('body', '', container.documentPart, word.blocks);
  for (const section of word.sections) {
    for (const [kind, stories] of [['header', section.headers ?? []], ['footer', section.footers ?? []]] as const) {
      for (const data of stories) {
        const key = kind + ':' + data.partPath;
        let story = pageStories.get(key);
        if (!story) {
          story = add(kind, data.partPath, data.partPath, data.blocks);
          story.references = [];
          pageStories.set(key, story);
        }
        (story.references ??= []).push({ sectionId: section.id, ...optionalField('sourceSectionId', storySource(word.sections,section.id,kind,data.type)),
          slot: data.type, inherited: data.inherited === true });
      }
    }
  }
  for (const [kind, collection] of [['footnote','footnotes'],['endnote','endnotes'],['comment','comments']] as const) {
    const partPath = relatedPart(collection);
    for (const data of word[collection]) {
      add(kind, data.id, partPath, data.blocks, data.startParagraphId ?? data.paragraphId);
    }
  }
  for (const data of word.noteSpecialStories) {
    add('note-separator', data.noteType + ':' + data.kind + ':' + data.id, relatedPart(data.noteType + 's'), data.blocks);
  }
  for (const story of shapeStories.values()) {
    story.frames?.sort((first, second) => (first.sequence ?? 0) - (second.sequence ?? 0));
    result.push(story);
  }
  return result;
}
