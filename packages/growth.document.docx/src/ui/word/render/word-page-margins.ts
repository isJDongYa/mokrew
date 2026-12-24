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
import type { WordPageState } from './word-continuation.js';
import { element } from '@mokrew/workbench/ui/elements';
import { isList, numeric, object, type Fields } from '@mokrew/contracts/field-values';
import { predefinedWordPageBorder } from '../../word-page-art-borders.js';

type Paper = {
  node: HTMLElement; section: Fields; margin: { top: number; left: number; bottom: number; right: number };
  first: boolean; blank: boolean;
};
type TextColumns = { section: Fields; container: HTMLElement; blocks: HTMLElement[] };
type LineNumbering = { restart: unknown; start: number; countBy: number; distance: number };
type NumberScope = { page: number; section: Fields; next: number };

const sides = ['top', 'left', 'bottom', 'right'] as const;
const cssStroke = new Map([['single','solid'], ['thick','solid'], ['double','double'], ['dashed','dashed'], ['dotted','dotted']]);
type BorderImage = (resource: string) => Promise<string>;
const imageResource = (value: unknown): string => {
  const id = object(value).resourceId;
  return typeof id === 'string' ? id : '';
};
const px = (points: number) => points * 4 / 3;

function drawPageBorder(paper: Paper, flags:Fields, loadImage?: BorderImage): void {
  const properties = object(object(paper.section.pageLayout).pageBorders);
  if (properties.display === 'firstPage' && !paper.first || properties.display === 'notFirstPage' && paper.first) return;
  const edges = object(properties.edges);
  const regions = sides.map(side => {
    const edge = object(edges[side]);
    const style = String(edge.style);
    const pattern = cssStroke.get(style);
    const image = imageResource(edge.image) || predefinedWordPageBorder(style, side);
    const cornerNames = side === 'top' ? ['topLeft', 'topRight'] : side === 'bottom' ? ['bottomLeft', 'bottomRight'] : [];
    const corners = cornerNames.map(name => {
      const neighbour = name.endsWith('Left') ? 'left' : 'right';
      const stock = object(edges[neighbour]).style === style && !imageResource(edge.image)
        ? predefinedWordPageBorder(style, name) : '';
      return [name, imageResource(edge[name]) || stock] as const;
    });
    const bordersArt = image || corners.some(([,id]) => id);
    const width = bordersArt ? Math.max(1, Math.min(31, numeric(edge.sizeValue ?? 12)))
      : pattern ? Math.max(.25, Math.min(12, numeric(edge.size ?? .5))) : 0;
    const distance = width ? Math.max(0, Math.min(31, numeric(edge.space))) : 0;
    let limit=paper.margin[side];
    if (side==='top' || side==='bottom') {
      const header=side==='top';
      const region=paper.node.querySelector<HTMLElement>(header?'header.word-page-story':'footer.word-page-story');
      const exclude=header?flags.bordersDoNotSurroundHeader:flags.bordersDoNotSurroundFooter;
      if (!exclude && region && !region.hasAttribute('data-empty') && region.childElementCount) {
        const position=parseFloat(region.style[side]);
        if (Number.isFinite(position)) limit=Math.min(limit,position);
      }
    }
    const align=flags.alignBordersAndEdges && (side==='left'||side==='right') &&
      paper.node.querySelector(':scope > table, :scope > p[data-word-borders]');
    const inset = properties.offsetFrom === 'page' ? px(distance) : Math.max(0, limit - px((align?0:distance) + width));
    return { side, edge, style, pattern, image, corners, width, inset };
  });
  if (regions.every(({width}) => width === 0)) return;
  const border = element('div', 'word-page-border');
  border.dataset.wordPageBorder = String(properties.offsetFrom ?? 'text');
  border.dataset.wordBorderLayer = properties.zOrder === 'back' ? 'back' : 'front';
  border.setAttribute('aria-hidden', 'true');
  const paint = (resource: string, marker: string, placement: Fields, repeat: string, scaling: string) => {
    const tile = element('span');
    tile.dataset.wordPageBorderArt = marker;
    Object.assign(tile.style, { position:'absolute', backgroundRepeat:repeat, backgroundSize:scaling, ...placement });
    if (resource.startsWith('/office-art-borders/')) {
      tile.style.backgroundImage = 'url(' + JSON.stringify(resource) + ')';
      const loading = element('img');
      loading.src = resource;
      loading.alt = '';
      loading.hidden = true;
      tile.append(loading);
    } else void loadImage?.(resource).then(url => { tile.style.backgroundImage = 'url(' + JSON.stringify(url) + ')' }).catch(() => {});
    border.append(tile);
  };
  for (const { side, edge, style, pattern, image, corners, width, inset } of regions) {
    border.style.setProperty(side, inset + 'px');
    if (!width) continue;
    border.setAttribute('data-border-' + side, style);
    const ink = edge.resolvedColor ?? edge.color;
    const color = typeof ink === 'string' && /^[\dA-F]{6}$/iu.test(ink) ? '#' + ink : 'currentColor';
    if (pattern && !image) border.style.setProperty('border-' + side, width + 'pt ' + pattern + ' ' + color);
    const horizontal = side === 'top' || side === 'bottom';
    const extent = width + 'pt';
    if (image) {
      const [from,to] = corners.map(([,id]) => id ? extent : '0');
      const trim = (boundary: 'top' | 'bottom') => {
        const neighbour = regions.find(region => region.side === boundary);
        return neighbour?.corners.some(([name, id]) => id && name.toLowerCase().endsWith(side)) ? neighbour.width + 'pt' : '0';
      };
      const placement = horizontal ? { left:from, right:to, height:extent } : { top:trim('top'), bottom:trim('bottom'), width:extent };
      paint(image, side, { [side]:'0', ...placement }, horizontal ? 'repeat-x' : 'repeat-y', horizontal ? 'auto 100%' : '100% auto');
    }
    for (const [name,id] of corners) if (id) {
      paint(id, name, { [side]:'0', [name.endsWith('Left') ? 'left' : 'right']:'0', width:extent, height:extent }, 'no-repeat', 'contain');
    }
  }
  paper.node.setAttribute('data-word-bordered', '');
  paper.node.append(border);
}

function numbering(section: Fields): LineNumbering | undefined {
  const raw = object(object(section.pageLayout).lineNumbering);
  const countBy = numeric(raw.countBy);
  if (!Number.isSafeInteger(countBy) || countBy < 1) return undefined;
  return { restart: raw.restart, countBy, start: Math.max(0, numeric(raw.start)) + 1, distance: px(numeric(raw.distance ?? 9)) };
}

export function visibleLines(paragraph: HTMLElement): number[] {
  const wrapped = [...paragraph.querySelectorAll<HTMLElement>(':scope > .word-wrap-line')];
  if (wrapped.length) return wrapped.map(line => {
    const rect = line.getBoundingClientRect();
    return rect.top + rect.height / 2;
  });
  const style = getComputedStyle(paragraph);
  const lineHeight = parseFloat(style.lineHeight) || (parseFloat(style.fontSize) || 14) * 1.15;
  const slots: number[] = [];
  const range = document.createRange();
  const add = (rects: DOMRectList) => {
    for (const rect of rects) if (rect.height > .1) slots.push((rect.top + rect.bottom) / 2);
  };
  function collect(node: Node): void {
    if (node instanceof Text) {
      if (node.length) { range.selectNodeContents(node); add(range.getClientRects()) }
      return;
    }
    if (node instanceof HTMLElement) {
      if (node.matches('button,[data-word-list-marker],[data-word-comment-mark],.word-comment-rail,.word-floating-origin')) return;
      if (node.matches('[data-word-inline-length],br')) { add(node.getClientRects()); return }
    }
    for (const child of node.childNodes) collect(child);
  }
  for (const child of paragraph.childNodes) collect(child);
  const lines: number[] = [];
  for (const slot of slots.sort((a, b) => a - b)) {
    if (slot - (lines.at(-1) ?? -Infinity) > lineHeight * .55) lines.push(slot);
  }
  if (lines.length) return lines;
  const rect = paragraph.getBoundingClientRect();
  return rect.height > .1 ? [rect.top + Math.min(lineHeight, rect.height) / 2] : [];
}

function bodyColumns(paper: Paper, sections: Map<unknown, Fields>): TextColumns[] {
  const groups: TextColumns[] = [];
  const blocks: HTMLElement[] = [];
  const bodyBlock = (node: Element): node is HTMLElement => node instanceof HTMLElement && (node.tagName === 'P'
    || node.tagName === 'TABLE' || node.tagName === 'FIGURE' || node.tagName === 'IMG');
  function flush(): void {
    if (blocks.length) groups.push({ section: paper.section, container: paper.node, blocks: blocks.splice(0) });
  }
  for (const child of paper.node.children) {
    if (child instanceof HTMLElement && child.classList.contains('word-section-flow')) {
      flush();
      const section = sections.get(child.dataset.wordSection) ?? paper.section;
      for (const column of child.children) if (column instanceof HTMLElement) {
        groups.push({ section, container: column, blocks: [...column.children].filter(bodyBlock) });
      }
    } else if (bodyBlock(child)) blocks.push(child);
  }
  flush();
  return groups;
}

export function paintWordPageMargins(word: Fields, papers: readonly Paper[], viewport: HTMLElement, loadImage?: BorderImage,
  resume?:WordPageState, checkpoint?:WordPageState): void {
  const sections = new Map((isList(word.sections) ? word.sections.map(object) : []).map(section => [section.id, section]));
  const retained=resume?.numbering.lines;
  const countedTables = new Set<string>(retained?.countedTables);
  const section=retained && sections.get(retained.sectionId);
  let cursor: NumberScope | undefined=section && retained ? {page:-1,section,next:retained.next} : undefined;
  const measure = element('div', 'word-measure');
  const measureLabels = [...sections.values()].some(section => numbering(section)) || papers.some(paper => numbering(paper.section));
  if (measureLabels) viewport.append(measure);
  try {
    for (const [index, paper] of papers.entries()) {
      drawPageBorder(paper, object(object(word.settings).flags), loadImage);
      if (paper.blank || !measureLabels) continue;
      const groups = bodyColumns(paper, sections);
      if (!groups.some(group => numbering(group.section))) { cursor = undefined; continue }
      measure.append(paper.node);
      const origin = paper.node.getBoundingClientRect();
      const rail = element('div', 'word-line-numbers');
      rail.setAttribute('aria-hidden', 'true');
      for (const { section, container, blocks } of groups) {
        const format = numbering(section);
        if (!format) { cursor = undefined; continue }
        if (!cursor || format.restart === 'newPage' && cursor.page !== index || format.restart === 'newSection' && cursor.section !== section) {
          cursor = { page: index, section, next: format.start };
        }
        cursor.page = index;
        cursor.section = section;
        const area = container.getBoundingClientRect();
        const direction = getComputedStyle(container).direction;
        for (const block of blocks) {
          if (block.tagName !== 'P') {
            const key = block.dataset.wordTable;
            if (!key || !countedTables.has(key)) cursor.next++;
            if (key) countedTables.add(key);
            continue;
          }
          if (block.hasAttribute('data-word-suppress-lines')) continue;
          const right = direction === 'rtl' || block.dir === 'rtl';
          const edge = right ? area.right + (container === paper.node ? -paper.margin.right : 0) + format.distance
            : area.left + (container === paper.node ? paper.margin.left : 0) - format.distance;
          for (const y of visibleLines(block)) {
            const value = cursor.next++;
            if (value % format.countBy) continue;
            const mark = element('span', 'word-line-number');
            mark.dataset.wordLineNumber = String(value);
            if (block.dataset.paragraph) mark.dataset.wordLineSource = block.dataset.paragraph;
            mark.style.top = y - origin.top + 'px';
            mark.style.left = edge - origin.left + 'px';
            if (right) mark.dataset.rightToLeft = '';
            rail.append(mark);
          }
        }
      }
      if(checkpoint && checkpoint.completed===(resume?.completed??0)+index+1 && cursor){
        checkpoint.numbering.lines={sectionId:String(cursor.section.id),next:cursor.next,countedTables:[...countedTables]};
      }
      if (rail.childElementCount) paper.node.append(rail);
      paper.node.remove();
    }
  } finally { measure.remove() }
}
