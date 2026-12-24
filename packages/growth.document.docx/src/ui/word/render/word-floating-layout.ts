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
import { recordWordBreak, recordWordPlacement } from './word-page-metrics.js';
import { element } from '@mokrew/workbench/ui/elements';
import { measureWordFloatingTable, paintWordFloatingTable } from './word-floating-table.js';
import { isList, itemAt, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

type Point = { x: number; y: number };
type Edges = { left: number; top: number; right: number; bottom: number };
type Interval = readonly [number, number];
type References = Readonly<Record<string, Interval>>;
export type WordFloatingFrame = { picture: Fields; frame: HTMLElement };
export type WordFloatingPage = { node: HTMLElement; width: number; height: number; margin: Edges };
export type WordFloatingPlacement = {
  id: string; page: number; x: number; y: number; width: number; height: number; rotation: number;
  anchor: Fields; anchorParagraph: string; outline: Point[]; distances: Edges;
  referenceX: References; referenceY: References; defaultX: Interval; defaultY: Interval;
  anchorPoint: Point;
  displacement?: number;
  blocked?: boolean;
  tableOrigin?: { node: HTMLElement; x: number; y: number };
};

const px = (point: unknown) => numeric(point) * 4 / 3;
function relativeExtent(raw:unknown, references:References, fallback:number) {
  const size=object(raw);
  const basis=references[stringValue(size.relativeFrom)];
  if (!basis) return fallback;
  const value=(basis[1]-basis[0])*numeric(size.percent)/100;
  return value>0 && Number.isFinite(value) ? value : fallback;
}

const onPaper = new WeakMap<HTMLElement, WordFloatingPlacement>();

export const wordFloatingPlacement = (frame: HTMLElement) => onPaper.get(frame);

export function wordFloatingOffset(item: WordFloatingPlacement, axis: 'x' | 'y', location: number, reference?: string): number {
  const horizontal = axis === 'x';
  const regions = horizontal ? item.referenceX : item.referenceY;
  const selected = reference ?? stringValue(object(item.anchor[horizontal ? 'horizontal' : 'vertical']).relativeFrom);
  const [start] = regions[selected] ?? (horizontal ? item.defaultX : item.defaultY);
  return Math.round((location - start) * .75 * 10000) / 10000;
}


function position(axis: Fields, references: Record<string, Interval>, length: number, fallback: Interval,
  insideStart: boolean): number {
  const [start, end] = references[stringValue(axis.relativeFrom)] ?? fallback;
  if (typeof axis.offset === 'number') return start + px(axis.offset);
  if (typeof axis.percent === 'number') return start + (end - start) * axis.percent / 100;
  const align = axis.align;
  if (align === 'center') return (start + end - length) / 2;
  if (align === 'right' || align === 'bottom' || align === 'inside' && !insideStart || align === 'outside' && insideStart) return end - length;
  return start;
}

// Possible y origins for an object of this height are bounded by the
// preceding objects' edges. Test the union, so moving past one object
// cannot move the frame back into an earlier one.
export function avoidWordOverlap(y:number, height:number, bottom:number, obstacles:readonly Interval[]) {
  const limits = [...obstacles].sort((a,b)=>a[0]-b[0]);
  let below = y;
  for (const [top,end] of limits) {
    if (below < end && below + height > top) below = end;
  }
  if (below===y || below+height<=bottom) return {y:below,blocked:false};
  let above = Math.min(y,bottom-height);
  for (const [top,end] of limits.reverse()) {
    if (above < end && above + height > top) above = top-height;
  }
  return above>=0 ? {y:above,blocked:false} : {y,blocked:true};
}

export function floatingWordPlacements(pages: readonly WordFloatingPage[], viewport: HTMLElement,
  frames: ReadonlyMap<string, WordFloatingFrame>, completed=0): WordFloatingPlacement[] {
  const resolved: WordFloatingPlacement[] = [];
  for (const [index, paper] of pages.entries()) {
    const origins = [...paper.node.querySelectorAll<HTMLElement>('[data-word-floating-origin]')];
    if (!origins.length) continue;
    paper.node.classList.add('word-measure');
    viewport.append(paper.node);
    try {
      const page = paper.node.getBoundingClientRect();
      const scale = page.width / paper.width || 1;
      const localX = (x: number) => (x - page.left) / scale;
      const localY = (y: number) => (y - page.top) / scale;
      const inner = { left: paper.margin.left, top: paper.margin.top, right: paper.width - paper.margin.right,
        bottom: paper.height - paper.margin.bottom };
      const odd = (completed + index) % 2 === 0;
      const notes=paper.node.querySelector<HTMLElement>('.word-page-notes');
      const noteBounds=notes?.getBoundingClientRect();
      const occupied = new Set<string>();
      for (const origin of origins) {
        const id = origin.dataset.wordFloatingOrigin;
        if (id === undefined) continue;
        const item = frames.get(id);
        if (!item || occupied.has(id)) continue;
        const anchor = object(item.picture.anchor);
        const table = item.frame instanceof HTMLTableElement ? item.frame : undefined;
        const paragraph = table ? origin : origin.closest<HTMLElement>('[data-paragraph]');
        if (!paragraph) continue;
        occupied.add(id);
        const p = paragraph.getBoundingClientRect();
        const pointer = origin.getBoundingClientRect();
        const columnElement = origin.closest<HTMLElement>(anchor.layoutInCell === false ? '.word-column' : 'td, th, .word-column');
        const column = columnElement?.getBoundingClientRect();
        const lineHeight = parseFloat(getComputedStyle(paragraph).lineHeight) || parseFloat(getComputedStyle(paragraph).fontSize) * 1.2;
        const line: Interval = [localY(pointer.y) - lineHeight * .8, localY(pointer.y) + lineHeight * .2];
        const marginX: Interval = [inner.left, inner.right];
        const marginY: Interval = [inner.top, inner.bottom];
        const columnX: Interval = column ? [localX(column.left), localX(column.right)] : marginX;
        const left: Interval = [0, inner.left];
        const right: Interval = [inner.right, paper.width];
        const top: Interval = [0, inner.top];
        const bottom: Interval = [inner.bottom, paper.height];
        const charX = localX(pointer.x);
        const tableSize = table ? measureWordFloatingTable(origin, table) : undefined;
        const paragraphY: Interval = [localY(p.top), localY(p.bottom)];
        const referenceX: References = {
          page: [0, paper.width], margin: marginX, column: columnX, character: [charX, charX],
          leftMargin: left, rightMargin: right, insideMargin: odd ? left : right, outsideMargin: odd ? right : left,
          'inner-margin-area': odd ? right : left, 'outer-margin-area': odd ? left : right,
        };
        const referenceY: References = {
          page: [0, paper.height], margin: marginY, paragraph: paragraphY, line,
          topMargin: top, bottomMargin: bottom, insideMargin: odd ? top : bottom, outsideMargin: odd ? bottom : top,
        };
        const width = tableSize ? tableSize.width / scale :
          relativeExtent(anchor.relativeWidth,referenceX,px(item.picture.width) || 192);
        const height = tableSize ? tableSize.height / scale :
          relativeExtent(anchor.relativeHeightSize,referenceY,px(item.picture.height) || 128);
        const defaultY = table ? marginY : paragraphY;
        const x = anchor.simple ? px(object(anchor.simple).x) : position(object(anchor.horizontal), referenceX, width, columnX, odd);
        const preferred = anchor.simple ? px(object(anchor.simple).y) : position(object(anchor.vertical), referenceY, height, defaultY, odd);
        const obstacles: Interval[] = [];
        // Page notes have already reserved a band. Body objects with an
        // exclusion zone must leave that band free, even on a pass where
        // no previous drawing would otherwise prevent overlap.
        if (noteBounds && anchor.wrap!=='none' && !anchor.behindText &&
            x<localX(noteBounds.right) && x+width>localX(noteBounds.left)) {
          obstacles.push([localY(noteBounds.top)-px(object(anchor.distances).bottom),paper.height]);
        }
        for (const previous of resolved) {
          if (previous.page !== index || !!previous.anchor.behindText !== !!anchor.behindText ||
            (previous.anchor.allowOverlap !== false && anchor.allowOverlap !== false)) continue;
          if (x < previous.x + previous.width && x + width > previous.x) obstacles.push([previous.y,previous.y+previous.height]);
        }
        const {y,blocked} = avoidWordOverlap(preferred,height,paper.height,obstacles);
        // A native group's transform belongs to the root grpSpPr, not its first child.
        const transform = item.picture.drawingKind === 'shape-group'
          ? records(object(item.picture.group).items)[0] : item.picture;
        const rotation = numeric(transform?.rotation) * Math.PI / 180;
        const outlineSource = object(anchor.polygon).points;
        const outline = (isList(outlineSource) ? outlineSource.map(object) : []).map(point => {
          const a = width * (numeric(point.x) / 21600 - .5);
          const b = height * (numeric(point.y) / 21600 - .5);
          return { x: x + width / 2 + a * Math.cos(rotation) - b * Math.sin(rotation),
            y: y + height / 2 + a * Math.sin(rotation) + b * Math.cos(rotation) };
        });
        const distance = (side: string) => px(object(anchor.distances)[side]) + px(object(anchor.effect)[side]);
        resolved.push({ id, page: index, x, y, width, height, rotation, displacement:y-preferred, blocked, anchor, anchorParagraph: paragraph.dataset.paragraph ?? table?.dataset.wordFloatingTableSource ?? id,
          referenceX, referenceY, defaultX: columnX, defaultY, anchorPoint: { x: Math.max(4, localX(p.left) - 24), y: paragraphY[0] },
          ...(table ? { tableOrigin: { node: origin, x: localX(pointer.x), y: localY(pointer.y) } } : {}),
          outline, distances: { left: distance('left'), top: distance('top'), right: distance('right'), bottom: distance('bottom') } });
      }
    } finally {
      paper.node.remove();
      paper.node.classList.remove('word-measure');
    }
  }
  return resolved;
}

export function paintFloatingWordObjects(pages: readonly WordFloatingPage[], placements: readonly WordFloatingPlacement[],
  frames: ReadonlyMap<string, WordFloatingFrame>): void {
  for (const [index, paper] of pages.entries()) {
    for (const item of placements) {
      if (item.page!==index) continue;
      recordWordPlacement(paper.node,item);
      if (item.blocked || item.y+item.height>paper.height) recordWordBreak(paper.node,
        item.blocked ? 'float-overlap' : 'float-overflow',item.id,0,item.height,paper.height-item.y);
      // Keep the authored anchor. Report the visible horizontal extent
      // separately so the caller can resize a figure that crosses a sheet edge.
      const visibleWidth = Math.min(paper.width, item.x + item.width) - Math.max(0, item.x);
      if (item.width > visibleWidth + .05) {
        recordWordBreak(paper.node, 'float-overflow', item.id, 0, item.width, visibleWidth);
      }
      if (!item.tableOrigin) continue;
      const table = frames.get(item.id)?.frame;
      if (table) paintWordFloatingTable(table, item);
    }
    const figures = placements.filter(value => value.page === index && !value.tableOrigin);
    if (!figures.length) continue;
    paper.node.style.isolation = 'isolate';
    for (const plane of ['behind', 'front']) {
      const layer = element('div', 'word-floating-layer');
      layer.dataset.wordFloatPlane = plane;
      Object.assign(layer.style, { position: 'absolute', inset: '0', pointerEvents: 'none', zIndex: plane === 'behind' ? '-1' : '2' });
      const selected = figures.filter(item => item.anchor.behindText === (plane === 'behind'))
        .sort((a, b) => numeric(a.anchor.relativeHeight) - numeric(b.anchor.relativeHeight));
      for (const [order, item] of selected.entries()) {
        const frame = frames.get(item.id)?.frame;
        if (!frame) continue;
        onPaper.set(frame, item);
        frame.dataset.wordFloatingAnchor = item.anchorParagraph;
        frame.style.setProperty('--word-anchor-left', item.anchorPoint.x - item.x + 'px');
        frame.style.setProperty('--word-anchor-top', item.anchorPoint.y - item.y + 'px');
        if (item.anchor.relativeWidth) frame.style.width = item.width + 'px';
        if (item.anchor.relativeHeightSize) frame.style.height = item.height + 'px';
        frame.dataset.wordWrap = stringValue(item.anchor.wrap);
        if (['tight', 'through'].includes(frame.dataset.wordWrap) && item.outline.length < 3) frame.dataset.wordWrapOutline = 'rectangle';
        Object.assign(frame.style, { position: 'absolute', left: item.x + 'px', top: item.y + 'px', zIndex: String(order) });
        if (!frame.style.pointerEvents) frame.style.pointerEvents = 'auto';
        layer.append(frame);
      }
      if (layer.childElementCount) paper.node.append(layer);
    }
  }
}

function mergeIntervals(intervals: Interval[]): Interval[] {
  const merged: Interval[] = [];
  for (const interval of intervals.sort((a, b) => a[0] - b[0])) {
    const previous = merged.at(-1);
    if (previous && interval[0] <= previous[1]) merged[merged.length - 1] = [previous[0], Math.max(previous[1], interval[1])];
    else merged.push(interval);
  }
  return merged;
}

function polygonIntervals(outline: readonly Point[], top: number, bottom: number): Interval[] {
  const edges = outline.map((start, i) => [start, itemAt(outline, (i + 1) % outline.length)] as const);
  const vertices = outline.map(point => point.y).filter(y => y > top && y < bottom).sort((a, b) => a - b);
  const slices = [top, ...vertices, bottom];
  return mergeIntervals(slices.flatMap((start, i) => {
    const end = slices[i + 1];
    if (end === undefined || end <= start) return [];
    const y = (start + end) / 2;
    const clipped = edges.filter(([a, b]) => a.y <= y && b.y > y || b.y <= y && a.y > y)
      .map(([a, b]) => ({ mid: a.x + (b.x - a.x) * (y - a.y) / (b.y - a.y),
        xAt: (sample: number) => a.x + (b.x - a.x) * (sample - a.y) / (b.y - a.y) }))
      .sort((a, b) => a.mid - b.mid);
    return clipped.flatMap((edge, index) => {
      const next = clipped[index + 1];
      return index % 2 || !next ? [] : [[Math.min(edge.xAt(start), edge.xAt(end)), Math.max(next.xAt(start), next.xAt(end))] as const];
    });
  }));
}

export function wordWrapIntervals(placements: readonly WordFloatingPlacement[], row: Edges): Interval[] {
  const exclusions: Interval[] = [];
  for (const item of placements) {
    const { anchor, distances, outline } = item;
    if (anchor.wrap === 'none') continue;
    const rotatedX = Math.abs(item.width * Math.cos(item.rotation)) + Math.abs(item.height * Math.sin(item.rotation));
    const rotatedY = Math.abs(item.height * Math.cos(item.rotation)) + Math.abs(item.width * Math.sin(item.rotation));
    const left = item.x + (item.width - rotatedX) / 2;
    const top = item.y + (item.height - rotatedY) / 2;
    const right = left + rotatedX;
    const bottom = top + rotatedY;
    if (row.bottom <= top - distances.top || row.top >= bottom + distances.bottom
        || row.right <= left - distances.left || row.left >= right + distances.right) continue;
    if (anchor.wrap === 'top-bottom') return [];
    const shaped = outline.length >= 3 && ['tight', 'through'].includes(stringValue(anchor.wrap));
    let occupied = shaped ? polygonIntervals(outline, row.top - distances.bottom, row.bottom + distances.top) : [[left, right] as const];
    if (anchor.wrap === 'tight' && occupied.length > 1) occupied = [[itemAt(occupied, 0)[0], itemAt(occupied, occupied.length - 1)[1]]];
    if (!occupied.length) continue;
    const minimum = itemAt(occupied, 0)[0] - distances.left;
    const maximum = itemAt(occupied, occupied.length - 1)[1] + distances.right;
    const side = anchor.side === 'largest' ? minimum - row.left >= row.right - maximum ? 'left' : 'right' : anchor.side;
    if (side === 'left') exclusions.push([minimum, row.right]);
    else if (side === 'right') exclusions.push([row.left, maximum]);
    else exclusions.push(...occupied.map(([a, b]) => [a - distances.left, b + distances.right] as const));
  }
  const intervals: Interval[] = [];
  let next = row.left;
  for (const [left, right] of mergeIntervals(exclusions)) {
    const end = Math.min(left, row.right);
    if (end > next) intervals.push([next, end]);
    next = Math.max(next, right);
  }
  if (next < row.right) intervals.push([next, row.right]);
  return intervals;
}
