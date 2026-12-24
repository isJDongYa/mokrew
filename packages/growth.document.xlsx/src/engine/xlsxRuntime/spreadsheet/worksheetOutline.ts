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
import { itemAt } from '@mokrew/contracts/field-values';
import { sheetLimits } from '@mokrew/document/sheet-layout';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxPartTree } from '../opc/partTrees.js';
import { applyXlsxWorksheetColumnPropertiesEdits, applyXlsxWorksheetRowPropertiesEdits, xlsxOutlineVisibilityNamespace } from './worksheetDimensionEditor.js';
import { resolveXlsxRows } from './worksheetGridXml.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';

type Axis = 'row' | 'column';
type Dimension = { outlineLevel?: number; collapsed?: boolean; hidden?: boolean };
type DimensionEdit = { outlineLevel?: number|null; collapsed?: boolean|null; hidden?: boolean; outlineManualHidden?: boolean };
type Segment = Dimension & { first: number; last: number };
type Worksheet = {
  rows: readonly (Dimension & { index: number })[];
  columnRanges?: readonly (Dimension & { min: number; max: number })[];
  properties?: { summaryBelow?: boolean; summaryRight?: boolean };
};
type Group = { axis: Axis; first: number; last: number; level: number; summary: number; collapsed: boolean };

function axisSegments(sheet: Worksheet, axis: Axis): Segment[] {
  return (axis==='row' ? sheet.rows.map(row=>({...row,first:row.index,last:row.index}))
    : (sheet.columnRanges ?? []).map(column=>({...column,first:column.min,last:column.max})))
    .sort((a,b)=>a.first-b.first);
}
const after = (sheet: Worksheet, axis: Axis) => (axis==='row' ? sheet.properties?.summaryBelow : sheet.properties?.summaryRight) !== false;
const lastIndex = (axis: Axis) => axis==='row' ? sheetLimits.rows : sheetLimits.columns;
const summaryIndex = (group: { first:number; last:number }, later: boolean, limit: number) => later
  ? Math.min(limit,group.last+1) : Math.max(1,group.first-1);
const contains = (group: { first:number; last:number }, index: number) => index>=group.first && index<=group.last;

function axisGroups(sheet: Worksheet, axis: Axis): Group[] {
  const segments = axisSegments(sheet,axis);
  const maximum = segments.reduce((largest,item)=>Math.max(largest,item.outlineLevel ?? 0),0);
  const result: Group[] = [];
  for (let level=1;level<=maximum;level++) {
    const ranges: {first:number;last:number}[] = [];
    for (const part of segments) {
      if ((part.outlineLevel ?? 0)<level) continue;
      const previous = ranges.at(-1);
      if (previous && previous.last+1===part.first) previous.last=part.last;
      else ranges.push({first:part.first,last:part.last});
    }
    for (const range of ranges) {
      const summary = summaryIndex(range,after(sheet,axis),lastIndex(axis));
      const marker = segments.find(item=>contains(item,summary));
      const detail = segments.filter(item=>item.first<=range.last && item.last>=range.first);
      result.push({...range,axis,level,summary,collapsed:Boolean(marker?.collapsed && detail.every(item=>item.hidden))});
    }
  }
  return result;
}

export function projectXlsxWorksheetOutline(sheet: Worksheet | undefined): Group[] {
  return sheet ? [...axisGroups(sheet,'row'),...axisGroups(sheet,'column')] : [];
}

function markedDimensions(entries: Map<string,Uint8Array>, part: string, axis: Axis): Set<number> {
  const root = childOoxmlElements(readXlsxPartTree(entries,part),undefined,'worksheet')[0];
  const marked = new Set<number>();
  if (!root) return marked;
  const ns = root.name.namespaceUri;
  const section = firstOoxmlElement(root,ns,axis==='row' ? 'sheetData' : 'cols');
  if (!section) return marked;
  const hasFlag = (element: typeof section) => getOoxmlAttribute(element,xlsxOutlineVisibilityNamespace,'manualHidden')==='1';
  if (axis==='row') {
    for (const {index,element} of resolveXlsxRows(section,ns)) if (hasFlag(element)) marked.add(index);
  } else {
    for (const group of childOoxmlElements(root,ns,'cols')) for (const column of childOoxmlElements(group,ns,'col')) {
      if (!hasFlag(column)) continue;
      const first = Number(getOoxmlAttribute(column,undefined,'min')), last = Number(getOoxmlAttribute(column,undefined,'max'));
      if (!Number.isSafeInteger(first)||!Number.isSafeInteger(last)||first<1||last>sheetLimits.columns) continue;
      for (let index=first;index<=last;index++) marked.add(index);
    }
  }
  return marked;
}

function outlineCoverage(groups: Group[]) {
  const ranges = [...groups].sort((a,b)=>a.first-b.first);
  let groupIndex = 0, coveredThrough = 0;
  return (index: number) => {
    while (ranges[groupIndex] && itemAt(ranges, groupIndex).first<=index) {
      coveredThrough = Math.max(coveredThrough,itemAt(ranges, groupIndex++).last);
    }
    return index<=coveredThrough;
  };
}

function outlineVisibilityChanges(segments: Segment[], groups: Group[], next: Group[], marked: Set<number>): Map<number,DimensionEdit> {
  const edits = new Map<number,DimensionEdit>();
  const previouslyHidden = outlineCoverage(groups.filter(group=>group.collapsed));
  const outlineHidden = outlineCoverage(next);
  for (const segment of segments) {
    if (!segment.outlineLevel) continue;
    const wasMarked = marked.has(segment.first);
    const wasInCollapsedGroup = previouslyHidden(segment.first);
    const manuallyHidden = segment.hidden===true && (wasMarked || !wasInCollapsedGroup);
    const covered = outlineHidden(segment.first);
    const hidden = covered || manuallyHidden;
    const preserve = covered && manuallyHidden;
    if (Boolean(segment.hidden)===hidden && wasMarked===preserve) continue;
    for (let index=segment.first;index<=segment.last;index++) edits.set(index,{hidden,outlineManualHidden:preserve});
  }
  const nextMarkers = new Set(next.map(group=>group.summary));
  const markers = [...new Set(groups.map(group=>group.summary))].sort((a,b)=>a-b);
  let segmentIndex = 0;
  for (const index of markers) {
    while (segments[segmentIndex] && itemAt(segments, segmentIndex).last<index) segmentIndex++;
    const segment = segments[segmentIndex];
    const before = segment && contains(segment,index) && Boolean(segment.collapsed);
    const flag = nextMarkers.has(index);
    if (Boolean(before)!==flag) edits.set(index,{...edits.get(index),collapsed:flag || null});
  }
  return edits;
}

export function applyXlsxWorksheetOutline(entries: Map<string,Uint8Array>, command: Record<string,unknown>): readonly string[] {
  const { sheetId, axis, action } = command;
  const first = Number(command.first), last = Number(command.last), level = Number(command.level);
  if (typeof sheetId!=='string' || (axis!=='row' && axis!=='column')) throw new Error('请选择行或列的大纲。');
  if (action!=='showLevel' && action!=='clear' && (!['group','ungroup','expand','collapse'].includes(String(action)) || !Number.isSafeInteger(first)
    || !Number.isSafeInteger(last) || first<1 || last<first || last>lastIndex(axis) || last-first>=1_000)) {
    throw new Error('请输入 1000 项以内的连续行或列。');
  }
  const sheet: Worksheet & {partPath: string} = parseXlsxWorksheetModel(entries,sheetId,undefined);
  const segments = axisSegments(sheet,axis);
  const groups = axisGroups(sheet,axis);
  let dimensions = new Map<number,DimensionEdit>();
  if (action==='clear') {
    // Remove all levels in one transaction, retaining manually hidden details.
    dimensions = outlineVisibilityChanges(segments,groups,[],markedDimensions(entries,sheet.partPath,axis));
    for (const item of segments) {
      if (!item.outlineLevel && !item.collapsed) continue;
      for (let index=item.first;index<=item.last;index++) {
        dimensions.set(index,{...dimensions.get(index),outlineLevel:null,collapsed:null});
      }
    }
  } else if (action==='showLevel') {
    const maximum = groups.reduce((highest,group)=>Math.max(highest,group.level),0);
    if (!maximum || !Number.isSafeInteger(level) || level<1 || level>maximum+1) throw new Error('该大纲级别不可用。');
    dimensions = outlineVisibilityChanges(segments,groups,groups.filter(group=>group.level>=level),markedDimensions(entries,sheet.partPath,axis));
  } else if (action==='group' || action==='ungroup') {
    if (groups.some(group=>group.collapsed && group.first<=last && group.last>=first)) {
      throw new Error('请先展开相交的分组，再更改分组层级。');
    }
    for (let index=first;index<=last;index++) {
      const before = segments.find(item=>contains(item,index))?.outlineLevel ?? 0;
      if (action==='group' && before>=7) throw new Error('已达到工作表分组层级上限。');
      const outlineLevel = action==='group' ? before+1 : Math.max(0,before-1);
      if (outlineLevel!==before) dimensions.set(index,{outlineLevel:outlineLevel || null});
    }
  } else {
    const group = groups.find(item=>item.first===first && item.last===last && item.level===level);
    if (!group) throw new Error('该分组已经更改。');
    const hide = action==='collapse';
    if (group.collapsed===hide) return [];
    // Coincident levels share a single OOXML summary marker. Releasing only
    // one leaves the same details covered by its twin on the next projection.
    const next = groups.filter(item=>item.first===first && item.last===last ? hide : item.collapsed);
    dimensions = outlineVisibilityChanges(segments,groups,next,markedDimensions(entries,sheet.partPath,axis));
  }
  if (!dimensions.size) return [];
  if (axis==='row') return applyXlsxWorksheetRowPropertiesEdits(entries,[...dimensions].map(([row,edit])=>({sheetId,row,...edit})));
  const sameProperties = (one: DimensionEdit, two: DimensionEdit) =>
    one.outlineLevel===two.outlineLevel && one.hidden===two.hidden && one.collapsed===two.collapsed
    && one.outlineManualHidden===two.outlineManualHidden;
  const edits: (DimensionEdit & {min:number;max:number})[] = [];
  for (const [column,edit] of [...dimensions].sort(([a],[b])=>a-b)) {
    const previous = edits.at(-1);
    if (previous && previous.max+1===column && sameProperties(previous,edit)) previous.max=column;
    else edits.push({min:column,max:column,...edit});
  }
  return applyXlsxWorksheetColumnPropertiesEdits(entries,edits.map(edit=>({sheetId,...edit})));
}
