import { sheetLimits } from '@mokrew/document/sheet-layout';
import { applyXlsxWorksheetColumnPropertiesEdit, applyXlsxWorksheetRowPropertiesEdits } from './worksheetDimensionEditor.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';

type Axis = 'row' | 'column';
type Dimension = { outlineLevel?: number; collapsed?: boolean; hidden?: boolean };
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

export function applyXlsxWorksheetOutline(entries: Map<string,Uint8Array>, command: Record<string,unknown>): readonly string[] {
  const { sheetId, axis, action } = command;
  const first = Number(command.first), last = Number(command.last), level = Number(command.level);
  if (typeof sheetId!=='string' || (axis!=='row' && axis!=='column')
    || !['group','ungroup','expand','collapse'].includes(String(action)) || !Number.isSafeInteger(first) || !Number.isSafeInteger(last)
    || first<1 || last<first || last>lastIndex(axis) || last-first>=1_000) throw new Error('请输入 1000 项以内的连续行或列。');
  const sheet: Worksheet = parseXlsxWorksheetModel(entries,sheetId,{});
  const segments = axisSegments(sheet,axis);
  const groups = axisGroups(sheet,axis);
  const dimensions: Map<number,Pick<Dimension,'outlineLevel'|'hidden'|'collapsed'>> = new Map();
  if (action==='group' || action==='ungroup') {
    if (groups.some(group=>group.collapsed && group.first<=last && group.last>=first)) {
      throw new Error('请先展开相交的分组，再更改分组层级。');
    }
    for (let index=first;index<=last;index++) {
      const before = segments.find(item=>contains(item,index))?.outlineLevel ?? 0;
      if (action==='group' && before>=7) throw new Error('已达到工作表分组层级上限。');
      const outlineLevel = action==='group' ? before+1 : Math.max(0,before-1);
      if (outlineLevel!==before) dimensions.set(index,{outlineLevel});
    }
  } else {
    const group = groups.find(item=>item.first===first && item.last===last && item.level===level);
    if (!group) throw new Error('该分组已经更改。');
    const hide = action==='collapse';
    if (group.collapsed===hide) return [];
    const descendants = groups.filter(item=>item!==group && item.collapsed && item.level>group.level
      && item.first>=group.first && item.last<=group.last);
    const ancestor = groups.some(item=>item.level<group.level && item.collapsed && item.first<=group.first && item.last>=group.last);
    for (let index=first;index<=last;index++) {
      dimensions.set(index,{hidden:hide || ancestor || descendants.some(item=>contains(item,index))});
    }
    const sharedMarker = groups.some(item=>item!==group && item.collapsed && item.summary===group.summary);
    dimensions.set(group.summary,{...dimensions.get(group.summary),collapsed:hide || sharedMarker});
  }
  if (!dimensions.size) return [];
  if (axis==='row') return applyXlsxWorksheetRowPropertiesEdits(entries,[...dimensions].map(([row,edit])=>({sheetId,row,...edit})));
  const sameProperties = (one: Dimension, two: Dimension) =>
    one.outlineLevel===two.outlineLevel && one.hidden===two.hidden && one.collapsed===two.collapsed;
  const edits: (Dimension & {min:number;max:number})[] = [];
  for (const [column,edit] of [...dimensions].sort(([a],[b])=>a-b)) {
    const previous = edits.at(-1);
    if (previous && previous.max+1===column && sameProperties(previous,edit)) previous.max=column;
    else edits.push({min:column,max:column,...edit});
  }
  return [...new Set(edits.flatMap(edit=>applyXlsxWorksheetColumnPropertiesEdit(entries,{sheetId,...edit})))];
}
