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
import type { OoxmlXmlElement, OoxmlXmlText } from '@mokrew/document/opc/ooxml/index';
import { rebaseReviewScopes } from './worksheetReviewExtensions.js';
import { shiftVolatileDependencies } from './volatileDependencies.js';
import { rewriteXlsxAxisPivots, translatedAxisRange } from './axisBindings.js';
import { rebaseXlsxFormControls } from './worksheetFormControls.js';
import { rewriteDrawingAnchors, rewriteTableAxisParts } from './gridAxisEditor.js';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, ooxmlName,
  setOoxmlAttribute, getOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { MAX_XLSX_COLUMN, MAX_XLSX_ROW, formatXlsxCellReference, parseXlsxCellRangeReference,
  parseXlsxCellReference } from './cellReference.js';
import { rewriteXlsxFormulaGridReferences } from './formulaReferences.js';
import { compactXlsxCellMetadata } from './metadataEditor.js';
import { parseXlsxMetadataModel } from './metadata.js';
import { inspectXlsxPackage } from './package.js';
import { transformXlsxGridCoordinate } from './referenceTransform.js';
import { compactXlsxValueMetadata } from './richValueEditor.js';
import { compactXlsxSharedStrings } from './sharedStrings.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { selectedSheetData, ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension,
  xlsxRowHasNoSemanticContent } from './worksheetGridXml.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { applyXlsxDeleteHyperlinkEdit } from './hyperlinkEditor.js';
import { applyXlsxDeleteCommentEdit } from './commentEditor.js';
import { applyXlsxDeleteThreadedCommentEdit } from './threadedCommentEditor.js';
import { rebaseDeletedRuleOrigins, retainXlsxRuleIdentities, shiftXlsxRuleScopes, shiftXlsxScopeRectangles } from './rangeMoveRules.js';
import { findXlsxVmlNoteClients } from './comments.js';
import { relatedFormulaOwners, detachedFormulaParts, rewriteFormulaHost, visitFormulaElements } from './formulaHosts.js';
import { syncCameraReferences } from './cameraLegacy.js';

type Axis = 'row' | 'column';
type Point = { row: number; column: number };
type Rectangle = { start: Point; end: Point };
type Shift = { axis: Axis; mutation: 'insert' | 'delete'; start: number; count: number; orthogonal:{ first:number;last:number } };
const opposite = (axis: Axis): Axis => axis === 'row' ? 'column' : 'row';
const limit = (axis: Axis) => axis === 'row' ? MAX_XLSX_ROW : MAX_XLSX_COLUMN;
const key = (name: string) => ooxmlName('',name,'');
const address = ({start,end}:Rectangle) => {
  const first = formatXlsxCellReference(start);
  const last = formatXlsxCellReference(end);
  return first === last ? first : first + ':' + last;
};

function planShift(command: Record<string, unknown>): Shift {
  const insertion = command.kind === 'sheet.insertCells';
  const legal = insertion ? ['right','down'] : ['left','up'];
  if (typeof command.range !== 'string' || !legal.includes(String(command.direction))) throw new Error('请选择有效的单元格移位方向。');
  const selection = parseXlsxCellRangeReference(command.range);
  const axis = command.direction === 'right' || command.direction === 'left' ? 'column' : 'row';
  const cross = opposite(axis);
  return { axis, mutation: insertion ? 'insert' : 'delete', start: selection.start[axis],
    count: selection.end[axis]-selection.start[axis]+1,
    orthogonal:{ first:selection.start[cross],last:selection.end[cross] } };
}
function affects(shift: Shift, range: Rectangle): boolean {
  const cross = opposite(shift.axis);
  return range.end[shift.axis] >= shift.start && range.start[cross] <= shift.orthogonal.last && range.end[cross] >= shift.orthogonal.first;
}
function addressAfter(shift: Shift, point:Point): Point | undefined {
  const cross = point[opposite(shift.axis)];
  if (cross < shift.orthogonal.first || cross > shift.orthogonal.last) return point;
  const coordinate = transformXlsxGridCoordinate(point[shift.axis],shift);
  return coordinate === undefined ? undefined : { ...point,[shift.axis]:coordinate };
}

/** Changes an orthogonal band of sparse cells, relocating typed payloads and references in the same native edit. */
export function applyXlsxCellAxisEdit(entries: Map<string,Uint8Array>, command: Record<string,unknown>): readonly string[] {
  const before = snapshotXlsxPartState(entries);
  const shift = planShift(command);
  const workbook = parseXlsxWorkbookModel(entries);
  const sheet = workbook.sheets.find((entry:{id:string})=>entry.id===command.sheetId);
  if (!sheet || sheet.kind !== 'worksheet' || sheet.capabilities.content !== 'grid-read-write') throw new Error('单元格移位需要可编辑的工作表。');
  const model = parseXlsxWorksheetModel(entries,sheet.id,undefined);
  // A band shift cannot preserve the relation between a rich key, its column
  // id and the records in the remaining columns of the same filter/sort area.
  // Table parts have their own translation/split check below.
  for(const owner of [model,...(model.customViews??[])]) {
    const filter=owner.autoFilter;
    const rich=filter?.columns.some((column:{criteria?:{kind:string}})=>column.criteria?.kind==='rich');
    const sort='sortState' in owner ? owner.sortState : undefined;
    const areas=[...(filter && rich || filter?.sortState?.richConditions?.length ? [filter.reference]:[]),
      ...(sort?.richConditions?.length ? [sort.reference]:[])];
    if(areas.some(reference=>!reference || affects(shift,parseXlsxCellRangeReference(reference))))
      throw new Error('XLSX cannot split a rich filter or sort area with a partial shift');
  }
  if (model.mergedRanges.some((item:{reference:string})=>affects(shift,parseXlsxCellRangeReference(item.reference))) ||
      model.tables.some((item:{range:string})=>!translatedAxisRange(item.range,shift))) {
    throw new Error('移位区域包含合并单元格或结构化表格。');
  }
  for (const cell of model.cells) {
    if (cell.formula && 'range' in cell.formula && cell.formula.range && affects(shift,cell.formula.range)) throw new Error('移位区域包含共享或数组公式区域。');
  }
  const ns = inspectXlsxPackage(entries).profile.spreadsheetml;
  shiftVolatileDependencies(entries,workbook,sheet,shift);
  rewriteXlsxAxisPivots(entries,workbook.advancedData,model,shift,ns);
  const rootPart = sheet.partPath;
  let modelChanged = false;
  for (const link of model.hyperlinks) {
    if (shiftXlsxScopeRectangles(parseXlsxCellRangeReference(link.reference),shift).length) continue;
    applyXlsxDeleteHyperlinkEdit(entries,{sheetId:sheet.id,range:link.reference});
    modelChanged = true;
  }
  for (const note of model.comments) {
    if (addressAfter(shift,parseXlsxCellReference(note.reference))) continue;
    applyXlsxDeleteCommentEdit(entries,{sheetId:sheet.id,cell:note.reference},undefined);
    modelChanged = true;
  }
  for (const thread of model.reviewConversations) {
    if (!thread.reference || addressAfter(shift,parseXlsxCellReference(thread.reference))) continue;
    applyXlsxDeleteThreadedCommentEdit(entries,{sheetId:sheet.id,commentId:itemAt(thread.messages, 0).id,deleteReplies:true});
    modelChanged = true;
  }
  const remaining = modelChanged ? parseXlsxWorksheetModel(entries,sheet.id,undefined) : model;
  const xml = readXlsxPartTree(entries, rootPart);
  const root = firstOoxmlElement(xml,ns,'worksheet');
  const grid = root && selectedSheetData(root, ns);
  if (!grid) throw new Error('工作表缺少单元格网格。');
  retainXlsxRuleIdentities(root, remaining);
  rebaseDeletedRuleOrigins(root,shift);
  const moving: { element: OoxmlXmlElement; row: OoxmlXmlElement; after: Point; }[] = [];
  for (const row of resolveXlsxRows(grid,ns)) {
    if (getOoxmlAttribute(row.element,undefined,'r')===undefined) setOoxmlAttribute(row.element,key('r'),String(row.index));
    for (const cell of resolveXlsxCells(row.element,row.index,ns)) {
      if (getOoxmlAttribute(cell.element,undefined,'r')===undefined) setOoxmlAttribute(cell.element,key('r'),cell.address);
      const after = addressAfter(shift,cell.reference);
      if (after?.[shift.axis] === cell.reference[shift.axis]) continue;
      if (after && after[shift.axis]>limit(shift.axis)) throw new RangeError('移位会把现有单元格推到工作表边界之外。');
      row.element.children.splice(row.element.children.indexOf(cell.element),1);
      if (after) moving.push({element:cell.element,row:row.element,after});
    }
  }
  for (const { element,row,after } of moving) {
    const nextRow = ensureXlsxRow(grid,ns,after.row);
    const placeholder = ensureXlsxCell(nextRow,ns,after);
    for (const attr of row.attributes) if (attr.name.namespaceUri === OOXML_NAMESPACE.xmlns
        && !element.attributes.some((own:{name:{localName:string;namespaceUri:string}})=>own.name.namespaceUri === OOXML_NAMESPACE.xmlns && own.name.localName === attr.name.localName)) {
      setOoxmlAttribute(element,attr.name,attr.value);
    }
    setOoxmlAttribute(element,key('r'),formatXlsxCellReference(after));
    nextRow.children[nextRow.children.indexOf(placeholder)]=element;
  }
  for (const {element} of resolveXlsxRows(grid,ns)) if (xlsxRowHasNoSemanticContent(element)) {
    grid.children.splice(grid.children.indexOf(element),1);
  }
  updateXlsxWorksheetDimension(root,grid,ns,undefined);
  shiftXlsxRuleScopes(root,shift);
  rebaseReviewScopes(root,refs=>refs.flatMap(ref=>shiftXlsxScopeRectangles(parseXlsxCellRangeReference(ref),shift).map(address)));
  for (const group of childOoxmlElements(root,ns,'hyperlinks')) for (const link of childOoxmlElements(group,ns,'hyperlink')) {
    const raw=getOoxmlAttribute(link,undefined,'ref');
    if (!raw) throw new Error('Missing XLSX range reference');
    const shifted=shiftXlsxScopeRectangles(parseXlsxCellRangeReference(raw),shift);
    if (shifted.length!==1) throw new Error('移位将单个超链接拆成多个区域。');
    setOoxmlAttribute(link,key('ref'),address(itemAt(shifted, 0)));
  }
  writeXlsxPartTree(entries, rootPart, xml);
  remapXlsxNotes(entries,remaining,shift.axis,point=>addressAfter(shift,point),ns);
  rewriteDrawingAnchors(entries,remaining,shift as Parameters<typeof rewriteDrawingAnchors>[2]);
  rewriteTableAxisParts(entries,remaining,ns,{...shift,sheetId:sheet.id});
  rewriteFormulas(entries,workbook,sheet,shift,ns,remaining);
  compactXlsxSharedStrings(entries);
  if (parseXlsxMetadataModel(entries)) {
    compactXlsxCellMetadata(entries);
    const metadata=parseXlsxMetadataModel(entries);
    if (metadata) compactXlsxValueMetadata(entries,metadata);
  }
  parseXlsxWorksheetModel(entries,sheet.id,undefined);
  return diffXlsxPartState(before, entries);
}

export function remapXlsxNotes(entries: Map<string,Uint8Array>, model: ReturnType<typeof parseXlsxWorksheetModel>, axis: Axis, locate:(point:Point)=>Point|undefined, ns: string) {
  const parts = new Map<string,string>();
  if (model.commentsPartPath) parts.set(model.commentsPartPath,'comment');
  for (const thread of model.reviewConversations) for (const msg of thread.messages) if (msg.partPath) parts.set(msg.partPath,'threadedComment');
  for (const [part,kind] of parts) {
    const xml = readXlsxPartTree(entries, part);
    visitOoxmlElements(xml,(node: OoxmlXmlElement)=>{
      if (node.name.localName !== kind || kind === 'comment' && node.name.namespaceUri !== ns) return;
      const ref = getOoxmlAttribute(node,undefined,'ref');
      if (!ref) return;
      const moved = locate(parseXlsxCellReference(ref));
      if (moved) setOoxmlAttribute(node,key('ref'),formatXlsxCellReference(moved));
    });
    writeXlsxPartTree(entries, part, xml);
  }
  if (!model.legacyDrawingPartPath) return;
  const xml=readXlsxPartTree(entries, model.legacyDrawingPartPath);
  for (const client of findXlsxVmlNoteClients(xml)) {
    const field=(local:string)=>firstOoxmlElement(client,client.name.namespaceUri,local);
    const value=(node: ReturnType<typeof firstOoxmlElement>)=>(node?.children.find((child:{kind:string})=>child.kind==='text') as OoxmlXmlText)?.value;
    const row=field('Row'),column=field('Column');
    const position={row:Number(value(row))+1,column:Number(value(column))+1};
    const next=locate(position);
    if (!next || next[axis]===position[axis]) continue;
    const coordinate=axis==='row' ? row : column;
    if (!coordinate) throw new Error('Missing XLSX anchor coordinate');
    coordinate.children=[{kind:'text',value:String(next[axis]-1)}];
    const anchor=field('Anchor');
    const values=value(anchor)?.split(',').map((part:string)=>Number(part.trim()));
    if (anchor && values?.length===8 && values.every(Number.isSafeInteger)) {
      const delta=next[axis]-position[axis];
      for (const index of axis==='row' ? [2,6] : [0,4]) {
        values[index]=Math.max(0,Math.min(limit(axis)-1,itemAt(values, index)+delta));
      }
      anchor.children=[{kind:'text',value:values.join(', ')}];
    }
  }
  writeXlsxPartTree(entries, model.legacyDrawingPartPath, xml);
}

function rewriteFormulas(entries: Map<string,Uint8Array>, workbook: ReturnType<typeof parseXlsxWorkbookModel>,
  target: {name:string;partPath:string}, shift: Shift, ns: string, model: ReturnType<typeof parseXlsxWorksheetModel>) {
  const targetIndex=workbook.sheets.findIndex((sheet:{partPath:string})=>sheet.partPath===target.partPath);
  const owners=relatedFormulaOwners(entries,new Map(workbook.sheets.map((s:{partPath:string;name:string})=>[s.partPath,s.name])));
  const rewrite=(formula:string,local:boolean)=>rewriteXlsxFormulaGridReferences(formula,shift,{
    targetSheetName:target.name, transformUnqualified:local, orthogonal:shift.orthogonal,
  });
  rebaseXlsxFormControls(entries,workbook,(address:string,owner:{partPath:string})=>rewrite(address,owner.partPath===target.partPath),model);
  const passive=detachedFormulaParts(entries);
  for (const part of [...entries.keys()].filter(part=>part.endsWith('.xml') && part!=='[Content_Types].xml')) {
    if (passive.has(part)) continue;
    const xml=readXlsxPartTree(entries, part);
    if (firstOoxmlElement(xml,ns,'externalLink')) continue;
    let changed=false;
    visitFormulaElements(xml,(node)=>{
      const local=owners.get(part)===target.name || part===target.partPath || part===workbook.partPath
        && node.name.localName==='definedName' && getOoxmlAttribute(node,undefined,'localSheetId')===String(targetIndex);
      changed=rewriteFormulaHost(node,text=>rewrite(text,local)) || changed;
    });
    if (changed) {
      syncCameraReferences(entries,part,xml);
      writeXlsxPartTree(entries, part, xml);
    }
  }
}
