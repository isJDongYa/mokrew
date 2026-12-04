import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml,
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
import { ensureXlsxCell, ensureXlsxRow, resolveXlsxCells, resolveXlsxRows, updateXlsxWorksheetDimension,
  xlsxRowHasNoSemanticContent } from './worksheetGridXml.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { applyXlsxDeleteHyperlinkEdit } from './hyperlinkEditor.js';
import { applyXlsxDeleteCommentEdit } from './commentEditor.js';
import { applyXlsxDeleteThreadedCommentEdit } from './threadedCommentEditor.js';
import { shiftXlsxRuleScopes, shiftXlsxScopeRectangles } from './rangeMoveRules.js';
import { findXlsxVmlNoteClients } from './comments.js';
import { XLSX_DATA_VALIDATION_XM_NAMESPACE } from './dataValidation.js';

type Axis = 'row' | 'column';
type Point = { row: number; column: number };
type Rectangle = { start: Point; end: Point };
type Shift = { axis: Axis; mutation: 'insert' | 'delete'; start: number; count: number; orthogonal:{ first:number;last:number } };
const opposite = (axis: Axis): Axis => axis === 'row' ? 'column' : 'row';
const limit = (axis: Axis) => axis === 'row' ? MAX_XLSX_ROW : MAX_XLSX_COLUMN;
const key = (name: string) => ooxmlName('',name,'');
const formulaNames = new Set(['f','formula','formula1','formula2','definedName','calculatedColumnFormula','totalsRowFormula']);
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
  const before = new Map(entries);
  const shift = planShift(command);
  const workbook = parseXlsxWorkbookModel(entries);
  const sheet = workbook.sheets.find((entry:{id:string})=>entry.id===command.sheetId);
  if (!sheet || sheet.kind !== 'worksheet' || sheet.capabilities.content !== 'grid-read-write') throw new Error('单元格移位需要可编辑的工作表。');
  const model = parseXlsxWorksheetModel(entries,sheet.id,undefined);
  for (const item of [...model.mergedRanges,...model.tables]) {
    if (affects(shift,parseXlsxCellRangeReference(item.reference ?? item.range))) throw new Error('移位区域包含合并单元格或结构化表格。');
  }
  for (const cell of model.cells) {
    if (cell.formula?.range && affects(shift,cell.formula.range)) throw new Error('移位区域包含共享或数组公式区域。');
  }
  const ns = inspectXlsxPackage(entries).profile.spreadsheetml;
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
    if (addressAfter(shift,parseXlsxCellReference(thread.reference))) continue;
    applyXlsxDeleteThreadedCommentEdit(entries,{sheetId:sheet.id,commentId:thread.messages[0].id,deleteReplies:true});
    modelChanged = true;
  }
  const remaining = modelChanged ? parseXlsxWorksheetModel(entries,sheet.id,undefined) : model;
  const source = readArchiveText(entries,rootPart);
  const xml = parseOoxmlXml(source,rootPart);
  const root = firstOoxmlElement(xml,ns,'worksheet');
  const grid = root && firstOoxmlElement(root,ns,'sheetData');
  if (!grid) throw new Error('工作表缺少单元格网格。');
  const moving = [];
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
  for (const group of childOoxmlElements(root,ns,'hyperlinks')) for (const link of childOoxmlElements(group,ns,'hyperlink')) {
    const raw=getOoxmlAttribute(link,undefined,'ref');
    const shifted=shiftXlsxScopeRectangles(parseXlsxCellRangeReference(raw),shift);
    if (shifted.length!==1) throw new Error('移位将单个超链接拆成多个区域。');
    setOoxmlAttribute(link,key('ref'),address(shifted[0]!));
  }
  writeArchiveText(entries,rootPart,serializeOoxmlXml(xml));
  rewriteNotesAndThreads(entries,remaining,shift,ns);
  rewriteFormulas(entries,workbook,sheet,shift,ns);
  compactXlsxSharedStrings(entries);
  if (parseXlsxMetadataModel(entries)) {
    compactXlsxCellMetadata(entries);
    const metadata=parseXlsxMetadataModel(entries);
    if (metadata) compactXlsxValueMetadata(entries,metadata);
  }
  parseXlsxWorksheetModel(entries,sheet.id,undefined);
  return [...new Set([...before.keys(),...entries.keys()])].filter(part=>before.get(part)!==entries.get(part));
}

function rewriteNotesAndThreads(entries: Map<string,Uint8Array>, model: ReturnType<typeof parseXlsxWorksheetModel>, shift: Shift, ns: string) {
  const parts = new Map<string,string>();
  if (model.commentsPartPath) parts.set(model.commentsPartPath,'comment');
  for (const thread of model.reviewConversations) for (const msg of thread.messages) if (msg.partPath) parts.set(msg.partPath,'threadedComment');
  for (const [part,kind] of parts) {
    const original = readArchiveText(entries,part);
    const xml = parseOoxmlXml(original,part);
    visitOoxmlElements(xml,(node: ReturnType<typeof firstOoxmlElement>)=>{
      if (node.name.localName !== kind || kind === 'comment' && node.name.namespaceUri !== ns) return;
      const ref = getOoxmlAttribute(node,undefined,'ref');
      if (!ref) return;
      const moved = addressAfter(shift,parseXlsxCellReference(ref));
      if (moved) setOoxmlAttribute(node,key('ref'),formatXlsxCellReference(moved));
    });
    const next=serializeOoxmlXml(xml);
    if (next!==original) writeArchiveText(entries,part,next);
  }
  if (!model.legacyDrawingPartPath) return;
  const original=readArchiveText(entries,model.legacyDrawingPartPath);
  const xml=parseOoxmlXml(original,model.legacyDrawingPartPath);
  for (const client of findXlsxVmlNoteClients(xml)) {
    const field=(local:string)=>firstOoxmlElement(client,client.name.namespaceUri,local);
    const value=(node: ReturnType<typeof firstOoxmlElement>)=>node?.children.find((child:{kind:string})=>child.kind==='text')?.value;
    const row=field('Row'),column=field('Column');
    const position={row:Number(value(row))+1,column:Number(value(column))+1};
    const next=addressAfter(shift,position);
    if (!next || next[shift.axis]===position[shift.axis]) continue;
    const coordinate=shift.axis==='row' ? row : column;
    coordinate.children=[{kind:'text',value:String(next[shift.axis]-1)}];
    const anchor=field('Anchor');
    const values=value(anchor)?.split(',').map((part:string)=>Number(part.trim()));
    if (anchor && values?.length===8 && values.every(Number.isSafeInteger)) {
      const delta=next[shift.axis]-position[shift.axis];
      for (const index of shift.axis==='row' ? [2,6] : [0,4]) {
        values[index]=Math.max(0,Math.min(limit(shift.axis)-1,values[index]+delta));
      }
      anchor.children=[{kind:'text',value:values.join(', ')}];
    }
  }
  const updated=serializeOoxmlXml(xml);
  if (updated!==original) writeArchiveText(entries,model.legacyDrawingPartPath,updated);
}

function rewriteFormulas(entries: Map<string,Uint8Array>, workbook: ReturnType<typeof parseXlsxWorkbookModel>,
  target: {name:string;partPath:string}, shift: Shift, ns: string) {
  const targetIndex=workbook.sheets.findIndex((sheet:{partPath:string})=>sheet.partPath===target.partPath);
  const formulaNamespaces = new Set([ns,OOXML_NAMESPACE.chart,OOXML_NAMESPACE.strictChart,XLSX_DATA_VALIDATION_XM_NAMESPACE]);
  for (const part of [...entries.keys()].filter(part=>part.endsWith('.xml') && part!=='[Content_Types].xml')) {
    const original=readArchiveText(entries,part);
    const xml=parseOoxmlXml(original,part);
    if (firstOoxmlElement(xml,ns,'externalLink')) continue;
    let changed=false;
    const rewrite=(formula:string,local:boolean)=>rewriteXlsxFormulaGridReferences(formula,shift,{
      targetSheetName:target.name, transformUnqualified:local, orthogonal:shift.orthogonal,
    });
    visitOoxmlElements(xml,(node:ReturnType<typeof firstOoxmlElement>)=>{
      if (!formulaNamespaces.has(node.name.namespaceUri)) return;
      const local=part===target.partPath || part===workbook.partPath
        && node.name.localName==='definedName' && getOoxmlAttribute(node,undefined,'localSheetId')===String(targetIndex);
      for (const child of node.children) if (formulaNames.has(node.name.localName) && (child.kind==='text' || child.kind==='cdata')) {
        const next=rewrite(child.value,local);
        if (next!==child.value) { changed=true; child.value=next; }
      }
      if (node.name.localName==='cfvo' && getOoxmlAttribute(node,undefined,'type')==='formula') {
        const raw=getOoxmlAttribute(node,undefined,'val');
        if (!raw) return;
        const next=rewrite(raw,local);
        if (next!==raw) { changed=true; setOoxmlAttribute(node,key('val'),next); }
      }
    });
    if (changed) writeArchiveText(entries,part,serializeOoxmlXml(xml));
  }
}
