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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { rewriteFormulaHost, visitFormulaElements } from './formulaHosts.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, cloneOoxmlNode, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW } from './cellReference.js';
import { XLSX_DATA_VALIDATION_EXTENSION_URI, XLSX_DATA_VALIDATION_REVISION_NAMESPACE, XLSX_DATA_VALIDATION_X14_NAMESPACE,
  XLSX_DATA_VALIDATION_XM_NAMESPACE } from './dataValidation.js';
import { rewriteXlsxMovedFormulaReferences, translateXlsxFormulaA1References } from './formulaReferences.js';
import { transformXlsxGridInterval } from './referenceTransform.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { readXlsxConditionalRuleIdentity, writeXlsxConditionalRuleIdentity } from './objectIdentity.js';
import { retainXlsxConditionalRuleIdentities } from './conditionalFormattingEditor.js';
import { retainXlsxValidationIdentities, writeValidationUid } from './dataValidationEditor.js';
import { retainXlsxSparklineGroupIdentities } from './sparklineEditor.js';

type Element = OoxmlXmlElement;
type Address = { row: number; column: number };
type Rectangle = { start: Address; end: Address };
export type XlsxRangeMovement = { source: Rectangle; destination: Rectangle; rowDelta: number; columnDelta: number;
  sourceName: string; destinationName: string; sheetNames?: readonly string[] };
type RuleType = 'conditional' | 'extendedConditional' | 'validation' | 'extendedValidation';
type RuleLocation = { type: RuleType; element: Element; parent: Element; ancestors: Element[]; ranges: Rectangle[] };
type XmlContents = { root: Element; name: string };
type BandedShift = { axis: 'row' | 'column'; mutation: 'insert' | 'delete'; start: number; count: number;
  orthogonal:{ first:number;last:number } };

const x14 = XLSX_DATA_VALIDATION_X14_NAMESPACE;
const xm = XLSX_DATA_VALIDATION_XM_NAMESPACE;
const cfExtension = '{78C0D931-6437-407D-A8EE-F0AAD7539E65}';
const key = (name: string) => ooxmlName('', name, '');
const children = (root: Element, name: string) => childOoxmlElements(root, root.name.namespaceUri, name);
const attr = (element: Element, name: string) => getOoxmlAttribute(element, undefined, name);
const isValidation = (type: RuleType) => type === 'validation' || type === 'extendedValidation';
const nodeText = (element: Element) => element.children.flatMap(node => node.kind === 'text' || node.kind === 'cdata' ? [node.value] : []).join('');

function intersect(a: Rectangle, b: Rectangle): Rectangle | undefined {
  const start = { row: Math.max(a.start.row,b.start.row), column: Math.max(a.start.column,b.start.column) };
  const end = { row: Math.min(a.end.row,b.end.row), column: Math.min(a.end.column,b.end.column) };
  if (start.row <= end.row && start.column <= end.column) return { start, end };
  return undefined;
}
export function subtractXlsxRectangle(range: Rectangle, area: Rectangle): Rectangle[] {
  const inside = intersect(range, area);
  if (!inside) return [range];
  const { start, end } = range;
  const left = inside.start.column;
  const right = inside.end.column;
  const top = inside.start.row;
  const bottom = inside.end.row;
  const remaining: Rectangle[] = [];
  if (start.row < top) remaining.push({ start, end: { row: top - 1, column: end.column } });
  if (start.column < left) remaining.push({ start: { row: top, column: start.column }, end: { row: bottom, column: left - 1 } });
  if (right < end.column) remaining.push({ start: { row: top, column: right + 1 }, end: { row: bottom, column: end.column } });
  if (bottom < end.row) remaining.push({ start: { row: bottom + 1, column: start.column }, end });
  return remaining;
}
function rangeText(ranges: readonly Rectangle[]): string {
  return [...new Set(ranges.map(({ start,end }) => {
    const first = formatXlsxCellReference(start);
    const last = formatXlsxCellReference(end);
    return first === last ? first : first + ':' + last;
  }))].join(' ');
}
function rangesOf(element: Element): Rectangle[] {
  const extended = element.name.namespaceUri === x14;
  const reference = extended ? firstOoxmlElement(element, xm, 'sqref') : undefined;
  const raw = reference ? nodeText(reference) : attr(element,'sqref');
  return raw?.trim().split(/\s+/u).filter(Boolean).map(parseXlsxCellRangeReference) ?? [];
}
function setRanges(element: Element, ranges: readonly Rectangle[]): void {
  const value = rangeText(ranges);
  if (element.name.namespaceUri === x14) {
    const ref = firstOoxmlElement(element,xm,'sqref');
    if (!ref) throw new Error('XLSX extended rule lacks its sqref element');
    ref.children = [{ kind: 'text', value }];
  } else setOoxmlAttribute(element,key('sqref'),value);
}
function sheetExt(root: Element, uri: string) {
  const list = children(root,'extLst')[0];
  const extension = list && children(list,'ext').find(candidate => attr(candidate,'uri') === uri);
  return { list, extension };
}
function locations(root: Element): RuleLocation[] {
  const result: RuleLocation[] = [];
  const add = (type: RuleType, parent: Element, name: string, ancestors: Element[]) => {
    for (const element of children(parent,name)) {
      const ranges = rangesOf(element);
      if (ranges.length) result.push({ type, parent, element, ancestors, ranges });
    }
  };
  add('conditional',root,'conditionalFormatting',[root]);
  const dv = children(root,'dataValidations')[0];
  if (dv) add('validation',dv,'dataValidation',[root,dv]);
  for (const { uri,type,containerName,nodeName } of [
    { uri:cfExtension,type:'extendedConditional',containerName:'conditionalFormattings',nodeName:'conditionalFormatting' },
    { uri:XLSX_DATA_VALIDATION_EXTENSION_URI,type:'extendedValidation',containerName:'dataValidations',nodeName:'dataValidation' },
  ] as const) {
    const { list,extension } = sheetExt(root,uri);
    const parent = extension && firstOoxmlElement(extension,x14,containerName);
    if (list && extension && parent) add(type,parent,nodeName,[root,list,extension,parent]);
  }
  return result;
}
function retainBindings(element: Element, ancestors: Element[]): void {
  const bindings = new Map<string,{name:ReturnType<typeof ooxmlName>;value:string}>();
  for (const ancestor of [...ancestors,element]) {
    for (const attribute of ancestor.attributes) if (attribute.name.namespaceUri === OOXML_NAMESPACE.xmlns) {
      bindings.set(attribute.name.localName,attribute);
    }
  }
  for (const { name,value } of bindings.values()) setOoxmlAttribute(element,name,value);
}
function insertOrdered(root: Element, child: Element) {
  const order = xlsxWorksheetChildOrder(child.name.localName) ?? Infinity;
  const next = root.children.findIndex(element => element.kind === 'element' && element.name.namespaceUri === root.name.namespaceUri
    && (xlsxWorksheetChildOrder(element.name.localName) ?? Infinity) > order);
  root.children.splice(next < 0 ? root.children.length : next,0,child);
}
function nativeChild(root: Element, local: string): Element {
  return ooxmlElement(ooxmlName(root.name.prefix,local,root.name.namespaceUri));
}
function targetParent(root: Element, location: RuleLocation): Element {
  if (location.type === 'conditional') return root;
  if (location.type === 'validation') {
    const current = children(root,'dataValidations')[0];
    if (current) return current;
    const value = nativeChild(root,'dataValidations');
    for (const name of ['disablePrompts','xWindow','yWindow']) setOoxmlAttribute(value,key(name),attr(location.parent,name));
    insertOrdered(root,value);
    return value;
  }
  const uri = location.type === 'extendedConditional' ? cfExtension : XLSX_DATA_VALIDATION_EXTENSION_URI;
  let { list,extension } = sheetExt(root,uri);
  if (!list) {
    list = nativeChild(root,'extLst');
    insertOrdered(root,list);
  }
  if (!extension) {
    extension = nativeChild(root,'ext');
    setOoxmlAttribute(extension,key('uri'),uri);
    list.children.push(extension);
  }
  const current = firstOoxmlElement(extension,x14,location.parent.name.localName);
  if (current) return current;
  const value = cloneOoxmlNode(location.parent);
  value.children = [];
  retainBindings(value,location.ancestors);
  extension.children.push(value);
  return value;
}
function rewriteFormulas(group: Element, move: XlsxRangeMovement, previousSheet: string, currentSheet: string,
  oldAnchor: Address, newSourceAnchor: Address): boolean {
  let changed = false;
  const translate = (formula: string) => rewriteXlsxMovedFormulaReferences(translateXlsxFormulaA1References(formula,
    newSourceAnchor.row-oldAnchor.row,newSourceAnchor.column-oldAnchor.column),move,previousSheet,currentSheet);
  visitFormulaElements(group,(node: Element) => {
    const { namespaceUri,localName } = node.name;
    if (namespaceUri===group.name.namespaceUri || namespaceUri===xm && localName==='f')
      changed=rewriteFormulaHost(node,translate) || changed;
  });
  return changed;
}
function conditionalUsesFormula(group: Element): boolean {
  let present = false;
  visitFormulaElements(group,(node: Element) => {
    const { namespaceUri,localName } = node.name;
    if (namespaceUri === xm && localName === 'f' || namespaceUri === group.name.namespaceUri
      && (localName === 'formula' || localName === 'cfvo' && attr(node,'type') === 'formula')) present = true;
  });
  return present;
}
export function retainXlsxRuleIdentities(root: Element, model: { conditionalFormattingRules: readonly import('./spreadsheetTypes.js').XlsxConditionalFormattingRuleModel[];
  dataValidations: readonly {index: number; uid?: string; source: string}[]; sparklineGroups: readonly {index:number; uid?:string}[] }): void {
  const namespace = root.name.namespaceUri;
  retainXlsxConditionalRuleIdentities(root, namespace, model.conditionalFormattingRules);
  retainXlsxValidationIdentities(root, namespace, model.dataValidations);
  retainXlsxSparklineGroupIdentities(root, model.sparklineGroups, undefined);
}
function adjustCloneIds(group: Element, generated: Map<string,string>, allocateIdentity: () => string): void {
  const newId = (old: string) => {
    let value = generated.get(old.toUpperCase());
    if (!value) { value = allocateIdentity(); generated.set(old.toUpperCase(),value); }
    return value;
  };
  visitFormulaElements({ children:[group] },(node: Element) => {
    if (node.name.localName === 'dataValidation') {
      const uid = node.attributes.find(item => item.name.namespaceUri === XLSX_DATA_VALIDATION_REVISION_NAMESPACE && item.name.localName === 'uid');
      if (uid) setOoxmlAttribute(node,uid.name,newId(uid.value));
    }
    if (node.name.localName === 'cfRule' && node.name.namespaceUri !== x14) {
      const uid = readXlsxConditionalRuleIdentity(node);
      if (uid) writeXlsxConditionalRuleIdentity(node, newId(uid));
    }
    if (node.name.namespaceUri !== x14) return;
    if (node.name.localName === 'cfRule') {
      const id = attr(node,'id');
      if (id) setOoxmlAttribute(node,key('id'),newId(id));
    }
    if (node.name.localName === 'id') for (const text of node.children) {
      if (text.kind === 'text' && text.value.trim()) text.value = newId(text.value.trim());
    }
  });
}
function cleanRuleContainers(root: Element, moved: Set<Element>): void {
  const conditionals = locations(root);
  const baseRules = conditionals.filter(rule => rule.type === 'conditional').flatMap(rule => children(rule.element,'cfRule'));
  const extendedRules = conditionals.filter(rule => rule.type === 'extendedConditional').flatMap(rule => children(rule.element,'cfRule'));
  const affected = new Set([...baseRules,...extendedRules].filter(rule => moved.has(rule)));
  const used = new Set([...baseRules,...extendedRules].filter(rule => !affected.has(rule))
    .map(rule => Number(attr(rule,'priority'))).filter(Number.isFinite));
  let priority = Math.max(0,...used);
  for (const rule of [...affected].sort((a,b) => Number(attr(a,'priority'))-Number(attr(b,'priority')))) {
    if (attr(rule,'priority') === undefined) continue;
    const current = Number(attr(rule,'priority'));
    const next = used.has(current) ? priority + 1 : current;
    if (next !== current) setOoxmlAttribute(rule,key('priority'),String(next));
    used.add(next);
    priority = Math.max(priority,next);
  }
  const validations = children(root,'dataValidations')[0];
  if (validations) updateContainer(root,validations,'dataValidation',true);
  for (const [uri, name, child, count] of [
    [cfExtension,'conditionalFormattings','conditionalFormatting',false],
    [XLSX_DATA_VALIDATION_EXTENSION_URI,'dataValidations','dataValidation',true],
  ] as const) {
    const { list,extension } = sheetExt(root,uri);
    const container = extension && firstOoxmlElement(extension,x14,name);
    if (!list || !extension || !container) continue;
    updateContainer(extension,container,child,count);
    if (!childOoxmlElements(extension,undefined,undefined).length) list.children.splice(list.children.indexOf(extension),1);
    if (!childOoxmlElements(list,undefined,undefined).length) root.children.splice(root.children.indexOf(list),1);
  }
}
function updateContainer(parent: Element, container: Element, child: string, count: boolean): void {
  const number = children(container,child).length;
  if (!number && childOoxmlElements(container,undefined,undefined).length === 0) parent.children.splice(parent.children.indexOf(container),1);
  else if (count) setOoxmlAttribute(container,key('count'),String(number));
}

/** Cuts applies-to ranges in groups instead of splitting range-wide rules into one rule per cell. */
export function moveXlsxRangeRules(sheets: readonly XmlContents[], move: XlsxRangeMovement,
  allocateIdentity: () => string): ReadonlySet<string> {
  const origin = sheets.find(sheet => sheet.name === move.sourceName);
  const target = sheets.find(sheet => sheet.name === move.destinationName);
  if (!origin || !target) throw new Error('Missing XLSX move source or destination');
  const incoming: { location: RuleLocation; element: Element }[] = [];
  const moved = new Set<Element>();
  const changed = new Set<string>();
  const generatedIds = new Map<string,string>();
  const shift = (point: Address) => ({ row:point.row+move.rowDelta, column:point.column+move.columnDelta });
  for (const sheet of sheets) {
    for (const location of locations(sheet.root)) {
      const { element, parent, ranges, type } = location;
      const anchor = itemAt(ranges, 0).start;
      const transfer = sheet === origin ? ranges.map(area => intersect(area,move.source)).filter((area): area is Rectangle => !!area) : [];
      let remaining = transfer.length ? ranges.flatMap(area => subtractXlsxRectangle(area,move.source)) : ranges;
      if (sheet === target && isValidation(type)) remaining = remaining.flatMap(area => subtractXlsxRectangle(area,move.destination));
      if (transfer.length) {
        const shifted = transfer.map(area=>({ start:shift(area.start),end:shift(area.end) }));
        if (sheet === target && !isValidation(type) && !conditionalUsesFormula(element)) {
          const extra = remaining.reduce((pieces,area)=>pieces.flatMap(piece=>subtractXlsxRectangle(piece,area)),shifted);
          setRanges(element,[...remaining,...extra]);
          changed.add(sheet.name);
          continue;
        }
        const copy = cloneOoxmlNode(element);
        if (remaining.length) adjustCloneIds(copy,generatedIds,allocateIdentity);
        if (sheet !== target) retainBindings(copy, location.ancestors);
        if (isValidation(type)) {
          const uid = getOoxmlAttribute(copy, XLSX_DATA_VALIDATION_REVISION_NAMESPACE, 'uid');
          if (uid) writeValidationUid(target.root, copy, uid);
        }
        setRanges(copy,shifted);
        rewriteFormulas(copy,move,sheet.name,target.name,anchor,itemAt(transfer, 0).start);
        for (const rule of children(copy,'cfRule')) moved.add(rule);
        incoming.push({ location,element:copy });
        changed.add(sheet.name);
        changed.add(target.name);
      }
      if (!remaining.length) {
        parent.children.splice(parent.children.indexOf(element),1);
        changed.add(sheet.name);
      }
      else {
        if (rangeText(remaining) !== rangeText(ranges)) {
          setRanges(element,remaining);
          changed.add(sheet.name);
        }
        if (rewriteFormulas(element,move,sheet.name,sheet.name,anchor,itemAt(remaining, 0).start)) changed.add(sheet.name);
      }
    }
  }
  for (const { location,element } of incoming) {
    const parent = targetParent(target.root,location);
    if (parent === target.root) insertOrdered(parent,element);
    else parent.children.push(element);
  }
  if (changed.has(origin.name)) cleanRuleContainers(origin.root,origin === target ? moved : new Set<OoxmlXmlElement>());
  if (target !== origin && changed.has(target.name)) cleanRuleContainers(target.root,moved);
  return changed;
}

export function retargetXlsxRuleDependencies(root: Element, name: string, move: XlsxRangeMovement): boolean {
  let changed = false;
  for (const { element,ranges } of locations(root)) {
    const anchor = itemAt(ranges, 0).start;
    if (rewriteFormulas(element,move,name,name,anchor,anchor)) changed = true;
  }
  return changed;
}

export function shiftXlsxScopeRectangles(range: Rectangle, shift: BandedShift): Rectangle[] {
  const { axis,orthogonal } = shift;
  const cross = axis==='row' ? 'column' : 'row';
  const first = Math.max(range.start[cross],orthogonal.first);
  const last = Math.min(range.end[cross],orthogonal.last);
  if (first>last || range.end[axis]<shift.start) return [range];
  const max = axis==='row' ? MAX_XLSX_ROW : MAX_XLSX_COLUMN;
  const value = transformXlsxGridInterval(range.start[axis],range.end[axis],shift);
  const parts: Rectangle[]=[];
  if (range.start[cross]<first) parts.push({start:range.start,end:{...range.end,[cross]:first-1}});
  if (value && value.start<=max) parts.push({start:{...range.start,[cross]:first,[axis]:value.start},
    end:{...range.end,[cross]:last,[axis]:Math.min(value.end,max)}});
  if (range.end[cross]>last) parts.push({start:{...range.start,[cross]:last+1},end:range.end});
  return parts;
}

// A relative rule is stored at the first cell of its first area. If that
// cell is deleted, first evaluate the relative offset from the surviving
// source cell. The ordinary reference rewrite then closes the deleted gap.
export function rebaseDeletedRuleOrigins(root: Element, edit: Omit<BandedShift,'orthogonal'> & {
  orthogonal?:BandedShift['orthogonal']}): void {
  if (edit.mutation!=='delete') return;
  const {axis,start,count}=edit;
  const cross=axis==='row'?'column':'row';
  const band=edit.orthogonal ?? {first:1,last:cross==='row'?MAX_XLSX_ROW:MAX_XLSX_COLUMN};
  const inBand=(point:Address)=>point[cross]>=band.first && point[cross]<=band.last;
  for (const {element,ranges} of locations(root)) {
    const prior=itemAt(ranges, 0).start;
    if (!inBand(prior) || prior[axis]<start || prior[axis]>=start+count) continue;
    const next=ranges.flatMap(range=>shiftXlsxScopeRectangles(range,{...edit,orthogonal:band}))[0]?.start;
    if (!next) continue;
    const source=inBand(next) && next[axis]>=start ? {...next,[axis]:next[axis]+count} : next;
    visitFormulaElements(element,(node:Element)=>{
      if (node.name.namespaceUri===element.name.namespaceUri || node.name.namespaceUri===xm && node.name.localName==='f')
        rewriteFormulaHost(node,(text:string)=>translateXlsxFormulaA1References(text,source.row-prior.row,source.column-prior.column));
    });
  }
}

export function shiftXlsxRuleScopes(root: Element, shift: BandedShift): void {
  for (const { element,parent,ranges } of locations(root)) {
    const remaining = ranges.flatMap(range=>shiftXlsxScopeRectangles(range,shift));
    if (!remaining.length) parent.children.splice(parent.children.indexOf(element),1);
    else if (rangeText(remaining)!==rangeText(ranges)) setRanges(element,remaining);
  }
  cleanRuleContainers(root,new Set<OoxmlXmlElement>());
}
