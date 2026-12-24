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
import { xlsxInlineText } from './richText.js';
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { isAbsolute, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellReference } from '@mokrew/document/xlsx/cell-reference';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { parseXlsxSharedStringTable } from './sharedStrings.js';
import { inspectXlsxPackage } from './package.js';
import { missingWorkbookPath } from './externalLinkExtensions.js';
import { applyXlsxUpdateTableEdit } from './tableEditor.js';

type EntryMap = Map<string, Uint8Array>;
type Link = { id: string; type: string; targetMode: 'Internal' | 'External'; target: string; resolvedTarget: string };
type LinkSet = { sourcePart: string; relationships: readonly Link[] };
type Name = { prefix: string; namespaceUri: string; localName: string; qualifiedName: string };
type XmlText = { kind: 'text' | 'cdata'; value: string };
type XmlElement = { kind: 'element'; name: Name; attributes: {name:Name;value:string}[]; children: (XmlElement | XmlText)[] };
type Cell = { reference: string; row: number; column: number; content?: import('./calculationTypes.js').CellContent };
type Sheet = { id: string; name: string; partPath: string; cells: readonly Cell[]; opaqueSource?: boolean;
  tables?: readonly { id: string; partPath: string }[] };
type SourceWorkbook = { worksheets: ReadonlyMap<string,Sheet>; sharedStrings: readonly {text?:string}[];
  definedNames:readonly {name:string;formula:string;scope:{kind?:string;sheetId?:string}}[] };
const normalized = (name:string) => name.toLocaleLowerCase('und');
type CurrentWorkbook = { workbook: { externalReferences: readonly { partPath: string }[] };
  worksheets: ReadonlyMap<string,Sheet> };
const maxWorkbookBytes = 20 * 1024 * 1024;
const maxInitialValues = 20_000;

const attr = (node: XmlElement|undefined,name: string,namespace = '') =>
  getOoxmlAttribute(node,namespace,name);
const children = (node: XmlElement|undefined,namespace: string,name: string): XmlElement[] => node ? childOoxmlElements(node,namespace,name) as XmlElement[] : [];
const first = (node: XmlElement|undefined,namespace: string,name: string) => children(node,namespace,name)[0];
const sameFile = (left: string,right: string) => resolve(left) === resolve(right);
const make = (parent: XmlElement,localName: string): XmlElement =>
  ooxmlElement(ooxmlName(parent.name.prefix,localName,parent.name.namespaceUri)) as XmlElement;
const put = (node: XmlElement,name: string,value: string) => setOoxmlAttribute(node,ooxmlName('',name,''),value);
const links = (sets: readonly LinkSet[],owner: string) => sets.find(set=>set.sourcePart===owner)?.relationships ?? [];

function accessibleWorkbook(command: Record<string,unknown>, destinationPath: string) {
  const {path,base64} = command;
  if (typeof path!=='string'||!isAbsolute(path)||path.includes('\0')||! /\.(xlsx|xlsm|xltx|xltm)$/iu.test(path)
      ||typeof base64!=='string'||base64.length>Math.ceil(maxWorkbookBytes/3)*4
      ||! /^[A-Za-z0-9+/]*={0,2}$/u.test(base64)) {
    throw new Error('Choose an authorized local OOXML workbook');
  }
  if (isAbsolute(destinationPath)&&sameFile(path,destinationPath)) throw new Error('A workbook cannot link to itself');
  const bytes = Buffer.from(base64,'base64');
  if (!bytes.length || bytes.toString('base64')!==base64) throw new Error('Invalid authorized workbook snapshot');
  if (bytes.length>maxWorkbookBytes) throw new Error('The source workbook must be at most 20 MiB');
  const entries = readOoxmlArchive(bytes);
  // This only checks the selected package. Source relationships are never followed outside it.
  inspectXlsxPackage(entries);
  return { path,entries };
}

function nativeCacheValue(cell: Cell,strings: readonly {text?:string}[],strict:boolean) {
  const data = cell.content;
  if (!data) return undefined;
  if (data.kind==='number' && Number.isFinite(data.value)) return {type:'n',text:String(data.value)};
  if (data.kind==='boolean') return {type:'b',text:data.value?'1':'0'};
  if (data.kind==='error' && data.code) return {type:'e',text:data.code};
  if (data.kind==='date' && data.iso) return {type:strict?'d':'str',text:data.iso};
  const string = data.kind==='sharedString' && data.index!==undefined ? strings[data.index]?.text : data.kind==='inlineString'
    ? xlsxInlineText(data.value) : data.kind==='formulaString' ? data.value : undefined;
  return typeof string==='string' ? {type:'str',text:string} : undefined;
}

function replaceCacheValue(cell: XmlElement,data: {type:string;text:string}) {
  put(cell,'t',data.type);
  setOoxmlAttribute(cell,ooxmlName('','vm',''),undefined);
  const value = first(cell,cell.name.namespaceUri,'v') ?? make(cell,'v');
  value.children = [{kind:'text',value:data.text}];
  if (!cell.children.includes(value)) cell.children.push(value);
}

function refreshWorkbookCache(book: XmlElement,upstream: SourceWorkbook,strict:boolean): boolean {
  const ns = book.name.namespaceUri;
  const declarations = children(first(book,ns,'sheetNames'),ns,'sheetName').map(item=>attr(item,'val'));
  if (!declarations.some(Boolean)) throw new Error('No worksheet names are registered on this external link');
  const upstreamSheets=upstream.worksheets;
  const base = first(book,ns,'sheetDataSet');
  const current = base ?? make(book,'sheetDataSet');
  for (const sheet of children(current,ns,'sheetData')) {
    for (const row of children(sheet,ns,'row')) {
      if (children(row,ns,'cell').some(cell=>!attr(cell,'r')))
        throw new Error('Cannot refresh external cache without a cell address in sheet '+attr(sheet,'sheetId')+', row '+attr(row,'r'));
    }
  }
  let changed = false;
  // Refresh only names already declared by the consumer. A local name on
  // one sheet must never shadow a workbook name or another sheet's name.
  const names=new Map(upstream.definedNames.map(item=>[(item.scope.sheetId??'')+'\0'+normalized(item.name),item]));
  for(const entry of children(first(book,ns,'definedNames'),ns,'definedName')) {
    const scope=attr(entry,'sheetId');
    const id=scope===undefined?'':upstreamSheets.get(normalized(declarations[Number(scope)]??''))?.id;
    if(id===undefined)throw new Error('Cannot resolve the external defined name scope');
    const match=names.get(id+'\0'+normalized(attr(entry,'name')??''));
    if(!match)continue; // A partial delivery need not contain all earlier names.
    const prior=attr(entry,'refersTo');
    const formula=match.formula.replace(/^=/u,'');
    if(prior?.replace(/^=/u,'')===formula)continue;
    const target=sheetRange(formula);
    if(!target?.sheet||!upstreamSheets.has(normalized(target.sheet)))
      throw new Error('Cannot safely cache the changed external name '+match.name);
    put(entry,'refersTo',(prior?.startsWith('=')?'=':'')+formula);
    changed=true;
  }
  let proposed = 0;
  for (const [index,name] of declarations.entries()) {
    const sheet = name ? upstreamSheets.get(normalized(name)) : undefined;
    if (!sheet || sheet.opaqueSource) throw new Error('Missing or unreadable linked worksheet '+(name??index));
    const saved = children(current,ns,'sheetData').find(item=>Number(attr(item,'sheetId'))===index);
    if(saved&&['true','1'].includes(attr(saved,'refreshError')??'')){
      put(saved,'refreshError','0');
      changed=true;
    }
    const records = children(saved,ns,'row').flatMap(row=>children(row,ns,'cell'));
    if (records.length) {
      const cells = new Map(sheet.cells.map(cell=>[cell.reference,cell]));
      for (const record of records) {
        const address = attr(record,'r');
        const source = address ? cells.get(address.trim().replace(/\$/gu,'').toUpperCase()) : undefined;
        const value = source && nativeCacheValue(source,upstream.sharedStrings,strict);
        if (!value) continue;
        const currentValue = first(record,ns,'v')?.children
          .filter((item):item is XmlText=>item.kind==='text'||item.kind==='cdata').map(item=>item.value).join('');
        if ((attr(record,'t')??'n')===value.type && currentValue===value.text) continue;
        replaceCacheValue(record,value);
        changed = true;
      }
      continue;
    }
    const projected = sheet.cells.flatMap(cell => {
      const value = nativeCacheValue(cell,upstream.sharedStrings,strict);
      return value ? [{cell,value}] : [];
    });
    proposed += projected.length;
    if (proposed>maxInitialValues) throw new Error('The linked source exceeds the 20,000-cell initial cache limit');
    if (!projected.length) continue;
    const data = saved ?? make(current,'sheetData');
    put(data,'sheetId',String(index));
    const byRow = new Map<number,XmlElement>();
    for (const {cell,value} of projected) {
      let row = byRow.get(cell.row);
      if (!row) { row=make(data,'row'); put(row,'r',String(cell.row)); byRow.set(cell.row,row) }
      const record = make(row,'cell');
      put(record,'r',cell.reference);
      replaceCacheValue(record,value);
      row.children.push(record);
    }
    // An empty cache can still declare rows. Replace those placeholders
    // instead of appending a second row with the same index.
    const emptyRows=new Set(children(data,ns,'row'));
    data.children=data.children.filter(node=>node.kind!=='element'||!emptyRows.has(node));
    for (const [,row] of [...byRow].sort(([a],[b])=>a-b)) {
      row.children.sort((a,b)=>a.kind==='element'&&b.kind==='element'
        ? parseXlsxCellReference(attr(a,'r')??'').column - parseXlsxCellReference(attr(b,'r')??'').column : 0);
      data.children.push(row);
    }
    if (!saved) current.children.push(data);
    changed = true;
  }
  if (changed && !base) book.children.push(current);
  return changed;
}

export function editLinkedWorkbook(entries: EntryMap, workbook: CurrentWorkbook, command: Record<string,unknown>, destinationPath: string) {
  const part = command.part;
  if (typeof part!=='string'||!workbook.workbook.externalReferences.some(item=>item.partPath===part))
    throw new Error('The external workbook link is not registered in this workbook');
  const pkg = readXlsxPackageGraph(entries);
  const {profile} = inspectXlsxPackage(entries,pkg);
  const ns = profile.spreadsheetml;
  const document = readXlsxPartTree(entries, part);
  const root = firstOoxmlElement(document,ns,'externalLink') as XmlElement|undefined;
  const book = first(root,ns,'externalBook');
  const id = attr(book,'id',profile.relationshipAttributes);
  const type = profile.documentRelationships+'/externalLinkPath';
  const relationship = links(pkg.relationshipSets,part).find(item=>item.id===id&&(item.type===type||item.type===missingWorkbookPath)&&item.targetMode==='External');
  if (!book||!relationship) throw new Error('This link does not point to an external workbook');
  if (relationship.type===missingWorkbookPath && command.kind!=='workbook.replaceLinkedWorkbook')
    throw new Error('Missing link source. Select a replacement workbook first.');
  const upstream = accessibleWorkbook(command,destinationPath);
  const model = parseXlsxWorkbookModel(upstream.entries);
  const labels = children(first(book,ns,'sheetNames'),ns,'sheetName').map(item=>normalized(attr(item,'val')??''));
  const names = new Set(labels);
  if(names.size!==labels.length||names.has(''))throw new Error('Ambiguous linked worksheet name');
  const selected=model.sheets.filter((sheet:{name:string;kind:string})=>sheet.kind==='worksheet'&&names.has(normalized(sheet.name)));
  if (command.kind==='workbook.replaceLinkedWorkbook') {
    if(selected.length!==names.size)throw new Error('Missing linked worksheet in replacement workbook');
    const target = pathToFileURL(upstream.path).href;
    updateOoxmlRelationships(entries,part,{upsert:[{ id:relationship.id,type,target,targetMode:'External' }]}, xlsxPartDrafts(entries));
    return;
  }
  const url = isAbsolute(relationship.target) ? pathToFileURL(relationship.target)
    : new URL(relationship.target.replace(/\\/gu,'/'),pathToFileURL(destinationPath));
  if (url.protocol!=='file:' || !sameFile(fileURLToPath(url),upstream.path))
    throw new Error('Select the current local link target, or replace the source first');
  // Only bind the selected upstream worksheets. This cache refresh never
  // opens a second editing session or follows a link from the source.
  const worksheets = new Map<string,ReturnType<typeof parseXlsxWorksheetModel>>();
  for (const sheet of selected) {
    worksheets.set(normalized(sheet.name),parseXlsxWorksheetModel(upstream.entries,sheet.id,undefined,{workbook:model}));
  }
  const rendered:SourceWorkbook={worksheets,definedNames:model.definedNames,
    sharedStrings:parseXlsxSharedStringTable(upstream.entries)?.items ?? []};
  if (refreshWorkbookCache(book,rendered,profile.conformance==='strict')) writeXlsxPartTree(entries, part, document);
  // This source is available only during the explicit, user-selected refresh.
  // Do not attach the upstream book or paths to the saved formula environment.
  return {index:String(workbook.workbook.externalReferences.findIndex(item=>item.partPath===part)+1),
    worksheets,sharedStrings:rendered.sharedStrings};
}

export function editLinkedQueryRange(entries: EntryMap, workbook: CurrentWorkbook, command: Record<string,unknown>) {
  const {sheetId,part,range} = command;
  if (typeof sheetId!=='string'||typeof part!=='string'||typeof range!=='string') throw new Error('Select a valid query table range');
  const sheet = workbook.worksheets.get(sheetId);
  const pkg = readXlsxPackageGraph(entries);
  const {profile} = inspectXlsxPackage(entries,pkg);
  const table = sheet?.tables?.find(table => links(pkg.relationshipSets,table.partPath).some(link =>
    link.type===profile.documentRelationships+'/queryTable' && link.targetMode==='Internal' && link.resolvedTarget===part));
  if (!table) throw new Error('The query is not attached to a table on the selected worksheet');
  return applyXlsxUpdateTableEdit(entries,{sheetId,tableId:table.id,range});
}
