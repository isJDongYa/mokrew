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
import type { OoxmlElementSource } from '@mokrew/document/opc/ooxml/index';
import type { WorkbookCompatibilityLexical, WorkbookPackageRelationship } from '@mokrew/contracts/spreadsheet-package';
import { childOoxmlElements, decodeOoxmlXmlSource, findOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';

type LexicalPart = ReturnType<typeof parseOoxmlXml>;
type Entries = ReadonlyMap<string,Uint8Array>;
type Layout = { workbook:string; sheets:readonly { partPath:string; name:string }[] };
type Profile = { spreadsheetml:string; documentRelationships:string; conformance:'strict'|'transitional' };
type Threshold = { type?:string; value?:number|string; maximumValue?:number|string; valueIso?:string; maximumValueIso?:string };
type Criteria = Threshold & {kind:string};
type AutoFilter = { reference?:string; columns: readonly { columnId:number; criteria?: Criteria; hiddenButton:boolean; showButton:boolean }[] };

type SavedView = {guid:string;autoFilter?:AutoFilter};
type PivotThreshold = Threshold & {filterId?:string;field?:string;reference?:string;columnId?:string};

export type WorkbookCompatibilityAst = {
  workbook: {
    properties: { dateSystem:string };
    sheets?:readonly {name:string;partPath:string;specialSheet?:{customViews?:readonly SavedView[]}}[];
    advancedData?: {pivotTables?:readonly {sourcePart:string;partPath:string;dynamicThresholds?:readonly PivotThreshold[]}[]};
    security: { sharing: { verifier?: {kind:string}; readOnlyRecommended?:boolean; userName?:string } };
    calculationChain?: { partPath:string; cells: readonly { sheetId:string; cell:string; referenceAttribute:'r'|'ref';
      newDependencyLevel:boolean; childChain:boolean; newThread:boolean; declaredArray?:boolean; arrayFormula:boolean }[] };
  };
  worksheets: ReadonlyMap<string,{
    name:string; partPath:string;
    cells: readonly { reference:string; storageType?:string }[];
    cellPresentations?: ReadonlyMap<string,{ displayValue?:string; temporal?:{kind:string;iso?:string;serial?:number;dateSystem?:string} }>;
    autoFilter?: AutoFilter;
    customViews?:readonly SavedView[];
    tables?: readonly { partPath:string; filter?:AutoFilter }[];
  }>;
};

const read = (node: OoxmlElementSource | undefined,key:string) => getOoxmlAttribute(node,'',key);
const authored = (node: OoxmlElementSource | undefined,keys:readonly string[]) => keys.map(key=>[key,read(node,key)] as const);

export function inspectWorkbookCompatibilityLexicals(entries:Entries, relationships:readonly WorkbookPackageRelationship[],
  layout:Layout,profile:Profile,ast:WorkbookCompatibilityAst,signal?:AbortSignal):WorkbookCompatibilityLexical[] {
  const rows:WorkbookCompatibilityLexical[] = [];
  const ns = profile.spreadsheetml;
  const family = profile.conformance;
  const source = (part:string):LexicalPart|undefined => {
    signal?.throwIfAborted();
    const bytes = entries.get(part);
    return bytes && processMarkupCompatibility(parseOoxmlXml(decodeOoxmlXmlSource(bytes),part),SUPPORTED_XLSX_NAMESPACES);
  };
  const dateSystem = ast.workbook.properties.dateSystem;
  const add = (kind:WorkbookCompatibilityLexical['kind'],part:string,title:string,
    values:readonly (readonly [string,string|number|boolean|undefined])[],sheet?:string,reference?:string) => {
    const details = [{key:'conformance',value:family},...values.flatMap(([key,value])=>value===undefined ? [] : [{key,value:String(value)}])];
    rows.push({kind,part,title,details,...(sheet?{sheet}:{}),...(reference?{reference}:{})});
  };

  const threshold = (criterion:Threshold) => {
    const average=criterion.type==='aboveAverage'||criterion.type==='belowAverage';
    const numericOnly=criterion.value!==undefined && String(criterion.value).trim()!=='' &&
      Number.isFinite(Number(criterion.value)) && criterion.maximumValue===undefined &&
      criterion.valueIso===undefined && criterion.maximumValueIso===undefined;
    const warning=!average ? undefined : !numericOnly
      ? 'Unexpected mean threshold. Preserve the source, without interpreting a date as a mean.'
      : family==='strict' ? 'Strict §18.3.2.5 gives conflicting val and valIso rules. Retained the numeric val.' : undefined;
    return [
      ['type',criterion.type],['val',criterion.value],['maxVal',criterion.maximumValue],
      ['valIso',criterion.valueIso],['maxValIso',criterion.maximumValueIso],['warning',warning],
    ] as const;
  };
  const filters = (part:string,sheet:string,filter:AutoFilter|undefined,guid?:string) => {
    for (const column of filter?.columns ?? []) {
      const criterion = column.criteria;
      if (criterion?.kind!=='dynamic') continue;
      add('dynamic-filter',part,'dynamicFilter',[
        ['colId',column.columnId],...threshold(criterion),
        ['hiddenButton',column.hiddenButton],['showButton',column.showButton],['customView',guid],
      ],sheet,filter?.reference);
    }
  };
  for (const sheet of ast.worksheets.values()) {
    for (const cell of sheet.cells) {
      signal?.throwIfAborted();
      const presentation = sheet.cellPresentations?.get(cell.reference);
      const time = presentation?.temporal;
      if (!time) continue;
      add('date-storage',sheet.partPath,'Calendar storage',[
        ['t',cell.storageType],['v',time.iso??time.serial],['logical type',time.kind],
        ['date system',time.dateSystem??dateSystem],['display',presentation?.displayValue],
      ],sheet.name,cell.reference);
    }
    filters(sheet.partPath,sheet.name,sheet.autoFilter);
    for (const table of sheet.tables ?? []) filters(table.partPath,sheet.name,table.filter);
    for (const view of sheet.customViews ?? []) filters(sheet.partPath,sheet.name,view.autoFilter,view.guid);
  }
  for (const sheet of ast.workbook.sheets ?? []) {
    for (const view of sheet.specialSheet?.customViews ?? []) filters(sheet.partPath,sheet.name,view.autoFilter,view.guid);
  }
  const sheetNames = new Map(layout.sheets.map(sheet=>[sheet.partPath,sheet.name]));
  for (const pivot of ast.workbook.advancedData?.pivotTables ?? []) {
    signal?.throwIfAborted();
    for (const criterion of pivot.dynamicThresholds ?? []) add('dynamic-filter',pivot.partPath,'dynamicFilter',[
      ['colId',criterion.columnId],...threshold(criterion),
      ['pivotFilterId',criterion.filterId],['field',criterion.field],
    ],sheetNames.get(pivot.sourcePart),criterion.reference);
  }
  const chain = ast.workbook.calculationChain;
  if (chain) for (const item of chain.cells) {
    signal?.throwIfAborted();
    add('calculation-reference',chain.partPath,'calcChain',[
      [item.referenceAttribute,item.cell],['l',item.newDependencyLevel],['s',item.childChain],
      ['t',item.newThread],['a',item.declaredArray ?? item.arrayFormula],
    ],ast.worksheets.get(item.sheetId)?.name,item.cell);
  }

  const sharing = ast.workbook.security.sharing;
  const workbook = source(layout.workbook);
  const sharingElement = workbook && findOoxmlElements(workbook,ns,'fileSharing')[0];
  if (sharingElement) add('file-sharing',layout.workbook,'fileSharing',[
    ['readOnlyRecommended',sharing.readOnlyRecommended],['userName',sharing.userName],
    ['reservationPassword',sharing.verifier?.kind==='legacy'?'legacy verifier':undefined],
    ['algorithmName',sharing.verifier?.kind==='modern'?read(sharingElement,'algorithmName'):undefined],
  ]);

  const role = (name:string) => profile.documentRelationships+'/'+name;
  const registered = new Set(sheetNames.keys());
  const seen = new Set<string>();
  for (const link of relationships) {
    if (link.mode!=='Internal' || link.issue || seen.has(link.resolved)) continue;
    if ((link.type===role('pivotTable')&&registered.has(link.source))
        || (link.type===role('pivotCacheDefinition')&&link.source===layout.workbook)) {
      seen.add(link.resolved);
      const pivot = source(link.resolved);
      if (!pivot) continue;
      for (const area of findOoxmlElements(pivot,ns,'pivotArea')) add('pivot-area',link.resolved,'pivotArea',
        authored(area,['type','field','axis','dataOnly','labelOnly','grandRow','grandCol','cacheIndex','outline','offset','fieldPosition']));
    }
    if (link.type!==role('connections')||link.source!==layout.workbook) continue;
    seen.add(link.resolved);
    const connectionSource = source(link.resolved);
    if (!connectionSource) continue;
    for (const connection of findOoxmlElements(connectionSource,ns,'connection')) {
      for (const text of childOoxmlElements(connection,ns,'textPr')) {
        const fields = childOoxmlElements(text,ns,'textFields')[0];
        add('text-source',link.resolved,read(connection,'name')??'textPr',[
          ...authored(text,['sourceFile','fileType','characterSet','codePage','firstRow','prompt','delimited','decimal','thousands',
            'tab','space','comma','semicolon','consecutive','qualifier','delimiter']),
          ...((fields&&childOoxmlElements(fields,ns,'textField'))??[]).map((field,index:number)=>
            ['textField '+(index+1),[read(field,'type'),read(field,'position')].filter(Boolean).join(' · ')] as const),
        ]);
      }
    }
  }
  return rows;
}
