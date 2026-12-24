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
import {rewritePivotInput} from './pivotDynamicSource.js';
import {rewriteXlsxFormulaSheetReference} from './formulaReferences.js';
import {OOXML_NAMESPACE} from '@mokrew/document/opc/ooxml/namespaces';
import {firstOoxmlElement, childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {readXlsxPartTree, writeXlsxPartTree} from '../opc/partTrees.js';
import type { PivotDynamicSource } from './pivotDynamicSource.js';
import type { XlsxPivotChartLink } from './pivotLinkedParts.js';

type PivotSheetLinks = {
  pivotTables?: readonly { sourcePart: string; name: string }[];
  pivotCacheDefinitions?: readonly {
    partPath: string;
    source: { kind: string; relationshipId?: string; sheetName?: string };
    dynamicSource?: PivotDynamicSource;
  }[];
  pivotLinks?: { charts: readonly XlsxPivotChartLink[] };
};

type Element = ReturnType<typeof firstOoxmlElement>;
type Entries = Parameters<typeof writeXlsxPartTree>[0];
const same=(a:unknown,b:unknown)=>typeof a==='string'&&typeof b==='string'&&a.toLocaleLowerCase('und')===b.toLocaleLowerCase('und');
const attr=(node:Element,name:string)=>getOoxmlAttribute(node,'',name);
const child=(node:Element,name:string)=>node && firstOoxmlElement(node,node.name.namespaceUri,name);

// Neither c:pivotSource/c:name nor worksheetSource/@sheet is an A1 formula.
// Bind each to its actual local report or source before rewriting it.
export function renamePivotSheetLinks(entries:Entries,catalog:PivotSheetLinks|undefined,
  sheet:{partPath:string;name:string},next:string,workbookName?:string) {
  for(const cache of catalog?.pivotCacheDefinitions??[]){
    const {source}=cache;
    if(cache.dynamicSource?.kind==='formula')rewritePivotInput(entries,cache.partPath,cache.dynamicSource,
      formula=>rewriteXlsxFormulaSheetReference(formula,sheet.name,next));
    if(source.kind!=='worksheet'||source.relationshipId!==undefined||!same(source.sheetName,sheet.name))continue;
    const doc=readXlsxPartTree(entries,cache.partPath);
    const root=doc.children.find((node:{kind:string})=>node.kind==='element');
    const from=child(child(root as OoxmlXmlElement,'cacheSource'),'worksheetSource');
    if(!from||!same(attr(from,'sheet'),sheet.name))continue;
    setOoxmlAttribute(from,ooxmlName('','sheet',''),next);
    writeXlsxPartTree(entries,cache.partPath,doc);
  }
  for(const link of catalog?.pivotLinks?.charts??[]){
    if(!link.worksheetPivot||link.externalPath||link.book&&!same(link.book,workbookName)||!same(link.sheet,sheet.name))continue;
    if(!catalog?.pivotTables?.some(table=>table.sourcePart===sheet.partPath&&same(table.name,link.name)))continue;
    const doc=readXlsxPartTree(entries,link.chartPart);
    const root=doc.children.find(n=>n.kind==='element');
    const node=child(child(root,'pivotSource'),'name');
    const text=node?.children.filter(n=>n.kind==='text'||n.kind==='cdata');
    if(!text?.length)continue;
    const split=link.source.lastIndexOf('!');
    const owner=(link.book?'['+link.book+']':'')+next;
    const prefix=link.source.startsWith("'")?"'"+owner.replaceAll("'","''")+"'":owner;
    itemAt(text, 0).value=prefix+link.source.slice(split);
    for(const item of text.slice(1))item.value='';
    writeXlsxPartTree(entries,link.chartPart,doc);
  }
}

// Only update an intact generated dashboard caption. Never search/replace
// ordinary cells, a user-edited caption, a formula, or an external hyperlink.
export function renameDashboardCaption(root:Element,oldName:string,newName:string) {
  if(root?.name.localName!=='worksheet')return false;
  const ns=root.name.namespaceUri;
  if(ns!==OOXML_NAMESPACE.spreadsheetml&&ns!==OOXML_NAMESPACE.strictSpreadsheetml)return false;
  const links=child(root,'hyperlinks');
  if(!links||!child(root,'drawing'))return false;
  const source="'"+oldName.replaceAll("'","''")+"'!";
  const link=childOoxmlElements(links,ns,'hyperlink').find((l:Element)=>attr(l,'ref')==='B3'
    &&getOoxmlAttribute(l,undefined,'id')===undefined&&attr(l,'location')?.startsWith(source));
  if(!link)return false;
  const location=attr(link,'location');
  const merges=child(root,'mergeCells');
  if(!merges)return false;
  const ranges=new Set(childOoxmlElements(merges,ns,'mergeCell').map((n:Element)=>attr(n,'ref')));
  if(!ranges.has('B1:M2')||!ranges.has('B3:M3'))return false;
  const rows=child(root,'sheetData');
  const row=rows&&childOoxmlElements(rows,ns,'row').find((r:Element)=>attr(r,'r')==='3');
  const cell=row&&childOoxmlElements(row,ns,'c').find((c:Element)=>attr(c,'r')==='B3');
  if(!cell||attr(cell,'t')!=='inlineStr'||child(cell,'f'))return false;
  const label=child(child(cell,'is'),'t')?.children;
  const caption=label?.[0];
  if(label?.length!==1||caption?.kind!=='text')return false;
  const description=attr(link,'display')??caption.value;
  if(caption.value!==description||!description.startsWith(location+':')||
    !/^\$[A-Z]+\$\d+:\$[A-Z]+\$\d+$/u.test(description.slice(source.length)))return false;
  const updated="'"+newName.replaceAll("'","''")+"'!"+description.slice(source.length);
  setOoxmlAttribute(link,ooxmlName('','display',''),updated);
  caption.value=updated;
  return true;
}
