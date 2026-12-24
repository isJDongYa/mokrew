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
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxPartTree, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
import { transformXlsxGridItem } from './referenceTransform.js';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import type { XmlElement as Element } from './xmlMappedFields.js';

type Sheet = {sheetId:number; id:string; kind:string};
type Axis = {axis:'row'|'column'; mutation:'insert'|'delete'|'move'; start:number; count:number; before?:number;
  overwrite?:boolean; orthogonal?:{first:number;last:number}};
type Binding = {sheetId:string; reference:string};
type Topic = {
  type:'realTimeData'|'olapFunctions'; first:string; arguments:readonly string[];
  valueType:'b'|'n'|'e'|'s'; value:string; dependencies:readonly Binding[];
};
export type VolatileDependencies = {partPath:string;relationshipId:string;topics:readonly Topic[]};

const children=(node:Element,name:string):Element[]=>childOoxmlElements(node,node.name.namespaceUri,name) as Element[];
const attr=(node:Element,name:string):string|undefined=>getOoxmlAttribute(node,'',name);
const text=(node:Element)=>decodeSpreadsheetText(node.children.map(c=>c.kind==='element'?'':c.value).join(''));

// §18.15. A topic is an offline cache, not permission to activate RTD or OLAP.
// Preserve empty argument slots as well as duplicate topics and references.
export function parseVolatileDependencies(root:Element,partPath:string,relationshipId:string,
  sheets:readonly Sheet[]):VolatileDependencies {
  const byId=new Map(sheets.map(s=>[s.sheetId,s]));
  const topics:Topic[]=[];
  const invalid=(field:string)=>new Error('Invalid XLSX volatile dependency '+field+' in '+partPath);
  const groups=children(root,'volType');
  if (!groups.length) throw invalid('volType');
  for (const group of groups) {
    const type=attr(group,'type');
    if (type!=='realTimeData' && type!=='olapFunctions') throw invalid('volType/@type');
    const mains=children(group,'main');
    if (!mains.length) throw invalid('main');
    for (const main of mains) {
      const name=attr(main,'first');
      if (name===undefined) throw invalid('main/@first');
      const first=decodeSpreadsheetText(name);
      const list=children(main,'tp');
      if (!list.length) throw invalid('tp');
      for (const topic of list) {
        const valueType=attr(topic,'t')??'n';
        if (valueType!=='b' && valueType!=='n' && valueType!=='e' && valueType!=='s') throw invalid('tp/@t');
        const values=children(topic,'v');
        if (values.length!==1) throw invalid('tp/v');
        const args=children(topic,'stp').map(text);
        const dependencies=children(topic,'tr').map(node=>{
          const raw=attr(node,'s')?.trim()??'';
          const sheet=byId.get(Number(raw));
          if (!/^\+?\d+$/u.test(raw) || !sheet || sheet.kind!=='worksheet') throw invalid('tr/@s '+raw);
          const reference=attr(node,'r')??'';
          try { parseXlsxCellReference(reference) } catch { throw invalid('tr/@r '+reference) }
          return Object.freeze({sheetId:sheet.id,reference});
        });
        if (!dependencies.length) throw invalid('tp/tr');
        topics.push(Object.freeze({type,first,arguments:Object.freeze(args),valueType,value:text(itemAt(values, 0)),
          dependencies:Object.freeze(dependencies)}));
      }
    }
  }
  return Object.freeze({partPath,relationshipId,topics:Object.freeze(topics)});
}

// Update only dependent cells on the edited worksheet. Never regenerate the
// topics from the display strings or drop an extension during cache cleanup.
export function shiftVolatileDependencies(entries:Map<string,Uint8Array>,
  workbook:{partPath:string;volatileDependencies?:VolatileDependencies},sheet:Sheet,edit?:Axis) {
  const source=workbook.volatileDependencies;
  if (!source) return;
  const {partPath,relationshipId}=source;
  const moved=new Map<string,string|undefined>();
  for (const topic of source.topics) for (const cell of topic.dependencies) {
    if (cell.sheetId!==sheet.id || moved.has(cell.reference)) continue;
    if (!edit) { moved.set(cell.reference,undefined); continue }
    const point=parseXlsxCellReference(cell.reference);
    const cross=edit.axis==='row'?point.column:point.row;
    if (edit.orthogonal && (cross<edit.orthogonal.first || cross>edit.orthogonal.last)) continue;
    const next=transformXlsxGridItem(point[edit.axis],edit);
    if (next!==point[edit.axis]) moved.set(cell.reference,next===undefined?undefined:
      formatXlsxCellReference({...point,[edit.axis]:next}));
  }
  if (!moved.size) return;
  const tree=readXlsxPartTree(entries,partPath);
  const root=tree.children.find((node:{kind:string})=>node.kind==='element') as Element|undefined;
  const unsafe=()=>Object.assign(new Error('无法安全改写易变依赖引用 · '+partPath),{code:'XLSX_BOUND_OBJECT',partPath});
  if (!root) throw unsafe();
  const prune=(parent:Element,node:Element)=>{
    if (node.children.some(c=>c.kind==='element')) throw unsafe();
    parent.children.splice(parent.children.indexOf(node),1);
  };
  let count=0;
  for (const group of children(root,'volType')) {
    for (const main of children(group,'main')) {
      for (const topic of children(main,'tp')) {
        for (const ref of children(topic,'tr')) {
          const key=attr(ref,'r')??'';
          if (Number(attr(ref,'s'))!==sheet.sheetId || !moved.has(key)) continue;
          count++;
          const next=moved.get(key);
          if (next===undefined) prune(topic,ref);
          else setOoxmlAttribute(ref,ooxmlName('','r',''),next);
        }
        if (!children(topic,'tr').length) {
          if (topic.children.some(c=>c.kind==='element' &&
              (c.name.namespaceUri!==root.name.namespaceUri || !['v','stp'].includes(c.name.localName)))) throw unsafe();
          main.children.splice(main.children.indexOf(topic),1);
        }
      }
      if (!children(main,'tp').length) prune(group,main);
    }
    if (!children(group,'main').length) prune(root,group);
  }
  const expected=source.topics.reduce((n,t)=>n+t.dependencies.filter(r=>r.sheetId===sheet.id && moved.has(r.reference)).length,0);
  if (count!==expected) throw unsafe();
  if (children(root,'volType').length) {
    writeXlsxPartTree(entries,partPath,tree);
    return;
  }
  if (root.children.some(c=>c.kind==='element')) throw unsafe();
  const drafts=xlsxPartDrafts(entries);
  updateOoxmlRelationships(entries,workbook.partPath,{removeIds:[relationshipId]},drafts);
  entries.delete(partPath);
  updateOoxmlContentTypes(entries,{overrides:{[partPath]:null}},drafts);
}
