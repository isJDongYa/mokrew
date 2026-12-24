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
import { posix } from 'node:path';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, cloneOoxmlNode, firstOoxmlElement, getOoxmlAttribute,
  ooxmlName, setOoxmlAttribute, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPartTree, readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import { allocateXlsxPartPath, allocateXlsxRelationshipId } from './metadataPackage.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxCellReference,formatXlsxCellReference } from './cellReference.js';
import { ensureXlsxCellStyle } from './styleEditor.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { applyXlsxWorksheetCellPropertiesEdit,applyXlsxWorksheetTypedCellEdit } from './worksheetGridEditor.js';
import { invalidateXlsxCalculationChain } from './calculationChain.js';
import type { XmlElement } from './xmlMappedFields.js';

// [MS-XLSX] §2.1.22, §2.3.9.1–4. A cell control is an XF complement.
// The cell itself owns the value. It has no worksheet control or drawing id.
import { catalogue, complementReference, contentType, feature, relation, uri, type CellControl } from './featurePropertyBags.js';
export type {CellControl} from './featurePropertyBags.js';
type Input=ReadonlyMap<string,Uint8Array>;
type Entries=Map<string,Uint8Array>;
type Link={id:string;type:string;targetMode:string;resolvedTarget:string};
type Links={sourcePart:string;relationships: readonly Link[]};
const attr=(node:XmlElement,name:string)=>getOoxmlAttribute(node,'',name);
const nodes=(node:XmlElement|undefined,ns:string,local:string):XmlElement[]=>node?childOoxmlElements(node,ns,local):[];
const set=(node:XmlElement,name:string,value:number|string)=>setOoxmlAttribute(node,ooxmlName('',name,''),String(value));

function element(prefix:string,local:string,namespace:string,children:XmlElement['children']=[]):XmlElement {
  return {kind:'element',name:ooxmlName(prefix,local,namespace),attributes:[],children};
}

function source(entries:Input,workbook:string) {
  const graph=readXlsxPackageGraph(entries);
  const links: readonly Link[]=graph.relationshipSets.find((item:Links)=>item.sourcePart===workbook)?.relationships??[];
  const records=links.filter(link=>link.type===relation);
  const part=records[0]?.resolvedTarget;
  if(!records.length) return {links};
  if(records.length!==1 || records[0]?.targetMode!=='Internal' || !part || !entries.has(part) ||
    ooxmlContentTypeForPart(graph.contentTypes,part)?.toLowerCase()!==contentType) return;
  return {links,part};
}

function extensions(xf:XmlElement) {
  const ns=xf.name.namespaceUri;
  return nodes(firstOoxmlElement(xf,ns,'extLst'),ns,'ext').filter(node=>attr(node,'uri')?.toUpperCase()===uri);
}

export function xlsxCellControlLookup(entries:Input,workbook:string) {
  let mappings:ReturnType<typeof catalogue>['mapped']|undefined;
  return (xf:XmlElement) => {
    try {
      const ref=complementReference(xf);
      if(!ref)return;
      if(!mappings) {
        const part=source(entries,workbook)?.part;
        if(!part)return;
        const body=inspectXlsxPartTree(entries,part).children.find((n:{kind:string})=>n.kind==='element') as XmlElement|undefined;
        if(!body)return;
        mappings=catalogue(body).mapped;
      }
      return mappings.get(ref.key)?.controls.get(ref.mapping);
    } catch {
      // Keep cell values readable. The extension inventory records the
      // binding issue and validation rejects attempts to save a broken link.
      return;
    }
  };
}

// Append without renumbering. Non-checkbox features may share both the part
// and the mapping table. An unrelated, existing mapping keeps its index.
function ensureCheckbox(entries:Entries,workbook:string,defaultChecked:boolean|null) {
  const existing=source(entries,workbook);
  if (!existing) throw Error('单元格控件属性关系不明确。');
  const dir=posix.dirname(workbook);
  const part=existing.part??allocateXlsxPartPath(entries,posix.join(dir,'featurePropertyBag'),'featurePropertyBag');
  if (!existing.part) {
    writeXlsxTemplatePart(entries,part,'<FeaturePropertyBags xmlns="'+feature+'"/>');
    updateOoxmlContentTypes(entries,{overrides:{[part]:contentType}},xlsxPartDrafts(entries));
    updateOoxmlRelationships(entries,workbook,{upsert:[{
      id:allocateXlsxRelationshipId(existing.links.map(item=>item.id),'rIdCellControls'),type:relation,
      target:posix.relative(dir,part),targetMode:'Internal',
    }]},xlsxPartDrafts(entries));
  }
  const document=readXlsxPartTree(entries,part);
  const root:XmlElement=firstOoxmlElement(document,feature,'FeaturePropertyBags') as XmlElement;
  if(!root) throw Error('单元格控件属性表无效。');
  const {bags,array,records,controls}=catalogue(root);
  const reusable=[...controls.values()].find(item=>item.defaultChecked===defaultChecked);
  if (reusable) return reusable.index;
  function node(local:string,fields:Record<string,string>={},children:XmlElement['children']=[]):XmlElement {
    const child=element(root.name.prefix,local,feature,children);
    for(const [name,value] of Object.entries(fields)) set(child,name,value);
    return child;
  }
  const integer=(n:number)=>[{kind:'text' as const,value:String(n)}];
  const start=bags.length;
  const added=[
    node('bag',{type:'Checkbox'},defaultChecked===false?[]:[node('i',{k:'default'},integer(defaultChecked?1:2))]),
    node('bag',{type:'XFControls'},[node('bagId',{k:'CellControl'},integer(start))]),
    node('bag',{type:'XFComplement'},[node('bagId',{k:'XFControls'},integer(start+1))]),
  ];
  const mapping=node('bagId',{},integer(start+2));
  if (array) array.children.push(mapping);
  else added.push(node('bag',{type:'XFComplements',extRef:'XFComplementsMapperExtRef'},
    [node('a',{k:'MappedFeaturePropertyBags'},[mapping])]));
  const tail=firstOoxmlElement(root,feature,'extLst');
  root.children.splice(tail?root.children.indexOf(tail):root.children.length,0,...added);
  if(attr(root,'count')!==undefined) set(root,'count',start+added.length);
  writeXlsxPartTree(entries,part,document);
  return records.length;
}

function checkboxStyle(entries:Entries,base:number,index:number|undefined) {
  if(!inspectXlsxPackage(entries).parts.styles) ensureXlsxCellStyle(entries,{},base);
  const pack=inspectXlsxPackage(entries),part=pack.parts.styles,ns=pack.profile.spreadsheetml;
  if (!part) throw new Error('Missing XLSX styles part');
  const document=readXlsxPartTree(entries,part);
  const root=firstOoxmlElement(document,ns,'styleSheet');
  if (!root) throw new Error('Missing XLSX styles root');
  const formats=firstOoxmlElement(root,ns,'cellXfs');
  if (!formats) throw new Error('Missing XLSX cell formats');
  const rows=nodes(formats,ns,'xf');
  if(!rows[base]) throw Error('单元格样式不存在。');
  const xf:XmlElement=cloneOoxmlNode(rows[base]);
  const old=extensions(xf);
  let list:XmlElement=firstOoxmlElement(xf,ns,'extLst') as XmlElement;
  if(index===undefined) {
    if(old.length!==1) throw Error('所选单元格没有可删除的复选框。');
    list.children.splice(list.children.indexOf(itemAt(old, 0)),1);
    if(!childOoxmlElements(list,undefined,undefined).length) xf.children.splice(xf.children.indexOf(list),1);
  } else {
    if(old.length) throw Error('单元格已有其他样式扩展，已保留原设置。');
    if(!list) {
      list=element(xf.name.prefix,'extLst',ns);
      xf.children.push(list);
    }
    const ref=element('xfpb','xfComplement',feature);
    set(ref,'i',index);
    const ext=element(xf.name.prefix,'ext',ns,[ref]);
    set(ext,'uri',uri);
    setOoxmlAttribute(ext,ooxmlName('xmlns','xfpb',OOXML_NAMESPACE.xmlns),feature);
    list.children.push(ext);
  }
  const key=(row:XmlElement)=>serializeOoxmlXml({children:[row]} as Parameters<typeof serializeOoxmlXml>[0]);
  const wanted=key(xf);
  const existing=rows.findIndex(row=>key(row)===wanted);
  if(existing!==-1) return existing;
  if(rows.length>=65_490) throw Error('工作簿单元格样式数量达到上限。');
  formats.children.push(xf);
  set(formats,'count',rows.length+1);
  writeXlsxPartTree(entries,part,document);
  return rows.length;
}

type Edit={sheetId:string;cell:string;checked?:boolean|null;remove?:boolean};
export function setXlsxCellCheckbox(entries:Entries,edit:Edit) {
  const model=parseXlsxWorksheetModel(entries,edit.sheetId,undefined);
  const current=model.cells.find((cell:{reference:string})=>cell.reference===edit.cell);
  const presentation=model.cellPresentations.get(edit.cell);
  const existing:CellControl|undefined=presentation?.resolvedStyle.cellControl;
  const point=parseXlsxCellReference(edit.cell);
  if (formatXlsxCellReference(point)!==edit.cell) throw Error('请使用规范的单元格引用。');
  const row=model.rows.find((row:{index:number;customFormat?:boolean})=>row.index===point.row && row.customFormat);
  const column=model.columnRanges.findLast((col:{min:number;max:number})=>col.min<=point.column && point.column<=col.max);
  const base=presentation?.effectiveStyleIndex??row?.styleIndex??column?.styleIndex??0;
  if(edit.remove===true) {
    if(!existing || edit.checked!==undefined) throw Error('请选择单元格内的复选框。');
    const styleIndex=checkboxStyle(entries,base,undefined);
    applyXlsxWorksheetCellPropertiesEdit(entries,{sheetId:edit.sheetId,cell:edit.cell,styleIndex});
    return;
  }
  if(current?.formula || current?.formulaMembership || current?.metadata || current?.content &&
      !['blank','boolean'].includes(current.content.kind)) throw Error('复选框不能覆盖原有的数据或公式。');
  const checked=edit.checked!==undefined?edit.checked:
    current?.content?.kind==='boolean'?current.content.value:existing?existing.defaultChecked:false;
  if(checked!==null && typeof checked!=='boolean') throw Error('请指定有效的复选框状态。');
  if(!existing) {
    const index=ensureCheckbox(entries,inspectXlsxPackage(entries).parts.workbook,checked);
    const styleIndex=checkboxStyle(entries,base,index);
    applyXlsxWorksheetCellPropertiesEdit(entries,{sheetId:edit.sheetId,cell:edit.cell,styleIndex});
  }
  applyXlsxWorksheetTypedCellEdit(entries,{sheetId:edit.sheetId,cell:edit.cell,
    content:checked===null?{kind:'blank'}:{kind:'boolean',value:checked}},undefined);
  invalidateXlsxCalculationChain(entries);
}
