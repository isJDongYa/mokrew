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
import type { XlsxLocalDateTime } from '@mokrew/xlsx-shared/date-serial';
import { finite, shape, text as stringField, list, choice, valuesOf, isObject, optional, flag } from '@mokrew/contracts/response-checks';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import {isList} from './array.js';
import type { OoxmlXmlElement as Tree } from '@mokrew/document/opc/ooxml/index';
import { diffXlsxPartState, readXlsxPackageGraph, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { posix as path } from 'node:path';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements,cloneOoxmlNode,firstOoxmlElement,getOoxmlAttribute,ooxmlName,parseOoxmlXml,
  serializeOoxmlXml,setOoxmlAttribute,visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { xlsxPortableCellStyle } from '../ast/foreignClipboard.js';
import { xlsxDateTimeToSerial } from './dateSerial.js';
import { inspectXlsxPackage } from './package.js';
import { rewriteXlsxFormulaSheetReference } from './formulaReferences.js';
import { tokenizeXlsxFormula } from './formulaLanguage.js';
import { ensureXlsxCellStyle,insertXlsxDifferentialStyleXml } from './styleEditor.js';
import { parseXlsxStylesModel,parseXlsxStyleColor,resolveXlsxStyle,resolveXlsxStyleColor } from './styles.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { applyXlsxWorkbookStructureEdit, applyXlsxWorksheetTransferParts } from './workbookEditor.js';

const supportedRelations=new Set(['drawing','chart','image','comments','vmlDrawing','table','hyperlink']);
const formulaNodes=new Set(['f','formula','formula1','formula2','calculatedColumnFormula','totalsRowFormula']);
const limits={ parts:512,bytes:32*1024*1024 };
const cellStyleAttributes: Readonly<Record<string,string>>={ c:'s',row:'s',col:'style' };
const rawAttr=(name:string)=>ooxmlName('',name,'');
const children=(parent:Tree|undefined, ns:string, name:string)=>parent ? childOoxmlElements(parent,ns,name) : [];

type DateSystem='1900'|'1904';
type SourceWorkbook = { worksheets:ReadonlyMap<string,{opaqueSource?:boolean;tables?:readonly {name:string;displayName?:string}[]}>;
  workbook:{ properties:{dateSystem:DateSystem}; sheets:readonly {id:string;name:string;kind:string;partPath:string}[];
  security?:{ protection?:{lockStructure?:boolean} };
  definedNames:readonly {name:string;formula:string;scope:{kind:string;sheetId?:string};hidden?:boolean}[] };
  textResources?:import('./styles.js').StyleResources };
type Relationship={id:string;type:string;target:string;targetMode:'Internal'|'External'};
export type WorksheetTransfer={ name:string; namespace:string; root:string; parts:TransferPart[];
  styles:Record<string,DocumentFields>; differentials:Record<string,string>; calendar:Record<string,XlsxLocalDateTime>;
  sourceDateSystem:DateSystem; localNames:{name:string;formula:string;hidden?:boolean}[] };
type TransferPart={ name:string; contentType:string; base64:string; relationships:Relationship[] };

function text(node:Tree):string { return node.children.flatMap(item=>item.kind==='text'||item.kind==='cdata' ? [item.value] : []).join(''); }
function root(xml:ReturnType<typeof parseOoxmlXml>):Tree {
  const value=xml.children.find(element=>element.kind==='element');
  if (!value) throw new Error('找不到工作表 XML 部件根元素。');
  return value;
}
function copyBindings(element:Tree, source:Tree):void {
  for (const attr of source.attributes) if (attr.name.namespaceUri===OOXML_NAMESPACE.xmlns
      && getOoxmlAttribute(element,OOXML_NAMESPACE.xmlns,attr.name.localName)===undefined) {
    setOoxmlAttribute(element,attr.name,attr.value);
  }
}
function styleKeys(element:Tree):string[] {
  return element.attributes.filter(item=>/dxfId$/iu.test(item.name.localName) && /^\d+$/u.test(item.value)).map(item=>item.value);
}
function checkFormula(formula:string, siblings:string[]):void {
  if (/\[(?:\d+|[^\]]+\.(?:xlsx|xlsm|xltx|xltm|xlsb))\]/iu.test(formula)
      || siblings.some(name=>rewriteXlsxFormulaSheetReference(formula,name,null)!==formula)) {
    throw new Error('无法保留跨表依赖。请将引用的工作表一起复制到同一文件，或检查外部工作簿引用。');
  }
}

/** Only the selected sheet, its owned related parts and the resources it actually uses cross the workbook boundary. */
export function exportXlsxWorksheetCopy(entries:Map<string,Uint8Array>,ast:SourceWorkbook,sheetId:unknown,peers?:unknown):WorksheetTransfer {
  const selected=ast.workbook.sheets.find(item=>item.id===sheetId);
  if (!selected || selected.kind!=='worksheet' || ast.worksheets.get(selected.id)?.opaqueSource) throw new Error('请选择可解析的普通工作表。');
  if (ast.workbook.security?.protection?.lockStructure) throw new Error('当前来源工作簿的结构受保护。');
  const sheet=selected;
  const pack=readXlsxPackageGraph(entries);
  const inspection=inspectXlsxPackage(entries,pack);
  const ns=inspection.profile.spreadsheetml;
  const sourceDateSystem=ast.workbook.properties.dateSystem;
  const renames=new Map<string,string>();
  if(isList(peers))for(const peer of peers){
    if(!peer || typeof peer!=='object' || !('sheet' in peer) || !('name' in peer))continue;
    const sibling=ast.workbook.sheets.find(item=>item.id===peer?.sheet&&item.id!==sheet.id&&item.kind==='worksheet');
    if(sibling&&typeof peer.name==='string'&&peer.name)renames.set(sibling.name,peer.name);
  }
  const siblings=ast.workbook.sheets.filter(item=>item.id!==sheet.id&&!renames.has(item.name)).map(item=>item.name);
  function remap(source:string){
    const swaps=new Map<string,string>();
    let out=source;
    for(const [key,value] of renames){
      if(key===value)continue;
      let alias='_copy_'+swaps.size;
      while(out.includes(alias)||[...renames.values()].includes(alias))alias+='_';
      const next=rewriteXlsxFormulaSheetReference(out,key,alias);
      if(next!==out){swaps.set(alias,value);out=next}
    }
    for(const [alias,value] of swaps)out=rewriteXlsxFormulaSheetReference(out,alias,value);
    return out;
  }
  // A pending domain edit may have introduced new styles while binding the
  // source AST draft. Resolve indices against that same draft, not the prior snapshot.
  const sourceStyle=parseXlsxStylesModel(entries);
  const theme=ast.textResources?.theme;
  const worksheet=parseXlsxWorksheetModel(entries,sheet.id,undefined);
  // DISPIMG refers to a workbook-wide catalogue outside the worksheet's
  // relationships. Copying only the formula would orphan its image ID.
  for(const cell of worksheet.cells)if(cell.displayImage)
    throw new Error('工作表 '+sheet.name+'!'+cell.reference+' 含工作簿级单元格图片，无法完整复制。');
  const styleRoot=inspection.parts.styles ? root(readXlsxPartTree(entries, inspection.parts.styles)) : undefined;
  const sourceDxfs=children(children(styleRoot,ns,'dxfs')[0],ns,'dxf');
  const strings=inspection.parts.sharedStrings
    ? root(readXlsxPartTree(entries, inspection.parts.sharedStrings)) : undefined;
  const sharedStrings=children(strings,ns,'si');
  const styles:Record<string,DocumentFields>={};
  const differentials:Record<string,string>={};
  const calendar:Record<string,XlsxLocalDateTime>={};
  const parts=new Map<string,TransferPart>();
  const rels=new Map(pack.relationshipSets.map(item=>[item.sourcePart,item]));
  const outsideTables=new Set([...ast.worksheets].filter(([id])=>id!==sheet.id)
    .flatMap(([,worksheet])=>(worksheet.tables ?? []).flatMap(table=>[table.name,table.displayName])).flatMap(name=>name?[name.toLowerCase()]:[]));
  const portableNames=new Map(ast.workbook.definedNames.filter(item=>item.scope.kind==='workbook')
    .map(item=>[item.name.toLowerCase(),item]));
  const localNames=new Map(ast.workbook.definedNames.filter(item=>item.scope.sheetId===sheet.id)
    .map(item=>[item.name.toLowerCase(),item]));
  function inspectFormula(formula:string):void {
    checkFormula(formula,siblings);
    if ((!portableNames.size && !outsideTables.size) || !formula.trim()) return;
    let tokens: ReturnType<typeof tokenizeXlsxFormula>;
    try { tokens=tokenizeXlsxFormula(formula); } catch { throw new Error('工作表公式包含无法迁移的工作簿名称。'); }
    for (const [index,token] of tokens.entries()) {
      if (token.type!=='identifier') continue;
      const name=String(token.value).toLowerCase();
      if (outsideTables.has(name) && tokens[index+1]?.type==='structured') throw new Error('所选工作表引用了其他工作表中的结构化表格。');
      const definition=portableNames.get(name);
      if (!definition || localNames.has(name)) continue;
      localNames.set(name,definition);
      inspectFormula(definition.formula);
    }
  }
  let bytes=0;
  function visit(name:string):void {
    if (parts.has(name)) return;
    const contentType=ooxmlContentTypeForPart(pack.contentTypes,name);
    if (!entries.has(name) || !contentType) throw new Error('工作表关联部件不可读取。');
    if (parts.size>=limits.parts) throw new Error('工作表及其关联部件超出单次复制大小。');
    const part:TransferPart={name,contentType,base64:'',relationships:[]};
    parts.set(name,part);
    if (name.endsWith('.xml')) {
      const document=readXlsxPartTree(entries, name);
      visitOoxmlElements(document,element=>{
        if(formulaNodes.has(element.name.localName)){
          const original=text(element);
          inspectFormula(original);
          const rewritten=remap(original);
          if(original!==rewritten)element.children=[{kind:'text',value:rewritten}];
        }
        const location=getOoxmlAttribute(element,undefined,'location');
        if (element.name.localName==='hyperlink' && location){
          checkFormula(location,siblings);setOoxmlAttribute(element,rawAttr('location'),remap(location));
        }
        if (element.name.namespaceUri===ns && name===sheet.partPath) {
          if (element.name.localName==='c') {
            if (getOoxmlAttribute(element,undefined,'cm')!==undefined || getOoxmlAttribute(element,undefined,'vm')!==undefined) {
              throw new Error('工作表使用工作簿级单元格元数据，暂不能跨文件保真复制。');
            }
            if (getOoxmlAttribute(element,undefined,'t')==='s') {
              const value=children(element,ns,'v')[0];
              const shared=value && sharedStrings[Number(text(value))];
              if (!strings || !shared || !value) throw new Error('工作表的共享字符串索引无效。');
              const inline=cloneOoxmlNode(shared);
              inline.name=ooxmlName(inline.name.prefix,'is',ns);
              copyBindings(inline,strings);
              element.children[element.children.indexOf(value)]=inline;
              setOoxmlAttribute(element,rawAttr('t'),'inlineStr');
            }
            const ref=getOoxmlAttribute(element,undefined,'r');
            const temporal=ref && worksheet.cellPresentations.get(ref)?.temporal;
            if (ref && temporal && (temporal.kind==='calendar'||temporal.kind==='excel1900LeapDay') && 'year' in temporal.value) calendar[ref]={...temporal.value};
          }
          const attr=cellStyleAttributes[element.name.localName];
          let key=attr && getOoxmlAttribute(element,undefined,attr);
          if (element.name.localName==='c' && key===undefined) {
            const ref=getOoxmlAttribute(element,undefined,'r');
            const effective=ref ? worksheet.cellPresentations.get(ref)?.effectiveStyleIndex : undefined;
            if (effective!==undefined) {
              key=String(effective);
              setOoxmlAttribute(element,rawAttr('s'),key);
            }
          }
          if (key!==undefined && styles[key]===undefined) {
            const resolved=resolveXlsxStyle(sourceStyle,theme,Number(key));
            if(resolved.cellControl)throw new Error('工作表 '+sheet.name+' 含单元格复选框，无法完整复制其控件属性。');
            styles[key]=xlsxPortableCellStyle(resolved);
          }
        }
        for (const key of styleKeys(element)) if (differentials[key]===undefined) {
          const dxf=sourceDxfs[Number(key)];
          if (!styleRoot || !dxf) throw new Error('工作表中的差异格式索引无效。');
          const copy=cloneOoxmlNode(dxf);
          copyBindings(copy,styleRoot);
          visitOoxmlElements(copy,color=>{
            if (!['color','fgColor','bgColor'].includes(color.name.localName)) return;
            const parsed=parseXlsxStyleColor(color,'worksheet copy');
            const resolved=parsed && resolveXlsxStyleColor(parsed,theme,sourceStyle?.colors);
            if (!resolved?.rgb) return;
            for (const attr of ['theme','tint','indexed','auto']) setOoxmlAttribute(color,rawAttr(attr),undefined);
            setOoxmlAttribute(color,rawAttr('rgb'),resolved.rgb);
          });
          differentials[key]=serializeOoxmlXml({kind: 'document', declarations: [], children: [copy]});
        }
      });
      const payload=Buffer.from(serializeOoxmlXml(document));
      bytes+=payload.length;
      if(bytes>limits.bytes)throw new Error('工作表及其关联部件超出单次复制大小。');
      part.base64=payload.toString('base64');
    } else {
      const payload=entries.get(name);
      if (!payload) throw new Error('Missing XLSX worksheet part');
      bytes+=payload.length;
      if(bytes>limits.bytes)throw new Error('工作表及其关联部件超出单次复制大小。');
      part.base64=Buffer.from(payload).toString('base64');
    }
    const set=rels.get(name);
    for (const relation of set?.relationships ?? []) {
      const kind=relation.type.slice(relation.type.lastIndexOf('/')+1);
      if (!supportedRelations.has(kind)) throw new Error('工作表包含需先迁移的工作簿级关联内容。');
      const external=relation.targetMode==='External';
      if (external && kind!=='hyperlink') throw new Error('工作表包含需先迁移的外部关联资源。');
      const target=external ? relation.target : relation.resolvedTarget;
      if (!external) visit(itemAt(target.split('#',1), 0));
      part.relationships.push({id:relation.id,type:relation.type,target,targetMode:external?'External':'Internal'});
    }
  }
  visit(sheet.partPath);
  for (const item of localNames.values()) inspectFormula(item.formula);
  return {name:sheet.name,namespace:ns,root:sheet.partPath,parts:[...parts.values()],styles,differentials,calendar,sourceDateSystem,
    localNames:[...localNames.values()].map(({name,formula,hidden})=>({name,formula:remap(formula),...optionalField('hidden', hidden)}))};
}

const relationship=shape<Relationship>({id:stringField,type:stringField,target:stringField,targetMode:choice('Internal','External')});
const transferPart=shape<TransferPart>({name:stringField,contentType:stringField,base64:stringField,relationships:list(relationship)});
const localName=shape<WorksheetTransfer['localNames'][number]>({name:stringField,formula:stringField,hidden:optional(flag)});
const calendarDate=shape<XlsxLocalDateTime>({
  year:finite,month:finite,day:finite,hour:optional(finite),minute:optional(finite),second:optional(finite),nanosecond:optional(finite),
});
const worksheetTransfer=shape<WorksheetTransfer>({
  name:stringField,namespace:stringField,root:stringField,parts:list(transferPart),sourceDateSystem:choice('1900','1904'),
  styles:valuesOf(isObject),differentials:valuesOf(stringField),calendar:valuesOf(calendarDate),localNames:list(localName),
});

export function importXlsxWorksheetCopy(entries:Map<string,Uint8Array>,command:DocumentFields):readonly string[] {
  const transfer=command.transfer;
  if (!worksheetTransfer(transfer) || !transfer.parts.length || transfer.parts.length>limits.parts)
        throw new Error('缺少有效的原生工作表复制内容。');
  const before = snapshotXlsxPartState(entries);
  const workbook=inspectXlsxPackage(entries);
  if (workbook.profile.spreadsheetml!==transfer.namespace) throw new Error('请将两个工作簿另存为相同的 OOXML 一致性格式后再复制工作表。');
  let bytes=0;
  for (const part of transfer.parts) {
    if (typeof part.base64!=='string' || !part.name || path.normalize(part.name)!==part.name || part.name.startsWith('../') || path.isAbsolute(part.name)
        || !isList(part.relationships)) throw new Error('工作表复制内容包含无效部件。');
    bytes+=Buffer.byteLength(part.base64,'base64');
  }
  if (bytes>limits.bytes*2) throw new Error('工作表及其关联部件超出单次复制大小。');
  const styles=new Map(Object.entries(transfer.styles).map(([id,style])=>[id,ensureXlsxCellStyle(entries,style)]));
  const differentials=new Map(Object.entries(transfer.differentials).map(([id,xml])=>[id,insertXlsxDifferentialStyleXml(entries,xml)]));
  const dateSystem=workbookDateSystem(entries,workbook.parts.workbook,transfer.namespace);
  const viewCount=Math.max(1,parseXlsxWorkbookModel(entries).views.length);
  const preferred=typeof command.name==='string' ? command.name : transfer.name;
  if (command.state!==undefined && command.state!=='visible' && command.state!=='hidden') throw new Error('无效的工作表可见状态。');
  if(command.position!==undefined && typeof command.position!=='number')throw new Error('无效的工作表位置。');
  const created=applyXlsxWorksheetTransferParts(entries,transfer,preferred,command.position);
  for (const name of created.parts) {
    if (!name.endsWith('.xml')) continue;
    const document=readXlsxPartTree(entries, name);
    visitOoxmlElements(document,element=>{
      if (element.name.namespaceUri===transfer.namespace && name===created.partPath) {
        const attr=cellStyleAttributes[element.name.localName];
        const old=attr && getOoxmlAttribute(element,undefined,attr);
        if (attr && old!==undefined) setOoxmlAttribute(element,rawAttr(attr),String(styles.get(old) ?? 0));
        if (element.name.localName==='sheetViews') {
          const views=children(element,transfer.namespace,'sheetView');
          for (const [index,view] of views.entries()) {
            if (index>=viewCount) { element.children.splice(element.children.indexOf(view),1); continue; }
            setOoxmlAttribute(view,rawAttr('tabSelected'),undefined);
            setOoxmlAttribute(view,rawAttr('workbookViewId'),String(index));
          }
        }
        if (element.name.localName==='c' && dateSystem!==transfer.sourceDateSystem) {
          const ref=getOoxmlAttribute(element,undefined,'r');
          const date=ref && transfer.calendar[ref];
          const value=children(element,transfer.namespace,'v')[0];
          if (date && value) value.children=[{kind:'text',value:String(xlsxDateTimeToSerial(date,dateSystem))}];
        }
      }
      for (const attr of element.attributes) if (/dxfId$/iu.test(attr.name.localName) && differentials.has(attr.value)) {
        attr.value=String(differentials.get(attr.value));
      }
      const location=getOoxmlAttribute(element,undefined,'location');
      if (element.name.localName==='hyperlink' && location) setOoxmlAttribute(element,rawAttr('location'),rewriteXlsxFormulaSheetReference(location,transfer.name,created.name));
    });
    writeXlsxPartTree(entries, name, document);
  }
  parseXlsxWorksheetModel(entries,created.sheetId,undefined);
  if (command.state==='hidden') applyXlsxWorkbookStructureEdit(entries,{kind:'setSheetState',sheetId:created.sheetId,state:'hidden'});
  return diffXlsxPartState(before, entries);
}

function workbookDateSystem(entries:Map<string,Uint8Array>,part:string,namespace:string):DateSystem {
  const xml=readXlsxPartTree(entries, part);
  const properties=firstOoxmlElement(root(xml),namespace,'workbookPr');
  return ['1','true'].includes(getOoxmlAttribute(properties,undefined,'date1904')??'') ? '1904' : '1900';
}
