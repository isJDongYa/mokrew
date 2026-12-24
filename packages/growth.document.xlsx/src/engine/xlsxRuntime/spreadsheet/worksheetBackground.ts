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
import { requireWorksheetChildOrder } from './worksheetSchema.js';
import { xlsxImageIssue } from './mediaResources.js';
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import { posix } from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute,
  visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';

type XmlElement = {kind:'element'; name:ReturnType<typeof ooxmlName>; children:XmlNode[]};
type XmlNode = XmlElement | {kind:'text'|'cdata'|'comment';value:string};
type Link = { id:string; targetMode:string; type:string; resolvedTarget:string };
const imageTypes = new Map([['image/png',{extension:'png'}],
  ['image/jpeg',{extension:'jpg'}],['image/gif',{extension:'gif'}]]);
export function applyXlsxWorksheetBackground(entries: Map<string,Uint8Array>, command: Record<string,unknown>): void {
  const {sheetId, image} = command;
  if (typeof sheetId !== 'string' || image === undefined) throw new TypeError('Worksheet background requires a worksheet and image');
  const pack = inspectXlsxPackage(entries);
  const sheet = parseXlsxWorkbookModel(entries).sheets.find((sheet:{id:string})=>sheet.id===sheetId);
  if (!sheet || sheet.kind !== 'worksheet') throw new Error('只有普通工作表可以设置背景图。');
  const namespace = pack.profile.spreadsheetml;
  const relationshipNamespace = pack.profile.relationshipAttributes;
  const xml = readXlsxPartTree(entries, sheet.partPath);
  const root = (xml.children as XmlNode[]).find((item):item is XmlElement=>item.kind==='element');
  if (!root || root.name.localName!=='worksheet' || root.name.namespaceUri!==namespace) throw new Error('Invalid worksheet root');
  const previous = firstOoxmlElement(root,namespace,'picture');
  if (!previous && image===null) return;
  const packageModel = readXlsxPackageGraph(entries);
  const relationships: readonly Link[] = packageModel.relationshipSets.find(set=>set.sourcePart===sheet.partPath)?.relationships ?? [];
  const previousId = previous && getOoxmlAttribute(previous,relationshipNamespace,'id');
  const resource = relationships.find(entry=>entry.id===previousId && entry.type===pack.profile.documentRelationships+'/image');
  if (previous) root.children.splice(root.children.indexOf(previous as XmlNode),1);
  let stillUsed = false;
  if (previousId) visitOoxmlElements(root,item=>{ if (['id','embed','link'].some(key=>getOoxmlAttribute(item,relationshipNamespace,key)===previousId)) stillUsed=true });
  const removeIds = resource && !stillUsed ? [resource.id] : [];

  const links: { id: string; type:string; target:string; targetMode:'Internal' }[] = [];
  if (image!==null) {
    const media = image as {mimeType?:string; dataBase64?:string};
    const format = imageTypes.get(media.mimeType ?? '');
    const encoded = media.dataBase64;
    if (!format || typeof encoded!=='string' || encoded.length>70_000_000
      || encoded.length%4!==0 || !/^[A-Za-z0-9+/]+={0,2}$/u.test(encoded)) {
      throw new TypeError('工作表背景图需要 PNG、JPEG 或 GIF。');
    }
    const bytes = Buffer.from(encoded,'base64');
    if (!bytes.length || bytes.length>50*1024*1024) throw new RangeError('工作表背景图上限为 50 MiB。');
    if (xlsxImageIssue(bytes,media.mimeType)) {
      throw new TypeError('背景图的文件内容与格式不一致。');
    }
    let suffix = 1;
    const path = () => posix.join(posix.dirname(pack.parts.workbook),'media','worksheet-background-'+suffix+'.'+format.extension);
    while (entries.has(path())) suffix++;
    const imagePart = path();
    if (!media.mimeType) throw new Error('Missing XLSX background content type');
    entries.set(imagePart,bytes);
    updateOoxmlContentTypes(entries,{overrides:{[imagePart]:media.mimeType}}, xlsxPartDrafts(entries));
    let next = 1;
    const used = new Set(relationships.map(entry=>entry.id));
    while (used.has('rIdSheetBackground'+next)) next++;
    const id = 'rIdSheetBackground'+next;
    links.push({id,type:pack.profile.documentRelationships+'/image',target:posix.relative(posix.dirname(sheet.partPath),imagePart),targetMode:'Internal'});
    const background = ooxmlElement(ooxmlName(root.name.prefix,'picture',namespace)) as XmlElement;
    setOoxmlAttribute(background,ooxmlName('xmlns','r','http://www.w3.org/2000/xmlns/'),relationshipNamespace);
    setOoxmlAttribute(background,ooxmlName('r','id',relationshipNamespace),id);
    const index = requireWorksheetChildOrder('picture');
    const nextChild = root.children.findIndex(child=>
      child.kind==='element' && child.name?.namespaceUri===namespace && (xlsxWorksheetChildOrder(child.name.localName) ?? -1)>index);
    root.children.splice(nextChild<0?root.children.length:nextChild,0,background);
  }
  writeXlsxPartTree(entries, sheet.partPath, xml);
  if (removeIds.length || links.length) updateOoxmlRelationships(entries,sheet.partPath,{removeIds,upsert:links}, xlsxPartDrafts(entries));
  if (resource?.targetMode==='Internal' && removeIds.length && !readXlsxPackageGraph(entries).relationshipSets
      .some(set=>set.relationships.some((entry:Link)=>entry.targetMode==='Internal' && entry.resolvedTarget===resource.resolvedTarget))) {
    entries.delete(resource.resolvedTarget);
    updateOoxmlContentTypes(entries,{cleanupOrphans:true}, xlsxPartDrafts(entries));
  }
}
