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
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {createXlsxXmlPartDraft} from '../ast/xmlPart.js';
import type {XlsxPackageSource} from '../ast/packageSource.js';
import type {XmlElement as Element} from '../spreadsheet/xmlMappedFields.js';

type Tree={children:Element['children']};
const pointer=(e:Element)=>e.name.namespaceUri===ns.spreadsheetRevision2014&&e.name.localName==='revisionPtr';
const wrapper=(e:Element)=>e.name.namespaceUri===ns.markupCompatibility&&['AlternateContent','Choice','Fallback'].includes(e.name.localName);
function hasPointer(root:Tree):boolean{
  return root.children.some(e=>e.kind==='element'&&(pointer(e)||wrapper(e)&&hasPointer(e)));
}
function removePointers(root:Tree) {
  root.children=root.children.filter(node=>{
    if(node.kind!=='element')return true;
    if(wrapper(node))removePointers(node);
    return !pointer(node);
  });
}

// MS-XLSX §2.4.72: Excel owns its runtime revision pointer. Drop this one
// workbook-level node on edited output. Never mutate the undo snapshot,
// rewrite vendor payloads, or touch the separate revision log parts.
export function withoutExcelRevisionPointer<T extends {source:XlsxPackageSource}>(ast:T):T{
  const {source}=ast,path=source.workbookPart;
  if(source.signatureParts.length)return ast;
  const part=source.xmlParts.get(path);
  if(!part)return ast;
  const workbook=(tree:Tree)=>tree.children.find((e):e is Element=>e.kind==='element'&&e.name.localName==='workbook');
  const root=workbook(part.tree);
  if(!root||!hasPointer(root))return ast;
  const draft=createXlsxXmlPartDraft(part);
  const next=workbook(draft.tree);
  if (!next) return ast;
  removePointers(next);
  const parts=new Map(source.xmlParts);
  parts.set(path,draft.commit());
  return {...ast,source:{...source,xmlParts:parts}};
}
