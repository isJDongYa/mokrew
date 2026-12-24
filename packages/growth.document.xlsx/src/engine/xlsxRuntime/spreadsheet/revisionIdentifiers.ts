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
import { getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { XmlElement } from './xmlMappedFields.js';

const base = 'http://schemas.microsoft.com/office/spreadsheetml/';
export const xr10 = base + '2016/revision10';
export const xr9 = base + '2016/revision9';
const revisionUris = new Set([base+'2014/revision', base+'2015/revision2', base+'2016/revision3',
  base+'2016/revision6', xr9, xr10]);
const guid = /^\{[\dA-F]{8}(?:-[\dA-F]{4}){3}-[\dA-F]{12}\}$/u;

export type RevisionIdentifier = {
  owner: string; ownerNamespace: string; namespaceUri: string; value?: string;
  kind: 'revision-identifier'; valid: boolean;
};

// An observed uid in alternate or vendor content does not confer ownership.
// Only a host parser may use an identifier to locate an editable object.
export function revisionIdentifier(element: XmlElement, namespaceUri: string, raw: string): RevisionIdentifier | undefined {
  if (!revisionUris.has(namespaceUri)) return undefined;
  const id=raw.trim(), valid=guid.test(id);
  return Object.freeze({kind:'revision-identifier',owner:element.name.localName,ownerNamespace:element.name.namespaceUri,
    namespaceUri,valid,...(valid && {value:id})});
}

// MS-XLSX 2.6.69–70 and 2.6.111–112. The four types each form
// an independent set. Presence cannot be inferred from a sibling type.
export function controlIdentifiers(invalid:(path:string,message:string)=>never) {
  const ids=new Set<string>();
  let present:boolean|undefined;
  return (path:string,element:XmlElement)=>{
    const value:string|undefined=getOoxmlAttribute(element,xr10,'uid')?.trim();
    if(present!==undefined && present!==(value!==undefined))invalid(path,'inconsistent xr10:uid presence');
    present=value!==undefined;
    if(value===undefined)return;
    if(!guid.test(value)||ids.has(value))invalid(path,'invalid xr10:uid');
    ids.add(value);
  };
}
