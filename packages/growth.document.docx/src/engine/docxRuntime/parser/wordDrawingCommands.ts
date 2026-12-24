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
import {childOoxmlElements, getOoxmlAttribute, OOXML_NAMESPACE} from '@mokrew/document/opc/ooxml/index';
import {wordDecimal} from './wordSchemaValues.js';

type Element = {name:{namespaceUri?:string; localName:string}};
function children(node: Element, ns?: string, name?: string): Element[] {
  return childOoxmlElements(node,ns,name);
}
const attr = (node: Element, key: string): string | undefined => getOoxmlAttribute(node,'',key);
const command = 'http://schemas.microsoft.com/office/drawing/2013/main/command';
const presentation = 'http://schemas.microsoft.com/office/powerpoint/2013/main/command';
const shapes = ['cxnSpMk','graphicFrameMk','grpSpMk','inkMk','picMk','spMk'];
const terminals = new Map<string,readonly string[]>(shapes.map(shape => [shape+'Lst',[shape]] as const));
terminals.set('deMkLst',shapes);
terminals.set('txMkLst',['spMk','txMk']);

function numeric(node: Element, key: string, min: number, max: number, optional = false) {
  const raw = attr(node,key);
  if (raw == null) return optional;
  const number = wordDecimal(raw.trim());
  return number !== undefined && number >= min && number <= max;
}

function identity(node: Element) {
  const {localName:name} = node.name;
  if (name === 'txMk') {
    return numeric(node,'cp',-2147483648,2147483647) && numeric(node,'len',-2147483648,2147483647,true)
      && children(node,command,'context').every(context =>
        numeric(context,'hash',0,4294967295) && numeric(context,'len',0,4294967295,true));
  }
  const creation = attr(node,'creationId');
  return numeric(node,'id',0,4294967295)
    && (creation === undefined || /^\{[\dA-F]{8}(?:-[\dA-F]{4}){3}-[\dA-F]{12}\}$/iu.test(creation));
}

// MS-ODRAWXML §2.29.3.4 uses a slide base path (MS-PPTX §2.12.3.15).
// The enclosing Word drawing owns the preserved bytes, never the target ID.
function describe(list: Element, allowed: readonly string[]) {
  const nodes = children(list);
  const leaf = nodes.at(-1);
  const host = nodes.slice(0,-1);
  const order = host.map(n=>n.name.localName).join('/');
  const slide = order === 'docMk/sldMk';
  const master = order === 'docMk/sldMasterMk' || order === 'docMk/sldMasterMk/sldLayoutMk';
  const ordered = (slide || master) && host.every(n => n.name.namespaceUri === presentation)
    && leaf?.name.namespaceUri === command && allowed.includes(leaf.name.localName);
  const valid = ordered && leaf && identity(leaf) && host.slice(1).every(n =>
    numeric(n,'sldId',slide ? 256 : 2147483648,slide ? 2147483647 : 4294967295)
      && numeric(n,'cId',0,4294967295,true));
  const path = nodes.map(node => {
    const {namespaceUri,localName} = node.name;
    const role = namespaceUri === presentation ? 'presentation' : namespaceUri === command ? 'drawing' : 'unknown';
    const keys = role === 'presentation' ? ['sldId','cId'] : role === 'drawing'
      ? localName === 'txMk' ? ['cp','len'] : ['id','creationId'] : [];
    const values = keys.flatMap(k=>{
      const value = attr(node,k);
      return value === undefined ? [] : [[k,value] as const];
    });
    return {role,kind:localName,...Object.fromEntries(values)};
  });
  return {kind:list.name.localName,path,editable:false,
    status:!ordered ? 'invalid-order' : !valid ? 'invalid-identity' : 'foreign-host'};
}

export function retainedDrawingCommands(properties?: Element) {
  if (!properties) return {};
  const ns = properties.name.namespaceUri?.startsWith('http://purl.oclc.org/ooxml/')
    ? OOXML_NAMESPACE.strictDrawingml : OOXML_NAMESPACE.drawingml;
  const list = children(properties,ns,'extLst')[0];
  if (!list) return {};
  const retainedCommands = children(list,ns,'ext').flatMap(ext =>
    children(ext).flatMap(item => {
      const allowed = item.name.namespaceUri === command && terminals.get(item.name.localName);
      return allowed ? [describe(item,allowed)] : [];
    }));
  return retainedCommands.length ? {retainedCommands} : {};
}
