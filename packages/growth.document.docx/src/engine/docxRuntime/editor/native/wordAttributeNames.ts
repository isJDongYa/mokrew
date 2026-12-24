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
import { OOXML_NAMESPACE as ns, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

type Element = { attributes: { name: { namespaceUri: string; prefix?: string; localName: string }; value: string }[] };
type Ancestors = readonly (Element | undefined)[];

// A transferred subtree can shadow either prefix. Resolve Ignorable in the
// scope of its own declaration, before inspecting any child declarations.
function scopeOf(node: Element, ancestors: Ancestors, uri?: string) {
  const names = new Map<string,string>();
  let ignored = false;
  for (const scope of [...ancestors,node]) {
    if (!scope) continue;
    for (const {name,value} of scope.attributes) {
      if (name.namespaceUri===ns.xmlns && name.prefix==='xmlns') names.set(name.localName,value);
    }
    const list = getOoxmlAttribute(scope,ns.markupCompatibility,'Ignorable');
    if (uri && list?.split(/\s+/u).some(key=>names.get(key)===uri)) ignored=true;
  }
  return {names,ignored};
}

function bind(node: Element, names: Map<string,string>, preferred: string, uri: string, fixed=false) {
  if (names.get(preferred)===uri) return preferred;
  if (!fixed) {
    for (const [name,value] of names) if (value===uri) return name;
  } else if (names.has(preferred)) {
    // A caller that already emitted a qualified name cannot change the
    // meaning of pre-existing attributes by rebinding their prefix.
    throw new Error('DOCX namespace prefix is already in use: '+preferred);
  }
  let prefix=preferred;
  for (let n=1;names.has(prefix);n++) prefix=preferred+'_'+n;
  setOoxmlAttribute(node,ooxmlName('xmlns',prefix,ns.xmlns),uri);
  names.set(prefix,uri);
  return prefix;
}

// Newly inserted Word attributes always need a non-default binding.
export function wordAttributePrefix(context: { root: Element; body?: Element; wordNamespace: string }) {
  const {root,body=root,wordNamespace}=context;
  return bind(body,scopeOf(body,[root]).names,'w',wordNamespace);
}

function ignorable(node: Element, preferred: string, uri: string, ancestors: Ancestors, fixed: boolean) {
  const {names,ignored}=scopeOf(node,ancestors,uri);
  const prefix=bind(node,names,preferred,uri,fixed);
  if (!ignored) {
    const mc=bind(node,names,'mc',ns.markupCompatibility);
    const current=getOoxmlAttribute(node,ns.markupCompatibility,'Ignorable');
    setOoxmlAttribute(node,ooxmlName(mc,'Ignorable',ns.markupCompatibility),current?current+' '+prefix:prefix);
  }
  return prefix;
}

export function ensureIgnorableNamespace(node: Element, prefix: string, uri: string) {
  ignorable(node,prefix,uri,[],true);
}

export function nativeParagraphName(owner: Element, ancestors: Ancestors) {
  const prefix=ignorable(owner,'w14',ns.word2010,ancestors,false);
  return ooxmlName(prefix,'paraId',ns.word2010);
}

export function setNativeParagraphId(node: Element, id: string, ancestors: Ancestors=[]) {
  const existing=node.attributes.find(({name})=>name.namespaceUri===ns.word2010 && name.localName==='paraId');
  if (existing) existing.value=id;
  else setOoxmlAttribute(node,nativeParagraphName(node,ancestors),id);
}
