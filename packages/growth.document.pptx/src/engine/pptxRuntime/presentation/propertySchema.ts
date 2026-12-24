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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { extendedType, extendedVectorBase, isExtendedNamespace } from '../ast/extendedProperties.js';
import { pptxVariantNamespaces } from '../ast/customPropertyValue.js';

type Element = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Issue = {part:string;xpath:string;detail:string};

// XSD constrains the attribute and the item types separately. Require their
// values to agree in a custom property as well, including nested variants.
export function validatePptxCustomContainers(part: string, root: Element, emit: (issue:Issue)=>void) {
  const {namespaceUri,localName} = root.name;
  if (localName!=='Properties' || !isExtendedNamespace(namespaceUri) && !['http://purl.oclc.org/ooxml/officeDocument/customProperties',
    'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties'].includes(namespaceUri)) return;
  const visit = (node: Element, xpath: string) => {
    const {namespaceUri:uri,localName:name} = node.name;
    const children = childOoxmlElements(node,undefined,undefined);
    // Some libxml2 builds accept stray characters in base64Binary. The
    // signature and stream values must decode after XML whitespace removal.
    if (pptxVariantNamespaces.has(uri) && ['blob','oblob','stream','ostream','storage','ostorage','vstream'].includes(name)) {
      const data = (node.children ?? []).filter(item => item.kind==='text' || item.kind==='cdata')
        .map(item => item.value).join('').replace(/[ \t\r\n]/gu,'');
      if (data.length % 4 || Buffer.from(data,'base64').toString('base64')!==data) {
        emit({part,xpath,detail:'Invalid base64Binary property'});
      }
    }
    if (pptxVariantNamespaces.has(uri) && (name==='vector' || name==='array')) {
      const type = getOoxmlAttribute(node,'','baseType');
      if (children.some(c=>c.name.namespaceUri!==uri || c.name.localName!==type)) {
        emit({part,xpath:xpath+'/@baseType',detail:'Property baseType does not match its items'});
      }
      const count = name==='vector' ? Number(getOoxmlAttribute(node,'','size'))
        : Number(getOoxmlAttribute(node,'','uBounds')) - Number(getOoxmlAttribute(node,'','lBounds')) + 1;
      if (Number.isInteger(count) && count!==children.length) {
        emit({part,xpath:xpath+(name==='vector'?'/@size':'/@uBounds'),detail:'Property dimensions do not match its items'});
      }
    }
    const seen = new Map<string,number>();
    for (const child of children) {
      const key = child.name.qualifiedName;
      const index = (seen.get(key) ?? 0)+1;
      seen.set(key,index);
      visit(child,xpath+'/'+key+'['+index+']');
    }
  };
  if (isExtendedNamespace(namespaceUri)) {
    for (const child of childOoxmlElements(root, namespaceUri, undefined)) {
      if (extendedType(child.name.localName) !== 'vector') continue;
      const [vector] = childOoxmlElements(child, undefined, 'vector');
      if (vector && getOoxmlAttribute(vector,'','baseType') !== extendedVectorBase(child.name.localName)) {
        emit({ part, xpath:'/'+root.name.qualifiedName+'/'+child.name.qualifiedName+'/'+vector.name.qualifiedName+'/@baseType',
          detail:'Extended property vector does not match its owner' });
      }
    }
  }
  visit(root,'/'+root.name.qualifiedName);
}

type PropertyParts = {custom?: string; extended?: string};

// Several schemas declare Properties, and a global vt:* declaration can
// validate as a standalone XML tree. Its package relationship still matters.
export function checkPptxPropertyHost(part: string, source: OoxmlElementSource, parts: PropertyParts, strict: boolean,
  emit: (issue:Issue)=>void) {
  if (part!==parts.custom && part!==parts.extended) return;
  const [root] = childOoxmlElements(source,undefined,undefined);
  const kind = part===parts.custom ? 'custom' : 'extended';
  const expected = strict ? 'http://purl.oclc.org/ooxml/officeDocument/'+kind+'Properties'
    : 'http://schemas.openxmlformats.org/officeDocument/2006/'+kind+'-properties';
  if (root?.name.localName!=='Properties' || root.name.namespaceUri!==expected) {
    emit({part,xpath:'/'+(root?.name.qualifiedName ?? '*'),detail:'Expected '+kind+' Properties in '+expected});
  }
}
