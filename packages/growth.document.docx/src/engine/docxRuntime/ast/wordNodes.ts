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
import { ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';

type Attributes = Record<string, string | number>;
export type NativeElement = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;

// Keep names, attributes and text separate until the writer escapes them once.
export function wordNodes(namespaces: Record<string, string>) {
  const resolve = (qualified: string) => {
    const [prefix, local] = (qualified.split(':')) as [string, string];
    if (!local) return ooxmlName('', qualified, '');
    const uri = prefix === 'xmlns' ? 'http://www.w3.org/2000/xmlns/' : prefix === 'xml'
      ? 'http://www.w3.org/XML/1998/namespace' : namespaces[prefix];
    if (!uri) throw new TypeError('Missing DOCX namespace for ' + prefix);
    return ooxmlName(prefix, local, uri);
  };
  function node(name: string, values: Attributes = {}, children: NativeElement['children'] = []): NativeElement {
    const attributes = Object.entries(values).map(([key, value]) => ({name:resolve(key),value:String(value)}));
    return { kind:'element', name:resolve(name), attributes, children };
  }
  const declarations = Object.fromEntries(Object.entries(namespaces).map(([prefix, uri]) => ['xmlns:' + prefix, uri]));
  return { node, declarations };
}

export function newWordPart(namespace: string, rootName: string, prefix = 'w', paragraph = false) {
  const { node, declarations } = wordNodes({ [prefix]: namespace });
  const root = node(prefix + ':' + rootName, declarations, paragraph ? [node(prefix + ':p')] : []);
  return { kind:'document' as const, children:[root] };
}
