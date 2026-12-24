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
import { type OoxmlXmlElement, type OoxmlXmlNode, type OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import { itemAt } from '@mokrew/contracts/field-values';
import { docxStage } from '../diagnostics.js';
import { decodeOoxmlXmlSource, encodeOoxmlXmlSource, ooxmlXmlEncoding, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { docxXmlPartLocations, docxXmlPartSource, originalDocxXmlPartBytes, type DocxXmlPart } from '../ast/xmlPart.js';

export function docxXmlPartBytes(part: DocxXmlPart) {
  const original = originalDocxXmlPartBytes(part);
  if (original) return Buffer.from(original);
  const source=docxXmlPartSource(part);
  if (source) {
    const encoded=serializeChanges(part,source);
    if (encoded) {
      docxStage('encode-xml',part.path);
      return encoded;
    }
  }
  return serializeDocxXmlTree(part);
}

export function serializeDocxXmlTree(part: DocxXmlPart) {
  docxStage('encode-xml', part.path);
  const document = part.tree;
  const declaration = document.declaration;
  const utf8Document = declaration?.encoding
    ? { ...document, declaration: { ...declaration, encoding: 'UTF-8' } }
    : document;
  // XML normalizes literal CR to LF on read. Keep the CRs decoded from
  // character references in text nodes when rewriting an adjacent paragraph.
  return Buffer.from(serializeOoxmlXml(utf8Document).replaceAll('\r', '&#xD;'), 'utf8');
}

type Name = {qualifiedName:string;namespaceUri?:string};
type XmlNode = OoxmlXmlNode | OoxmlXmlDocument;
function sameName(a:Name|undefined,b:Name|undefined) {
  return a?.qualifiedName===b?.qualifiedName && a?.namespaceUri===b?.namespaceUri;
}
function sameTag(a:XmlNode,b:XmlNode) {
  if (a.kind!==b.kind) return false;
  if (a.kind==='document') return true;
  if (a.kind==='processing-instruction' && b.kind==='processing-instruction')
    return a.target===b.target && a.value===b.value;
  if (a.kind!=='element'||b.kind!=='element')
    return 'value' in a && 'value' in b && a.value===b.value;
  const attrs=a.attributes,rhs=b.attributes;
  return sameName(a.name,b.name) &&
    attrs.length===rhs.length && attrs.every((attr,i)=>attr.value===itemAt(rhs, i).value && sameName(attr.name,itemAt(rhs, i).name));
}

// The AST chooses which complete elements to emit. Unchanged siblings,
// namespace declarations, comments and XML declaration retain source bytes.
// Any unproven boundary falls back to the whole-tree encoder.
function serializeChanges(part:DocxXmlPart,source:DocxXmlPart) {
  const original=originalDocxXmlPartBytes(source),locations=docxXmlPartLocations(source);
  const before=source.tree,after=part.tree;
  if (!original || !locations || JSON.stringify(before.declaration)!==JSON.stringify(after.declaration))return;
  const encoding = ooxmlXmlEncoding(original);
  const declared = before.declaration?.encoding?.toLowerCase().replace(/^utf-?/, 'utf-');
  if (declared && declared !== encoding.charset &&
      !(declared === 'utf-16' && encoding.bom && encoding.charset !== 'utf-8')) return;
  const changes:{start:number;end:number;node:OoxmlXmlElement}[]=[];
  const visit=(a:XmlNode,b:XmlNode):boolean=>{
    if(a===b)return true;
    const old='children' in a ? a.children : [],next='children' in b ? b.children : [];
    const checkpoint=changes.length;
    if(sameTag(a,b) && old.length===next.length && old.every((item,i)=>visit(item,itemAt(next, i))))return true;
    changes.length=checkpoint;
    const span=locations.get(a);
    if (!span || a.kind!=='element' || b.kind!=='element')return false;
    changes.push({...span,node:b});
    return true;
  };
  if (!visit(before,after))return;
  if (!changes.length)return Buffer.from(original);
  const text=decodeOoxmlXmlSource(original);
  const chunks:string[]=[];
  let cursor=0;
  for(const {start,end,node} of changes) {
    if(start<cursor || end<=start || text[start]!=='<' || text[end-1]!=='>')return;
    const encoded=serializeOoxmlXml({kind:'document',children:[node]}).replaceAll('\r','&#xD;');
    chunks.push(text.slice(cursor,start),encoded);
    cursor=end;
  }
  chunks.push(text.slice(cursor));
  return encodeOoxmlXmlSource(chunks.join(''),encoding);
}
