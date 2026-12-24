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
import { OOXML_NAMESPACE as ns, childOoxmlElements, getOoxmlAttribute, ooxmlName,
  setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

import { wordNodes,type NativeElement as Node } from './ast/wordNodes.js';
type Character={fontFamily:string;codePoint:number};
const childrenOf=(node:Node)=>childOoxmlElements(node,undefined,undefined);
const ext=ns.word2015Symex;
const mc=ns.markupCompatibility;

// The parser sees an active branch. Native edits see the original XML tree,
// where the same symbol may still be wrapped with an older-reader fallback.
function nodes(node:Node) {
  if(node.name.namespaceUri===ext && node.name.localName==='symEx')return {symbol:node};
  if(node.name.namespaceUri!==mc||node.name.localName!=='AlternateContent')return;
  const children=childrenOf(node),[choice,fallback]=children;
  if(!choice||children.length>2||choice.name.namespaceUri!==mc||choice.name.localName!=='Choice')return;
  const atoms=childrenOf(choice),symbol=atoms[0];
  if(atoms.length!==1||!symbol||symbol.name.namespaceUri!==ext||symbol.name.localName!=='symEx')return;
  if(getOoxmlAttribute(choice,undefined,'Requires')?.trim()!==symbol.name.prefix)return;
  if(fallback && (fallback.name.namespaceUri!==mc||fallback.name.localName!=='Fallback'))return;
  return {symbol,fallback};
}

// Only the native symbol and its text-only compatibility copy can be
// recreated by the clipboard. Any extra markup keeps the whole branch pinned.
export function editableSymbolChoice(node:Node) {
  const target=nodes(node);
  if(!target?.fallback || !extendedSymbol(node))return false;
  const {symbol,fallback}=target;
  const [choice]=childrenOf(node);
  const [text,extra]=childrenOf(fallback);
  const plainContainer=(part:Node)=>part.children.every(child=>
    child.kind==='element'||child.kind==='text'&&!child.value.trim());
  return !!choice && plainContainer(node) && plainContainer(choice) && plainContainer(fallback)
    && node.attributes.every(attr=>attr.name.namespaceUri===ns.xmlns &&
      (attr.value===mc&&attr.name.localName===node.name.prefix || attr.value===ext&&attr.name.localName===symbol.name.prefix))
    && choice.attributes.length===1 && choice.attributes[0]?.name.namespaceUri===''
    && choice.attributes[0].name.localName==='Requires'
    && !symbol.children.length && symbol.attributes.every(attr=>attr.name.namespaceUri===ext &&
      (attr.name.localName==='font'||attr.name.localName==='char'))
    && !fallback.attributes.length && !extra && !!text && text.name.localName==='t'
    && (text.name.namespaceUri===ns.wordprocessingml||text.name.namespaceUri===ns.strictWordprocessingml)
    && !text.attributes.length && text.children.length===1 && text.children[0]?.kind==='text';
}

export function extendedSymbol(node:Node){
  const tag=nodes(node)?.symbol;
  if(!tag)return;
  const hex=getOoxmlAttribute(tag,ext,'char');
  if(!hex||!/^\p{ASCII_Hex_Digit}{8}$/u.test(hex))return;
  const codePoint=parseInt(hex,16);
  if(codePoint>0x10ffff||codePoint>=0xd800&&codePoint<=0xdfff)return;
  const fontFamily=getOoxmlAttribute(tag,ext,'font')?.trim()||'Symbol';
  return {fontFamily,codePoint,character:String.fromCodePoint(codePoint),extended:true};
}

export function setExtendedSymbol(node:Node,character:Character){
  const target=nodes(node);
  if(!target)return false;
  const {symbol,fallback}=target;
  const value=String.fromCodePoint(character.codePoint);
  if(fallback){
    const items=childrenOf(fallback),text=items[0];
    if(items.length!==1||!text||text.name.localName!=='t'
      ||!([ns.wordprocessingml,ns.strictWordprocessingml]).some(uri => uri === text.name.namespaceUri)
      ||childrenOf(text).length || /\p{Cc}/u.test(value))
      throw new Error('Cannot safely replace a structured DOCX symbol fallback');
    text.children=[{kind:'text',value}];
  }
  setOoxmlAttribute(symbol,ooxmlName(symbol.name.prefix,'font',ext),character.fontFamily);
  setOoxmlAttribute(symbol,ooxmlName(symbol.name.prefix,'char',ext),character.codePoint.toString(16).padStart(8,'0').toUpperCase());
  return true;
}

export function extendedSymbolChoice(character:Character,fallbackText:Node){
  const {node,declarations}=wordNodes({mc,w16se:ext});
  const atom=node('w16se:symEx');
  setExtendedSymbol(atom,character);
  return node('mc:AlternateContent',declarations,[
    node('mc:Choice',{Requires:'w16se'},[atom]),
    node('mc:Fallback',{},[fallbackText]),
  ]);
}
