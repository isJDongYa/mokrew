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
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { wordFieldText, wordFieldValue, type WordFieldElement as Element } from '../../wordFieldNodes.js';
import { cloneOoxmlNode } from './wordDocumentEditor.part03.js';
import { createRun, insertWordPropertyChild } from './wordDocumentEditor.part06.js';

type Writer = {wordNamespace:string};
type Piece = {text:string; style?:Element};
type PriorRow = {paragraph?:Element; title:Piece[]; page?:Element; anchor?:string};
type Group = {paragraphs:Element[]};
const children=(p:Element)=>p.children.filter((n):n is Element=>n.kind==='element'&&'name' in n);
const child=(p:Element,k:string)=>children(p).find(n=>n.name.namespaceUri===p.name.namespaceUri&&n.name.localName===k);
const value=(n:Element|undefined)=>n&&wordFieldValue(n,'val');

function readRow(p:Element):PriorRow|undefined {
  const title:Piece[]=[],addresses=new Set<string>();
  let label=false,page:Element|undefined;
  const scan=(n:Element,style?:Element)=>{
    if(n.name.namespaceUri!==p.name.namespaceUri)return;
    const key=n.name.localName;
    if(key==='pPr'||key==='rPr')return;
    if(key==='hyperlink'){
      const name=wordFieldValue(n,'anchor');
      if(name)addresses.add(name);
    }
    if(key==='fldSimple'||key==='instrText'){
      const field=key==='fldSimple'?wordFieldValue(n,'instr'):wordFieldText(n);
      const name=/^\s*PAGEREF\s+"?([^"\s]+)/iu.exec(field??'')?.[1];
      if(name){addresses.add(name);label=true}
    }
    if(key==='tab')label=true;
    if(key==='t'){
      if(label)page??=style;
      else title.push({text:wordFieldText(n),style});
      return;
    }
    if(key==='r')style=child(n,'rPr');
    for(const item of children(n))scan(item,style);
  };
  scan(p);
  if(!title.length||addresses.size>1)return;
  return {paragraph:child(p,'pPr'),title,page,anchor:[...addresses][0]};
}

// Match identity before formatting. Shared anchors (e.g. multiple TC fields
// on one paragraph) must not carry a different entry's local styling.
export function previousContentsRows(group:Group|undefined){
  const index=new Map<string,PriorRow|null>();
  for(const p of group?.paragraphs??[]){
    const row=readRow(p);
    if(!row)continue;
    const id=row.anchor?'bookmark:'+row.anchor:'text:'+row.title.map(r=>r.text).join('').trim();
    index.set(id,index.has(id)?null:row);
  }
  return (name:string|undefined,text:string)=>{
    const key=name&&index.has('bookmark:'+name)?'bookmark:'+name:'text:'+text;
    const item=index.get(key);
    index.delete(key);
    return item??undefined;
  };
}

// Keep exact runs in an unchanged title. If a title changed, preserve its
// common prefix and suffix by Unicode scalar, including locally styled words.
function titlePieces(prior:Piece[],next:string):Piece[]{
  if(prior.length<2)return [{text:next,style:prior[0]?.style}];
  const old=prior.flatMap(r=>Array.from(r.text,c=>({c,style:r.style})));
  const fresh=Array.from(next),limit=Math.min(old.length,fresh.length);
  let start=0,end=0;
  while(start<limit&&itemAt(old, start).c===fresh[start])start++;
  while(end<limit-start&&old.at(-1-end)?.c===fresh.at(-1-end))end++;
  const result:Piece[]=[];
  for(let i=0;i<fresh.length;i++){
    const original=i<start?i:i>=fresh.length-end?i+old.length-fresh.length:Math.min(start,old.length-1);
    const style=old[original]?.style,last=result.at(-1);
    if(last&&last.style===style)last.text+=itemAt(fresh, i);
    else result.push({text:itemAt(fresh, i),style});
  }
  return result;
}

export function contentsRun(ctx:Writer,text:string,style?:Element){
  const run=createRun(ctx as Parameters<typeof createRun>[0],{text});
  if(style)run.children.unshift(cloneOoxmlNode(style as OoxmlXmlNode));
  return run;
}

export function contentsTitle(ctx:Writer,text:string,old?:PriorRow){
  return titlePieces(old?.title??[],text).map(piece=>contentsRun(ctx,piece.text,piece.style));
}

export function contentsParagraph(ctx:Writer,defaults:Element,old:PriorRow|undefined,replaceTabs:boolean){
  if(!old?.paragraph)return defaults;
  const props=cloneOoxmlNode(old.paragraph as OoxmlXmlNode) as Element;
  const original=value(child(props,'pStyle')),next=value(child(defaults,'pStyle'));
  const changeRank=!!original&&/^TOC[1-9]$/iu.test(original)&&original!==next;
  const replace=new Set(['outlineLvl',...(changeRank?['pStyle','ind']:[]),...(replaceTabs?['tabs']:[])]);
  props.children=props.children.filter(n=>!('name' in n&&n.name.namespaceUri===ctx.wordNamespace&&replace.has(n.name.localName)));
  for(const prop of children(defaults)){
    if(!child(props,prop.name.localName))insertWordPropertyChild(ctx as Parameters<typeof insertWordPropertyChild>[0],props,prop);
  }
  return props;
}
