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
import { childOoxmlElements, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { OoxmlPartDrafts } from '@mokrew/document/opc/ooxml/xmlAst';
import type { WordFieldElement } from '../../wordFieldNodes.js';
import { projectSource, type WordBibliography, bibliographySourcesRoot, bibliographyStylePaths, isWordBibliographyStyle } from '../../wordBibliography.js';

type SourceChange = {tag:string; partPath:string; key:string; value:string; authorIndex:number};
const properties = new Set(['Title','Year','City','Publisher','JournalName','Volume','Issue','Pages','Edition']);
const personKeys = new Map([['Last','last'],['First','first'],['Middle','middle']] as const);

// Resolve the tag against the current snapshot. A caller cannot supply a part
// path or replace a complete source store through this command.
export function planSourceChange(model:WordBibliography, command:import('../../wordTypes.js').WordCommand<'word.updateBibliographySource'>) {
  const original=model.sources.find(item=>item.tag===command.sourceTag);
  if(!original || model.ambiguousTags.includes(original.tag)) throw new Error('Select a unique bibliography source');
  const authorIndex=command.authorIndex??0;
  if(typeof authorIndex!=='number'||!Number.isSafeInteger(authorIndex)||authorIndex<0)throw new Error('Invalid author index');
  const key=command.property==='author'?(original.corporateAuthor?'Corporate':'Last'):command.property;
  const value=command.value;
  if(typeof key!=='string'||typeof value!=='string'||!value.trim()||value.length>4096||/[\u0000-\u001f\ufffe\uffff]/u.test(value))
    throw new Error('Expected a nonempty bibliography value');
  const next={...original,values:{...original.values},authors:original.authors.map(person=>({...person}))};
  let prior: string | undefined;
  if(key==='Corporate'){
    prior=original.corporateAuthor;
    next.corporateAuthor=value;
  }else if(key==='Last'||key==='First'||key==='Middle'){
    const field=personKeys.get(key);
    if (!field) throw new Error('Unknown DOCX bibliography name component');
    prior=original.authors[authorIndex]?.[field];
    if(prior)itemAt(next.authors, authorIndex)[field]=value;
  }else if(properties.has(key)){
    prior=original.values[key];
    next.values[key]=value;
    if(key==='Title')next.title=value;
    if(key==='Year')next.year=value;
  }
  if(!prior)throw new Error('The requested bibliography property is missing or unsupported');
  if(prior===value)return;
  return {source:{tag:original.tag,partPath:original.partPath,key,value,authorIndex},
    bibliography:{...model,sources:model.sources.map(s=>s===original?next:s)}};
}

export function editBibliographySource(parts:OoxmlPartDrafts, change:SourceChange){
  const {partPath,key,value,tag,authorIndex}=change;
  const doc=parts.read(partPath);
  const root=bibliographySourcesRoot(doc);
  if(!root)throw new Error('Missing source store');
  const children=(parent:WordFieldElement,name:string)=>childOoxmlElements(parent,root.name.namespaceUri,name);
  const single=(list:WordFieldElement[])=>{
    if(list.length!==1)throw new Error('Missing or ambiguous bibliography value');
    return itemAt(list, 0);
  };
  let node=single(children(root,'Source').filter(s=>projectSource(s,partPath)?.tag===tag));
  if(!properties.has(key)){
    node=single(children(single(children(node,'Author')),'Author'));
    if(key!=='Corporate'){
      const list=single(children(node,'NameList'));
      node=single(children(list,'Person').filter(person=>['First','Middle','Last'].some(n=>children(person,n).length)).slice(authorIndex,authorIndex+1));
    }
  }
  const leaf=single(children(node,key));
  if(leaf.children.some(c=>c.kind==='element'))throw new Error('Structured source value cannot be overwritten');
  const texts=leaf.children.filter(c=>c.kind==='text'||c.kind==='cdata');
  if(texts.length!==1 || !texts[0] || !('value' in texts[0]))throw new Error('Ambiguous source text');
  Object.assign(texts[0],{kind:'text',value});
  parts.write(partPath,doc);
}

export function editWordBibliographyStyle(parts: OoxmlPartDrafts, stores: readonly string[], style: unknown) {
  if (!isWordBibliographyStyle(style)) throw new Error('Unsupported DOCX bibliography style');
  const styles = {
    SelectedStyle: '\\' + bibliographyStylePaths[style],
    StyleName: style,
    URI: 'http://schemas.openxmlformats.org/bibliographicStyle/' + style,
  };
  for (const partPath of stores) {
    const document = parts.read(partPath);
    const root = bibliographySourcesRoot(document);
    if (!root) throw new Error('DOCX bibliography source store changed before editing: ' + partPath);
    for (const [name, value] of Object.entries(styles)) setOoxmlAttribute(root, ooxmlName('', name, ''), value);
    parts.write(partPath, document);
  }
}
