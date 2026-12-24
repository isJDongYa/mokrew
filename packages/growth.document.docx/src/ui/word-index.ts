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
import { type WordPageMap } from '@mokrew/docx-shared/pagination';
import { wordIndexInstruction, wordReferenceFieldResult } from '@mokrew/docx-shared/reference-entries';
import { element } from '@mokrew/workbench/ui/elements';
import { optionalField, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

export function wordIndexOptions(values:Record<string,string>) {
  const runIn=values.layout==='runIn';
  return {identifier:values.identifier?.trim()??'',...optionalField('sortBy', values.sortBy),runIn,
    rightAlign:!runIn && values.right==='true',columns:Number(values.columns)};
}

export function wordIndexPreview(tools:OfficeTools,word:Fields,pagination:WordPageMap | undefined) {
  const fields=records(word.fields).filter(f=>f.sourcePartPath===word.documentPart&&!f.hiddenByParent)
    .filter(f=>object(f.referenceEntry).kind==='index');
  const bookmarks=records(word.bookmarks).map(b=>({name:stringValue(b.name),startParagraphId:stringValue(b.startParagraphId),
    ...optionalField('endParagraphId', stringValue(b.endParagraphId)||undefined)}));
  const pages=pagination?.paragraphs ?? {},fieldPages=pagination?.fields ?? {};
  const node=element('div','word-index-preview');
  node.setAttribute('aria-label',tools.label(['索引预览','Index preview']));
  node.setAttribute('role','status');
  return {node,update:(values:Record<string,string>)=>{
    const settings=wordIndexOptions(values);
    const matches=fields.filter(f=>stringValue(object(f.referenceEntry).identifier).toLowerCase()===(settings.identifier||'i').toLowerCase());
    const source=matches.map(f=>({id:stringValue(f.id),instruction:stringValue(f.instruction),paragraphId:stringValue(f.paragraphId)}));
    const instruction=wordIndexInstruction(settings,matches.some(f=>/\p{Script=Han}/u.test(stringValue(f.instruction))));
    const result=wordReferenceFieldResult(instruction,{fields:source,bookmarks,pages,fieldPages,
      paragraphs:source.map(item=>({id:item.paragraphId}))});
    node.style.columnCount=String(result?settings.columns:1);
    node.replaceChildren();
    if(!result){
      node.textContent=tools.label(matches.length?['当前页码不可用','Page numbers are unavailable']:['尚未标记索引项','No index entries marked']);
      return;
    }
    for(const line of result.split('\n')){
      const [entry,page]=line.split('\t');
      const row=element('div','word-index-line',entry);
      if(page){
        const leader=element('span');
        leader.dataset.leader=values.leader;
        row.append(leader,page);
      }
      node.append(row);
    }
  }};
}

// A generated INDEX may contain separate runs for text, tabs and soft breaks.
// Keep those spans intact so selection and field navigation retain their offsets.
export function columnizeWordIndexes(paragraph:HTMLElement,columns:Map<string,number>) {
  let group:HTMLElement|undefined;
  for(const child of Array.from(paragraph.children)){
    const id=child.getAttribute('data-word-field-id');
    const count=id&&columns.get(id);
    if(!id || !count || count<2){group=undefined;continue}
    if(!group || group.dataset.wordIndexColumns!==id){
      group=element('span','word-index-columns');
      group.dataset.wordIndexColumns=id;
      group.style.columnCount=String(count);
      child.before(group);
    }
    group.append(child);
  }
}
