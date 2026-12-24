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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';
import { wordFieldText, wordFieldValue, type WordFieldElement } from './wordFieldNodes.js';
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';

const wordNamespaces = new Set<string>([OOXML_NAMESPACE.wordprocessingml, OOXML_NAMESPACE.strictWordprocessingml]);
type Child = WordFieldElement['children'][number];
type ContentsGroup = {
  parent: WordFieldElement; start: WordFieldElement; end: WordFieldElement;
  begin: WordFieldElement; separate: WordFieldElement; close: WordFieldElement;
  paragraphs: WordFieldElement[]; instruction: string; locked: boolean;
};
type PendingField = { start: WordFieldElement; begin: WordFieldElement; separate?: WordFieldElement; codes: string[] };

function isElement(node: Child): node is WordFieldElement {
  return node.kind === 'element' && 'name' in node;
}
function isWord(node: Child, name: string): boolean {
  return isElement(node) && wordNamespaces.has(node.name.namespaceUri) && node.name.localName === name;
}

export function collectWordContentsGroups(body: WordFieldElement, active?: WeakSet<WordFieldElement>): ContentsGroup[] {
  const groups: ContentsGroup[] = [];
  function scanContainer(parent: WordFieldElement, readOnly = false): void {
    if (isWord(parent, 'sdt')) {
      const properties = parent.children.filter(isElement).filter(n=>isWord(n,'sdtPr'));
      readOnly ||= properties.some(p=>p.children.filter(isElement).some(n=>
        isWord(n,'lock') && wordFieldValue(n,'val')!=='unlocked' || isWord(n,'dataBinding')));
    }
    const pending: PendingField[] = [];
    for (const paragraph of parent.children) {
      if (!isElement(paragraph)) continue;
      if (active && !active.has(paragraph) || !isWord(paragraph, 'p')) {
        pending.length = 0;
        if (wordNamespaces.has(paragraph.name.namespaceUri)
          && ['sdt', 'sdtContent', 'tbl', 'tr', 'tc', 'customXml'].includes(paragraph.name.localName)) {
          scanContainer(paragraph, readOnly);
        }
        continue;
      }
      const walk = (node: WordFieldElement): void => {
        if (active && !active.has(node) || isWord(node, 'fldSimple') || isWord(node, 'rPr') || isWord(node, 'pPr')) return;
        const current = pending.at(-1);
        if (isWord(node, 'fldChar')) {
          const type = wordFieldValue(node, 'fldCharType');
          if (type === 'begin') pending.push({ start: paragraph, begin: node, codes: [] });
          else if (type === 'separate' && current) current.separate = node;
          else if (type === 'end' && current) {
            pending.pop();
            const instruction = current.codes.join('').trim();
            if (!pending.length && current.start !== paragraph && current.separate && /^TOC(?:\s|$)/iu.test(instruction)) {
              const paragraphs = parent.children.slice(parent.children.indexOf(current.start), parent.children.indexOf(paragraph) + 1)
                .filter((node): node is WordFieldElement => isElement(node) && isWord(node, 'p'));
              const locked = readOnly || /^(?:1|true|on)$/iu.test(wordFieldValue(current.begin, 'fldLock') ?? '');
              groups.push({ parent, start: current.start, end: paragraph, begin: current.begin,
                separate: current.separate, close: node, paragraphs, instruction, locked });
            }
          }
        } else if (isWord(node, 'instrText') && current && !current.separate) current.codes.push(wordFieldText(node));
        else for (const child of node.children) if (isElement(child) && !isWord(child, 'p')) walk(child);
      };
      for (const child of paragraph.children) if (isElement(child)) walk(child);
    }
  }
  scanContainer(body);
  return groups;
}

export function wordHeadingContentsOptions(instruction: string) {
  const field = parseWordFieldInstruction(instruction, ['o','t','c','f'], ['n']);
  const flags = new Set(['o', 'h', 'u', 'z', 'n', 't', 'c','f']);
  if (field?.command !== 'TOC' || field.args.length || [...field.switches.keys()].some(key => !flags.has(key))) return undefined;
  const range = (input: string | true | undefined, fallback: [number, number]): [number, number] | undefined => {
    if (input === undefined || input === true) return fallback;
    const match = /^([1-9])(?:-([1-9]))?$/u.exec(input);
    if (!match) return undefined;
    const first = Number(match[1]), last = Number(match[2] ?? match[1]);
    return first <= last ? [first, last] : undefined;
  };
  const levels = range(field.switches.get('o')?.at(-1), [1, 9]);
  const omit = field.switches.has('n') ? range(field.switches.get('n')?.at(-1), [1, 9]) : undefined;
  if (!levels || field.switches.has('n') && !omit) return undefined;
  const raw = field.switches.get('t')?.at(-1);
  const caption = field.switches.get('c')?.at(-1);
  const entryId=field.switches.get('f')?.at(-1);
  if(entryId!==undefined&&(typeof entryId!=='string'||!/^[a-z]$/iu.test(entryId)||caption||raw))return undefined;
  if (caption && (typeof caption !== 'string' || raw)) return undefined;
  const styles: Array<{name:string; level:number}> = [];
  if (raw) {
    if (typeof raw !== 'string') return undefined;
    const entries = raw.split(/[,;]/u).map(item=>item.trim());
    for (let i=0;i<entries.length;i+=2) {
      if (!entries[i] || !/^[1-9]$/u.test(entries[i+1] ?? '')) return undefined;
      styles.push({name:itemAt(entries, i), level:Number(entries[i+1])});
    }
  }
  return { levels, omit, ...(entryId?{entryId}:{}),
    ...(raw&&!field.switches.has('o')&&!field.switches.has('u')?{styleOnly:true}:{}),hyperlinks: field.switches.has('h'), ...(styles.length ? {styles}:{}), ...(caption ? {caption}:{}) };
}

export function wordContentsLevel(block:{styleId?:string; outlineLevel?:number; runs?:readonly {field?:string}[]},
  styles: readonly {id:string;name?:string}[], options:NonNullable<ReturnType<typeof wordHeadingContentsOptions>>) {
  if (options.caption) {
    const label = options.caption.toLowerCase();
    return block.runs?.some(run=>/^SEQ\s+/iu.test(run.field ?? '') &&
      run.field?.split(/\s+/u)[1]?.replaceAll('"','').toLowerCase() === label) ? 1 : undefined;
  }
  const name = styles.find(style=>style.id===block.styleId)?.name ?? block.styleId;
  const mapped = options.styles?.find(item=>item.name===name)?.level;
  if (mapped) return mapped;
  if(options.styleOnly||options.entryId)return undefined;
  const level = (block.outlineLevel ?? 9)+1;
  return level>=options.levels[0] && level<=options.levels[1] ? level : undefined;

}

// The generated title and optional trailing paragraph share their owner's
// native document-part wrapper. A refresh writes only the inner TOC field.
// Existing fields without a marked wrapper are still readable independently.
export function contentsTag(manual:boolean,page:boolean,tail:boolean) {
  return 'mokrew.contents.'+(manual?'manual':'field')+'.'+(page?(tail?'page-tail':'page'):'inline');
}

export function contentsOwners(body:WordFieldElement) {
  const elements=(p:WordFieldElement|undefined)=>p?.children.filter(isElement)??[];
  const find=(n:WordFieldElement|undefined,k:string)=>elements(n).find(e=>isWord(e,k));
  const value=(n:WordFieldElement|undefined)=>n?wordFieldValue(n,'val'):undefined;
  const output: { control: OoxmlXmlElement; content: OoxmlXmlElement; paragraphs: OoxmlXmlElement[];
    rows: OoxmlXmlElement[]; manual: boolean; page: boolean; tail: boolean; locked: boolean }[]=[];
  for(const control of elements(body)){
    if(!isWord(control,'sdt'))continue;
    const props=find(control,'sdtPr'),content=find(control,'sdtContent');
    if(!content||value(find(find(props,'docPartObj'),'docPartGallery'))!=='Table of Contents')continue;
    const tag=value(find(props,'tag'));
    const match=tag&&/^mokrew\.contents\.(manual|field)\.(inline|page|page-tail)$/u.exec(tag);
    // An imported gallery with no private tag can only own the exact
    // field range. Never infer ownership of a nearby title or page break.
    if(!match&&tag!==undefined)continue;
    const locked=value(find(props,'lock'));
    const manual=match?.[1]==='manual',page=!!match&&match[2]!=='inline',tail=match?.[2]==='page-tail';
    const paragraphs=elements(content);
    if(!paragraphs.every(p=>isWord(p,'p')))continue;
    const rows=paragraphs.slice(page?1:0,tail?-1:undefined);
    if(!rows.length)continue;
    const isBoundary=(p:WordFieldElement|undefined)=>{
      const flag=find(find(p,'pPr'),'pageBreakBefore');
      return !!flag&&!/^(0|off|false)$/iu.test(value(flag)??'');
    };
    const validTitle=!page||isBoundary(paragraphs[0]);
    const validTail=!tail||isBoundary(paragraphs.at(-1))&&elements(paragraphs.at(-1)).every(n=>isWord(n,'pPr'));
    const validManual=!manual||rows.length===3&&rows.every((row,i)=>value(find(find(row,'pPr'),'pStyle'))==='TOC'+(i+1));
    const valid=validTitle&&validTail&&validManual
      && elements(control).filter(n=>isWord(n,'sdtContent')).length===1
      && elements(control).filter(n=>isWord(n,'sdtPr')).length===1
      && !find(props,'dataBinding') && elements(props).filter(n=>isWord(n,'lock')).length<=1;
    output.push({control,content,paragraphs,rows,manual,page,tail,locked:!valid||!!locked&&locked!=='unlocked'});
  }
  return output;
}
