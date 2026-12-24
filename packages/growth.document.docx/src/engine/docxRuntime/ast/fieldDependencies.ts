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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { evaluateWordFormula, type WordFormulaSyntax,type FormulaDetails,type FormulaCell } from '@mokrew/docx-shared/table-formula';
import { wordBibliographicSourceTags } from '../wordBibliographyFields.js';
import { parseWordFieldInstruction } from '@mokrew/docx-shared/field-syntax';

type Field = {
  id: string; instruction?: string; result?: string; locked?: boolean; dirty?: boolean; preserveReason?:FieldProblem;
  sourcePartPath?: string; paragraphId?: string; instructionSegments?: readonly (string | { fieldId:string })[];
};
type Block = {
  id?: string; text?: string; runs?: readonly { text?: string; fieldId?: string }[];
  rows?: readonly { cells?: readonly { blocks: readonly Block[] }[] }[];
};
import { bookmarkContains, type Bookmark as Mark } from './bookmarkRange.js';
type Projection = { blocks: readonly Block[]; fields?: readonly Field[]; bookmarks?: readonly Mark[];
  bibliography?: { sources: readonly {tag:string}[]; ambiguousTags: readonly string[] } };
type Dependency = { type:string; key:string };
export type FieldProblem = 'field-deleted' | 'field-invalid-boundary' | 'field-cross-paragraph' | 'field-nested-result'
  | 'field-index-source' | 'field-index-layout'
  | 'field-bibliography-source-missing' | 'field-bibliography-source-ambiguous'
  | 'field-cycle' | 'field-dependency-blocked' | 'field-bookmark-missing' | 'field-input-required'
  | 'field-format-unsupported' | 'field-formula-division-by-zero' | 'field-formula-invalid-reference' | 'field-formula-error';
type Node = { sources:Dependency[]; inputs:string[]; consumers:string[]; dirty:boolean; problem?:FieldProblem;
  tableFormula?:{summary:FormulaDetails;cells:FormulaCell[]};
  expression?:WordFormulaSyntax; resultMismatch?: boolean };
type Plan = { nodes: Map<string, Node>; order: string[] };
const plans = new WeakMap<Projection,Plan>();

function *paragraphs(blocks: readonly Block[]): Generator<Block, void, void> {
  for (const block of blocks) {
    if (block.runs && block.id) yield block;
    for (const row of block.rows ?? []) for (const cell of row.cells ?? []) yield* paragraphs(cell.blocks);
  }
}

// Bookmark offsets refer to the pre-edit text. Replacing a result must not
// shift the following text or count the same multi-run field more than once.
export function bookmarkFragments(block:Block, start=0, end=block.text?.length ?? 0) {
  const fragments: {text:string; fieldId?:string; whole:boolean}[] = [];
  let offset=0;
  for (const run of block.runs ?? []) {
    const text=run.text ?? '', next=offset+text.length;
    if (next>start && offset<end && text.length) {
      const part=text.slice(Math.max(0,start-offset),end-offset);
      const prior=fragments.at(-1);
      if (prior && run.fieldId && prior.fieldId===run.fieldId) {
        prior.text+=part;
        prior.whole &&= next<=end;
      } else fragments.push({text:part,...optionalField('fieldId', run.fieldId),whole:offset>=start && next<=end});
    }
    offset=next;
  }
  if (offset!==block.text?.length) return [{text:block.text?.slice(start,end) ?? '',whole:false,fieldId:undefined}];
  return fragments;
}

export function fieldDependencies(word: Projection): Plan {
  const cached=plans.get(word);
  if (cached) return cached;
  const fields=word.fields ?? [];
  const nodes=new Map<string,Node>();
  for (const field of fields) nodes.set(field.id,{sources:[],inputs:[],consumers:[],dirty:!!field.dirty});
  const marks=new Map((word.bookmarks ?? []).filter(b=>b.shadowedBy===undefined).map(b=>[b.name.toLowerCase(),b]));
  const blocks=[...paragraphs(word.blocks)];
  const positions=new Map(blocks.map((p,i)=>[p.id,i]));
  const references=new Map<string,string[]>();
  const bookmarkValues=new Map<string,string>();
  const assignments=new Map<string,string>();
  const previousSequence=new Map<string,string>();
  const sourceTags=new Set(word.bibliography?.sources.map(s=>s.tag));
  const ambiguousTags=new Set(word.bibliography?.ambiguousTags);
  function inputs(mark:Mark) {
    const known=references.get(mark.name);
    if (known) return known;
    const first=positions.get(mark.startParagraphId), last=positions.get(mark.endParagraphId ?? '');
    const ids=new Set<string>();
    if (first!==undefined && last!==undefined) for (let n=first;n<=last;n++) {
      if (!bookmarkContains(word.blocks,mark,itemAt(blocks, n).id)) continue;
      for (const f of bookmarkFragments(itemAt(blocks, n),n===first?mark.startOffset:0,n===last?mark.endOffset:undefined)) {
        if (f.fieldId) ids.add(f.fieldId);
      }
    }
    const result=[...ids];
    references.set(mark.name,result);
    return result;
  }
  for (const field of fields) {
    const node=nodes.get(field.id);
    if (!node) continue;
    if (field.preserveReason) { node.problem=field.preserveReason; continue }
    const deps=new Set<string>();
    for (const part of field.instructionSegments ?? []) if(typeof part!=='string')deps.add(part.fieldId);
    const code=parseWordFieldInstruction(field.instruction ?? '');
    const op=code?.command ?? '', name=code?.args[0]?.toLowerCase() ?? '';
    const source=(type:string,key:string)=>node.sources.push({type,key});
    const key=field.sourcePartPath+'#'+name;
    // A forward REF can pull a later SEQ ahead of its predecessors. Preserve
    // document order within each story and counter, even for locked results.
    if (op==='SEQ' && name) {
      const previous=previousSequence.get(key);
      previousSequence.set(key,field.id);
      if (previous) {
        node.inputs.push(previous);
        nodes.get(previous)?.consumers.push(field.id);
      }
    }
    if (field.locked) continue;
    if (['AUTONUM','AUTONUMLGL','AUTONUMOUT','BIDIOUTLINE'].includes(op)) source('numbering',op);
    if (op==='CITATION' || op==='BIBLIOGRAPHY') {
      const tags=wordBibliographicSourceTags(field.instruction ?? '');
      if (tags) {
        for (const tag of tags.length ? tags : sourceTags) source('bibliography',tag);
        if (tags.some(tag=>ambiguousTags.has(tag)) || !tags.length && ambiguousTags.size)
          node.problem='field-bibliography-source-ambiguous';
        else if (tags.some(tag=>!sourceTags.has(tag)) || !tags.length && !sourceTags.size)
          node.problem='field-bibliography-source-missing';
      }
    }
    // Refresh is non-interactive. A blank prompt has no confirmed value
    // and cannot be used to clear the caches of dependent references.
    if ((op==='ASK'||op==='FILLIN') && !field.result) node.problem='field-input-required';
    if (op==='REF' || op==='PAGEREF' || op==='NOTEREF' || op==='GOTOBUTTON') {
      const setter=op==='REF' && assignments.get(key);
      if (setter) deps.add(setter);
      else if (name && !deps.size) {
        source('bookmark',name);
        const mark=marks.get(name);
        if (!mark) node.problem='field-bookmark-missing';
        else if (op==='REF' && code && !['n','r','w','p'].some(s=>code.switches.has(s))) {
          for (const id of inputs(mark)) deps.add(id);
          // A plain REF may have a cached result but no explicit w:dirty
          // flag after its bookmark changed. Compare exactly the text the
          // evaluator would use, without evaluating or mutating the field.
          if (!deps.size && code.args.length===1 && [...code.switches.keys()].every(key=>key==='h')) {
            const start=positions.get(mark.startParagraphId), end=positions.get(mark.endParagraphId ?? '');
            if (start!==undefined && end!==undefined && start<=end && mark.endOffset!==undefined) {
              let value=bookmarkValues.get(name);
              if (value===undefined) {
                value=blocks.slice(start,end+1).filter(block=>bookmarkContains(word.blocks,mark,block.id))
                  .map(block=>bookmarkFragments(block,block.id===mark.startParagraphId?mark.startOffset:0,
                    block.id===mark.endParagraphId?mark.endOffset:undefined)
                  .map(part=>part.text).join('')).join('\n');
                bookmarkValues.set(name,value);
              }
              if (field.result!==value) node.resultMismatch=true;
            }
          }
        }
      }
    }
    if (field.paragraphId && field.instruction?.trimStart().startsWith('=')) {
      const formula=evaluateWordFormula(word.blocks,field.paragraphId,field.instruction,{syntax:true});
      if (formula.syntax) node.expression=formula.syntax;
      if(formula.details?.target && formula.cells)
        node.tableFormula={summary:formula.details,cells:formula.cells};
      for (const id of formula.paragraphs) {
        source('paragraph',id);
        const i=positions.get(id);
        if (i!==undefined) for (const run of itemAt(blocks, i).runs ?? []) if (run.fieldId) deps.add(run.fieldId);
      }
      for (const name of formula.bookmarks) {
        const setter=assignments.get(field.sourcePartPath+'#'+name);
        if (setter) deps.add(setter);
        else {
          source('bookmark',name);
          const mark=marks.get(name);
          if (mark) for (const id of inputs(mark)) deps.add(id);
        }
      }
      if(formula.unsupportedFormat && !formula.bookmarks.size && !deps.size)node.problem='field-format-unsupported';
      const expected=formula.error??formula.details?.result;
      if (!formula.bookmarks.size && expected!==undefined && field.result!==expected) node.resultMismatch=true;
    }
    if (op==='SET'||op==='ASK') assignments.set(key,field.id);
    if (['PAGE','NUMPAGES','SECTION','SECTIONPAGES','PAGEREF','NOTEREF','TOC'].includes(op)) source('pagination',field.paragraphId ?? '');
    if (['TOC','STYLEREF'].includes(op)) source('headings',name);
    if (['LISTNUM','SEQ','AUTONUM'].includes(op) || op==='REF' && code && ['n','r','w'].some(s=>code.switches.has(s))) source('numbering',name);
    if (['DOCPROPERTY','DOCVARIABLE','INFO','DATE','TIME','TITLE','AUTHOR','SUBJECT','FILENAME','SAVEDATE','CREATEDATE',
      'KEYWORDS','COMMENTS','REVNUM','LASTSAVEDBY','PRINTDATE','EDITTIME'].includes(op)) source('property',name || op);
    if (['MERGEFIELD','NEXT','NEXTIF','MERGEREC','MERGESEQ','SKIPIF','ADDRESSBLOCK','GREETINGLINE'].includes(op)) source('mailMerge',name);
    for (const id of deps) {
      const upstream=nodes.get(id);
      if (!upstream) continue;
      node.inputs.push(id);
      upstream.consumers.push(field.id);
    }
  }

  // Traverse iteratively so a long chain of forward references cannot
  // exhaust the JS call stack. Only members of the back edge form a cycle.
  const order:string[]=[];
  const active=new Map<string,number>(), done=new Set<string>();
  for (const start of nodes.keys()) {
    if (done.has(start)) continue;
    const stack=[{id:start,index:0}];
    while (stack.length) {
      const frame=itemAt(stack, stack.length - 1);
      const node=nodes.get(frame.id);
      if (!node) { stack.pop(); continue }
      active.set(frame.id,stack.length-1);
      const next=node.inputs[frame.index++];
      if (next!==undefined) {
        const cycle=active.get(next);
        if (cycle!==undefined) {
          for (const member of stack.slice(cycle)) {
            const target = nodes.get(member.id);
            if (target) target.problem='field-cycle';
          }
        } else if (!done.has(next)) stack.push({id:next,index:0});
        continue;
      }
      if (!node.problem && node.inputs.some(id=>nodes.get(id)?.problem))node.problem='field-dependency-blocked';
      node.dirty ||= node.inputs.some(id=>{
        const upstream=nodes.get(id);
        return upstream?.dirty || upstream?.resultMismatch;
      });
      active.delete(frame.id);
      stack.pop();
      done.add(frame.id);
      order.push(frame.id);
    }
  }
  const plan={nodes,order};
  if (Object.isFrozen(word)) plans.set(word,plan);
  return plan;
}
