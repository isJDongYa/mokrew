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
import { optionalField } from '@mokrew/contracts/field-values';
import { getOoxmlAttribute, OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';

export type WordFieldElement = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type WordFieldNode = WordFieldElement | { kind: string; value?: string };
type FieldPolicy = { preserveReason?: 'field-deleted' | 'field-invalid-boundary' | 'field-cross-paragraph' | 'field-nested-result' };
export type ComplexField = FieldPolicy & {
  kind: 'complex';
  startParagraph: WordFieldElement;
  endParagraph: WordFieldElement;
  resultParts?: (WordFieldElement | string)[];
  boundaryParagraphs:WordFieldElement[];
  suppressed?:{target:Set<WordFieldElement>; node:WordFieldElement}[];
  begin: WordFieldElement;
  end: WordFieldElement;
  separate?: WordFieldElement;
  instructionParts: Array<WordFieldElement | ComplexField>;
  resultTexts: WordFieldElement[];
  boundaries: WordFieldElement[];
  hiddenByParent: boolean;
};
export type SimpleField = FieldPolicy & { kind: 'simple'; field: WordFieldElement; resultTexts: WordFieldElement[] };
type Pending = Omit<ComplexField,'end'|'endParagraph'>;
type Issue = {reason:string; ordinal?:number; command?:'INDEX'};
type Scan = {
  fields:(SimpleField | ComplexField)[];
  hiddenText:Set<WordFieldElement>;
  ordinals:Map<WordFieldElement,number>;
  starts:Map<WordFieldElement,number>;
  completion:Map<WordFieldElement,number>;
  issues:Issue[];
};
type Sequence = { stack:Pending[]; scans:WeakMap<WordFieldElement,Scan> };
// Avoid retaining a set and three maps for every ordinary paragraph in a large story.
const emptyScan:Scan={fields:[],issues:[],hiddenText:new Set<WordFieldElement>(),ordinals:new Map<WordFieldElement, number>(),starts:new Map<WordFieldElement, number>(),completion:new Map<WordFieldElement, number>()};

function unclosed(scan:Scan,field:Pending) {
  const index=field.instructionParts.every(p=>p.kind!=='complex')
    && /^\s*INDEX(?:\s|$)/iu.test(field.instructionParts.map(wordFieldText).join(''));
  scan.issues.push({reason:'unclosed-begin',...optionalField('ordinal', scan.ordinals.get(field.begin)),...(index?{command:'INDEX' as const}:{})});
  // An unfinished instruction must not hide all the following body text.
  for(const {target,node} of field.suppressed??[])target.delete(node);
}

// A paired complex field can span sibling paragraphs, but never joins
// independent stories or two table cells. Local writer ordinals are left
// intact. Spanning fields are appended to their start paragraph for reading.
export function prepareWordFieldScans(nodes:WordFieldNode[], scans:WeakMap<WordFieldElement,Scan>) {
  const flow:Sequence = {stack:[],scans};
  function finish() {
    for (const field of flow.stack) {
      const scan = scans.get(field.startParagraph);
      if (scan) unclosed(scan, field);
    }
    flow.stack.length=0;
  }
  for (const node of nodes) {
    if (!isWordFieldElement(node)) continue;
    const name=node.name.localName;
    if (name==='p' && (node.name.namespaceUri===OOXML_NAMESPACE.wordprocessingml ||
        node.name.namespaceUri===OOXML_NAMESPACE.strictWordprocessingml)) {
      if (!scans.has(node)) {
        const scanned=scanWordParagraphFields(node,undefined,flow);
        scans.set(node,scanned.fields.length || scanned.issues.length || scanned.ordinals.size || scanned.hiddenText.size
          ? scanned : emptyScan);
      }
    } else if (!/^(?:bookmark|commentRange|perm)(?:Start|End)$/u.test(name)) finish();
  }
  finish();
}

export function wordFieldValue(element: WordFieldElement, name: string): string | undefined {
  return getOoxmlAttribute(element, element.name.namespaceUri, name);
}

export function wordFieldText(node: WordFieldNode): string {
  if (node.kind === 'element' && 'children' in node) return node.children.map(wordFieldText).join('');
  return (node.kind === 'text' || node.kind === 'cdata') && 'value' in node ? node.value ?? '' : '';
}

export function wordCachedFieldText(node: WordFieldNode): string {
  if (!isWordFieldElement(node)) return '';
  switch (node.name.localName) {
    case 't':
    case 'delText': return wordFieldText(node);
    case 'br':
    case 'cr': return '\n';
    case 'tab': return '\t';
    default: return node.children.map(wordCachedFieldText).join('');
  }
}

function isWordFieldElement(node: WordFieldNode): node is WordFieldElement {
  return node.kind === 'element' && 'name' in node;
}

export function scanWordParagraphFields(paragraph: WordFieldElement, includeElement?: (element: WordFieldElement) => boolean, flow?:Sequence):Scan {
  const namespace = paragraph.name.namespaceUri;
  const simple: SimpleField[] = [];
  const complex: ComplexField[] = [];
  const hiddenText = new Set<WordFieldElement>();
  const ordinals = new Map<WordFieldElement, number>();
  const starts = new Map<WordFieldElement, number>();
  const completion = new Map<WordFieldElement, number>();
  const issues: Issue[] = [];
  const stack:Pending[] = flow?.stack ?? [];
  for (const field of stack) {
    if (field.separate) (field.resultParts ??= [...field.resultTexts]).push('\n');
  }
  let boundaryIndex = 0;
  const visit = (children: WordFieldNode[], simpleParent?: SimpleField, deleted = false) => {
    for (const node of children) {
      if (!isWordFieldElement(node)) continue;
      const word = node.name.namespaceUri === namespace || node.name.namespaceUri === OOXML_NAMESPACE.wordprocessingml
        || node.name.namespaceUri === OOXML_NAMESPACE.strictWordprocessingml;
      // In particular, a pPr/tabs/tab stop is not a tab character in the cached result.
      if (word && ['p','pPr','rPr'].includes(node.name.localName)) continue;
      if (includeElement && !includeElement(node)) {
        if (!word) visit(node.children, simpleParent, deleted);
        continue;
      }
      const kind = word ? node.name.localName : '';
      const current = stack.at(-1);
      if (kind === 'fldSimple') {
        if (!wordFieldValue(node, 'instr')?.trim()) { issues.push({reason:'missing-instruction'}); continue }
        const item: SimpleField = { kind: 'simple', field: node, resultTexts: [], ...(deleted?{preserveReason:'field-deleted'}:{}) };
        if (simpleParent) simpleParent.preserveReason ??= 'field-nested-result';
        if (current?.separate) {
          current.preserveReason ??= 'field-nested-result';
          (current.resultParts ??= [...current.resultTexts]).push(node);
        }
        starts.set(node, starts.size);
        simple.push(item);
        visit(node.children, item, deleted);
        completion.set(node, completion.size);
      } else if (kind === 'fldChar' && !simpleParent) {
        const marker = wordFieldValue(node, 'fldCharType');
        ordinals.set(node, boundaryIndex++);
        if (marker === 'begin') {
          starts.set(node, starts.size);
          if (current?.separate) current.preserveReason ??= 'field-nested-result';
          stack.push({ kind: 'complex', startParagraph:paragraph, begin: node, instructionParts: [], resultTexts: [], boundaries: [node], boundaryParagraphs:[paragraph],
            ...(deleted ? {preserveReason:'field-deleted'}:{}),
            hiddenByParent: stack.some(field => !field.separate) });
        } else if (marker === 'separate' && current) {
          if (current.separate) {
            current.preserveReason='field-invalid-boundary';
            issues.push({reason:'duplicate-separate',...optionalField('ordinal', ordinals.get(node))});
          } else current.separate = node;
          if (deleted) current.preserveReason ??= 'field-deleted';
          current.boundaries.push(node);
          current.boundaryParagraphs.push(paragraph);
          if (flow && current.startParagraph !== paragraph) {
            const ordinal = ordinals.get(node);
            if (ordinal !== undefined) flow.scans.get(current.startParagraph)?.ordinals.set(node, ordinal);
          }
        } else if (marker === 'end' && current) {
          stack.pop();
          if (!current.instructionParts.some(part => part.kind === 'complex' || wordFieldText(part).trim())) {
            issues.push({reason:'missing-instruction',...optionalField('ordinal', ordinals.get(node))});
            continue;
          }
          const finished: ComplexField = { ...current, endParagraph:paragraph, end: node,
            boundaries: [...current.boundaries, node], boundaryParagraphs:[...current.boundaryParagraphs,paragraph] };
          if (deleted) finished.preserveReason ??= 'field-deleted';
          const parent = stack.at(-1);
          if (parent && !parent.separate) parent.instructionParts.push(finished);
          else if (parent) {
            const cache=parent.resultParts ??= [...parent.resultTexts];
            for (const item of finished.resultParts ?? finished.resultTexts) cache.push(item);
          }
          const first = flow && current.startParagraph!==paragraph && flow.scans.get(current.startParagraph);
          if (first) {
            finished.preserveReason ??= 'field-cross-paragraph';
            first.fields.push(finished);
            first.completion.set(finished.begin,first.completion.size);
            const ordinal = ordinals.get(node);
            if (ordinal !== undefined) first.ordinals.set(node, ordinal);
          } else {
            complex.push(finished);
            completion.set(finished.begin, completion.size);
          }
        } else issues.push({reason:'unmatched-'+(marker==='separate'||marker==='end'?marker:'marker'),...optionalField('ordinal', ordinals.get(node))});
      } else if ((kind === 'instrText' || kind === 'delInstrText') && current && !current.separate && !simpleParent) {
        if (deleted || kind==='delInstrText') current.preserveReason ??= 'field-deleted';
        current.instructionParts.push(node);
      } else if (kind === 't' || kind === 'delText' || kind === 'cr' || kind === 'tab'
        || kind === 'br' && !['page', 'column'].includes(wordFieldValue(node, 'type') ?? '')) {
        if (simpleParent) simpleParent.resultTexts.push(node);
        else if (current?.separate) {
          current.resultTexts.push(node);
          current.resultParts?.push(node);
          if (deleted || kind==='delText') current.preserveReason ??= 'field-deleted';
        }
        const owner=stack.findLast(field=>!field.separate);
        if (owner) {
          hiddenText.add(node);
          (owner.suppressed??=[]).push({target:hiddenText,node});
        }
      } else visit(node.children, simpleParent, deleted || kind==='del' || kind==='moveFrom');
    }
  };
  visit(paragraph.children);
  const scan={ fields: [...simple, ...complex], hiddenText, ordinals, starts, completion, issues };
  if (!flow) for(const field of stack)unclosed(scan,field);
  return scan;
}
