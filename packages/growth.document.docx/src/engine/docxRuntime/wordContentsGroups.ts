import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';
import { wordFieldText, wordFieldValue, type WordFieldElement } from './wordFieldNodes.js';
import { parseWordFieldInstruction } from './wordFieldSyntax.js';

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
  function scanContainer(parent: WordFieldElement): void {
    const pending: PendingField[] = [];
    for (const paragraph of parent.children) {
      if (!isElement(paragraph)) continue;
      if (active && !active.has(paragraph) || !isWord(paragraph, 'p')) {
        pending.length = 0;
        if (wordNamespaces.has(paragraph.name.namespaceUri)
          && ['sdt', 'sdtContent', 'tbl', 'tr', 'tc', 'customXml'].includes(paragraph.name.localName)) {
          scanContainer(paragraph);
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
              const locked = /^(?:1|true|on)$/iu.test(wordFieldValue(current.begin, 'fldLock') ?? '');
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
  const field = parseWordFieldInstruction(instruction, ['o'], ['n']);
  const flags = new Set(['o', 'h', 'u', 'z', 'n']);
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
  return { levels, omit, hyperlinks: field.switches.has('h') };
}
