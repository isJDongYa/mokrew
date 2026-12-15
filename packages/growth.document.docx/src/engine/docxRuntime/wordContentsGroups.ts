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
      styles.push({name:entries[i]!, level:Number(entries[i+1])});
    }
  }
  return { levels, omit, ...(entryId?{entryId}:{}),
    ...(raw&&!field.switches.has('o')&&!field.switches.has('u')?{styleOnly:true}:{}),hyperlinks: field.switches.has('h'), ...(styles.length ? {styles}:{}), ...(caption ? {caption}:{}) };
}

export function wordContentsLevel(block:{styleId?:string; outlineLevel?:number; runs?:Array<{field?:string}>},
  styles: Array<{id:string;name?:string}>, options:NonNullable<ReturnType<typeof wordHeadingContentsOptions>>) {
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
