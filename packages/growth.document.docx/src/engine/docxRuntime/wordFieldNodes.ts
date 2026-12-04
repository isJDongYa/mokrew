import { getOoxmlAttribute, OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';

export interface WordFieldElement {
  kind: 'element';
  name: { namespaceUri: string; localName: string };
  children: WordFieldNode[];
}
type WordFieldNode = WordFieldElement | { kind: string; value?: string };
type ComplexField = {
  kind: 'complex';
  begin: WordFieldElement;
  end: WordFieldElement;
  separate?: WordFieldElement;
  instructionParts: Array<WordFieldElement | ComplexField>;
  resultTexts: WordFieldElement[];
  boundaries: WordFieldElement[];
  hiddenByParent: boolean;
};
type SimpleField = { kind: 'simple'; field: WordFieldElement; resultTexts: WordFieldElement[] };
export type WordFieldNodes = ComplexField | SimpleField;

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

export function scanWordParagraphFields(paragraph: WordFieldElement, includeElement?: (element: WordFieldElement) => boolean) {
  const namespace = paragraph.name.namespaceUri;
  const simple: SimpleField[] = [];
  const complex: ComplexField[] = [];
  const hiddenText = new Set<WordFieldElement>();
  const ordinals = new Map<WordFieldElement, number>();
  const starts = new Map<WordFieldElement, number>();
  const completion = new Map<WordFieldElement, number>();
  const stack: Array<Omit<ComplexField, 'end'>> = [];
  let boundaryIndex = 0;
  const visit = (children: WordFieldNode[], simpleParent?: SimpleField) => {
    for (const node of children) {
      if (!isWordFieldElement(node)) continue;
      const word = node.name.namespaceUri === namespace || node.name.namespaceUri === OOXML_NAMESPACE.wordprocessingml
        || node.name.namespaceUri === OOXML_NAMESPACE.strictWordprocessingml;
      if (word && node.name.localName === 'p') continue;
      if (includeElement && !includeElement(node)) {
        if (!word) visit(node.children, simpleParent);
        continue;
      }
      const kind = word ? node.name.localName : '';
      const current = stack.at(-1);
      if (kind === 'fldSimple') {
        if (!wordFieldValue(node, 'instr')?.trim()) continue;
        const item: SimpleField = { kind: 'simple', field: node, resultTexts: [] };
        starts.set(node, starts.size);
        simple.push(item);
        visit(node.children, item);
        completion.set(node, completion.size);
      } else if (kind === 'fldChar' && !simpleParent) {
        const marker = wordFieldValue(node, 'fldCharType');
        ordinals.set(node, boundaryIndex++);
        if (marker === 'begin') {
          starts.set(node, starts.size);
          stack.push({ kind: 'complex', begin: node, instructionParts: [], resultTexts: [], boundaries: [node],
            hiddenByParent: stack.some(field => !field.separate) });
        } else if (marker === 'separate' && current) {
          current.separate = node;
          current.boundaries.push(node);
        } else if (marker === 'end' && current) {
          stack.pop();
          if (!current.instructionParts.some(part => part.kind === 'complex' || wordFieldText(part).trim())) continue;
          const finished: ComplexField = { ...current, end: node, boundaries: [...current.boundaries, node] };
          const parent = stack.at(-1);
          if (parent && !parent.separate) parent.instructionParts.push(finished);
          complex.push(finished);
          completion.set(finished.begin, completion.size);
        }
      } else if ((kind === 'instrText' || kind === 'delInstrText') && current && !current.separate && !simpleParent) {
        current.instructionParts.push(node);
      } else if (kind === 't' || kind === 'delText' || kind === 'cr' || kind === 'tab'
        || kind === 'br' && !['page', 'column'].includes(wordFieldValue(node, 'type') ?? '')) {
        if (simpleParent) simpleParent.resultTexts.push(node);
        else if (current?.separate) current.resultTexts.push(node);
        if (stack.some(field => !field.separate)) hiddenText.add(node);
      } else visit(node.children, simpleParent);
    }
  };
  visit(paragraph.children);
  return { fields: [...simple, ...complex], hiddenText, ordinals, starts, completion };
}
