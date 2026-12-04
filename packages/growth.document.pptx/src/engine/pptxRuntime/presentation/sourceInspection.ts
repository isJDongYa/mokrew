import { decodeOoxmlXmlSource, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

type Name = { namespaceUri: string; localName: string; qualifiedName: string };
type Attribute = { name: Name; value: string };
type Element = { kind: 'element'; name: Name; attributes: Attribute[]; children: Child[] };
type Child = Element | { kind: string };
type Span = { start: number; end: number };
type AttributeSpan = { start: number; valueStart: number; valueEnd: number };
type Value = string | number | boolean | undefined;
type Result = { key: string; detail: Record<string, Value> };

const expanded = ({ namespaceUri, localName }: Name) => namespaceUri ? '{' + namespaceUri + '}' + localName : localName;
const previewLimit = 768;

function coordinate(lines: readonly number[], start: number) {
  let low = 0, high = lines.length;
  while (low + 1 < high) {
    const middle = low + Math.floor((high - low) / 2);
    if (lines[middle]! <= start) low = middle;
    else high = middle;
  }
  return { line: low + 1, column: start - lines[low]! + 1 };
}

function* records(nodes: Child[], source: string, locations: WeakMap<Element, Span>,
  attributes: WeakMap<Attribute, AttributeSpan>, section: 'source-elements' | 'source-attributes',
  part: string, path = '', parent?: string): Generator<Result> {
  const occurrences = new Map<string, number>();
  for (const child of nodes) {
    if (child.kind !== 'element') continue;
    const element = child as Element;
    const name = expanded(element.name);
    const number = (occurrences.get(name) ?? 0) + 1;
    occurrences.set(name, number);
    const ownerPath = path + '/' + name + '[' + number + ']';
    if (section === 'source-elements') {
      const { start, end } = locations.get(element)!;
      yield { key: element.name.qualifiedName, detail: { name, parent, path: ownerPath, part, position: start,
        end, length: end - start } };
    } else {
      for (const attribute of element.attributes) {
        const range = attributes.get(attribute);
        if (!range) throw new Error('Cannot locate presentation XML attribute ' + attribute.name.qualifiedName);
        const { start, valueStart, valueEnd } = range;
        const limit = Math.min(valueEnd, valueStart + previewLimit);
        const cut = limit < valueEnd && /[\uDC00-\uDFFF]/u.test(source.charAt(limit)) ? limit - 1 : limit;
        yield { key: '@' + attribute.name.qualifiedName, detail: { name: expanded(attribute.name), parent: name,
          path: ownerPath, part, position: start, end: valueEnd + 1, length: valueEnd - valueStart,
          quote: source.charAt(valueStart - 1), raw: source.slice(valueStart, cut), truncated: cut < valueEnd || undefined,
          value: attribute.value.slice(0, previewLimit) } };
      }
    }
    yield* records(element.children, source, locations, attributes, section, part, ownerPath, name);
  }
}

export function inspectPresentationXmlSource(bytes: Uint8Array, part: string, section: 'source-elements' | 'source-attributes',
  query: string, offset: number, pageSize: number, signal?: AbortSignal) {
  const source = decodeOoxmlXmlSource(bytes);
  const locations = new WeakMap<Element, Span>();
  const attributes = new WeakMap<Attribute, AttributeSpan>();
  const parsed = parseOoxmlXml(source, part, section === 'source-elements' ? { locations } : { attributeLocations: attributes }) as { children: Child[] };
  const lines = [0];
  for (const match of source.matchAll(/\r\n|[\r\n]/gu)) lines.push(match.index + match[0].length);
  const terms = query.split(/\s+/u).filter(Boolean).map(value => {
    const exact = /^(name|path|parent)=(.+)$/u.exec(value);
    return exact ? { field: exact[1], value: exact[2]! } : { value: value.toLowerCase() };
  });
  const rows: Result[] = [];
  let total = 0;
  for (const row of records(parsed.children, source, locations, attributes, section, part)) {
    signal?.throwIfAborted();
    if (terms.length) {
      const fields = [row.key, ...Object.values(row.detail)].map(value => String(value ?? '').toLowerCase());
      if (!terms.every(term => term.field ? row.detail[term.field] === term.value
        : fields.some(value => value.includes(term.value)))) continue;
    }
    if (total >= offset && rows.length < pageSize) {
      rows.push({ ...row, detail: { ...row.detail, ...coordinate(lines, row.detail.position as number) } });
    }
    total++;
  }
  return { rows, total };
}
