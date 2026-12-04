import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { parseOoxmlXml, serializeOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';

type Entries = ReadonlyMap<string, Uint8Array>;
type Region = { start: number; end: number; key: string };
type Element = { name: { namespaceUri: string; localName: string } };
const branchNames = new Set(['AlternateContent', 'Choice', 'Fallback']);

function branchRegions(source: string, path: string): Region[] {
  const locations = new WeakMap<Element, { start: number; end: number }>();
  const document = parseOoxmlXml(source, path, { locations });
  const regions: Region[] = [];
  visitOoxmlElements(document, (node: Element) => {
    if (node.name.namespaceUri !== OOXML_NAMESPACE.markupCompatibility || !branchNames.has(node.name.localName)) return;
    regions.push({ ...locations.get(node)!, key: serializeOoxmlXml({ kind: 'document', children: [node] }) });
  });
  return regions;
}

export function retainPptxCompatibilityBranches(source: Entries, working: Map<string, Uint8Array>): void {
  for (const [part, original] of source) {
    const next = working.get(part);
    if (!next || !part.toLowerCase().endsWith('.xml') || Buffer.compare(original, next) === 0) continue;
    const authored = readArchiveText(source, part);
    if (!authored.includes(OOXML_NAMESPACE.markupCompatibility) || !authored.includes('AlternateContent')) continue;
    const output = readArchiveText(working, part);
    if (!output.includes('AlternateContent')) continue;
    const originals = new Map<string, string[]>();
    for (const { key, start, end } of branchRegions(authored, part)) {
      const candidates = originals.get(key) ?? [];
      candidates.push(authored.slice(start, end));
      originals.set(key, candidates);
    }
    let offset = 0;
    const occurrences = new Map<string, number>();
    const chunks: string[] = [];
    for (const { key, start, end } of branchRegions(output, part)) {
      const occurrence = occurrences.get(key) ?? 0;
      occurrences.set(key, occurrence + 1);
      const raw = originals.get(key)?.[occurrence];
      // Parent regions precede nested regions. An intact parent carries its original children.
      if (raw === undefined || start < offset || raw === output.slice(start, end)) continue;
      chunks.push(output.slice(offset, start), raw);
      offset = end;
    }
    if (chunks.length) writeArchiveText(working, part, chunks.join('') + output.slice(offset));
  }
}
