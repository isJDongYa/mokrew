import { ooxmlContentTypeForPart, type parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';

const styleNamespace = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';
const relationPrefix = 'http://schemas.microsoft.com/office/2012/relationships/';
const artNamespaces = new Set(['http://schemas.openxmlformats.org/drawingml/2006/main', 'http://purl.oclc.org/ooxml/drawingml/main']);
const typeByRelation = { chartStyle: 'application/vnd.ms-office.chartstyle+xml', chartColorStyle: 'application/vnd.ms-office.chartcolorstyle+xml' } as const;
type Element = { kind: 'element'; name: { namespaceUri: string; localName: string }; children: { kind: string }[] };
type Relationship = { type: string; targetMode: string; resolvedTarget?: string };
type Package = ReturnType<typeof parseOoxmlPackageModel>;

function root(entries: Map<string, Uint8Array>, part: string): Element | undefined {
  if (!entries.has(part)) return;
  try { return parseOoxmlXml(readArchiveText(entries, part), part).children.find((node: { kind: string }) => node.kind === 'element') as Element | undefined }
  catch { return undefined }
}
function attr(element: Element | undefined, name: string): string | undefined { return getOoxmlAttribute(element, '', name) }
function unsigned(value: string | undefined): number | undefined {
  if (value !== undefined && /^\d+$/u.test(value) && Number(value) <= 0xffffffff) return Number(value);
}
function direct(element: Element, namespace?: string, name?: string): Element[] {
  return childOoxmlElements(element, namespace, name) as Element[];
}

export function readXlsxChartStyles(entries: Map<string, Uint8Array>, model: Package, path: string) {
  const relationships: Relationship[] = model.relationshipSets.find(({ sourcePart }: { sourcePart: string }) => sourcePart === path)?.relationships ?? [];
  function resolve(kind: keyof typeof typeByRelation, tag: string) {
    const matches = relationships.filter(rel => rel.type === relationPrefix + kind && rel.targetMode === 'Internal' && rel.resolvedTarget);
    if (matches.length !== 1) return;
    const part = matches[0]!.resolvedTarget!;
    if (ooxmlContentTypeForPart(model.contentTypes, part) !== typeByRelation[kind]) return;
    const content = root(entries, part);
    if (content?.name.namespaceUri === styleNamespace && content.name.localName === tag) return { part, content };
  }
  const style = resolve('chartStyle', 'chartStyle'), colors = resolve('chartColorStyle', 'colorStyle');
  if (!style && !colors) return;
  const chartStyle = style && { part: style.part, id: unsigned(attr(style.content, 'id')), components: direct(style.content, styleNamespace).map(item => {
    const ref = (name: string) => firstOoxmlElement(item, styleNamespace, name) as Element | undefined;
    return { name: item.name.localName, fillIndex: unsigned(attr(ref('fillRef'), 'idx')), lineIndex: unsigned(attr(ref('lnRef'), 'idx')),
      fontIndex: attr(ref('fontRef'), 'idx') };
  }) };
  const baseColors = colors ? direct(colors.content).filter(color => artNamespaces.has(color.name.namespaceUri)).map(color => ({
    kind: color.name.localName, value: attr(color, 'val'),
  })) : [];
  const colorStyle = colors && { part: colors.part, id: unsigned(attr(colors.content, 'id')), method: attr(colors.content, 'meth'),
    colors: baseColors, variations: direct(colors.content, styleNamespace, 'variation').map(item => direct(item)
      .map(value => ({ kind: value.name.localName, value: attr(value, 'val') }))) };
  return { chartStyle, colorStyle };
}
