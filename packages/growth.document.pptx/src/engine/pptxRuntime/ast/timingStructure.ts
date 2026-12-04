import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxTimingChildTypes } from './timingSchema.js';

type XmlName = { qualifiedName: string; namespaceUri: string; localName: string };
type XmlElement = { kind: 'element'; name: XmlName; attributes: { name: XmlName; value: string }[]; children: XmlNode[] };
type XmlNode = XmlElement | { kind: string; value?: string };
type TimingNode = {
  kind: string;
  name: XmlName;
  parentType?: string;
  partPath: string;
  path: string;
  attributes: readonly { name: XmlName; value: string }[];
  text?: string;
  children: readonly TimingNode[];
};
type TimingRequest = { query?: unknown; offset?: unknown };
const roots: Readonly<Record<string, string>> = { timing: 'CT_SlideTiming', transition: 'CT_SlideTransition' };
const presentationNamespaces = new Set<string>([OOXML_NAMESPACE.presentationml, OOXML_NAMESPACE.strictPresentationml]);
const drawingNamespaces = new Set<string>([OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml]);
const drawingChildren: Readonly<Record<string, Readonly<Record<string, string>>>> = {
  'a:CT_AnimationElementChoice': { dgm: 'a:CT_AnimationDgmElement', chart: 'a:CT_AnimationChartElement' },
  'a:CT_AnimationGraphicalObjectBuildProperties': {
    bldDgm: 'a:CT_AnimationDgmBuildProperties', bldChart: 'a:CT_AnimationChartBuildProperties',
  },
  'a:CT_Color': {
    scrgbClr: 'a:CT_ScRgbColor', srgbClr: 'a:CT_SRgbColor', hslClr: 'a:CT_HslColor',
    sysClr: 'a:CT_SystemColor', schemeClr: 'a:CT_SchemeColor', prstClr: 'a:CT_PresetColor',
  },
};

/** Parse the effective, namespace-qualified timeline and transition structure. */
export function readPptxTimingAst(entries: Map<string, Uint8Array>, partPath: string): readonly TimingNode[] {
  const xml = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const view = processMarkupCompatibility(xml, SUPPORTED_PPTX_NAMESPACES);
  const slide = (view.children as XmlNode[]).find(isElement);
  if (!slide || slide.name.localName !== 'sld'
      || !presentationNamespaces.has(slide.name.namespaceUri)) {
    throw new Error('The PPTX timing part is not a PresentationML slide: ' + partPath);
  }
  const namespace = slide.name.namespaceUri;
  const children = perNamePath(slide.children, '/' + slide.name.qualifiedName);
  return children.flatMap(({ node, path }) =>
    node.name.namespaceUri === namespace && Object.hasOwn(roots, node.name.localName)
      ? [parseTimingNode(node, roots[node.name.localName]!, undefined, namespace, partPath, path)] : [],
  );
}

export function inspectPptxTimingAst(entries: Map<string, Uint8Array>, partPath: string, request: TimingRequest) {
  const matches: Omit<TimingNode, 'children'>[] = [];
  const term = typeof request.query === 'string' ? request.query.trim().slice(0, 512).toLowerCase() : '';
  const visit = ({ children, ...node }: TimingNode) => {
    if (!term || node.name.qualifiedName.toLowerCase().includes(term) || node.kind.toLowerCase().includes(term)
      || node.path.toLowerCase().includes(term) || node.parentType?.toLowerCase().includes(term)) matches.push(node);
    for (const child of children) visit(child);
  };
  for (const root of readPptxTimingAst(entries, partPath)) visit(root);
  const pageSize = 50;
  const requested = Number.isSafeInteger(request.offset) ? request.offset as number : 0;
  const lastPage = Math.max(0, Math.floor((matches.length - 1) / pageSize) * pageSize);
  const offset = Math.min(lastPage, Math.max(0, Math.floor(requested / pageSize) * pageSize));
  return { partPath, offset, pageSize, total: matches.length, rows: matches.slice(offset, offset + pageSize) };
}

function parseTimingNode(node: XmlElement, nativeType: string, parentType: string | undefined,
  namespace: string, partPath: string, path: string): TimingNode {
  const children = perNamePath(node.children, path).map(({ node: child, path: childPath }) => {
    const name = child.name;
    const table = name.namespaceUri === namespace ? pptxTimingChildTypes
      : drawingNamespaces.has(name.namespaceUri) ? drawingChildren : undefined;
    const childTypes = table && Object.hasOwn(table, nativeType) ? table[nativeType] : undefined;
    const childType = childTypes && Object.hasOwn(childTypes, name.localName)
      ? childTypes[name.localName]!
      : name.namespaceUri === OOXML_NAMESPACE.powerpoint2015Morph && name.localName === 'morph' && nativeType === 'CT_SlideTransition'
        ? 'CT_MorphTransition' : 'extension';
    return parseTimingNode(child, childType, nativeType, namespace, partPath, childPath);
  });
  const text = node.children.flatMap(child => !isElement(child) && (child.kind === 'text' || child.kind === 'cdata')
    ? [child.value ?? ''] : []).join('');
  return {
    kind: nativeType, name: node.name, parentType, partPath, path, children,
    attributes: node.attributes.filter(({ name }) => name.namespaceUri !== OOXML_NAMESPACE.xmlns),
    ...(text.trim() ? { text } : {}),
  };
}

function perNamePath(elements: readonly XmlNode[], parentPath: string) {
  const counts = new Map<string, number>();
  return elements.filter(isElement).map(node => {
    const key = '{' + node.name.namespaceUri + '}' + node.name.localName;
    const occurrence = (counts.get(key) ?? 0) + 1;
    counts.set(key, occurrence);
    return { node, path: parentPath + '/' + node.name.qualifiedName + '[' + occurrence + ']' };
  });
}

function isElement(node: XmlNode): node is XmlElement {
  return node.kind === 'element';
}
