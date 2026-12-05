import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';

const FONT_ELEMENTS = new Set(['latin', 'ea', 'cs', 'sym', 'font', 'buFont']);
const FONT_ROOT_NAMESPACES = new Set<string>([
  OOXML_NAMESPACE.drawingml, OOXML_NAMESPACE.strictDrawingml, OOXML_NAMESPACE.presentationml,
  OOXML_NAMESPACE.strictPresentationml, OOXML_NAMESPACE.chart, OOXML_NAMESPACE.strictChart, OOXML_NAMESPACE.diagram,
]);

export type PptxTypefaceElement = {
  readonly name?: { readonly namespaceUri: string; readonly localName: string };
  readonly attributes?: readonly {
    readonly name: { readonly namespaceUri: string; readonly localName: string };
    readonly value: string;
  }[];
};

export function pptxTypefaceKey(value: string) {
  return value.trim().normalize('NFC').toLowerCase();
}

export function pptxTypefacePart(part: string, contentType?: string) {
  return part.endsWith('.xml') && /(?:presentationml\.|drawingml\.|\.theme(?:Override)?\+xml$)/u.test(contentType ?? '');
}

export function pptxTypefaceRoot(node: PptxTypefaceElement | undefined) {
  return node?.name && FONT_ROOT_NAMESPACES.has(node.name.namespaceUri);
}

export function pptxTypefaceAttribute(node: PptxTypefaceElement) {
  const namespace = node.name?.namespaceUri;
  if ((namespace !== OOXML_NAMESPACE.drawingml && namespace !== OOXML_NAMESPACE.strictDrawingml)
    || !node.name || !FONT_ELEMENTS.has(node.name.localName)) return undefined;
  return node.attributes?.find(({ name }) => name.namespaceUri === '' && name.localName === 'typeface');
}
