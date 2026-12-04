import {
  childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { parseRelationships } from '@mokrew/document/opc/projection/xml';

import type { WordFieldElement as XmlElement } from './wordFieldNodes.js';
type WordPackage = { readText(path: string): string | undefined };
const bibliographyNamespaces = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/bibliography',
  'http://purl.oclc.org/ooxml/officeDocument/bibliography',
]);
const customXmlTypes = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/customXml',
]);
const stylePaths = { APA: 'APA.XSL', MLA: 'MLA.XSL' } as const;
export type WordBibliographyStyle = keyof typeof stylePaths;
export type BibliographySource = {
  tag: string; partPath: string; title?: string; type?: string; year?: string; locale?: string;
  authors: Array<{ first?: string; middle?: string; last?: string }>;
  corporateAuthor?: string;
  values: Record<string, string>;
};
type BibliographyStore = { partPath: string; styleName?: string; selectedStyle?: string; styleUri?: string };
export type WordBibliography = {
  stores: BibliographyStore[];
  sources: BibliographySource[];
  ambiguousTags: string[];
  style?: WordBibliographyStyle;
};

function readSourcesRoot(pkg: WordPackage, partPath: string) {
  const xml = pkg.readText(partPath);
  if (!xml) return undefined;
  let document: ReturnType<typeof parseOoxmlXml>;
  try { document = parseOoxmlXml(xml, partPath); } catch { return undefined; }
  const root = (childOoxmlElements(document, undefined, undefined) as XmlElement[]).find(node => node.name.localName === 'Sources'
    && bibliographyNamespaces.has(node.name.namespaceUri));
  return root && { document, root };
}

function textOf(element: XmlElement | undefined): string | undefined {
  return element?.children.map(node => (node.kind === 'text' || node.kind === 'cdata') && 'value' in node ? node.value : '').join('').trim() || undefined;
}

function projectSource(element: XmlElement, partPath: string): BibliographySource | undefined {
  const namespace = element.name.namespaceUri;
  const values = Object.fromEntries((childOoxmlElements(element, namespace, undefined) as XmlElement[]).flatMap(node => {
    const value = textOf(node);
    return value ? [[node.name.localName, value]] : [];
  }));
  const tag = values.Tag;
  if (!tag) return undefined;
  const child = (parent: XmlElement | undefined, name: string) => parent && firstOoxmlElement(parent, namespace, name);
  const author = child(child(element, 'Author'), 'Author');
  const names = child(author, 'NameList');
  const authors = names ? (childOoxmlElements(names, namespace, 'Person') as XmlElement[]).flatMap(person => {
    const first = textOf(child(person, 'First')), middle = textOf(child(person, 'Middle')), last = textOf(child(person, 'Last'));
    return first || middle || last ? [{ first, middle, last }] : [];
  }) : [];
  return { tag, partPath, title: values.Title, type: values.SourceType, year: values.Year, locale: values.LCID,
    authors, corporateAuthor: textOf(child(author, 'Corporate')), values };
}

function supportedStyle(store: BibliographyStore | undefined): WordBibliographyStyle | undefined {
  if (!store) return undefined;
  const path = store.selectedStyle?.split(/[\\/]/u).at(-1)?.toLowerCase();
  if (path) {
    if (path === 'apa.xsl' || path === 'apasixtheditionofficeonline.xsl'
      || path === 'apaseventheditionofficeonline.xsl') return 'APA';
    if (path === 'mla.xsl' || path === 'mla7th.xsl' || path === 'mlaseventheditionofficeonline.xsl'
      || path === 'mlaeightheditionofficeonline.xsl') return 'MLA';
    return undefined;
  }
  const name = store.styleName?.trim().toUpperCase() ?? store.styleUri?.split('/').at(-1)?.toUpperCase();
  return name === 'MLA' || name === 'APA' ? name : name ? undefined : 'APA';
}

export function parseWordBibliography(pkg: WordPackage, documentPart: string): WordBibliography | undefined {
  const stores: BibliographyStore[] = [];
  const sources: BibliographySource[] = [];
  const visited = new Set<string>();
  const tags = new Map<string, number>();
  for (const relation of parseRelationships(pkg, documentPart).values()) {
    if (relation.targetMode === 'External' || !customXmlTypes.has(relation.type) || visited.has(relation.target)) continue;
    visited.add(relation.target);
    const partPath: string = relation.target;
    const parsed = readSourcesRoot(pkg, partPath);
    if (!parsed) continue;
    const { root } = parsed;
    stores.push({ partPath, styleName: getOoxmlAttribute(root, '', 'StyleName'),
      selectedStyle: getOoxmlAttribute(root, '', 'SelectedStyle'), styleUri: getOoxmlAttribute(root, '', 'URI') });
    for (const element of childOoxmlElements(root, root.name.namespaceUri, 'Source')) {
      const source = projectSource(element, partPath);
      if (!source) continue;
      sources.push(source);
      tags.set(source.tag, (tags.get(source.tag) ?? 0) + 1);
    }
  }
  if (!stores.length) return undefined;
  const styles = new Set(stores.map(supportedStyle));
  return { stores, sources, ambiguousTags: [...tags].filter(([, count]) => count > 1).map(([tag]) => tag),
    style: styles.size === 1 ? [...styles][0] : undefined };
}

export function isWordBibliographyStyle(value: unknown): value is WordBibliographyStyle {
  return typeof value === 'string' && Object.hasOwn(stylePaths, value);
}

export function writeWordBibliographyStyle(
  entries: Map<string, Uint8Array>, pkg: WordPackage, documentPart: string, style: unknown,
): boolean {
  if (!isWordBibliographyStyle(style)) throw new Error('Unsupported DOCX bibliography style');
  const model = parseWordBibliography(pkg, documentPart);
  if (!model) throw new Error('DOCX bibliography source store is unavailable');
  const path = '\\' + stylePaths[style];
  const uri = 'http://schemas.openxmlformats.org/bibliographicStyle/' + style;
  let changed = false;
  for (const store of model.stores) {
    if (store.styleName === style && store.selectedStyle === path && store.styleUri === uri) continue;
    const parsed = readSourcesRoot(pkg, store.partPath);
    if (!parsed) throw new Error('DOCX bibliography source store changed before editing');
    for (const [name, value] of [['SelectedStyle', path], ['StyleName', style], ['URI', uri]] as const) {
      setOoxmlAttribute(parsed.root, ooxmlName('', name, ''), value);
    }
    writeArchiveText(entries, store.partPath, serializeOoxmlXml(parsed.document));
    changed = true;
  }
  return changed;
}
