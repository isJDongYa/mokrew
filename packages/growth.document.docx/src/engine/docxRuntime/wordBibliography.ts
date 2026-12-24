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
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import type { DocxXmlPart } from './ast/xmlPart.js';
import type { WordFieldElement as XmlElement } from './wordFieldNodes.js';
type WordPackage = {
  hasPart(path: string): boolean;
  readXmlPart(path: string): DocxXmlPart | undefined;
  relationshipsBySource: ReadonlyMap<string, readonly { type: string; targetMode: string; resolvedTarget: string }[]>;
};
const bibliographyNamespaces = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/bibliography',
  'http://purl.oclc.org/ooxml/officeDocument/bibliography',
]);
const customXmlTypes = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml',
  'http://purl.oclc.org/ooxml/officeDocument/relationships/customXml',
]);
export const bibliographyStylePaths = { APA: 'APA.XSL', MLA: 'MLA.XSL' } as const;
export type WordBibliographyStyle = keyof typeof bibliographyStylePaths;
export type BibliographySource = {
  tag: string; partPath: string; title?: string; type?: string; year?: string; locale?: string;
  authors: Array<Record<'first' | 'middle' | 'last', string | undefined>>;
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

export function bibliographySourcesRoot(document: DocxXmlPart['tree']) {
  return (childOoxmlElements(document, undefined, undefined)).find(node => node.name.localName === 'Sources'
    && bibliographyNamespaces.has(node.name.namespaceUri));
}

function readSourcesRoot(pkg: WordPackage, path: string) {
  if (!pkg.hasPart(path)) return undefined;
  try {
    const part = pkg.readXmlPart(path);
    return part && bibliographySourcesRoot(part.tree);
  } catch {
    return undefined;
  }
}

function textOf(element: XmlElement | undefined): string | undefined {
  return element?.children.map(node => (node.kind === 'text' || node.kind === 'cdata') && 'value' in node ? node.value : '').join('').trim() || undefined;
}

export function projectSource(element: XmlElement, partPath: string): BibliographySource | undefined {
  const namespace = element.name.namespaceUri;
  const values = Object.fromEntries((childOoxmlElements(element, namespace, undefined)).flatMap(node => {
    const value = textOf(node);
    return value ? [[node.name.localName, value]] : [];
  }));
  const tag = values.Tag;
  if (!tag) return undefined;
  const child = (parent: XmlElement | undefined, name: string) => parent && firstOoxmlElement(parent, namespace, name);
  const author = child(child(element, 'Author'), 'Author');
  const names = child(author, 'NameList');
  const authors = names ? (childOoxmlElements(names, namespace, 'Person')).flatMap(person => {
    const first = textOf(child(person, 'First')), middle = textOf(child(person, 'Middle')), last = textOf(child(person, 'Last'));
    return first || middle || last ? [{ first, middle, last }] : [];
  }) : [];
  return { tag, partPath, ...optionalField('title', values.Title), ...optionalField('type', values.SourceType), ...optionalField('year', values.Year), ...optionalField('locale', values.LCID),
    authors, ...optionalField('corporateAuthor', textOf(child(author, 'Corporate'))), values };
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
  for (const relation of pkg.relationshipsBySource.get(documentPart) ?? []) {
    const partPath = relation.resolvedTarget;
    if (relation.targetMode === 'External' || !customXmlTypes.has(relation.type) || visited.has(partPath)) continue;
    visited.add(partPath);
    const root = readSourcesRoot(pkg, partPath);
    if (!root) continue;
    stores.push({ partPath, ...optionalField('styleName', getOoxmlAttribute(root, '', 'StyleName')),
      ...optionalField('selectedStyle', getOoxmlAttribute(root, '', 'SelectedStyle')), ...optionalField('styleUri', getOoxmlAttribute(root, '', 'URI')) });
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
    ...optionalField('style', styles.size === 1 ? [...styles][0] : undefined) };
}

export function isWordBibliographyStyle(value: unknown): value is WordBibliographyStyle {
  return typeof value === 'string' && Object.hasOwn(bibliographyStylePaths, value);
}
