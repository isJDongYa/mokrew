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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
// PDF metadata uses namespace-aware RDF/XML regardless of the source prefixes.
import {
  childOoxmlElements, findOoxmlElements, getOoxmlAttribute, ooxmlName, parseOoxmlXml,
  serializeOoxmlXml, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';

const RDF = 'http://www.w3.org/1999/02/22-rdf-syntax-ns#';
const XML = 'http://www.w3.org/XML/1998/namespace';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
const DC = 'http://purl.org/dc/elements/1.1/';
const PDF = 'http://ns.adobe.com/pdf/1.3/';
const XMP = 'http://ns.adobe.com/xap/1.0/';
const DECLARATIONS = 'http://pdfa.org/declarations/';

const properties = {
  title: [DC, 'dc', 'title', 'Alt'],
  description: [DC, 'dc', 'description', 'Alt'],
  author: [DC, 'dc', 'creator', 'Seq'],
  keywords: [PDF, 'pdf', 'Keywords', ''],
  producer: [PDF, 'pdf', 'Producer', ''],
  creatorTool: [XMP, 'xmp', 'CreatorTool', ''],
  createDate: [XMP, 'xmp', 'CreateDate', ''],
  modifyDate: [XMP, 'xmp', 'ModifyDate', ''],
} as const;

export const editablePdfXmpProperties = ['title', 'description', 'author', 'keywords'] as const;
export type PdfXmpEdit = Partial<Record<typeof editablePdfXmpProperties[number], string | null>>;
type XmpProperties = Partial<Record<keyof typeof properties, string>>;

export const PDF_XMP_MAX_BYTES = 4 * 1024 * 1024;
const xmlLimits = {
  maxSourceCharacters: PDF_XMP_MAX_BYTES,
  maxDepth: 64,
  maxElements: 32768,
  maxTotalTextCharacters: PDF_XMP_MAX_BYTES,
  maxTotalAttributeCharacters: PDF_XMP_MAX_BYTES,
};
const emptyPacket = '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="' + RDF + '"><rdf:Description rdf:about=""/></rdf:RDF></x:xmpmeta>';

type NodeName = ReturnType<typeof ooxmlName>;
type XmlText = { kind: string; value?: string };
type XmlElement = { kind: 'element'; name: NodeName; attributes: Array<{ name: NodeName; value: string }>; children: Array<XmlElement | XmlText> };
type XmlPacket = { kind: 'document'; declaration?: { encoding?: string }; children: Array<XmlElement | XmlText> };

function elements(parent: XmlPacket | XmlElement, namespace: string, key: string): XmlElement[] {
  return childOoxmlElements(parent, namespace, key);
}

function newElement(prefix: string, localName: string, namespace: string): XmlElement {
  return { kind: 'element', name: ooxmlName(prefix, localName, namespace),
    attributes: [{ name: ooxmlName('xmlns', prefix, XMLNS), value: namespace }], children: [] };
}

function decodePacket(bytes: Uint8Array): string {
  if (bytes.byteLength > PDF_XMP_MAX_BYTES) throw new RangeError('PDF metadata stream exceeds the XMP inspection limit');
  return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
}

function parsePacket(xml: string) {
  const packet = parseOoxmlXml(xml, 'PDF XMP', xmlLimits);
  if (packet.children.some((node: { kind: string }) => node.kind === 'doctype')) {
    throw new TypeError('PDF XMP cannot contain a document type declaration');
  }
  return packet;
}

function rdfDescriptions(packet: ReturnType<typeof parsePacket>) {
  return (findOoxmlElements(packet, RDF, 'RDF')).flatMap(rdf => elements(rdf, RDF, 'Description'));
}

function textContent(element: XmlElement): string {
  return element.children.map(child => 'value' in child && (child.kind === 'text' || child.kind === 'cdata') ? child.value ?? '' : '').join('');
}

function propertyValue(descriptions: ReturnType<typeof rdfDescriptions>, namespace: string, key: string, container = ''): string | undefined {
  for (const description of descriptions) {
    const short = getOoxmlAttribute(description, namespace, key);
    if (short !== undefined) return short;
    for (const property of elements(description, namespace, key)) {
      const array = container ? elements(property, RDF, container)[0] : undefined;
      const values = array ? elements(array, RDF, 'li') : [];
      const fallback = container === 'Alt' ? values.find(entry => getOoxmlAttribute(entry, XML, 'lang') === 'x-default') : undefined;
      return textContent(fallback ?? values[0] ?? property);
    }
  }
  return undefined;
}

function identifierProperties(descriptions: ReturnType<typeof rdfDescriptions>) {
  const artwork = 'http://www.aiim.org/pdfa/ns/id/';
  const accessibility = 'http://www.aiim.org/pdfua/ns/id/';
  const prepress = 'http://www.npes.org/pdfx/ns/id/';
  const printing = 'http://www.npes.org/pdfvt/ns/id/';
  const engineering = 'http://www.aiim.org/pdfe/ns/id/';
  const emailArchive = 'http://www.pdfa.org/eapdf/ns/id/';
  const value = (namespace: string, key: string) => propertyValue(descriptions, namespace, key)?.trim() || undefined;
  const partA = value(artwork, 'part');
  const conformance = value(artwork, 'conformance')?.toUpperCase();
  const partUA = value(accessibility, 'part');
  const emailVersion=value(emailArchive,'version');
  const emailRevision=value(emailArchive,'rev');
  const emailConformance=value(emailArchive,'conformance')?.toLowerCase();
  const validPart = (part: string | undefined) => part && /^[1-9][0-9]*$/u.test(part) ? part : undefined;
  const fixedIdentifier = (family: string, raw: string | undefined) => raw?.startsWith(family + '-') ? raw : undefined;
  const wtpdfClaims = new Set(descriptions.flatMap(description=>elements(description,DECLARATIONS,'declarations'))
    .flatMap(list=>elements(list,RDF,'Bag')).flatMap(bag=>elements(bag,RDF,'li')).flatMap(item=>{
      const claim=elements(item,DECLARATIONS,'conformsTo')[0];
      const uri=claim && (getOoxmlAttribute(claim,RDF,'resource') ?? textContent(claim)).trim();
      const level=uri && /^https?:\/\/pdfa\.org\/declarations\/wtpdf\/?#(reuse|accessibility)1\.0$/u.exec(uri)?.[1];
      return level ? [level] : [];
    }));
  return [
    validPart(partA) ? {
      family: 'PDF/A', label: 'PDF/A-' + partA + (conformance ?? '').toLowerCase(), source: 'xmp',
      part: Number(partA), conformance, revision: value(artwork, 'rev'),
    } : undefined,
    validPart(partUA) ? {
      family: 'PDF/UA', label: 'PDF/UA-' + partUA, source: 'xmp',
      part: Number(partUA), revision: value(accessibility, 'rev'),
    } : undefined,
    emailVersion==='1' && emailRevision==='2024' && emailConformance && /^(?:s|si|m|mi|c|ci)$/u.test(emailConformance) ? {
      family:'EA-PDF',label:'EA-PDF 1'+emailConformance,source:'xmp',part:1,revision:emailRevision,conformance:emailConformance,
    } : undefined,
    ...[
      ['PDF/X', value(prepress, 'GTS_PDFXVersion')],
      ['PDF/VT', value(printing, 'PDFVTVersion') ?? value(printing, 'GTS_PDFVTVersion')],
      ['PDF/E', value(engineering, 'ISO_PDFEVersion')],
    ].flatMap(([family, raw]) => family && fixedIdentifier(family, raw) ? [{ family, ...optionalField('label', raw), source: 'xmp' }] : []),
    ...[...wtpdfClaims].map(level=>({family:'WTPDF',label:'WTPDF 1.0 '+level,source:'xmp'})),
  ].filter(item => item !== undefined);
}

export function readPdfXmpPacket(bytes: Uint8Array) {
  const descriptions = rdfDescriptions(parsePacket(decodePacket(bytes)));
  if (!descriptions.length) throw new TypeError('PDF XMP does not contain an RDF description');
  const values: XmpProperties = {};
  for (const [key, [namespace, , localName, container]] of Object.entries(properties)) {
    const value = propertyValue(descriptions, namespace, localName, container);
    if (value !== undefined) Object.assign(values, { [key]: value });
  }
  return { properties: values, declarations: identifierProperties(descriptions) };
}

export function writePdfXmpPacket(bytes: Uint8Array | undefined, changes: PdfXmpEdit): Buffer {
  const packet = parsePacket(bytes ? decodePacket(bytes) : emptyPacket);
  const descriptions = rdfDescriptions(packet);
  if (!descriptions.length) throw new TypeError('PDF XMP does not contain an RDF description');
  for (const key of editablePdfXmpProperties) {
    if (!Object.hasOwn(changes, key)) continue;
    const [namespace, prefix, localName, container] = properties[key];
    const matches = descriptions.flatMap(parent => elements(parent, namespace, localName).map(node => ({ parent, node })));
    const attributeParent = descriptions.find(description => getOoxmlAttribute(description, namespace, localName) !== undefined);
    const value = changes[key];
    if (value === null) {
      for (const { parent, node } of matches) parent.children = parent.children.filter(child => child !== node);
      for (const description of descriptions) setOoxmlAttribute(description, ooxmlName(prefix, localName, namespace), undefined);
      continue;
    }
    if (value === undefined) continue;
    if (attributeParent && !matches.length && !container) {
      const existing = attributeParent.attributes.find(attribute => attribute.name.namespaceUri === namespace && attribute.name.localName === localName);
      if (existing) existing.value = value;
      continue;
    }
    const property = matches[0]?.node ?? newElement(prefix, localName, namespace);
    if (!matches.length) itemAt(descriptions, 0).children.push(property);
    for (const description of descriptions) setOoxmlAttribute(description, ooxmlName(prefix, localName, namespace), undefined);
    const text = { kind: 'text', value };
    if (!container) {
      property.children = [text];
      continue;
    }
    let array = elements(property, RDF, container)[0];
    if (!array) {
      array = newElement('rdf', container, RDF);
      property.children = [array];
    }
    const items = elements(array, RDF, 'li');
    const existing = container === 'Alt' ? items.find(item => getOoxmlAttribute(item, XML, 'lang') === 'x-default') : items[0];
    const item = existing ?? newElement('rdf', 'li', RDF);
    if (container === 'Alt') {
      setOoxmlAttribute(item, ooxmlName('xml', 'lang', XML), 'x-default');
      // Equal strings in separate locales do not imply a shared translation.
    }
    item.children = [text];
    if (!existing) array.children.unshift(item);
  }
  const result = packet.declaration?.encoding ? { ...packet, declaration: { ...packet.declaration, encoding: 'UTF-8' } } : packet;
  return Buffer.from(serializeOoxmlXml(result), 'utf8');
}

export function writePdfa4Identification(bytes:Uint8Array|undefined,profile:'4'|'4e'|'4f') {
  const packet=parsePacket(bytes?decodePacket(bytes):emptyPacket);
  const descriptions=rdfDescriptions(packet);
  if(!descriptions.length) throw new TypeError('PDF XMP does not contain an RDF description');
  const namespace='http://www.aiim.org/pdfa/ns/id/';
  const keys=['part','rev','conformance','amd','corr'];
  for(const parent of descriptions) {
    parent.children=parent.children.filter(child=>!(
      child.kind==='element' && 'name' in child && child.name.namespaceUri===namespace &&
      keys.includes(child.name.localName)));
    for(const key of keys) setOoxmlAttribute(parent,ooxmlName('pdfaid',key,namespace),undefined);
  }
  const values:[string,string][]=[['part','4'],['rev','2020']];
  if(profile!=='4') values.push(['conformance',profile.slice(1).toUpperCase()]);
  for(const [key,value] of values) {
    const item=newElement('pdfaid',key,namespace);
    item.children.push({kind:'text',value});
    itemAt(descriptions, 0).children.push(item);
  }
  return Buffer.from(serializeOoxmlXml(packet),'utf8');
}
