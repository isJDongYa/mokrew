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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { unzipSync, strFromU8, strToU8 } from 'fflate';
import { ParseOption, XmlDocument, XmlLibError, XsdValidator, xmlRegisterInputProvider } from 'libxml2-wasm';
import { OOXML_NAMESPACE } from './namespaces.js';
import { decodeOoxmlXmlSource, parseOoxmlXml } from './xmlAst.js';
import { prepareOoxmlSchemaXml } from './schemaXml.js';
export { prepareOoxmlSchemaXml };

export type OoxmlSchemaFamily = 'strict' | 'transitional';

type SchemaProfile = {
  namespaces: ReadonlySet<string>;
  validators: Map<string, XsdValidator>;
  paths: ReadonlyMap<string, string>;
};
type Part = { path: string; contentType?: string };
type Issue = { part: string; detail: string; line?: number; column?: number; xpath?: string };

const schemaRoot = 'mokrew-schema:///';
const assetRoot = new URL('../../../assets/ooxml-schemas/', import.meta.url);
const profiles = new Map<string, SchemaProfile>();
const schemaFiles = new Map<string, Uint8Array>();
const readOptions = ParseOption.XML_PARSE_NONET | ParseOption.XML_PARSE_NO_XXE;
const xmlNamespaceSchema = '<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="http://www.w3.org/XML/1998/namespace">'
  + '<xs:attribute name="space"><xs:simpleType><xs:restriction base="xs:NCName"><xs:enumeration value="default"/>'
  + '<xs:enumeration value="preserve"/></xs:restriction></xs:simpleType></xs:attribute></xs:schema>';

const opened = new Map<number, { data: Uint8Array; offset: number }>();
let handleId = 0;
let registered = false;

function initializeSchemaResolver(): void {
  if (registered) return;
  registered = xmlRegisterInputProvider({
    match: name => schemaFiles.has(name),
    open(name) {
      const data = schemaFiles.get(name);
      if (!data) return;
      const id = ++handleId;
      opened.set(id, { data, offset: 0 });
      return id;
    },
    read(id, target) {
      const source = opened.get(id);
      if (!source) return -1;
      const part = source.data.subarray(source.offset, source.offset + target.length);
      target.set(part);
      source.offset += part.length;
      return part.length;
    },
    close: id => opened.delete(id),
  });
  if (!registered) throw new Error('Office XML Schema import provider unavailable');
}

// libxml2 accepts punctuation-only base64Binary values such as "!". In
// WordprocessingML this can silently invalidate uniqueTag and the four
// binary settings attributes. Restate the XSD lexical space, including
// collapsed whitespace and the zero padding bits of the final sextet.
function wordBinaryAttributes(schema: string): string {
  const symbol = '[a-zA-Z0-9+/] *';
  const pattern = ' *(' + symbol.repeat(4) + ')*(' + symbol + '[AQgw] *= *= *|'
    + symbol.repeat(2) + '[AEIMQUYcgkosw048] *= *)?';
  return schema.replace(/<xsd:attribute name="(val|hashValue|saltValue|hash|salt)" type="xsd:base64Binary"([^>]*)\/>/gu,
    '<xsd:attribute name="$1"$2><xsd:simpleType><xsd:restriction base="xsd:base64Binary">'
    + '<xsd:pattern value="' + pattern + '"/></xsd:restriction></xsd:simpleType></xsd:attribute>');
}

// Additional editions must use distinct resolver URLs as their imported
// schemas have the same file names and target namespaces as the bundled set.
export function ooxmlSchemaProfile(family: OoxmlSchemaFamily, iso2026?: Uint8Array): SchemaProfile {
  const key = iso2026 ? 'iso-2026/' + family : family;
  if (iso2026) {
    const expected = family === 'strict'
      ? '5eb6200de11595c3e9c75d40261773475342ca368286af380a60914eb2e724b0'
      : '734d2acb903c1a4b625dbce8c22ef8e8fc329c16cd9e6dde8cb79a9ccbd484f2';
    if (createHash('sha256').update(iso2026).digest('hex') !== expected) {
      throw new Error('ISO/IEC 29500:2026 schema archive checksum mismatch for ' + family);
    }
  }
  const existing = profiles.get(key);
  if (existing) return existing;
  initializeSchemaResolver();
  const label = family === 'strict' ? 'Strict' : 'Transitional';
  const archive = unzipSync(iso2026 ?? readFileSync(new URL('OfficeOpenXML-XMLSchema-' + label + '.zip', assetRoot)));
  const prefix = schemaRoot + key + '/';
  const paths = new Map<string, string>();
  schemaFiles.set(prefix + 'xml.xsd', strToU8(xmlNamespaceSchema));
  for (const [name, bytes] of Object.entries(archive)) {
    if (!/^[\w-]+\.xsd$/u.test(name)) continue;
    let xml = strFromU8(bytes);
    const uri = /targetNamespace="([^"]+)"/u.exec(xml)?.[1];
    if (!uri) continue;
    const url = prefix + name;
    xml = xml.replace('<xsd:import namespace="http://www.w3.org/XML/1998/namespace"/>',
      '<xsd:import namespace="http://www.w3.org/XML/1998/namespace" schemaLocation="xml.xsd"/>');
    if (name === 'wml.xsd') xml = wordBinaryAttributes(xml);
    // The three Strict ST_OnOff constraints use the Transitional literal off.
    if (family === 'strict' && name === 'wml.xsd') {
      xml = xml.replaceAll('type="s:ST_OnOff" use="optional" default="off"', 'type="s:ST_OnOff" use="optional" default="false"');
    }
    schemaFiles.set(url, strToU8(xml));
    paths.set(uri, url);
  }
  const namespaces = new Set([...paths.keys(), OOXML_NAMESPACE.xml, OOXML_NAMESPACE.xmlns]);
  const result = { paths, namespaces, validators: new Map<string, XsdValidator>() };
  profiles.set(key, result);
  return result;
}

function schemaBytes(path: string) {
  const bytes = schemaFiles.get(path);
  if (!bytes) throw new Error('Unknown Office schema definition: ' + path);
  return bytes;
}

export function readOoxmlSchemaDefinition(path: string): string {
  return strFromU8(schemaBytes(path));
}

// CT_Schema embeds an XSD via an xs:any with strict processing. Compile the
// bundled grammar only for MapInfo. Never dereference locations in workbook XML.
function mapInfoSchema(sml: string): string {
  const path = sml.replace(/sml\.xsd$/u, 'sml-maps.xsd');
  if (schemaFiles.has(path)) return path;
  const prefix = path.slice(0, path.lastIndexOf('/') + 1);
  const w3c = unzipSync(readFileSync(new URL('W3C-XMLSchema.zip', assetRoot)));
  const schema = w3c['XMLSchema.xsd'], xmlSchema = w3c['xml.xsd'];
  if (!schema || !xmlSchema) throw new Error('Missing bundled W3C XML schema');
  const grammar = strFromU8(schema)
    .replace(/<!DOCTYPE[^]*?\]>/u, '')
    .replace('schemaLocation="http://www.w3.org/2001/xml.xsd"', 'schemaLocation="maps-xml.xsd"');
  const xml = readOoxmlSchemaDefinition(sml).replace('<xsd:import ',
    '<xsd:import namespace="http://www.w3.org/2001/XMLSchema" schemaLocation="XMLSchema.xsd"/><xsd:import ');
  schemaFiles.set(prefix + 'maps-xml.xsd', xmlSchema);
  schemaFiles.set(prefix + 'XMLSchema.xsd', strToU8(grammar));
  schemaFiles.set(path, strToU8(xml));
  return path;
}

function validatorFor(profile: SchemaProfile, path: string): XsdValidator {
  const cached = profile.validators.get(path);
  if (cached) return cached;
  // Transitional WML references VML through processContents="lax".
  // Compile the three shipped entry points together so a declared shape
  // is checked while genuinely undeclared extensions remain admissible.
  // Do not change the WML archive, Strict or other document formats.
  const { wordprocessingml, vml, officeVml } = OOXML_NAMESPACE;
  const useVml = path === profile.paths.get(wordprocessingml) && profile.paths.has(vml) && profile.paths.has(officeVml);
  const xml = useVml
    ? XmlDocument.fromString('<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema">'
      + [wordprocessingml, vml, officeVml].map(ns => '<xsd:import namespace="' + ns
        + '" schemaLocation="' + profile.paths.get(ns) + '"/>').join('')
      + '</xsd:schema>', { url: path + '.set', option: readOptions })
    : XmlDocument.fromBuffer(schemaBytes(path), { url: path, option: readOptions });
  try {
    const compiled = XsdValidator.fromDoc(xml);
    profile.validators.set(path, compiled);
    return compiled;
  } finally { xml.dispose() }
}

type XmlParts = ReadonlyMap<string, Uint8Array> | ((path: string) => ReturnType<typeof parseOoxmlXml>);

function schemaSource(parts: XmlParts, path: string) {
  if (typeof parts === 'function') return parts(path);
  const bytes = parts.get(path);
  if (!bytes) throw new Error(`OOXML part is missing: ${path}`);
  return parseOoxmlXml(decodeOoxmlXmlSource(bytes), path);
}

export function validateOoxmlSchema(entries: XmlParts, parts: readonly Part[], family: OoxmlSchemaFamily,
  signal?: AbortSignal, options?: {
    iso2026?: Uint8Array;
    onSchema?: (part: string, schema: string) => void;
    validateProjection?: (part: string, projection: string, emit: (issue: Issue) => void, source: ReturnType<typeof parseOoxmlXml>) => void;
    validateLexical?: (part: string, projection: string, emit: (issue: Issue) => void) => void;
    onSkip?: (part: string, namespace?: string) => void;
    onIssue?: (issue: Issue) => void;
  }) {
  const profile = ooxmlSchemaProfile(family, options?.iso2026);
  const issues: Issue[] = [];
  let checkedParts = 0, skippedParts = 0, invalidParts = 0, issueCount = 0;
  const addIssue = (issue: Issue) => {
    issueCount += 1;
    options?.onIssue?.(issue);
    if (issues.length < 100) issues.push(issue);
  };
  for (const { path, contentType } of parts) {
    if (!contentType?.endsWith('+xml') && !contentType?.endsWith('/xml')) continue;
    signal?.throwIfAborted();
    let source: ReturnType<typeof parseOoxmlXml>;
    let prepared: string;
    let schema: string | undefined;
    try {
      source = schemaSource(entries, path);
      const root = source.children.find(node => node.kind === 'element');
      schema = root?.name?.namespaceUri ? profile.paths.get(root.name.namespaceUri) : undefined;
      if (!schema) {
        skippedParts += 1;
        options?.onSkip?.(path, root?.name?.namespaceUri);
        continue;
      }
      if (root?.name?.localName === 'MapInfo' && schema.endsWith('/sml.xsd')) schema = mapInfoSchema(schema);
      options?.onSchema?.(path, schema.slice(schema.lastIndexOf('/') + 1));
      prepared = prepareOoxmlSchemaXml(source, profile.namespaces);
    } catch (error) {
      invalidParts += 1;
      checkedParts += 1;
      addIssue({ part: path, detail: error instanceof Error ? error.message : String(error) });
      continue;
    }
    const validator = validatorFor(profile, schema);
    checkedParts += 1;
    let xml: XmlDocument | undefined;
    try {
      xml = XmlDocument.fromString(prepared, { url: path, option: readOptions });
      const previous = issueCount;
      options?.validateProjection?.(path, prepared, addIssue, source);
      validator.validate(xml);
      options?.validateLexical?.(path, prepared, addIssue);
      if (issueCount > previous) invalidParts++;
    } catch (error) {
      invalidParts += 1;
      const details = error instanceof XmlLibError ? error.details : [];
      if (!details.length) addIssue({ part: path, detail: error instanceof Error ? error.message : String(error) });
      for (const detail of details) {
        addIssue(omitUndefined({ part: path, detail: detail.message.trim(), line: detail.line || undefined,
          column: detail.col || undefined, xpath: detail.xpath }));
      }
    } finally { xml?.dispose() }
  }
  return { family, checkedParts, skippedParts, invalidParts, issueCount, issues };
}

export function validateEmbeddedXmlSchema(schema: string, data: string): void {
  const definition = XmlDocument.fromString(schema, { option: readOptions });
  let value: XmlDocument | undefined;
  let validator: XsdValidator | undefined;
  try {
    validator = XsdValidator.fromDoc(definition);
    value = XmlDocument.fromString(data, { option: readOptions });
    validator.validate(value);
  } finally {
    value?.dispose();
    validator?.dispose();
    definition.dispose();
  }
}
