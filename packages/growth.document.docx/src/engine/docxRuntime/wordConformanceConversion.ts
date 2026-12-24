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
import type { OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import type { WordConformance, WordConversion, WordConversionIssue } from '@mokrew/contracts/word-conformance';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, parseOoxmlXml, serializeOoxmlXml, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { wordDecimal, wordTextScale } from './parser/wordSchemaValues.js';
import { readWordPackage } from './parser/wordPackage.js';
import { validateWordSchema, wordSchemaConversion } from './wordSchemaValidation.js';

type XmlName = { prefix: string; namespaceUri: string; localName: string; qualifiedName: string };
type XmlAttribute = { name: XmlName; value: string };
type XmlElement = { name: XmlName; attributes: XmlAttribute[] };
type XmlDocument = { children: Array<{ kind: string; name?: XmlName }>; declaration?: { encoding?: string } };

const relation = (family: WordConformance) => (family === 'strict' ? ns.strictRelationshipAttributes : ns.relationshipAttributes) + '/';
const word = (family: WordConformance) => family === 'strict' ? ns.strictWordprocessingml : ns.wordprocessingml;

// Relationship roles defined in both ECMA-376 class schemas are converted as roles, never as target URLs.
const standardRelations = new Set([
  'officeDocument', 'styles', 'numbering', 'settings', 'webSettings', 'fontTable', 'header', 'footer', 'footnotes', 'endnotes',
  'comments', 'glossaryDocument', 'image', 'hyperlink', 'theme', 'themeOverride', 'chart', 'chartUserShapes',
  'diagramColors', 'diagramData', 'diagramLayout', 'diagramQuickStyle', 'package', 'customXml', 'customXmlProps',
  'extended-properties', 'custom-properties', 'printerSettings',
]);

// Transitional dml-chart has whole-number alternatives to these Strict
// percentages. Restrict conversion to chart elements' unqualified val.
const chartPercentages = new Set(['hPercent','depthPercent','thickness','gapWidth','gapDepth',
  'overlap','bubbleScale','holeSize','secondPieSize','lblOffset']);
const tableWidths = new Set(['tblW','tblInd','tblCellSpacing','tcW','wBefore','wAfter']);

// Transitional table widths without a percent sign use fiftieths of a percent,
// whereas a run's w:w uses whole percentages. Never round a source measure.
function strictPercentage(element: XmlElement, attribute: XmlAttribute): string | undefined {
  if (element.name.namespaceUri===ns.chart) {
    if (attribute.name.qualifiedName !== 'val' || !/^[+-]?\d+$/u.test(attribute.value.trim())) return undefined;
    const value=Number(attribute.value);
    return Number.isSafeInteger(value) ? value+'%' : undefined;
  }
  if (attribute.name.namespaceUri!==ns.wordprocessingml || attribute.value.includes('%')) return undefined;
  if (element.name.localName==='zoom' && attribute.name.localName==='percent') {
    const value=wordDecimal(attribute.value);
    if (value!==undefined) return value+'%';
  }
  if (element.name.localName==='w' && attribute.name.localName==='val') {
    const value=wordTextScale(attribute.value,ns.wordprocessingml);
    if (value!==undefined) return value+'%';
  }
  if (attribute.name.localName==='w' && tableWidths.has(element.name.localName)
      && element.attributes.some(a=>a.name.namespaceUri===ns.wordprocessingml && a.name.localName==='type' && a.value==='pct')) {
    const steps=wordDecimal(attribute.value);
    if (steps===undefined) return undefined;
    const value=Math.abs(steps);
    const fraction=String((value%50)*2).padStart(2,'0').replace(/0+$/u,'');
    return (steps<0?'-':'')+Math.floor(value/50)+(fraction?'.'+fraction:'')+'%';
  }
}

const lexicalBoolean = new Map([['on', 'true'], ['off', 'false']]);

export function convertWordConformance(entries: ReadonlyMap<string, Uint8Array>, source: WordConformance, target: WordConformance,
  signal?: AbortSignal): { report: WordConversion; output?: ReadonlyMap<string, Uint8Array> } {
  const model = readWordPackage(entries);
  const report: WordConversion = { source, target, ready: false, changes: [], issues: [], issueCount: 0 };
  const blocked = new Set<string>();
  const add = (reason: WordConversionIssue['reason'], part: string, detail: string, line?: number) => {
    blocked.add(part);
    report.issueCount++;
    if (report.issues.length < 100) report.issues.push({ reason, part, detail, ...(line ? { line } : {}) });
  };
  if (source === target) {
    add('identity', model.documentPart, source);
    return { report };
  }
  if (model.identity === 'macroDocument' || model.identity === 'macroTemplate')
    add('macro', model.documentPart, model.contentType);
  for (const signature of model.signatureInspection.signatures)
    add('signature', signature.part ?? signature.origin ?? '[Content_Types].xml', 'XML Digital Signature');
  for (const issue of model.missingTargets) add('invalid-part', issue.part, issue.id + ' · ' + issue.target);
  for (const issue of model.invalidExternalUris) add('invalid-part', issue.part, issue.id + ' · ' + issue.target);
  const { namespaces, migrationNamespaces, onOff } = wordSchemaConversion(source, target);
  const sourceRelation = relation(source), targetRelation = relation(target);
  const wordNamespace = word(source);
  const drawingNamespace = source === 'strict' ? ns.strictDrawingml : ns.drawingml;
  const output = new Map(entries);
  const percentages = new Map<string,number>();

  const scanSchema = (family: WordConformance, archive: ReadonlyMap<string, Uint8Array>,
    reason: 'source-schema' | 'target-schema') => {
    const schema = validateWordSchema(archive, model.parts, family, signal);
    for (const issue of schema.issues) add(reason, issue.part, issue.detail, issue.line);
    report.issueCount += schema.issueCount - schema.issues.length;
  };
  scanSchema(source, entries, 'source-schema');

  for (const { path, contentType } of model.parts) {
    signal?.throwIfAborted();
    if (!contentType?.endsWith('/xml') && !contentType?.endsWith('+xml') && !path.endsWith('.rels')) continue;
    const related = path.endsWith('.rels');
    const change = { part: path, namespaces: 0, relationships: 0, onOff: 0 };
    const blockers = new Set<string>();
    const legacy = (name: XmlName) => {
      if (migrationNamespaces.has(name.namespaceUri)) blockers.add(name.qualifiedName + ' · ' + name.namespaceUri);
    };
    const rename = (name: XmlName) => {
      legacy(name);
      const replacement = namespaces.get(name.namespaceUri);
      if (!replacement) return;
      name.namespaceUri = replacement;
      change.namespaces++;
    };
    try {
      const xml = parseOoxmlXml(readArchiveText(entries, path), path) as XmlDocument;
      const root = xml.children.find(node => node.kind === 'element')?.name;
      if (!root || !related && !namespaces.has(root.namespaceUri) && !migrationNamespaces.has(root.namespaceUri)) continue;
      if (xml.children.some((node: { kind: string }) => node.kind === 'doctype')) {
        add('invalid-part', path, 'DOCTYPE');
        continue;
      }
      // Word's default element has distinct text, numeric, and checkbox definitions.
      const checkboxDefaults = new WeakSet<XmlElement>();
      visitOoxmlElements(xml, (element: XmlElement) => {
        const local = element.name.localName;
        const sourceWord = element.name.namespaceUri === wordNamespace;
        if (sourceWord && local === 'checkBox') {
          for (const entry of childOoxmlElements(element, wordNamespace, 'default')) checkboxDefaults.add(entry);
        }
        const normalizeOnOff = target === 'strict' && sourceWord && (onOff.has(local) || checkboxDefaults.has(element));
        const relationship = element.name.namespaceUri === ns.relationships && local === 'Relationship';
        const relationshipId = relationship && element.attributes.find(attribute => attribute.name.qualifiedName === 'Id')?.value;
        // Read the type before any namespace renaming (attribute order is insignificant).
        const chartPercent = element.name.namespaceUri===ns.chart && chartPercentages.has(local);
        if (target==='strict' && (sourceWord || chartPercent)) for (const attribute of element.attributes) {
          const value = strictPercentage(element,attribute);
          if (value!==undefined) {
            attribute.value=value;
            percentages.set(path,(percentages.get(path)??0)+1);
          }
        }
        for (const attribute of element.attributes) {
          const attributeName = attribute.name;
          if (path === model.documentPart && local === 'document' && element.name.namespaceUri === wordNamespace
            && attributeName.namespaceUri === wordNamespace && attributeName.localName === 'conformance') {
            if (attribute.value !== source) add('identity', path, attributeName.qualifiedName + ' = ' + attribute.value);
            attribute.value = target;
          }
          if (attributeName.namespaceUri === ns.xmlns || element.name.namespaceUri === drawingNamespace
            && local === 'graphicData' && attributeName.qualifiedName === 'uri') {
            const next = namespaces.get(attribute.value);
            if (next) { attribute.value = next; change.namespaces++; }
          }
          if (relationship && attributeName.qualifiedName === 'Type' && attribute.value.startsWith(targetRelation)) {
            add('relationship',path,relationshipId+' · inconsistent source family · '+attribute.value);
          }
          if (relationship && attributeName.qualifiedName === 'Type' && attribute.value.startsWith(sourceRelation)) {
            const role = attribute.value.slice(sourceRelation.length);
            if (!standardRelations.has(role)) add('relationship', path, relationshipId + ' · ' + role);
            else {
              attribute.value = targetRelation + role;
              change.relationships++;
            }
          }
          if (normalizeOnOff && attributeName.namespaceUri === wordNamespace && attributeName.localName === 'val') {
            const value = lexicalBoolean.get(attribute.value);
            if (value) { attribute.value = value; change.onOff++; }
          }
          rename(attributeName);
        }
        rename(element.name);
      });
      for (const detail of blockers) add('legacy-markup', path, detail);
      if (change.namespaces || change.relationships || change.onOff) {
        if (xml.declaration) xml.declaration.encoding = 'UTF-8';
        writeArchiveText(output, path, serializeOoxmlXml(xml as OoxmlXmlDocument));
        report.changes.push(change);
      }
    } catch (error) { add('invalid-part', path, error instanceof Error ? error.message : String(error)); }
  }

  if (!report.changes.some(change => change.part === model.documentPart && change.namespaces > 0)) {
    add('identity', model.documentPart, word(target));
  }
  scanSchema(target, output, 'target-schema');
  if (report.issueCount === 0) {
    try {
      const converted = readWordPackage(output);
      if (converted.identity !== model.identity || converted.documentPart !== model.documentPart
        || converted.missingTargets.length || converted.invalidExternalUris.length) {
        add('identity', model.documentPart, converted.contentType);
      }
    } catch (error) {
      add('identity', model.documentPart, error instanceof Error ? error.message : String(error));
    }
  }
  const changes = new Map(report.changes.map(item=>[item.part,item]));
  report.parts = model.parts.map(({path,contentType})=>({
    part:path,contentType,normalizedValues:(changes.get(path)?.onOff??0)+(percentages.get(path)??0),
    disposition:blocked.has(path)?'blocked':changes.has(path)?'convert':'preserve',
  }));
  report.ready = report.issueCount === 0;
  return { report, ...(report.ready ? { output } : {}) };
}
