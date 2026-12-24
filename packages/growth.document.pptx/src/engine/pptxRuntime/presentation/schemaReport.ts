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
import { pptxDictionary } from '../ast/dictionary.js';
import { inspectPptxThumbnails } from './thumbnails.js';
import { customXmlSchemaInput, inspectPptxDataStores } from './customXmlSchema.js';
import { checkPptxPropertyHost, validatePptxCustomContainers } from './propertySchema.js';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import type { OoxmlSchemaFamily } from '@mokrew/document/opc/ooxml/schemaValidation';

type Entries = ReadonlyMap<string, Uint8Array>;
type PackageModel = ReturnType<typeof parseOoxmlPackageModel>;
type Issue = {
  part: string; detail: string; xpath?: string; line?: number; column?: number;
  code?: string; sourcePart?: string; relationshipId?: string; targetMode?: string; target?: string;
};
type Relationship = { id: string; target: string; targetMode: string; resolvedTarget: string; diagnostic?: string };
type Part = { path: string; contentType?: string };
type Omitted = { path: string; reason: 'no-schema' | 'non-xml' | 'relationship-targets-only'; namespace?: string };
type Origin = 'inherited' | 'introduced' | 'unclassified';

// libxml2 accepts incomplete exponents (e.g. "1.5e") as xsd:float.
// Check only the active PML timing tree, never private extension payloads.
const xsdFloat = /^(?:[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?|-?INF|NaN)$/u;
type Element = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
export function validatePptxLexical(part: string, projection: string, emit: (issue: Issue) => void): void {
  if (!projection.includes('fltVal') && !projection.includes('/docPropsVTypes')) return;
  const [root] = childOoxmlElements(parseOoxmlXml(projection, part), undefined, undefined);
  if (root?.name.localName==='Properties') validatePptxCustomContainers(part,root,emit);
  const uri = root?.name.namespaceUri;
  if (!root || (uri !== ns.presentationml && uri !== ns.strictPresentationml)) return;
  const visit = (node: Element, path: string) => {
    const children = childOoxmlElements(node, uri, undefined);
    const seen = new Map<string, number>();
    for (const child of children) {
      const { localName, qualifiedName } = child.name;
      if (localName === 'extLst') continue;
      const number = (seen.get(localName) ?? 0) + 1;
      seen.set(localName, number);
      const xpath = path + '/' + qualifiedName + '[' + number + ']';
      if (localName === 'fltVal') {
        const value = getOoxmlAttribute(child, '', 'val');
        if (typeof value === 'string' && !xsdFloat.test(value.trim())) {
          emit({ part, xpath: xpath + '/@val', detail: 'Invalid timing xsd:float value ' + JSON.stringify(value.slice(0, 128)) });
        }
      } else visit(child, xpath);
    }
  };
  for (const timing of childOoxmlElements(root, uri, 'timing')) {
    visit(timing, '/' + root.name.qualifiedName + '/' + timing.name.qualifiedName);
  }
}

function editionArchive(edition: unknown, family: OoxmlSchemaFamily) {
  if (edition === 'ecma-2016') return;
  if (edition !== 'iso-2026') throw new Error('未知的演示文稿 XML 模式版本。');
  // Only the host can configure the published ZIPs. Never open a path supplied
  // by a document or preview request. The common resolver verifies each digest.
  const directory = process.env.MOKREW_OOXML_2026_SCHEMA_DIR;
  if (!directory) throw new Error('缺少 ISO/IEC 29500:2026 模式附件。请配置 MOKREW_OOXML_2026_SCHEMA_DIR。');
  const label = family === 'strict' ? 'Strict' : 'Transitional';
  return readFileSync(join(directory, 'OfficeOpenXML-XMLSchema-' + label + '.zip'));
}

// This check does not fetch external links. It also works on a package whose
// slide reader would reject a missing target or an unsupported MCE directive.
export function inspectPptxRelationshipTargets(entries: Entries, model: PackageModel, target: string | undefined,
  report: (issue: Issue) => void, signal?: AbortSignal) {
  const checked: string[] = [];
  let internal = 0, external = 0;
  for (const set of model.relationshipSets) {
    if (target && target !== set.relationshipPart) continue;
    signal?.throwIfAborted();
    checked.push(set.relationshipPart);
    let index = 0;
    for (const item of set.relationships) {
      index++;
      const outside = item.targetMode === 'External';
      if (outside) external++;
      else internal++;
      const invalid = item.diagnostic === 'invalid-external-uri' || /%(?![\da-f]{2})/iu.test(item.target);
      const missing = !outside && !entries.has(item.resolvedTarget.replace(/[?#].*$/u, ''));
      if (!invalid && !missing) continue;
      const sourcePart = set.sourcePart || '/';
      report({
        part: set.relationshipPart, sourcePart, relationshipId: item.id,
        target: item.target, targetMode: item.targetMode,
        xpath: '/Relationships/Relationship[' + index + ']/@Target',
        code: invalid ? 'invalid-target-uri' : 'missing-target',
        detail: sourcePart + ' · ' + item.id + ' · ' + (invalid ? 'Target URI 词法错误 ' : '内部目标不存在 ') + item.target,
      });
    }
  }
  inspectPptxThumbnails(entries,model,target,report);
  return { checked, internal, external };
}

function selectedParts(entries: Entries, model: PackageModel, target?: string) {
  const parts: Part[] = [];
  for (const path of entries.keys()) {
    if (target && path !== target) continue;
    parts.push({ path, ...optionalField('contentType', ooxmlContentTypeForPart(model.contentTypes, path)) });
  }
  return parts;
}

function identity(issue: Issue) {
  // Match relationship IDs rather than sibling positions. The latter may shift
  // when a different link in the same relationship part is removed.
  return JSON.stringify([issue.part, issue.relationshipId ?? issue.xpath, issue.code, issue.detail]);
}

// dgm:shape/@r:blip uses the diagram layout's relationship set, not
// that of its slide. Empty strings are the declared no-image default.
function checkLayoutImages(part: string, projection: string, context: PackageModel, family: OoxmlSchemaFamily,
  emit: (issue: Issue) => void) {
  if (!projection.includes('layoutDef') || !projection.includes(':blip=')) return;
  const strict=family==='strict';
  const uri=strict?'http://purl.oclc.org/ooxml/drawingml/diagram':ns.diagram;
  const r=strict?ns.strictRelationshipAttributes:ns.relationshipAttributes;
  const [layout]=childOoxmlElements(parseOoxmlXml(projection,part),uri,'layoutDef');
  if (!layout) return;
  const links: readonly (Relationship & { type:string })[]=context.relationshipSets.find(set=>set.sourcePart===part)?.relationships??[];
  const byId=new Map(links.map(link=>[link.id,link]));
  const visit=(parent:Element,path:string) => {
    const count=new Map<string,number>();
    for (const node of childOoxmlElements(parent,uri,undefined)) {
      const key=node.name.localName;
      count.set(key,(count.get(key)??0)+1);
      const here=path+'/'+node.name.qualifiedName+'['+count.get(key)+']';
      if (key==='shape') {
        const id=getOoxmlAttribute(node,r,'blip');
        if (!id) continue;
        const rel=byId.get(id);
        if (!rel || rel.type!==r+'/image' || (rel.targetMode!=='External' &&
          !ooxmlContentTypeForPart(context.contentTypes,itemAt(rel.resolvedTarget.split(/[?#]/u,1), 0))?.startsWith('image/'))) {
          emit({part,relationshipId:id,xpath:here+'/@r:blip',code:'diagram-layout-image',
            detail:'Diagram layout image reference requires an image relationship owned by the layout'});
        }
      } else if (key!=='extLst') visit(node,here);
    }
  };
  visit(layout,'/'+layout.name.qualifiedName);
}

export async function pptxSchemaReport(entries: Entries, model: PackageModel, family: OoxmlSchemaFamily,
  request: Record<string, unknown>, signal?: AbortSignal, original: Entries = entries) {
  const edition = request.edition ?? 'ecma-2016';
  const iso2026 = editionArchive(edition, family);
  const target = typeof request.part === 'string' && request.part ? request.part : undefined;
  const { validateOoxmlSchema } = await import('@mokrew/document/opc/ooxml/schemaValidation');
  const { graphicDataChecks } = await import('./graphicDataSchema.js');
  const { isVmlDrawing, validateVmlDrawings } = await import('./vmlSchema.js');
  const { mathSchemaChecks } = await import('./mathSchema.js');
  const checks = (context: PackageModel) => {
    const graphicData = graphicDataChecks(family, iso2026, signal);
    const math = mathSchemaChecks(family, iso2026, signal);
    function validateProjection(part: string, projection: string, emit: (issue: Issue) => void, source: ReturnType<typeof parseOoxmlXml>) {
      checkPptxPropertyHost(part,source,context.propertyParts,family==='strict',emit);
      checkLayoutImages(part,projection,context,family,emit);
      graphicData.check(part, projection, emit);
      math.check(part, source, emit);
    }
    return { graphicData: graphicData.report, math: math.report, validateProjection };
  };
  const skippedProperty = (context:PackageModel,path:string,emit:(issue:Issue)=>void) => {
    const metadata: { custom?:string; extended?:string } = context.propertyParts;
    if (path===metadata.custom || path===metadata.extended) {
      emit({part:path,xpath:'/*',detail:'Unrecognized document properties namespace'});
    }
  };
  const current = checks(model);
  const parts = selectedParts(entries, model, target);
  const changed = new Set(parts.filter(({ path }) => {
    const old = original.get(path), now = entries.get(path);
    return !old || !now || old !== now && !Buffer.from(old.buffer, old.byteOffset, old.byteLength).equals(now);
  }).map(part => part.path));
  const pending = new Map<string, number>();
  let overflow = false;
  const compareTargets = changed.size > 0 || original.size !== entries.size;
  if (compareTargets) {
    const before = parseOoxmlPackageModel(original, { allowUnnamedCustomProperties: true, packIri: true });
    const remember = (issue: Issue) => {
      const key = identity(issue);
      if (pending.size < 10000 || pending.has(key)) pending.set(key, (pending.get(key) ?? 0) + 1);
      else overflow = true;
    };
    const selected = selectedParts(original, before, target);
    const previous = selected.filter(part => changed.has(part.path));
    validateVmlDrawings(original, selected, before, family, remember, iso2026, signal);
    validateOoxmlSchema(customXmlSchemaInput(original,previous,family).entries, previous, family, signal, {
      ...optionalField('iso2026', iso2026), onIssue: remember, validateLexical: validatePptxLexical,
      validateProjection: checks(before).validateProjection,
      onSkip(path) { skippedProperty(before,path,remember); },
    });
    inspectPptxDataStores(original, before, family, target, remember);
    inspectPptxRelationshipTargets(original, before, target, remember, signal);
  }
  const issues: (Issue & { origin: Origin })[] = [];
  const origins = { inherited: 0, introduced: 0, unclassified: 0 };
  const invalid = new Set<string>();
  const onIssue = (issue: Issue) => {
    const key = identity(issue);
    const count = pending.get(key) ?? 0;
    // An unchanged relationship can become dangling when a target is removed.
    const compared = issue.relationshipId || issue.code?.startsWith('custom-xml-') ? compareTargets : changed.has(issue.part);
    const origin = !compared || count ? 'inherited' : overflow ? 'unclassified' : 'introduced';
    if (count) pending.set(key, count - 1);
    origins[origin]++;
    invalid.add(issue.part);
    if (issues.length < 100) issues.push({ ...issue, origin });
  };
  const omitted = new Map<string, Omitted>();
  const schemas: Record<string, string> = pptxDictionary();
  const metadata = customXmlSchemaInput(entries,parts,family);
  const xml = validateOoxmlSchema(metadata.entries, parts, family, signal, { ...optionalField('iso2026', iso2026), onIssue, validateLexical: validatePptxLexical,
    validateProjection: current.validateProjection,
    onSchema(path, schema) { schemas[path] = schema; },
    onSkip(path, namespace) {
      omitted.set(path, { path, reason: 'no-schema', ...optionalField('namespace', namespace) });
      skippedProperty(model,path,onIssue);
    },
  });
  const vml = validateVmlDrawings(entries, parts, model, family, onIssue, iso2026, signal);
  inspectPptxDataStores(entries, model, family, target, onIssue);
  const relationships = inspectPptxRelationshipTargets(entries, model, target, onIssue, signal);
  const checked: string[] = [];
  const relationParts = new Set(relationships.checked);
  for (const { path, contentType } of parts) {
    if (relationParts.has(path)) omitted.set(path, { path, reason: 'relationship-targets-only' });
    else if (isVmlDrawing({path,...optionalField('contentType', contentType)})) checked.push(path);
    else if (!contentType?.endsWith('+xml') && !contentType?.endsWith('/xml')) omitted.set(path, { path, reason: 'non-xml' });
    else if (!omitted.has(path)) checked.push(path);
  }
  const issueCount = origins.inherited + origins.introduced + origins.unclassified;
  return {
    ...(metadata.aliases.length ? {customXmlNamespaceProjections:metadata.aliases} : {}),
    family, edition, scope: target ?? 'package', checkedParts: xml.checkedParts + vml.checkedParts, skippedParts: xml.skippedParts,
    invalidParts: invalid.size, issueCount, issues, origins, checked, schemas, omitted: [...omitted.values()], relationships,
    // Only issue a result for the requested checks. A passing XML projection
    // does not establish whole-document conformance or playback fidelity.
    graphicData: current.graphicData, math: current.math, vml,
    verdict: invalid.size ? 'invalid' : current.graphicData.skipped ? 'graphic-payloads-skipped'
      : checked.length ? 'checked-xml-valid' : 'no-matching-xml-schema',
    preservation: origins.introduced || origins.unclassified ? 'review-required' : 'no-new-diagnostics',
  };
}
