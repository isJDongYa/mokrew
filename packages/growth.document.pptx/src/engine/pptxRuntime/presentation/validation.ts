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
import { itemAt } from '@mokrew/contracts/field-values';
import { pptxOwnerRelationships } from '../ast/sourceGraph.js';
import type { OoxmlArchiveEntries, OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import type { PptxPackageInspection } from './package.js';
import type { PresentationNamespaces } from '../presentationTypes.js';
import type { PptxOpaqueMarkup } from '../ast/opaqueMarkup.js';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { hasPptxCompatibilityMarkup } from '../parser/markup.js';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import {
  getOoxmlAttribute,
  parseOoxmlXml,
  visitOoxmlElements,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { PPTX_REVISION_INFO_RELATIONSHIP } from './collaborationMetadata.js';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import { PptxParseError, pptxParseFailure, pptxRelationshipHint } from '../parser/diagnostics.js';
import { pptxLocalReferenceId, pptxTimingNodeReference, pptxTimingTargetReference } from '../ast/timingReferences.js';

type DrawingContext = { packageModel: Parameters<typeof pptxRelationshipsFor>[0]; profile: PresentationNamespaces };
type IdentityConflict = { code: 'duplicate-shape-id'; shapeId: string; partPath: string; message: string };
type LocalReference = { id: string; valid: Set<string>; role: string; element: string; subshape?: boolean };
type Source = Parameters<typeof pptxOwnerRelationships>[0] & { opaqueMarkup?: readonly PptxOpaqueMarkup[] };

// Opening can retain an otherwise readable slide with ambiguous native
// drawing IDs. Saving, imports and generated packages still use strict checks.
export function validatePptxPackageForOpen(entries: OoxmlArchiveEntries, inspection: PptxPackageInspection) {
  validateRelationshipTargets(entries, inspection, true);
  const pending = validateSlideDeclarations(inspection);
  const conflicts: IdentityConflict[] = [];
  const record = (conflict: IdentityConflict) => conflicts.push(conflict);
  // The full parser visits the original syntax of every declared slide.
  // Consume it immediately, with the same strict MCE projection as before.
  // No document-wide cache of raw or projected slide trees is retained.
  return {
    inspectSlide(partPath: string, syntax: OoxmlXmlDocument) {
      if (!pending.has(partPath)) return;
      try {
        validateLocalDrawingReferences(entries, partPath, inspection, record, syntax);
        pending.delete(partPath);
      } catch (cause) {
        // Keep reference diagnostics distinct from XML syntax failures.
        throw pptxParseFailure('invalid-presentation', cause, {});
      }
    },
    finish() {
      if (pending.size) throw new Error('PPTX slide was not validated: ' + pending.values().next().value);
      return conflicts;
    },
  };
}

export function validatePptxPackageForSave(entries: OoxmlArchiveEntries, slideBindings?: ReadonlyMap<string, { partPath: string; relationshipId: string }>, source?: Source, rewritten?: ReadonlySet<PptxOpaqueMarkup>) {
  // Check the newly materialized bytes, including unchanged slides. Reuse each
  // page's syntax only for the duration of its own root and reference checks.
  // Preserve the precedence of package and declaration errors over local errors.
  let localFailure: { cause: unknown } | undefined;
  const validated = new Set<string>();
  const inspection = inspectPptxPackage(entries, (partPath, syntax, context) => {
    if (localFailure) return;
    try {
      validateLocalDrawingReferences(entries, partPath, context, undefined, syntax);
      validated.add(partPath);
    } catch (cause) {
      localFailure = { cause };
    }
  });
  validateRelationshipTargets(entries, inspection, false);
  if (source) for (const record of source.opaqueMarkup ?? []) {
    if (!entries.has(record.partPath) || rewritten?.has(record)) continue;
    for (const id of record.relationshipIds) {
      const original = pptxOwnerRelationships(source, record.partPath).find(link => link.id === id);
      const saved = pptxRelationshipsFor(inspection.packageModel, record.partPath).find(link => link.id === id);
      // A paired 3D model can already have a missing relationship, leaving
      // its fallback picture as the only active drawing. Editing that picture
      // must preserve the unresolved reference, never add or retarget it.
      if (!original && !saved && record.kind === 'inactive-compatibility-branch' &&
          record.modelSourceIds?.includes(id)) continue;
      if (!original || !saved || original.type !== saved.type || original.targetMode !== saved.targetMode ||
          original.target !== saved.target || original.resolvedTarget !== saved.resolvedTarget) {
        throw new Error('PPTX 编译会改变保留扩展的关系。' + record.partPath + ' ' + id);
      }
    }
  }
  const declared = validateSlideDeclarations(inspection);
  if (slideBindings?.size) {
    const pages = new Map(inspection.parts.slides.map(slide => [slide.id, slide]));
    for (const [id, target] of slideBindings) {
      const declared = pages.get(id);
      if (!declared || declared.relationshipId !== target.relationshipId || declared.partPath !== target.partPath) {
        throw new Error('PPTX compiled slide identity differs from the presentation AST: ' + id);
      }
    }
  }
  if (localFailure) throw localFailure.cause;
  for (const path of declared) {
    if (!validated.has(path)) throw new Error('PPTX slide was not validated: ' + path);
  }
  return Object.freeze({
    conformance: inspection.profile.conformance,
    presentationPart: inspection.parts.presentation,
    slides: inspection.parts.slides.length,
  });
}

function validateRelationshipTargets(entries: OoxmlArchiveEntries, inspection: PptxPackageInspection, opening: boolean) {
  // A single resave can leave many slide-specific relationships dangling.
  // Report a bounded list, preserving the first location used by existing readers.
  const missing: { sourcePart: string; partPath: string; relationshipId: string; target: string; resolvedTarget: string }[] = [];
  let count = 0;
  for (const set of inspection.packageModel.relationshipSets) {
    for (const relationship of set.relationships) {
      if (relationship.targetMode !== 'Internal') continue;
      const target = relationship.resolvedTarget.replace(/[?#].*$/u, '');
      if (!entries.has(target)) {
        // Missing optional revision history or an image need not hide readable slides.
        // Saving still requires a complete archive. Never relax validation of
        // slide, master, theme or unknown relationship types.
        if (opening && relationship.type === PPTX_REVISION_INFO_RELATIONSHIP
          && target && set.sourcePart === inspection.parts.presentation) continue;
        if (opening && relationship.type === inspection.profile.documentRelationships + '/image'
          && target && inspection.parts.slides.some(slide => slide.partPath === set.sourcePart)) continue;
        count++;
        if (missing.length < 128) missing.push({
          sourcePart: set.sourcePart, partPath: set.relationshipPart, relationshipId: relationship.id,
          target: relationship.target, resolvedTarget: target,
        });
        continue;
      }
      if (!count && !ooxmlContentTypeForPart(inspection.packageModel.contentTypes, target)) {
        throw new Error(`PPTX relationship target has no content type: ${target}`);
      }
    }
  }
  if (count) {
    const { sourcePart, partPath, relationshipId, target, resolvedTarget } = itemAt(missing, 0);
    const summary = count > 1 ? ` (missing targets for ${count} relationships)` : '';
    throw new PptxParseError({
      code: 'broken-relationship',
      message: `PPTX relationship target is missing from ${sourcePart || '<package>'}: ${resolvedTarget}${summary}` + pptxRelationshipHint(relationshipId),
      location: { partPath, relationshipId, target },
      missingTargetCount: count, missingTargets: missing,
    });
  }
}

function validateSlideDeclarations(inspection: PptxPackageInspection) {
  const ids = new Set<string>();
  const relationshipIds = new Set<string>();
  const targets = new Set<string>();
  for (const slide of inspection.parts.slides) {
    if (ids.has(slide.id)) throw new Error(`PPTX presentation has duplicate slide Id: ${slide.id}`);
    if (relationshipIds.has(slide.relationshipId)) throw new Error(`PPTX presentation reuses a slide relationship Id: ${slide.relationshipId}`);
    if (targets.has(slide.partPath)) throw new Error(`PPTX presentation declares the same slide part more than once: ${slide.partPath}`);
    ids.add(slide.id);
    relationshipIds.add(slide.relationshipId);
    targets.add(slide.partPath);
  }
  return targets;
}

// A subSp token can name a VML subshape (ECMA-376 §19.5.77). Only
// consult drawings attached to this slide, never an unrelated slide or
// a global pool of VML IDs. Other timing and connector IDs stay local.
function legacySubshapeIds(entries: OoxmlArchiveEntries, partPath: string, inspection: DrawingContext) {
  const ids = new Set<string>();
  if (inspection.profile.conformance !== 'transitional') return ids;
  const names = new Set(['shape','group','rect','roundrect','oval','polyline','line','curve','arc','image']);
  for (const rel of pptxRelationshipsFor(inspection.packageModel,partPath)) {
    if (rel.type !== inspection.profile.documentRelationships+'/vmlDrawing' || rel.targetMode !== 'Internal') continue;
    const path = rel.resolvedTarget;
    if (!entries.has(path)) continue;
    const tree = parseOoxmlXml(readArchiveText(entries,path),path);
    visitOoxmlElements(tree, element => {
      if (element.name.namespaceUri !== 'urn:schemas-microsoft-com:vml' || !names.has(element.name.localName)) return;
      const id = getOoxmlAttribute(element,'urn:schemas-microsoft-com:office:office','spid') || getOoxmlAttribute(element,'','id');
      if (id) ids.add(id);
    });
  }
  return ids;
}

function validateLocalDrawingReferences(entries: OoxmlArchiveEntries, partPath: string, inspection: DrawingContext, reportConflict: ((conflict: IdentityConflict) => void) | undefined, syntax: OoxmlXmlDocument) {
  const { profile } = inspection;
  const raw = syntax;
  const document = hasPptxCompatibilityMarkup(raw)
    ? processMarkupCompatibility(raw, SUPPORTED_PPTX_NAMESPACES, { validateOrder:true, ignorePreservation:true })
    : raw;
  const shapeIds = new Set<string>();
  const timeIds = new Set<string>();
  const references: LocalReference[] = [];
  const attribute = (element: OoxmlXmlElement, field: string) => pptxLocalReferenceId(getOoxmlAttribute(element, undefined, field));
  visitOoxmlElements(document, element => {
    const { namespaceUri, localName } = element.name;
    if (namespaceUri === profile.presentationml && localName === 'cNvPr') {
      const id = attribute(element, 'id');
      if (!id) throw new Error(`PPTX non-visual shape properties have no Id in ${partPath}`);
      if (shapeIds.has(id)) {
        if (!reportConflict) throw new Error(`PPTX slide has duplicate shape Id ${id}: ${partPath}`);
        reportConflict({ code: 'duplicate-shape-id', shapeId: id, partPath, message: '幻灯片包含重复对象 ID ' + id + '，当前文稿只能检查。' });
      }
      shapeIds.add(id);
    }
    if (namespaceUri === profile.presentationml && localName === 'cTn') {
      const id = attribute(element, 'id');
      if (id) timeIds.add(id);
    }
    const shapeId = namespaceUri === profile.drawingml && ['stCxn', 'endCxn'].includes(localName)
      ? attribute(element, 'id') : pptxTimingTargetReference(element, profile.presentationml);
    const timeId = pptxTimingNodeReference(element, profile.presentationml);
    if (shapeId) references.push({ id:shapeId, valid:shapeIds, role:'shape', element:element.name.qualifiedName,
      subshape:namespaceUri===profile.presentationml && localName==='subSp' });
    if (timeId) references.push({ id:timeId, valid:timeIds, role:'time node', element:element.name.qualifiedName });
  });
  let legacy: Set<string> | undefined;
  for (const reference of references) {
    if (reference.valid.has(reference.id)) continue;
    if (reference.subshape && (legacy ??= legacySubshapeIds(entries,partPath,inspection)).has(reference.id)) continue;
    throw new PptxParseError({
      code:'broken-relationship',
      message:`PPTX ${reference.element} references a missing local ${reference.role} ${reference.id}: ${partPath}`,
      location:{ partPath, target:reference.id, element:reference.element },
    });
  }
}
