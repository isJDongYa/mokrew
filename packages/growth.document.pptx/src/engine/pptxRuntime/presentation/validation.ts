// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/validation.mjs
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import {
  getOoxmlAttribute,
  parseOoxmlXml,
  visitOoxmlElements,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { PPTX_REVISION_INFO_RELATIONSHIP } from './collaborationMetadata.js';
import { inspectPptxPackage } from './package.js';
import { PptxParseError } from '../parser/diagnostics.js';
import { pptxLocalReferenceId, pptxTimingNodeReference, pptxTimingTargetReference } from '../ast/timingReferences.js';

// Opening can retain an otherwise readable slide with ambiguous native
// drawing IDs. Saving, imports and generated packages still use strict checks.
export function validatePptxPackageForOpen(entries, inspection) {
  const conflicts = [];
  validatePackage(entries, inspection, conflict => conflicts.push(conflict));
  return conflicts;
}

export function validatePptxPackageForSave(entries, inspection = inspectPptxPackage(entries)) {
  return validatePackage(entries, inspection);
}

function validatePackage(entries, inspection, reportConflict) {
  validateRelationshipTargets(entries, inspection, !!reportConflict);
  validateSlideDeclarations(inspection);
  for (const slide of inspection.parts.slides) validateLocalDrawingReferences(entries, slide.partPath, inspection.profile, reportConflict);
  return Object.freeze({
    conformance: inspection.profile.conformance,
    presentationPart: inspection.parts.presentation,
    slides: inspection.parts.slides.length,
  });
}

function validateRelationshipTargets(entries, inspection, opening) {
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
        throw new PptxParseError({
          code: 'broken-relationship',
          message: `PPTX relationship target is missing from ${set.sourcePart || '<package>'}: ${target}`,
          location: { partPath: set.relationshipPart, relationshipId: relationship.id, target: relationship.target },
        });
      }
      if (!ooxmlContentTypeForPart(inspection.packageModel.contentTypes, target)) {
        throw new Error(`PPTX relationship target has no content type: ${target}`);
      }
    }
  }
}

function validateSlideDeclarations(inspection) {
  const ids = new Set();
  const relationshipIds = new Set();
  const targets = new Set();
  for (const slide of inspection.parts.slides) {
    if (ids.has(slide.id)) throw new Error(`PPTX presentation has duplicate slide Id: ${slide.id}`);
    if (relationshipIds.has(slide.relationshipId)) throw new Error(`PPTX presentation reuses a slide relationship Id: ${slide.relationshipId}`);
    if (targets.has(slide.partPath)) throw new Error(`PPTX presentation declares the same slide part more than once: ${slide.partPath}`);
    ids.add(slide.id);
    relationshipIds.add(slide.relationshipId);
    targets.add(slide.partPath);
  }
}

function validateLocalDrawingReferences(entries, partPath, profile, reportConflict) {
  const raw = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const document = processMarkupCompatibility(raw, SUPPORTED_PPTX_NAMESPACES, { validateOrder:true, ignorePreservation:true });
  const shapeIds = new Set();
  const timeIds = new Set();
  const references = [];
  const attribute = (element, field) => pptxLocalReferenceId(getOoxmlAttribute(element, undefined, field));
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
    if (shapeId) references.push({ id:shapeId, valid:shapeIds, role:'shape', element:element.name.qualifiedName });
    if (timeId) references.push({ id:timeId, valid:timeIds, role:'time node', element:element.name.qualifiedName });
  });
  for (const reference of references) {
    if (reference.valid.has(reference.id)) continue;
    throw new PptxParseError({
      code:'broken-relationship',
      message:`PPTX ${reference.element} references a missing local ${reference.role} ${reference.id}: ${partPath}`,
      location:{ partPath, target:reference.id, element:reference.element },
    });
  }
}
