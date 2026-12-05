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
import { inspectPptxPackage } from './package.js';
import { PptxParseError } from '../parser/diagnostics.js';

export function validatePptxPackageForSave(entries, inspection = inspectPptxPackage(entries)) {
  validateRelationshipTargets(entries, inspection);
  validateSlideDeclarations(inspection);
  for (const slide of inspection.parts.slides) validateShapeIds(entries, slide.partPath, inspection.profile.presentationml);
  return Object.freeze({
    conformance: inspection.profile.conformance,
    presentationPart: inspection.parts.presentation,
    slides: inspection.parts.slides.length,
  });
}

function validateRelationshipTargets(entries, inspection) {
  for (const set of inspection.packageModel.relationshipSets) {
    for (const relationship of set.relationships) {
      if (relationship.targetMode !== 'Internal') continue;
      const target = relationship.resolvedTarget.replace(/[?#].*$/u, '');
      if (!entries.has(target)) {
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

function validateShapeIds(entries, partPath, presentationNamespace) {
  const raw = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const document = processMarkupCompatibility(raw, SUPPORTED_PPTX_NAMESPACES, { validateOrder: true, ignorePreservation: true });
  const ids = new Set();
  visitOoxmlElements(document, (element) => {
    if (element.name.namespaceUri !== presentationNamespace || element.name.localName !== 'cNvPr') return;
    const id = getOoxmlAttribute(element, undefined, 'id');
    if (!id) throw new Error(`PPTX non-visual shape properties have no Id in ${partPath}`);
    if (ids.has(id)) throw new Error(`PPTX slide has duplicate shape Id ${id}: ${partPath}`);
    ids.add(id);
  });
}
