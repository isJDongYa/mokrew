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
import type { OoxmlEntrySource } from '@mokrew/document/opc/ooxml/index';
import { projectCoreProperties } from '../opc/coreProperties.js';
import { readDocxPackageModel } from '../opc/xmlPolicy.js';
import { inspectOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readWordAuxiliary } from './wordAuxiliary.js';
import { docxXmlPartLocations, type DocxXmlPart } from '../ast/xmlPart.js';
import { findMissingDocxTargets, type MissingDocxTarget } from '../opc/missingTargets.js';

export function readWordPackage(entries: OoxmlEntrySource, readXmlPart?: (path: string) => DocxXmlPart) {
  const { model, parts, documentPart, contentType, identity } = readDocxPackageModel(entries, readXmlPart);
  const missingTargets = locateMissingTargets(findMissingDocxTargets(entries, model.relationshipSets), readXmlPart);
  const invalidExternalUris: Array<{ part: string; id: string; target: string }> = [];
  for (const { relationshipPart, relationships } of model.relationshipSets) {
    for (const relationship of relationships) {
      if (relationship.diagnostic === 'invalid-external-uri') {
        invalidExternalUris.push({ part: relationshipPart, id: relationship.id, target: relationship.target });
      }
    }
  }
  const corePath = model.propertyParts.core;
  const metadata = corePath && readXmlPart ? projectCoreProperties(readXmlPart(corePath)) : undefined;
  return { documentPart, identity, contentType, parts, missingTargets, invalidExternalUris,
    signatureInspection: inspectOoxmlDigitalSignatures(entries, model),
    auxiliary: readWordAuxiliary(entries, documentPart, model, readXmlPart?.(documentPart), readXmlPart), ...model,
    properties: {...model.properties, ...(metadata && {core:metadata.core})},
    ...(metadata ? {coreDiagnostics:metadata.issues} : {}) };
}

function locateMissingTargets(targets: readonly MissingDocxTarget[], readXmlPart?: (path: string) => DocxXmlPart) {
  if (!readXmlPart) return targets;
  const namespace = OOXML_NAMESPACE.relationships;
  const byPart = new Map<string, Map<string, { start: number; end: number }>>();
  return targets.map(target => {
    let spans = byPart.get(target.part);
    if (!spans) {
      spans = new Map<string, { start: number; end: number; }>();
      byPart.set(target.part, spans);
      const part = readXmlPart(target.part);
      const locations = docxXmlPartLocations(part);
      const root = childOoxmlElements(part.tree, namespace, 'Relationships')[0];
      if (locations && root) for (const node of childOoxmlElements(root, namespace, 'Relationship')) {
        const id = getOoxmlAttribute(node, '', 'Id');
        const span = locations.get(node);
        if (id && span) spans.set(id, span);
      }
    }
    const sourceSpan = spans.get(target.id);
    return sourceSpan ? { ...target, sourceSpan } : target;
  });
}
