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
import type { PresentationNamespaces } from '../presentationTypes.js';
import type {
  OoxmlArchiveEntries, OoxmlPackageModel, OoxmlPackageRelationship, OoxmlXmlDocument, OoxmlXmlElement,
} from '@mokrew/document/opc/ooxml/index';
import { MAIN_CONTENT_TYPES } from '../ast/packageIdentity.js';
import { pptxOwnerRelationships } from '../ast/sourceGraph.js';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { finishSteps } from '../workSteps.js';
import { PptxParseError, pptxParseFailure, pptxRelationshipHint } from '../parser/diagnostics.js';
import { hasPptxCompatibilityMarkup, processPptxMarkup } from '../parser/markup.js';
import { PPTX_MAX_SHAPE_ID, PPTX_MAX_SLIDE_ID } from '../ast/nodeIdentity.js';
import { readPptxRetiredIds } from './identityMarkup.js';
import {
  ooxmlContentTypeForPart,
  parseOoxmlPackageModelSteps,
  resolveOoxmlOfficeDocumentPart,
} from '@mokrew/document/opc/ooxml/packageModel';
import {
  childOoxmlElements,
  firstOoxmlElement,
  getOoxmlAttribute,
  parseOoxmlXml,
} from '@mokrew/document/opc/ooxml/xmlAst';

export type PptxPackageInspection = ReturnType<typeof inspectPptxPackage>;
export type PptxSlidePart = PptxPackageInspection['parts']['slides'][number];
export type PptxRelatedPart = Readonly<{ relationshipId: string; partPath: string; id?: string }>;

type SlideInspector = (partPath: string, syntax: OoxmlXmlDocument,
  context: { profile: PresentationNamespaces; packageModel: OoxmlPackageModel }) => void;
type VerifiedDependencies = Map<string, { name: string; namespace: string }>;
type PartRequest = {
  entries: OoxmlArchiveEntries;
  profile: PresentationNamespaces;
  relationships: readonly OoxmlPackageRelationship[];
  sourcePart: string;
  label: string;
  rootLocalName: string;
};
type PartDeclaration = PartRequest & {
  element: OoxmlXmlElement;
  index: number;
  expectedKind: string;
  inspectSlide?: SlideInspector;
  packageModel?: OoxmlPackageModel;
};
type RelatedPartRequest = PartRequest & {
  kind: string;
  rootNamespace?: string;
  verifiedDependencies?: VerifiedDependencies;
};

export const PPTX_TRANSITIONAL_RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const PPTX_STRICT_RELATIONSHIPS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

const TRANSITIONAL_PROFILE = Object.freeze({
  conformance: 'transitional',
  presentationml: OOXML_NAMESPACE.presentationml,
  drawingml: OOXML_NAMESPACE.drawingml,
  chart: OOXML_NAMESPACE.chart,
  relationshipAttributes: OOXML_NAMESPACE.relationshipAttributes,
  documentRelationships: PPTX_TRANSITIONAL_RELATIONSHIPS,
});

const STRICT_PROFILE = Object.freeze({
  conformance: 'strict',
  presentationml: OOXML_NAMESPACE.strictPresentationml,
  drawingml: OOXML_NAMESPACE.strictDrawingml,
  chart: OOXML_NAMESPACE.strictChart,
  relationshipAttributes: OOXML_NAMESPACE.strictRelationshipAttributes,
  documentRelationships: PPTX_STRICT_RELATIONSHIPS,
});

export function resolvePptxPresentationPart(entries: OoxmlArchiveEntries, packageModel: OoxmlPackageModel) {
  return resolveOoxmlOfficeDocumentPart(entries, {
    label: 'PPTX',
    relationshipTypes: [
      `${PPTX_TRANSITIONAL_RELATIONSHIPS}/officeDocument`,
      `${PPTX_STRICT_RELATIONSHIPS}/officeDocument`,
    ],
    contentTypes: Object.keys(MAIN_CONTENT_TYPES),
  }, packageModel);
}

export function inspectPptxPackage(entries: OoxmlArchiveEntries, inspectSlide?: SlideInspector) {
  return finishSteps(inspectPptxPackageSteps(entries, inspectSlide));
}

// If OPC rejects an incomplete relationship, the last XML document is
// still available. Locate it without rereading the archive, resolving a
// target, or including external addresses in diagnostic text.
function* readPptxPackageModel(entries: OoxmlArchiveEntries) {
  let partPath: string | undefined, document: ReturnType<typeof parseOoxmlXml> | undefined;
  const readXmlPart = (path: string) => {
    partPath = path;
    document = parseOoxmlXml(readArchiveText(entries, path), path);
    return document;
  };
  try {
    return yield* parseOoxmlPackageModelSteps(entries, { allowUnnamedCustomProperties: true, packIri: true, readXmlPart });
  } catch (cause) {
    if (!document || !(cause instanceof Error) || cause.message !== 'OPC relationship is incomplete: ' + partPath) throw cause;
    const root = (document).children.find((node): node is OoxmlXmlElement => node.kind === 'element'
      && node.name.namespaceUri === OOXML_NAMESPACE.relationships && node.name.localName === 'Relationships');
    if (!root) throw cause;
    for (const item of childOoxmlElements(root, OOXML_NAMESPACE.relationships, 'Relationship')) {
      const id = getOoxmlAttribute(item, undefined, 'Id')?.trim();
      const type = getOoxmlAttribute(item, undefined, 'Type')?.trim();
      const target = getOoxmlAttribute(item, undefined, 'Target');
      if (id && type && target) continue;
      const field = !id ? 'Id' : !type ? 'Type' : 'Target';
      const external = getOoxmlAttribute(item, undefined, 'TargetMode') === 'External';
      throw new PptxParseError({
        code: 'broken-relationship',
        message: cause.message + ' (' + (external ? 'external ' : '') + field + ' missing or empty)' + pptxRelationshipHint(id),
        location: { ...optionalField('partPath', partPath), ...(id ? { relationshipId: id } : {}) },
      }, cause);
    }
    throw cause;
  }
}

export function* inspectPptxPackageSteps(entries: OoxmlArchiveEntries, inspectSlide?: SlideInspector) {
  const packageModel = yield* readPptxPackageModel(entries);
  yield;
  const presentationPart = resolvePptxPresentationPart(entries, packageModel);
  const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, presentationPart);
  const identity = Object.entries(MAIN_CONTENT_TYPES).find(([key]) => key === contentType)?.[1];
  if (!identity) throw new Error('Unsupported PPTX main content type');
  const presentationDocument = parsePart(entries, presentationPart);
  const rawRoot = documentRoot(presentationDocument, 'presentation', presentationPart);
  const profile = profileForPresentation(rawRoot, presentationPart);
  const root = documentRoot(
    processPptxMarkup(presentationDocument, presentationPart),
    'presentation',
    presentationPart,
  );
  const presentationRelationships = relationshipsFor(packageModel, presentationPart);
  assertRelationshipFamily(presentationRelationships, profile, presentationPart);

  const slideList = firstOoxmlElement(root, profile.presentationml, 'sldIdLst');
  const slides: ReturnType<typeof declaredPresentationPart>[] = [];
  const declarations = childOoxmlElements(slideList ?? root, profile.presentationml, 'sldId');
  for (const [index, element] of declarations.entries()) {
    yield;
    slides.push(declaredPresentationPart({
      entries,
      element,
      index,
      label: 'slide',
      expectedKind: 'slide',
      ...optionalField('inspectSlide', inspectSlide),
      packageModel,
      profile,
      relationships: presentationRelationships,
      sourcePart: presentationPart,
      rootLocalName: 'sld',
    }));
  }

  const masterList = firstOoxmlElement(root, profile.presentationml, 'sldMasterIdLst');
  const slideMasters = childOoxmlElements(masterList ?? root, profile.presentationml, 'sldMasterId')
    .map((element, index) => declaredPresentationPart({
      entries,
      element,
      index,
      label: 'slide master',
      expectedKind: 'slideMaster',
      profile,
      relationships: presentationRelationships,
      sourcePart: presentationPart,
      rootLocalName: 'sldMaster',
    }));

  const notesMasterList = firstOoxmlElement(root, profile.presentationml, 'notesMasterIdLst');
  const declaredNotesMasters = childOoxmlElements(notesMasterList ?? root, profile.presentationml, 'notesMasterId')
    .map((element, index) => declaredPresentationPart({
      entries,
      element,
      index,
      label: 'notes master',
      expectedKind: 'notesMaster',
      profile,
      relationships: presentationRelationships,
      sourcePart: presentationPart,
      rootLocalName: 'notesMaster',
    }));

  const handoutMasterList = firstOoxmlElement(root, profile.presentationml, 'handoutMasterIdLst');
  const declaredHandoutMasters = childOoxmlElements(handoutMasterList ?? root, profile.presentationml, 'handoutMasterId')
    .map((element, index) => declaredPresentationPart({
      entries,
      element,
      index,
      label: 'handout master',
      expectedKind: 'handoutMaster',
      profile,
      relationships: presentationRelationships,
      sourcePart: presentationPart,
      rootLocalName: 'handoutMaster',
    }));

  // A deck can have thousands of references to the same layout, master or
  // theme. Reuse only the successful root check in this read-only inspection.
  // Each source relationship still needs its own multiplicity and target check.
  const verifiedDependencies: VerifiedDependencies = new Map<string, { name: string; namespace: string }>();
  const inspectedSlides: ReturnType<typeof inspectSlideDependencies>[] = [];
  for (const slide of slides) {
    yield;
    inspectedSlides.push(inspectSlideDependencies(verifiedDependencies, entries, packageModel, slide, profile));
  }
  const discoveredMasters = uniqueRecords([
    ...slideMasters,
    ...inspectedSlides.flatMap(({ master }) => master ? [master] : []),
  ]);
  const masterDependencies = discoveredMasters.map((master) => inspectMasterDependencies(
    entries,
    packageModel,
    master,
    profile,
  ));
  const discoveredLayouts = uniqueRecords([
    ...inspectedSlides.flatMap(({ layout }) => layout ? [layout] : []),
    ...masterDependencies.flatMap(({ layouts }) => layouts),
  ]);
  const auxiliaryMasters = (declared: PptxRelatedPart[], kind: string) => {
    if (declared.length) return declared;
    const related = optionalRelationshipPart({
      entries, profile, relationships: presentationRelationships, sourcePart: presentationPart, kind, label: kind, rootLocalName: kind,
    });
    return related ? [related] : [];
  };
  const inspectedNotesMasters = auxiliaryMasters(declaredNotesMasters, 'notesMaster').map((master) => inspectAuxiliaryMasterDependencies(
    entries,
    packageModel,
    master,
    profile,
  ));
  const inspectedHandoutMasters = auxiliaryMasters(declaredHandoutMasters, 'handoutMaster').map((master) => inspectAuxiliaryMasterDependencies(
    entries,
    packageModel,
    master,
    profile,
  ));
  const themes = uniqueRecords([
    ...inspectedSlides.flatMap(({ theme }) => theme ? [theme] : []),
    ...masterDependencies.flatMap(({ theme }) => theme ? [theme] : []),
    ...inspectedNotesMasters.flatMap(({ theme }) => theme ? [theme] : []),
    ...inspectedHandoutMasters.flatMap(({ theme }) => theme ? [theme] : []),
  ]);
  const knownThemes = new Set(themes.map(theme => theme.partPath));
  const detachedThemes: Readonly<{ partPath: string }>[] = [];
  for (const partPath of entries.keys()) {
    if (knownThemes.has(partPath) || ooxmlContentTypeForPart(packageModel.contentTypes, partPath)
      !== 'application/vnd.openxmlformats-officedocument.theme+xml') continue;
    try {
      assertPartRoot(entries, partPath, 'theme', profile.drawingml);
      detachedThemes.push(Object.freeze({ partPath }));
    } catch { /* Keep an unreferenced malformed theme in the source archive. */ }
  }

  return Object.freeze({
    packageModel,
    profile,
    contentType,
    identity,
    retiredSlideIds: readPptxRetiredIds(rawRoot, 256, PPTX_MAX_SLIDE_ID),
    documents: Object.freeze({
      presentation: presentationDocument,
    }),
    parts: Object.freeze({
      presentation: presentationPart,
      slides: Object.freeze(inspectedSlides),
      slideMasters: Object.freeze(discoveredMasters.map((master, index: number) => Object.freeze({
        ...master, layoutPartPaths: Object.freeze(itemAt(masterDependencies, index).layouts.map(({ partPath }) => partPath)),
        layoutDeclarations: itemAt(masterDependencies, index).layouts,
      }))),
      slideLayouts: Object.freeze(discoveredLayouts),
      themes: Object.freeze([...themes, ...detachedThemes]),
      notesMasters: Object.freeze(inspectedNotesMasters),
      handoutMasters: Object.freeze(inspectedHandoutMasters),
      ...optionalSingletonParts(entries, presentationRelationships, profile, presentationPart),
    }),
  });
}

function inspectAuxiliaryMasterDependencies(entries: OoxmlArchiveEntries, packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes' | 'propertyParts' | 'specialParts'>, master: PptxRelatedPart, profile: PresentationNamespaces) {
  const relationships = relationshipsFor(packageModel, master.partPath);
  assertRelationshipFamily(relationships, profile, master.partPath);
  const theme = optionalRelationshipPart({
    entries,
    relationships,
    sourcePart: master.partPath,
    profile,
    kind: 'theme',
    label: `theme for ${master.partPath}`,
    rootLocalName: 'theme',
    rootNamespace: profile.drawingml,
  });
  return Object.freeze({
    ...master,
    relationships: Object.freeze(relationships),
    ...(theme ? { theme } : {}),
  });
}

function inspectMasterDependencies(entries: OoxmlArchiveEntries, packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes' | 'propertyParts' | 'specialParts'>, master: PptxRelatedPart, profile: PresentationNamespaces) {
  const relationships = relationshipsFor(packageModel, master.partPath);
  assertRelationshipFamily(relationships, profile, master.partPath);
  const layouts = relationships
    .filter(({ type }) => type === `${profile.documentRelationships}/slideLayout`)
    .map((relationship) => {
      const partPath = requiredInternalPart(entries, relationship, `slide layout for ${master.partPath}`, master.partPath);
      assertPartRoot(entries, partPath, 'sldLayout', profile.presentationml);
      return Object.freeze({ relationshipId: relationship.id, partPath });
    });
  const masterRoot = documentRoot(processPptxMarkup(parsePart(entries, master.partPath), master.partPath), 'sldMaster', master.partPath);
  const declarations = childOoxmlElements(firstOoxmlElement(masterRoot, profile.presentationml, 'sldLayoutIdLst') ?? masterRoot,
    profile.presentationml, 'sldLayoutId');
  const orderedLayouts = new Map<string, PptxRelatedPart>(layouts.map(layout => [layout.relationshipId, layout]));
  const declared = declarations.flatMap(element => {
    const relationshipId = getOoxmlAttribute(element, profile.relationshipAttributes, 'id');
    if (!relationshipId) return [];
    const layout = orderedLayouts.get(relationshipId);
    if (!layout) return [];
    orderedLayouts.delete(relationshipId);
    return [Object.freeze({ ...layout, ...optionalField('id', getOoxmlAttribute(element, '', 'id')) })];
  });
  const theme = optionalRelationshipPart({
    entries,
    relationships,
    sourcePart: master.partPath,
    profile,
    kind: 'theme',
    label: `theme for ${master.partPath}`,
    rootLocalName: 'theme',
    rootNamespace: profile.drawingml,
  });
  return Object.freeze({ layouts: Object.freeze([...declared, ...orderedLayouts.values()]), ...(theme ? { theme } : {}) });
}

function inspectSlideDependencies(verifiedDependencies: VerifiedDependencies, entries: OoxmlArchiveEntries, packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes' | 'propertyParts' | 'specialParts'>, slide: ReturnType<typeof declaredPresentationPart>, profile: PresentationNamespaces) {
  const relationships = relationshipsFor(packageModel, slide.partPath);
  assertRelationshipFamily(relationships, profile, slide.partPath);
  const layout = optionalRelationshipPart({
    verifiedDependencies, entries,
    relationships,
    sourcePart: slide.partPath,
    profile,
    kind: 'slideLayout',
    label: `slide layout for ${slide.partPath}`,
    rootLocalName: 'sldLayout',
  });
  let master: Readonly<{ relationshipId: string; partPath: string }> | undefined;
  let theme: Readonly<{ relationshipId: string; partPath: string }> | undefined;
  if (layout) {
    const layoutRelationships = relationshipsFor(packageModel, layout.partPath);
    assertRelationshipFamily(layoutRelationships, profile, layout.partPath);
    master = optionalRelationshipPart({
      verifiedDependencies, entries,
      relationships: layoutRelationships,
      sourcePart: layout.partPath,
      profile,
      kind: 'slideMaster',
      label: `slide master for ${layout.partPath}`,
      rootLocalName: 'sldMaster',
    });
    if (master) {
      const masterRelationships = relationshipsFor(packageModel, master.partPath);
      assertRelationshipFamily(masterRelationships, profile, master.partPath);
      theme = optionalRelationshipPart({
        verifiedDependencies, entries,
        relationships: masterRelationships,
        sourcePart: master.partPath,
        profile,
        kind: 'theme',
        label: `theme for ${master.partPath}`,
        rootLocalName: 'theme',
        rootNamespace: profile.drawingml,
      });
    }
  }
  return Object.freeze({
    ...slide,
    relationships: Object.freeze(relationships),
    ...(layout ? { layout } : {}),
    ...(master ? { master } : {}),
    ...(theme ? { theme } : {}),
  });
}

function declaredPresentationPart({
  entries,
  element,
  index,
  label,
  expectedKind,
  profile,
  relationships,
  sourcePart,
  rootLocalName,
  inspectSlide,
  packageModel,
}: PartDeclaration) {
  const id = getOoxmlAttribute(element, '', 'id') ?? String(index + 1);
  const relationshipId = getOoxmlAttribute(element, profile.relationshipAttributes, 'id') ?? '';
  if (!relationshipId) throw new Error(`PPTX ${label} declaration has no relationship Id`);
  const matches = relationships.filter(({ id: candidate }: { id: string }) => candidate === relationshipId);
  if (matches.length !== 1) throw new PptxParseError({
    code: 'broken-relationship',
    message: `PPTX ${label} relationship is missing or duplicated: ${relationshipId}`
      + (expectedKind === 'slide' ? ` (slide ${index + 1}, id ${id})` : ''),
    location: { partPath: sourcePart, relationshipId },
  });
  const relationship = itemAt(matches, 0);
  const expectedType = `${profile.documentRelationships}/${expectedKind}`;
  if (relationship.type !== expectedType) {
    throw new Error(`PPTX ${label} relationship type is invalid: ${relationship.type}`);
  }
  const detail = expectedKind === 'slide' ? ` (slide ${index + 1}, id ${id}, ${relationshipId})` : '';
  const partPath = requiredInternalPart(entries, relationship, label, sourcePart, detail);
  const syntax = parsePart(entries, partPath);
  const raw = assertPartRoot(entries, partPath, rootLocalName, profile.presentationml, syntax);
  if (expectedKind === 'slide' && packageModel) inspectSlide?.(partPath, syntax, { profile, packageModel });
  return Object.freeze({ id, relationshipId, partPath, ...(expectedKind === 'slide'
    ? { retiredShapeIds: readPptxRetiredIds(raw, 1, PPTX_MAX_SHAPE_ID) } : {}) });
}

function optionalSingletonParts(entries: OoxmlArchiveEntries, relationships: readonly OoxmlPackageRelationship[], profile: PresentationNamespaces, sourcePart: string) {
  const descriptors = [
    ['presentationProperties', 'presProps', 'presentationPr', profile.presentationml],
    ['viewProperties', 'viewProps', 'viewPr', profile.presentationml],
    ['tableStyles', 'tableStyles', 'tblStyleLst', profile.drawingml],
    ['commentAuthors', 'commentAuthors', 'cmAuthorLst', profile.presentationml],
  ] as const;
  const parts: Partial<Record<typeof descriptors[number][0], PptxRelatedPart>> = {};
  for (const [property, kind, rootLocalName, rootNamespace] of descriptors) {
    const part = optionalRelationshipPart({ entries, relationships, profile, sourcePart, kind, label: property, rootLocalName, rootNamespace });
    if (part) parts[property] = part;
  }
  return parts;
}

function optionalRelationshipPart({ entries, relationships, profile, sourcePart, kind, label, rootLocalName,
  rootNamespace = profile.presentationml, verifiedDependencies }: RelatedPartRequest) {
  const type = `${profile.documentRelationships}/${kind}`;
  const matches = relationships.filter((relationship) => relationship.type === type);
  if (matches.length > 1) throw new Error(`PPTX has multiple ${label} relationships`);
  if (matches.length === 0) return undefined;
  const relationship = itemAt(matches, 0);
  const partPath = requiredInternalPart(entries, relationship, label, sourcePart);
  const verified = verifiedDependencies?.get(partPath);
  if (!verified || verified.name !== rootLocalName || verified.namespace !== rootNamespace) {
    assertPartRoot(entries, partPath, rootLocalName, rootNamespace);
    verifiedDependencies?.set(partPath, { name: rootLocalName, namespace: rootNamespace });
  }
  return Object.freeze({ relationshipId: relationship.id, partPath });
}

function profileForPresentation(root: OoxmlXmlElement, partPath: string) {
  if (root.name.namespaceUri === OOXML_NAMESPACE.presentationml) return TRANSITIONAL_PROFILE;
  if (root.name.namespaceUri === OOXML_NAMESPACE.strictPresentationml) return STRICT_PROFILE;
  throw new Error(`Unsupported PPTX presentation namespace in ${partPath}: ${root.name.namespaceUri || '<empty>'}`);
}

function assertRelationshipFamily(relationships: readonly OoxmlPackageRelationship[], profile: PresentationNamespaces, sourcePart: string): void {
  const governed = new Set([
    'officeDocument', 'slide', 'slideMaster', 'slideLayout', 'notesMaster', 'notesSlide',
    'handoutMaster', 'theme', 'presProps', 'viewProps', 'tableStyles', 'comments',
    'commentAuthors', 'image', 'chart', 'diagramData', 'diagramLayout', 'diagramQuickStyle',
    'diagramColors', 'audio', 'video', 'media', 'oleObject', 'package', 'hyperlink',
  ]);
  for (const relationship of relationships) {
    const kind = relationship.type.slice(relationship.type.lastIndexOf('/') + 1);
    if (!governed.has(kind)) continue;
    const standardFamily = relationship.type.startsWith(`${PPTX_TRANSITIONAL_RELATIONSHIPS}/`)
      || relationship.type.startsWith(`${PPTX_STRICT_RELATIONSHIPS}/`);
    if (standardFamily && !relationship.type.startsWith(`${profile.documentRelationships}/`)) {
      const label = profile.conformance === 'strict' ? 'Strict' : 'Transitional';
      throw new Error(`PPTX relationship namespace does not match the ${label} presentation in ${sourcePart}: ${relationship.type}`);
    }
  }
}

function requiredInternalPart(entries: OoxmlArchiveEntries, relationship: OoxmlPackageRelationship, label: string, sourcePart: string, detail = ''): string {
  if (relationship.targetMode !== 'Internal') throw new Error(`PPTX ${label} relationship must be internal`);
  if (!entries.has(relationship.resolvedTarget)) {
    throw new PptxParseError({
      code: 'broken-relationship',
      message: `PPTX ${label} relationship target is missing: ${relationship.resolvedTarget}${detail}`,
      location: { partPath: sourcePart, relationshipId: relationship.id, target: relationship.target },
    });
  }
  return relationship.resolvedTarget;
}

function assertPartRoot(entries: OoxmlArchiveEntries, partPath: string, localName: string, namespaceUri: string, document = parsePart(entries, partPath)) {
  const raw = documentRoot(document, localName, partPath);
  const semantic = hasPptxCompatibilityMarkup(document)
    ? documentRoot(processPptxMarkup(document, partPath), localName, partPath) : raw;
  if (raw.name.namespaceUri !== namespaceUri || semantic.name.namespaceUri !== namespaceUri) {
    throw new Error(`PPTX ${localName} namespace does not match the presentation in ${partPath}`);
  }
  return raw;
}

export function pptxRelationshipsFor(packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes'>, sourcePart: string) {
  return relationshipsFor(packageModel, sourcePart);
}

function relationshipsFor(packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes'>, sourcePart: string) {
  return pptxOwnerRelationships(packageModel, sourcePart);
}

export function parsePptxPart(entries: OoxmlArchiveEntries, partPath: string) {
  return parsePart(entries, partPath);
}

function parsePart(entries: OoxmlArchiveEntries, partPath: string): OoxmlXmlDocument {
  try {
    return parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  } catch (cause) {
    throw pptxParseFailure('invalid-markup', cause, { partPath });
  }
}

export function pptxDocumentRoot(document: OoxmlXmlDocument, localName: string, partPath: string) {
  return documentRoot(document, localName, partPath);
}

function documentRoot(document: OoxmlXmlDocument, localName: string, partPath: string): OoxmlXmlElement {
  const root = document.children.find((node) => node.kind === 'element');
  if (!root || root.name.localName !== localName) throw new Error(`PPTX ${localName} root is missing: ${partPath}`);
  return root;
}

function uniqueRecords(records: PptxRelatedPart[]) {
  const seen = new Set<string>();
  return records.filter(({ partPath }) => {
    if (seen.has(partPath)) return false;
    seen.add(partPath);
    return true;
  });
}
