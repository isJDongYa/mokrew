// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/package.mjs
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { PptxParseError, pptxParseFailure } from '../parser/diagnostics.js';
import { processPptxMarkup } from '../parser/markup.js';
import { PPTX_MAX_SHAPE_ID, PPTX_MAX_SLIDE_ID } from '../ast/nodeIdentity.js';
import { readPptxRetiredIds } from './identityMarkup.js';
import {
  ooxmlContentTypeForPart,
  parseOoxmlPackageModel,
  resolveOoxmlOfficeDocumentPart,
} from '@mokrew/document/opc/ooxml/packageModel';
import {
  childOoxmlElements,
  firstOoxmlElement,
  getOoxmlAttribute,
  parseOoxmlXml,
} from '@mokrew/document/opc/ooxml/xmlAst';

export const PPTX_TRANSITIONAL_RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const PPTX_STRICT_RELATIONSHIPS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

const MAIN_CONTENT_TYPES = Object.freeze({
  'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml': 'pptx',
  'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml': 'potx',
  'application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml': 'ppsx',
  'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml': 'pptm',
  'application/vnd.ms-powerpoint.template.macroEnabled.main+xml': 'potm',
  'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml': 'ppsm',
});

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

export function resolvePptxPresentationPart(entries, packageModel) {
  return resolveOoxmlOfficeDocumentPart(entries, {
    label: 'PPTX',
    relationshipTypes: [
      `${PPTX_TRANSITIONAL_RELATIONSHIPS}/officeDocument`,
      `${PPTX_STRICT_RELATIONSHIPS}/officeDocument`,
    ],
    contentTypes: Object.keys(MAIN_CONTENT_TYPES),
  }, packageModel);
}

export function inspectPptxPackage(entries) {
  const packageModel = parseOoxmlPackageModel(entries);
  const presentationPart = resolvePptxPresentationPart(entries, packageModel);
  const contentType = ooxmlContentTypeForPart(packageModel.contentTypes, presentationPart);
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
  const slides = childOoxmlElements(slideList ?? root, profile.presentationml, 'sldId')
    .map((element, index) => declaredPresentationPart({
      entries,
      element,
      index,
      label: 'slide',
      expectedKind: 'slide',
      profile,
      relationships: presentationRelationships,
      sourcePart: presentationPart,
      rootLocalName: 'sld',
    }));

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

  const inspectedSlides = slides.map((slide) => inspectSlideDependencies(
    entries,
    packageModel,
    slide,
    profile,
  ));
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
  const auxiliaryMasters = (declared, kind) => {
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
  const detachedThemes = [];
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
    identity: MAIN_CONTENT_TYPES[contentType],
    retiredSlideIds: readPptxRetiredIds(rawRoot, 256, PPTX_MAX_SLIDE_ID),
    documents: Object.freeze({
      presentation: presentationDocument,
    }),
    parts: Object.freeze({
      presentation: presentationPart,
      slides: Object.freeze(inspectedSlides),
      slideMasters: Object.freeze(discoveredMasters.map((master, index) => Object.freeze({
        ...master, layoutPartPaths: Object.freeze(masterDependencies[index].layouts.map(({ partPath }) => partPath)),
        layoutDeclarations: masterDependencies[index].layouts,
      }))),
      slideLayouts: Object.freeze(discoveredLayouts),
      themes: Object.freeze([...themes, ...detachedThemes]),
      notesMasters: Object.freeze(inspectedNotesMasters),
      handoutMasters: Object.freeze(inspectedHandoutMasters),
      ...optionalSingletonParts(entries, presentationRelationships, profile, presentationPart),
    }),
  });
}

function inspectAuxiliaryMasterDependencies(entries, packageModel, master, profile) {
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

function inspectMasterDependencies(entries, packageModel, master, profile) {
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
  const orderedLayouts = new Map(layouts.map(layout => [layout.relationshipId, layout]));
  const declared = declarations.flatMap(element => {
    const relationshipId = getOoxmlAttribute(element, profile.relationshipAttributes, 'id');
    const layout = orderedLayouts.get(relationshipId);
    if (!layout) return [];
    orderedLayouts.delete(relationshipId);
    return [Object.freeze({ ...layout, id: getOoxmlAttribute(element, '', 'id') })];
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

function inspectSlideDependencies(entries, packageModel, slide, profile) {
  const relationships = relationshipsFor(packageModel, slide.partPath);
  assertRelationshipFamily(relationships, profile, slide.partPath);
  const layout = optionalRelationshipPart({
    entries,
    relationships,
    sourcePart: slide.partPath,
    profile,
    kind: 'slideLayout',
    label: `slide layout for ${slide.partPath}`,
    rootLocalName: 'sldLayout',
  });
  let master;
  let theme;
  if (layout) {
    const layoutRelationships = relationshipsFor(packageModel, layout.partPath);
    assertRelationshipFamily(layoutRelationships, profile, layout.partPath);
    master = optionalRelationshipPart({
      entries,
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
        entries,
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
}) {
  const id = getOoxmlAttribute(element, '', 'id') ?? String(index + 1);
  const relationshipId = getOoxmlAttribute(element, profile.relationshipAttributes, 'id') ?? '';
  if (!relationshipId) throw new Error(`PPTX ${label} declaration has no relationship Id`);
  const matches = relationships.filter(({ id: candidate }) => candidate === relationshipId);
  if (matches.length !== 1) throw new PptxParseError({
    code: 'broken-relationship',
    message: `PPTX ${label} relationship is missing or duplicated: ${relationshipId}`,
    location: { partPath: sourcePart, relationshipId },
  });
  const relationship = matches[0];
  const expectedType = `${profile.documentRelationships}/${expectedKind}`;
  if (relationship.type !== expectedType) {
    throw new Error(`PPTX ${label} relationship type is invalid: ${relationship.type}`);
  }
  const partPath = requiredInternalPart(entries, relationship, label, sourcePart);
  const raw = assertPartRoot(entries, partPath, rootLocalName, profile.presentationml);
  return Object.freeze({ id, relationshipId, partPath, ...(expectedKind === 'slide'
    ? { retiredShapeIds: readPptxRetiredIds(raw, 1, PPTX_MAX_SHAPE_ID) } : {}) });
}

function optionalSingletonParts(entries, relationships, profile, sourcePart) {
  const descriptors = [
    ['presentationProperties', 'presProps', 'presentationPr', profile.presentationml],
    ['viewProperties', 'viewProps', 'viewPr', profile.presentationml],
    ['tableStyles', 'tableStyles', 'tblStyleLst', profile.drawingml],
    ['commentAuthors', 'commentAuthors', 'cmAuthorLst', profile.presentationml],
  ];
  return Object.fromEntries(descriptors.flatMap(([property, kind, rootLocalName, rootNamespace]) => {
    const part = optionalRelationshipPart({ entries, relationships, profile, sourcePart, kind, label: property, rootLocalName, rootNamespace });
    return part ? [[property, part]] : [];
  }));
}

function optionalRelationshipPart({ entries, relationships, profile, sourcePart, kind, label, rootLocalName, rootNamespace = profile.presentationml }) {
  const type = `${profile.documentRelationships}/${kind}`;
  const matches = relationships.filter((relationship) => relationship.type === type);
  if (matches.length > 1) throw new Error(`PPTX has multiple ${label} relationships`);
  if (matches.length === 0) return undefined;
  const relationship = matches[0];
  const partPath = requiredInternalPart(entries, relationship, label, sourcePart);
  assertPartRoot(entries, partPath, rootLocalName, rootNamespace);
  return Object.freeze({ relationshipId: relationship.id, partPath });
}

function profileForPresentation(root, partPath) {
  if (root.name.namespaceUri === OOXML_NAMESPACE.presentationml) return TRANSITIONAL_PROFILE;
  if (root.name.namespaceUri === OOXML_NAMESPACE.strictPresentationml) return STRICT_PROFILE;
  throw new Error(`Unsupported PPTX presentation namespace in ${partPath}: ${root.name.namespaceUri || '<empty>'}`);
}

function assertRelationshipFamily(relationships, profile, sourcePart) {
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

function requiredInternalPart(entries, relationship, label, sourcePart) {
  if (relationship.targetMode !== 'Internal') throw new Error(`PPTX ${label} relationship must be internal`);
  if (!entries.has(relationship.resolvedTarget)) {
    throw new PptxParseError({
      code: 'broken-relationship',
      message: `PPTX ${label} relationship target is missing: ${relationship.resolvedTarget}`,
      location: { partPath: sourcePart, relationshipId: relationship.id, target: relationship.target },
    });
  }
  return relationship.resolvedTarget;
}

function assertPartRoot(entries, partPath, localName, namespaceUri) {
  const document = parsePart(entries, partPath);
  const raw = documentRoot(document, localName, partPath);
  const semantic = documentRoot(processPptxMarkup(document, partPath), localName, partPath);
  if (raw.name.namespaceUri !== namespaceUri || semantic.name.namespaceUri !== namespaceUri) {
    throw new Error(`PPTX ${localName} namespace does not match the presentation in ${partPath}`);
  }
  return raw;
}

export function pptxRelationshipsFor(packageModel, sourcePart) {
  return relationshipsFor(packageModel, sourcePart);
}

function relationshipsFor(packageModel, sourcePart) {
  return packageModel.relationshipSets.find(({ sourcePart: candidate }) => candidate === sourcePart)?.relationships ?? [];
}

export function parsePptxPart(entries, partPath) {
  return parsePart(entries, partPath);
}

function parsePart(entries, partPath) {
  try {
    return parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  } catch (cause) {
    throw pptxParseFailure('invalid-markup', cause, { partPath });
  }
}

export function pptxDocumentRoot(document, localName, partPath) {
  return documentRoot(document, localName, partPath);
}

function documentRoot(document, localName, partPath) {
  const root = document.children.find((node) => node.kind === 'element');
  if (!root || root.name.localName !== localName) throw new Error(`PPTX ${localName} root is missing: ${partPath}`);
  return root;
}

function uniqueRecords(records) {
  const seen = new Set();
  return records.filter(({ partPath }) => {
    if (seen.has(partPath)) return false;
    seen.add(partPath);
    return true;
  });
}
