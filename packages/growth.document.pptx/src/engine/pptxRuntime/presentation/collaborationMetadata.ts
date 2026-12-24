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
import type { OoxmlArchiveEntries, OoxmlPackageModel, OoxmlXmlElement, OoxmlXmlParent } from '@mokrew/document/opc/ooxml/index';
import { slideBaseMonikers } from '../parser/slideBaseMonikers.js';
import { readArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import {
  childOoxmlElements,
  getOoxmlAttribute,
  parseOoxmlXml,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { pptxRelationshipsFor } from './package.js';

export const PPTX_REVISION_INFO_RELATIONSHIP = 'http://schemas.microsoft.com/office/2015/10/relationships/revisionInfo';
export const PPTX_REVISION_INFO_CONTENT_TYPE = 'application/vnd.ms-powerpoint.revisioninfo+xml';
export const PPTX_CHANGES_INFO_RELATIONSHIP = 'http://schemas.microsoft.com/office/2016/11/relationships/changesInfo';
export const PPTX_CHANGES_INFO_CONTENT_TYPE = 'application/vnd.ms-powerpoint.changesinfo+xml';

const UINT32_MAX = 4_294_967_295;
const INT32_MIN = -2_147_483_648;
const INT32_MAX = 2_147_483_647;
const ST_GUID = /^\{[0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/iu;
const DOCUMENT_CHANGE_TYPES = new Set([
  'undo', 'redo', 'ext', 'custSel', 'mod', 'addSld', 'delSld', 'modSld', 'sldOrd',
  'addMainMaster', 'delMainMaster', 'modMainMaster', 'mainMasterOrd',
  'addSection', 'delSection', 'modSection', 'addCmAuthor', 'delCmAuthor', 'modCmAuthor',
  'replTag', 'delTag', 'addCustShow', 'delCustShow', 'modCustShow', 'modNotesMaster',
  'modHandout', 'modShowInfo', 'addOsfTaskPaneApp', 'delOsfTaskPaneApp', 'setSldSz',
  'modRtl', 'modChgInfo',
]);
const SLIDE_CHANGE_TYPES = new Set([
  'addSp', 'delSp', 'modSp', 'spOrd', 'new', 'add', 'del', 'mod', 'ord', 'replId',
  'modTransition', 'modMedia', 'setBg', 'setFolMasterAnim', 'setFolMasterObjs',
  'modClrScheme', 'addAnim', 'delAnim', 'modAnim', 'replTag', 'delTag', 'setClrOvrMap',
  'delDesignElem', 'modShow', 'addCm', 'delCm', 'modCm', 'chgLayout', 'modNotes',
  'modNotesTx', 'setSldSyncInfo', 'newSectionLinks',
]);
const MASTER_CHANGE_TYPES = new Set([
  'addSp', 'delSp', 'modSp', 'spOrd', 'new', 'add', 'del', 'mod', 'ord', 'replId',
  'modTransition', 'modMedia', 'setBg', 'setFolMasterAnim', 'setFolMasterObjs',
  'modClrScheme', 'addAnim', 'delAnim', 'modAnim', 'replTag', 'delTag', 'setClrOvrMap',
  'delDesignElem', 'modShow', 'addSldLayout', 'delSldLayout', 'modSldLayout', 'sldLayoutOrd',
]);
const SLIDE_LAYOUT_CHANGE_TYPES = new Set([
  'addSp', 'delSp', 'modSp', 'spOrd', 'new', 'add', 'del', 'mod', 'ord', 'replId',
  'modTransition', 'modMedia', 'setBg', 'setFolMasterAnim', 'setFolMasterObjs',
  'modClrScheme', 'addAnim', 'delAnim', 'modAnim', 'replTag', 'delTag', 'setClrOvrMap',
  'delDesignElem', 'modShow',
]);
const COMMENT_CHANGE_TYPES = new Set(['add', 'del', 'mod', 'replId']);
const COMMENT_AUTHOR_CHANGE_TYPES = new Set(['add', 'del', 'mod', 'replId']);
const COMMENT_V2_MONIKER = 'http://schemas.microsoft.com/office/powerpoint/2019/9/main/command';
const COMMENT_V2_COMMAND = 'http://schemas.microsoft.com/office/powerpoint/2022/06/main/command';
const COMMENT_REPLY_V2_CHANGE_TYPES = new Set(['add', 'del', 'mod', 'modRxn']);
const COMMENT_V2_CHANGE_TYPES = new Set([...COMMENT_REPLY_V2_CHANGE_TYPES, 'modTsk']);
const COMMON_OBJECT_CHANGE_TYPES = ['add', 'del', 'mod', 'ord', 'topLvl', 'modVis', 'replST', 'delST', 'replId'];
const OBJECT_CHANGE_SPECS = Object.freeze({
  spChg: objectChangeSpec('shape', 'spMkLst', 'spMk', ['modCrop']),
  grpChg: objectChangeSpec('group', 'grpSpMkLst', 'grpSpMk'),
  graphicFrameChg: objectChangeSpec('graphicFrame', 'graphicFrameMkLst', 'graphicFrameMk', ['modGraphic']),
  picChg: objectChangeSpec('picture', 'picMkLst', 'picMk', ['modCrop']),
  inkChg: objectChangeSpec('ink', 'inkMkLst', 'inkMk', ['reco', 'modStrokes']),
  cxnChg: objectChangeSpec('connector', 'cxnSpMkLst', 'cxnSpMk'),
});

type CollaborationPartRequest = Readonly<{
  contentType: string;
  label: string;
  relationshipType: string;
}>;
type SlideMonikerTarget = Readonly<{ slideId: string; creationId?: number }>;
type MasterMonikerTarget = Readonly<{ masterId: string; creationId?: number }>;
type SlideLayoutMonikerTarget = Readonly<{ masterId: string; masterCreationId?: number;
  slideLayoutId: string; creationId?: number }>;
type DrawingObjectParent =
  | Readonly<{ kind: 'slide'; target: SlideMonikerTarget }>
  | Readonly<{ kind: 'master'; target: MasterMonikerTarget }>
  | Readonly<{ kind: 'layout'; target: SlideLayoutMonikerTarget }>;
type ObjectChangeSpec = Readonly<{
  kind: string;
  label: string;
  monikerListName: string;
  monikerName: string;
  types: ReadonlySet<string>;
}>;
type OrderedChildDescriptor = readonly [namespaceUri: string, localName: string, order: number];

export function parsePptxRevisionInfo(entries: OoxmlArchiveEntries, packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes' | 'propertyParts' | 'specialParts'>, presentationPart: string) {
  const partPath = resolveCollaborationPart(entries, packageModel as OoxmlPackageModel, presentationPart, {
    contentType: PPTX_REVISION_INFO_CONTENT_TYPE,
    label: 'revision information',
    relationshipType: PPTX_REVISION_INFO_RELATIONSHIP,
  });
  if (!partPath) return undefined;

  const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const root = document.children.find((node) => node.kind === 'element');
  if (!root || root.name.localName !== 'revInfo') {
    throw new Error(`PPTX revInfo root is missing: ${partPath}`);
  }
  if (root.name.namespaceUri !== OOXML_NAMESPACE.powerpoint2015Revision) {
    throw new Error(`PPTX revision information namespace is invalid: ${root.name.namespaceUri || '<empty>'}`);
  }

  const revisionLists = childOoxmlElements(root, OOXML_NAMESPACE.powerpoint2015Revision, 'revLst');
  const extensionLists = childOoxmlElements(root, OOXML_NAMESPACE.powerpoint2015Revision, 'extLst');
  if (revisionLists.length > 1) throw new Error('PPTX revision information has multiple revision lists');
  if (extensionLists.length > 1) throw new Error('PPTX revision information has multiple extension lists');
  assertRevisionInfoChildren(root);

  const clients = revisionLists.length === 0
    ? []
    : childOoxmlElements(itemAt(revisionLists, 0), OOXML_NAMESPACE.powerpoint2015Revision, 'client')
      .map(parseClientRevision);
  assertRevisionListChildren(revisionLists[0]);

  return Object.freeze({
    partPath,
    clients: Object.freeze(clients),
    hasExtensions: extensionLists.length === 1,
  });
}

export function parsePptxChangesInfo(entries: OoxmlArchiveEntries, packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes' | 'propertyParts' | 'specialParts'>, presentationPart: string) {
  const partPath = resolveCollaborationPart(entries, packageModel as OoxmlPackageModel, presentationPart, {
    contentType: PPTX_CHANGES_INFO_CONTENT_TYPE,
    label: 'changes information',
    relationshipType: PPTX_CHANGES_INFO_RELATIONSHIP,
  });
  if (!partPath) return undefined;

  const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const root = document.children.find((node) => node.kind === 'element');
  if (!root || root.name.localName !== 'chgInfo') {
    throw new Error(`PPTX chgInfo root is missing: ${partPath}`);
  }
  if (root.name.namespaceUri !== OOXML_NAMESPACE.powerpoint2013Command) {
    throw new Error(`PPTX changes information namespace is invalid: ${root.name.namespaceUri || '<empty>'}`);
  }
  const listElements = root.children.filter((node) => node.kind === 'element');
  for (const element of listElements) {
    if (element.name.namespaceUri !== OOXML_NAMESPACE.powerpoint2013Command || element.name.localName !== 'docChgLst') {
      throw new Error(`PPTX changes information child is invalid: ${element.name.qualifiedName}`);
    }
  }
  return Object.freeze({
    partPath,
    changeLists: Object.freeze(listElements.map(parseDocumentChangeList)),
    ...slideBaseMonikers(listElements as Parameters<typeof slideBaseMonikers>[0]),
  });
}

function resolveCollaborationPart(entries: OoxmlArchiveEntries, packageModel: OoxmlPackageModel, presentationPart: string, {
  contentType,
  label,
  relationshipType,
}: CollaborationPartRequest) {
  const matches = pptxRelationshipsFor(packageModel, presentationPart)
    .filter(({ type }) => type === relationshipType);
  if (matches.length > 1) throw new Error(`PPTX has multiple ${label} relationships`);
  if (matches.length === 0) return undefined;
  const relationship = itemAt(matches, 0);
  if (relationship.targetMode !== 'Internal') {
    throw new Error(`PPTX ${label} relationship must be internal`);
  }
  const partPath = relationship.resolvedTarget;
  if (!entries.has(partPath)) {
    // A missing revision log has no authority to supply client or version data.
    // OPC inspection still records the broken target and compilation refuses it.
    if (relationshipType === PPTX_REVISION_INFO_RELATIONSHIP) return undefined;
    throw new Error(`PPTX ${label} relationship target is missing: ${partPath}`);
  }
  const actualContentType = ooxmlContentTypeForPart(packageModel.contentTypes, partPath);
  if (actualContentType !== contentType) {
    throw new Error(`PPTX ${label} content type is invalid: ${actualContentType ?? '<missing>'}`);
  }
  if (pptxRelationshipsFor(packageModel, partPath).length > 0) {
    throw new Error(`PPTX ${label} part must not have relationships`);
  }
  return partPath;
}

function parseDocumentChangeList(element: OoxmlXmlElement) {
  const children = orderedChildren(element, [
    [OOXML_NAMESPACE.drawing2013Command, 'chgData', 0],
    [OOXML_NAMESPACE.powerpoint2013Command, 'docChg', 1],
    [OOXML_NAMESPACE.presentationml, 'extLst', 2],
  ], 'change list');
  const metadataNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.drawing2013Command, 'chgData');
  const extensionNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.presentationml, 'extLst');
  if (metadataNodes.length > 1) throw new Error('PPTX changes information change list has multiple metadata elements');
  if (extensionNodes.length > 1) throw new Error('PPTX changes information change list has multiple extension lists');
  const metadata = metadataNodes[0] ? parseChangesData(metadataNodes[0]) : undefined;
  return Object.freeze({
    ...(metadata ? { metadata } : {}),
    documentChanges: Object.freeze(
      matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'docChg')
        .map(parseDocumentChange),
    ),
    hasExtensions: extensionNodes.length === 1,
  });
}

function parseDocumentChange(element: OoxmlXmlElement) {
  const types = requiredChangeTypes(element, DOCUMENT_CHANGE_TYPES, 'document');
  const children = orderedChildren(element, [
    [OOXML_NAMESPACE.drawing2013Command, 'chgData', 0],
    [OOXML_NAMESPACE.powerpoint2013Command, 'docMkLst', 1],
    [OOXML_NAMESPACE.powerpoint2013Command, 'sldChg', 2],
    [OOXML_NAMESPACE.powerpoint2013Command, 'sldMasterChg', 3],
    [OOXML_NAMESPACE.powerpoint2013Command, 'cmAuthorChg', 4],
    [OOXML_NAMESPACE.presentationml, 'extLst', 5],
  ], 'document change');
  const metadataNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.drawing2013Command, 'chgData');
  const monikerNodes = matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'docMkLst');
  const extensionNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.presentationml, 'extLst');
  if (metadataNodes.length > 1) throw new Error('PPTX changes information document change has multiple metadata elements');
  if (monikerNodes.length !== 1) throw new Error('PPTX changes information document moniker list is required');
  if (extensionNodes.length > 1) throw new Error('PPTX changes information document change has multiple extension lists');
  parseDocumentMonikerList(itemAt(monikerNodes, 0));
  const metadata = metadataNodes[0] ? parseChangesData(metadataNodes[0]) : undefined;
  return Object.freeze({
    types: Object.freeze(types),
    ...(metadata ? { metadata } : {}),
    slideChanges: Object.freeze(
      matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'sldChg')
        .map(parseSlideChange),
    ),
    masterChanges: Object.freeze(
      matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'sldMasterChg')
        .map(parseMasterChange),
    ),
    commentAuthorChanges: Object.freeze(
      matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'cmAuthorChg')
        .map(parseCommentAuthorChange),
    ),
    hasExtensions: extensionNodes.length === 1,
  });
}

function parseSlideChange(element: OoxmlXmlElement) {
  const types = requiredChangeTypes(element, SLIDE_CHANGE_TYPES, 'slide');
  const children = orderedChildren(element, [
    [OOXML_NAMESPACE.drawing2013Command, 'chgData', 0],
    [OOXML_NAMESPACE.powerpoint2013Command, 'sldMkLst', 1],
    [OOXML_NAMESPACE.drawing2013Command, 'spChg', 2],
    [OOXML_NAMESPACE.drawing2013Command, 'grpChg', 3],
    [OOXML_NAMESPACE.drawing2013Command, 'graphicFrameChg', 4],
    [OOXML_NAMESPACE.drawing2013Command, 'picChg', 5],
    [OOXML_NAMESPACE.drawing2013Command, 'inkChg', 6],
    [OOXML_NAMESPACE.drawing2013Command, 'cxnChg', 7],
    [OOXML_NAMESPACE.powerpoint2013Command, 'cmChg', 8],
    [OOXML_NAMESPACE.presentationml, 'extLst', 9],
  ], 'slide change');
  const metadataNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.drawing2013Command, 'chgData');
  const monikerNodes = matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'sldMkLst');
  const extensionNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.presentationml, 'extLst');
  assertOptionalSingleton(metadataNodes, 'slide change metadata');
  assertRequiredSingleton(monikerNodes, 'slide moniker list');
  assertOptionalSingleton(extensionNodes, 'slide change extension list');
  const metadata = metadataNodes[0] ? parseChangesData(metadataNodes[0]) : undefined;
  const target = parseSlideMonikerList(itemAt(monikerNodes, 0));
  const modernComments = extensionNodes.flatMap((extensionList: OoxmlXmlParent) => (
    childOoxmlElements(extensionList, OOXML_NAMESPACE.presentationml, 'ext').flatMap(extension => (
      childOoxmlElements(extension, COMMENT_V2_COMMAND, 'cmChg').map(comment => parseCommentV2Change(comment, target))
    ))
  ));
  return Object.freeze({
    types: Object.freeze(types),
    ...(metadata ? { metadata } : {}),
    target,
    objectChanges: Object.freeze(parseDrawingObjectChanges(children, { kind: 'slide', target })),
    comments: Object.freeze(
      matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'cmChg')
        .map(element => parseCommentChange(element, target)),
    ),
    ...(modernComments.length ? { modernComments: Object.freeze(modernComments) } : {}),
    hasExtensions: extensionNodes.length === 1,
  });
}

function parseMasterChange(element: OoxmlXmlElement) {
  const types = requiredChangeTypes(element, MASTER_CHANGE_TYPES, 'master');
  const children = orderedChildren(element, [
    [OOXML_NAMESPACE.drawing2013Command, 'chgData', 0],
    [OOXML_NAMESPACE.powerpoint2013Command, 'sldMasterMkLst', 1],
    [OOXML_NAMESPACE.drawing2013Command, 'spChg', 2],
    [OOXML_NAMESPACE.drawing2013Command, 'grpChg', 3],
    [OOXML_NAMESPACE.drawing2013Command, 'graphicFrameChg', 4],
    [OOXML_NAMESPACE.drawing2013Command, 'picChg', 5],
    [OOXML_NAMESPACE.drawing2013Command, 'inkChg', 6],
    [OOXML_NAMESPACE.drawing2013Command, 'cxnChg', 7],
    [OOXML_NAMESPACE.powerpoint2013Command, 'sldLayoutChg', 8],
    [OOXML_NAMESPACE.presentationml, 'extLst', 9],
  ], 'master change');
  const metadataNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.drawing2013Command, 'chgData');
  const monikerNodes = matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'sldMasterMkLst');
  const extensionNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.presentationml, 'extLst');
  assertOptionalSingleton(metadataNodes, 'master change metadata');
  assertRequiredSingleton(monikerNodes, 'master moniker list');
  assertOptionalSingleton(extensionNodes, 'master change extension list');
  const metadata = metadataNodes[0] ? parseChangesData(metadataNodes[0]) : undefined;
  const target = parseMasterMonikerList(itemAt(monikerNodes, 0));
  return Object.freeze({
    types: Object.freeze(types),
    ...(metadata ? { metadata } : {}),
    target,
    objectChanges: Object.freeze(parseDrawingObjectChanges(children, { kind: 'master', target })),
    slideLayoutChanges: Object.freeze(
      matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'sldLayoutChg')
        .map((child) => parseSlideLayoutChange(child, target)),
    ),
    hasExtensions: extensionNodes.length === 1,
  });
}

function parseSlideLayoutChange(element: OoxmlXmlElement, masterTarget: MasterMonikerTarget) {
  const types = requiredChangeTypes(element, SLIDE_LAYOUT_CHANGE_TYPES, 'slide layout');
  const children = orderedChildren(element, [
    [OOXML_NAMESPACE.drawing2013Command, 'chgData', 0],
    [OOXML_NAMESPACE.powerpoint2013Command, 'sldLayoutMkLst', 1],
    [OOXML_NAMESPACE.drawing2013Command, 'spChg', 2],
    [OOXML_NAMESPACE.drawing2013Command, 'grpChg', 3],
    [OOXML_NAMESPACE.drawing2013Command, 'graphicFrameChg', 4],
    [OOXML_NAMESPACE.drawing2013Command, 'picChg', 5],
    [OOXML_NAMESPACE.drawing2013Command, 'inkChg', 6],
    [OOXML_NAMESPACE.drawing2013Command, 'cxnChg', 7],
    [OOXML_NAMESPACE.presentationml, 'extLst', 8],
  ], 'slide layout change');
  const metadataNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.drawing2013Command, 'chgData');
  const monikerNodes = matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'sldLayoutMkLst');
  const extensionNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.presentationml, 'extLst');
  assertOptionalSingleton(metadataNodes, 'slide layout change metadata');
  assertRequiredSingleton(monikerNodes, 'slide layout moniker list');
  assertOptionalSingleton(extensionNodes, 'slide layout change extension list');
  const metadata = metadataNodes[0] ? parseChangesData(metadataNodes[0]) : undefined;
  const target = parseSlideLayoutMonikerList(itemAt(monikerNodes, 0), masterTarget);
  return Object.freeze({
    types: Object.freeze(types),
    ...(metadata ? { metadata } : {}),
    target,
    objectChanges: Object.freeze(parseDrawingObjectChanges(children, { kind: 'layout', target })),
    hasExtensions: extensionNodes.length === 1,
  });
}

function parseCommentAuthorChange(element: OoxmlXmlElement) {
  const types = requiredChangeTypes(element, COMMENT_AUTHOR_CHANGE_TYPES, 'comment author');
  const children = orderedChildren(element, [
    [OOXML_NAMESPACE.drawing2013Command, 'chgData', 0],
    [OOXML_NAMESPACE.powerpoint2013Command, 'cmAuthorMkLst', 1],
    [OOXML_NAMESPACE.presentationml, 'extLst', 2],
  ], 'comment author change');
  const metadataNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.drawing2013Command, 'chgData');
  const monikerNodes = matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'cmAuthorMkLst');
  const extensionNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.presentationml, 'extLst');
  assertOptionalSingleton(metadataNodes, 'comment author change metadata');
  assertRequiredSingleton(monikerNodes, 'comment author moniker list');
  assertOptionalSingleton(extensionNodes, 'comment author change extension list');
  const metadata = metadataNodes[0] ? parseChangesData(metadataNodes[0]) : undefined;
  return Object.freeze({
    types: Object.freeze(types),
    ...(metadata ? { metadata } : {}),
    target: parseCommentAuthorMonikerList(itemAt(monikerNodes, 0)),
    hasExtensions: extensionNodes.length === 1,
  });
}

function parseCommentChange(element: OoxmlXmlElement, slideTarget: SlideMonikerTarget) {
  const types = requiredChangeTypes(element, COMMENT_CHANGE_TYPES, 'comment');
  const children = orderedChildren(element, [
    [OOXML_NAMESPACE.drawing2013Command, 'chgData', 0],
    [OOXML_NAMESPACE.powerpoint2013Command, 'cmMkLst', 1],
    [OOXML_NAMESPACE.presentationml, 'extLst', 2],
  ], 'comment change');
  const metadataNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.drawing2013Command, 'chgData');
  const monikerNodes = matchingChildren(children, OOXML_NAMESPACE.powerpoint2013Command, 'cmMkLst');
  const extensionNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.presentationml, 'extLst');
  assertOptionalSingleton(metadataNodes, 'comment change metadata');
  assertRequiredSingleton(monikerNodes, 'comment moniker list');
  assertOptionalSingleton(extensionNodes, 'comment change extension list');
  const metadata = metadataNodes[0] ? parseChangesData(metadataNodes[0]) : undefined;
  const target = parseCommentMonikerList(itemAt(monikerNodes, 0));
  assertParentMoniker(target.slideId, target.slideCreationId, slideTarget.slideId, slideTarget.creationId,
    'comment moniker slide');
  return Object.freeze({
    types: Object.freeze(types),
    ...(metadata ? { metadata } : {}),
    target,
    hasExtensions: extensionNodes.length === 1,
  });
}

type CommentV2Change = Readonly<{
  types: readonly string[];
  target: ReturnType<typeof parseCommentV2Monikers>;
  metadata?: ReturnType<typeof parseChangesData>;
  replies?: readonly CommentV2Change[];
  hasExtensions: boolean;
}>;

function parseCommentV2Change(element: OoxmlXmlElement, slideTarget: SlideMonikerTarget, parentCommentId?: string): CommentV2Change {
  const isReply = parentCommentId !== undefined;
  const label = isReply ? 'modern comment reply' : 'modern comment';
  const monikerName = isReply ? 'cmRplyMkLst' : 'cmMkLst';
  const types = requiredChangeTypes(element, isReply ? COMMENT_REPLY_V2_CHANGE_TYPES : COMMENT_V2_CHANGE_TYPES, label);
  const layout: OrderedChildDescriptor[] = [
    [OOXML_NAMESPACE.drawing2013Command, 'chgData', 0],
    [COMMENT_V2_MONIKER, monikerName, 1],
    [OOXML_NAMESPACE.presentationml, 'extLst', 3],
  ];
  if (!isReply) layout.push([COMMENT_V2_COMMAND, 'cmRplyChg', 2]);
  const children = orderedChildren(element, layout, `${label} change`);
  const monikers = matchingChildren(children, COMMENT_V2_MONIKER, monikerName);
  const metadata = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.drawing2013Command, 'chgData');
  const extensions = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.presentationml, 'extLst');
  assertRequiredSingleton(monikers, `${label} moniker list`);
  assertOptionalSingleton(metadata, `${label} change metadata`);
  assertOptionalSingleton(extensions, `${label} change extension list`);
  const target = parseCommentV2Monikers(itemAt(monikers, 0), slideTarget, parentCommentId);
  const replies = matchingChildren(children, COMMENT_V2_COMMAND, 'cmRplyChg');
  return Object.freeze({
    types: Object.freeze(types),
    target,
    ...(metadata[0] ? { metadata: parseChangesData(metadata[0]) } : {}),
    ...(!isReply ? { replies: Object.freeze(replies.map(reply => parseCommentV2Change(reply, slideTarget, target.commentId))) } : {}),
    hasExtensions: extensions.length === 1,
  });
}

function parseCommentV2Monikers(element: OoxmlXmlElement, slideTarget: SlideMonikerTarget, parentCommentId?: string) {
  const isReply = parentCommentId !== undefined;
  const monikers = element.children.filter(node => node.kind === 'element');
  const [document, slide, comment, reply] = monikers;
  const label = isReply ? 'modern comment reply' : 'modern comment';
  if (!document || !slide || !comment || monikers.length !== (isReply ? 4 : 3)
      || document.name.namespaceUri !== OOXML_NAMESPACE.powerpoint2013Command || document.name.localName !== 'docMk'
      || slide.name.namespaceUri !== OOXML_NAMESPACE.powerpoint2013Command || slide.name.localName !== 'sldMk'
      || comment.name.namespaceUri !== COMMENT_V2_MONIKER || comment.name.localName !== 'cmMK'
      || isReply && (!reply || reply.name.namespaceUri !== COMMENT_V2_MONIKER || reply.name.localName !== 'cmRplyMk')
      || monikers.some((node: OoxmlXmlElement) => node.children.some(child => child.kind === 'element'))) {
    throw new Error(`PPTX changes information ${label} moniker list is invalid`);
  }
  const slideId = requiredUnsignedId(slide, 'sldId', `${label} moniker slide id`);
  const slideCreationId = optionalUnsignedNumber(slide, 'cId', `${label} moniker slide creation id`);
  assertParentMoniker(slideId, slideCreationId, slideTarget.slideId, slideTarget.creationId, `${label} moniker slide`);
  const commentId = requiredCommentV2Id(comment, 'modern comment');
  if (isReply && commentId.toUpperCase() !== parentCommentId.toUpperCase()) {
    throw new Error('PPTX changes information reply moniker does not match its parent comment');
  }
  return Object.freeze(compact({
    slideId,
    slideCreationId,
    commentId,
    ...(isReply && reply ? { replyId: requiredCommentV2Id(reply, label) } : {}),
  }));
}

function requiredCommentV2Id(element: OoxmlXmlElement, label: string) {
  const id = getOoxmlAttribute(element, undefined, 'id');
  if (!id || !ST_GUID.test(id)) throw new TypeError(`PPTX changes information ${label} moniker id is not an ST_Guid: ${id}`);
  return id;
}

function requiredChangeTypes(element: OoxmlXmlElement, allowed: Set<string>, label: string) {
  const rawTypes = getOoxmlAttribute(element, undefined, 'chg');
  if (rawTypes === undefined) {
    throw new TypeError(`PPTX changes information ${label} change types are required`);
  }
  const types = rawTypes.trim() ? rawTypes.trim().split(/\s+/u) : [];
  for (const type of types) {
    if (!allowed.has(type)) {
      throw new TypeError(`PPTX changes information ${label} change type is invalid: ${type}`);
    }
  }
  return types;
}

function objectChangeSpec(kind: string, monikerListName: string, monikerName: string, extraTypes: readonly string[] = []) {
  return Object.freeze({
    kind,
    label: kind === 'graphicFrame' ? 'graphic frame' : kind,
    monikerListName,
    monikerName,
    types: new Set([...COMMON_OBJECT_CHANGE_TYPES, ...extraTypes]),
  });
}

function parseDrawingObjectChanges(children: OoxmlXmlElement[], parent: DrawingObjectParent) {
  return children
    // MS-PPTX §5.3 declares the change element in pc, with its type
    // and moniker list in ac. Also retain older producers' ac elements.
    .filter(({ name }) => ([OOXML_NAMESPACE.powerpoint2013Command, OOXML_NAMESPACE.drawing2013Command] as readonly string[]).includes(name.namespaceUri)
      && Object.hasOwn(OBJECT_CHANGE_SPECS, name.localName))
    .map((element) => parseDrawingObjectChange(element, parent));
}

function parseDrawingObjectChange(element: OoxmlXmlElement, parent: DrawingObjectParent) {
  const spec = OBJECT_CHANGE_SPECS[element.name.localName as keyof typeof OBJECT_CHANGE_SPECS];
  const types = requiredChangeTypes(element, spec.types, spec.label);
  const children = orderedChildren(element, [
    [OOXML_NAMESPACE.drawing2013Command, 'chgData', 0],
    [OOXML_NAMESPACE.drawing2013Command, spec.monikerListName, 1],
    [OOXML_NAMESPACE.drawingml, 'extLst', 2],
  ], `${spec.label} change`);
  const metadataNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.drawing2013Command, 'chgData');
  const monikerNodes = matchingChildren(children, OOXML_NAMESPACE.drawing2013Command, spec.monikerListName);
  const extensionNodes = matchingOwnedChangeChildren(element, children, OOXML_NAMESPACE.drawingml, 'extLst');
  assertOptionalSingleton(metadataNodes, `${spec.label} change metadata`);
  assertRequiredSingleton(monikerNodes, `${spec.label} moniker list`);
  assertOptionalSingleton(extensionNodes, `${spec.label} change extension list`);
  const metadata = metadataNodes[0] ? parseChangesData(metadataNodes[0]) : undefined;
  return Object.freeze({
    kind: spec.kind,
    types: Object.freeze(types),
    ...(metadata ? { metadata } : {}),
    target: parseDrawingObjectMonikerList(itemAt(monikerNodes, 0), spec, parent),
    hasExtensions: extensionNodes.length === 1,
  });
}

function parseDrawingObjectMonikerList(element: OoxmlXmlElement, spec: ObjectChangeSpec, parent: DrawingObjectParent) {
  const baseNames = (parent.kind as string) === 'slide'
    ? ['sldMk']
    : (parent.kind as string) === 'layout' ? ['sldMasterMk', 'sldLayoutMk'] : ['sldMasterMk'];
  const children = element.children.filter((node) => node.kind === 'element');
  const presentationNames = ['docMk', ...baseNames];
  const object = itemAt(children, presentationNames.length);
  const valid = children.length === presentationNames.length + 1
    && presentationNames.every((localName, index) => (
      itemAt(children, index).name.namespaceUri === OOXML_NAMESPACE.powerpoint2013Command
      && itemAt(children, index).name.localName === localName
    ))
    && object.name.namespaceUri === OOXML_NAMESPACE.drawing2013Command
    && object.name.localName === spec.monikerName;
  if (!valid || children.some((child: OoxmlXmlElement) => child.children.some((node) => node.kind === 'element'))) {
    throw new Error(`PPTX changes information ${spec.label} moniker list is invalid`);
  }
  const creationId = getOoxmlAttribute(object, undefined, 'creationId');
  if (creationId !== undefined && !ST_GUID.test(creationId)) {
    throw new TypeError(`PPTX changes information ${spec.label} moniker creation id is not an ST_Guid: ${creationId}`);
  }
  const parentTarget = drawingObjectParentTarget(children, spec, parent);
  return Object.freeze(compact({
    ...parentTarget,
    objectId: requiredUnsignedId(object, 'id', `${spec.label} moniker object id`),
    creationId,
  }));
}

function drawingObjectParentTarget(children: OoxmlXmlElement[], spec: ObjectChangeSpec, parent: DrawingObjectParent) {
  if (parent.kind === 'slide') {
    const slide = itemAt(children, 1);
    const slideId = requiredUnsignedId(slide, 'sldId', `${spec.label} moniker slide id`);
    const slideCreationId = optionalUnsignedNumber(slide, 'cId', `${spec.label} moniker slide creation id`);
    assertParentMoniker(slideId, slideCreationId, parent.target.slideId, parent.target.creationId, `${spec.label} moniker slide`);
    return { slideId, slideCreationId };
  }
  const master = itemAt(children, 1);
  const masterId = requiredUnsignedId(master, 'sldId', `${spec.label} moniker master id`);
  const masterCreationId = optionalUnsignedNumber(master, 'cId', `${spec.label} moniker master creation id`);
  const expectedMasterCreationId = parent.kind === 'layout'
    ? parent.target.masterCreationId
    : parent.target.creationId;
  assertParentMoniker(masterId, masterCreationId, parent.target.masterId, expectedMasterCreationId, `${spec.label} moniker master`);
  if (parent.kind === 'master') return { masterId, masterCreationId };

  const layout = itemAt(children, 2);
  const slideLayoutId = requiredUnsignedId(layout, 'sldId', `${spec.label} moniker slide layout id`);
  const slideLayoutCreationId = optionalUnsignedNumber(layout, 'cId', `${spec.label} moniker slide layout creation id`);
  assertParentMoniker(
    slideLayoutId,
    slideLayoutCreationId,
    parent.target.slideLayoutId,
    parent.target.creationId,
    `${spec.label} moniker slide layout`,
  );
  return { masterId, masterCreationId, slideLayoutId, slideLayoutCreationId };
}

function assertParentMoniker(id: string, creationId: number | undefined, expectedId: string,
  expectedCreationId: number | undefined, label: string) {
  if (id !== expectedId || (
    creationId !== undefined
    && expectedCreationId !== undefined
    && creationId !== expectedCreationId
  )) {
    throw new Error(`PPTX changes information ${label} does not match its parent`);
  }
}

function parseDocumentMonikerList(element: OoxmlXmlElement) {
  parseMonikerSequence(element, ['docMk'], 'document moniker list');
}

function parseSlideMonikerList(element: OoxmlXmlElement) {
  const parts = parseMonikerSequence(element, ['docMk', 'sldMk'], 'slide moniker list');
  const slide = itemAt(parts, 1);
  return Object.freeze(compact({
    slideId: requiredUnsignedId(slide, 'sldId', 'slide moniker slide id'),
    creationId: optionalUnsignedNumber(slide, 'cId', 'slide moniker creation id'),
  }));
}

function parseMasterMonikerList(element: OoxmlXmlElement) {
  const parts = parseMonikerSequence(element, ['docMk', 'sldMasterMk'], 'master moniker list');
  const master = itemAt(parts, 1);
  return Object.freeze(compact({
    masterId: requiredUnsignedId(master, 'sldId', 'master moniker master id'),
    creationId: optionalUnsignedNumber(master, 'cId', 'master moniker creation id'),
  }));
}

function parseSlideLayoutMonikerList(element: OoxmlXmlElement, masterTarget: MasterMonikerTarget) {
  const parts = parseMonikerSequence(
    element,
    ['docMk', 'sldMasterMk', 'sldLayoutMk'],
    'slide layout moniker list',
  );
  const master = itemAt(parts, 1);
  const slideLayout = itemAt(parts, 2);
  const masterId = requiredUnsignedId(master, 'sldId', 'slide layout moniker master id');
  const masterCreationId = optionalUnsignedNumber(master, 'cId', 'slide layout moniker master creation id');
  assertParentMoniker(
    masterId,
    masterCreationId,
    masterTarget.masterId,
    masterTarget.creationId,
    'slide layout moniker master',
  );
  return Object.freeze(compact({
    masterId,
    masterCreationId,
    slideLayoutId: requiredUnsignedId(slideLayout, 'sldId', 'slide layout moniker slide layout id'),
    creationId: optionalUnsignedNumber(slideLayout, 'cId', 'slide layout moniker creation id'),
  }));
}

function parseCommentAuthorMonikerList(element: OoxmlXmlElement) {
  const parts = parseMonikerSequence(element, ['docMk', 'cmAuthorMk'], 'comment author moniker list');
  const author = itemAt(parts, 1);
  return Object.freeze({
    authorId: requiredUnsignedNumber(author, 'id', 'comment author moniker author id'),
  });
}

function parseCommentMonikerList(element: OoxmlXmlElement) {
  const parts = parseMonikerSequence(
    element,
    ['docMk', 'sldMk', 'cmMk'],
    'comment moniker list',
  );
  const slide = itemAt(parts, 1);
  const comment = itemAt(parts, 2);
  return Object.freeze(compact({
    slideId: requiredUnsignedId(slide, 'sldId', 'comment moniker slide id'),
    slideCreationId: optionalUnsignedNumber(slide, 'cId', 'comment moniker slide creation id'),
    authorId: requiredUnsignedNumber(comment, 'authorId', 'comment moniker author id'),
    index: requiredUnsignedNumber(comment, 'idx', 'comment moniker index'),
  }));
}

function parseMonikerSequence(element: OoxmlXmlElement, localNames: string[], label: string) {
  const children = element.children.filter((node) => node.kind === 'element');
  if (children.length !== localNames.length || children.some((child: OoxmlXmlElement, index: number) => (
    child.name.namespaceUri !== OOXML_NAMESPACE.powerpoint2013Command
    || child.name.localName !== localNames[index]
  ))) {
    throw new Error(`PPTX changes information ${label} is invalid`);
  }
  for (const child of children) {
    if (child.children.some((node) => node.kind === 'element')) {
      throw new Error(`PPTX changes information ${label} is invalid`);
    }
  }
  return children;
}

function requiredUnsignedId(element: OoxmlXmlElement, attributeName: string, label: string) {
  const value = getOoxmlAttribute(element, undefined, attributeName);
  if (value === undefined) throw new TypeError(`PPTX changes information ${label} is required`);
  unsignedIntValue(value, label);
  return value;
}

function requiredUnsignedNumber(element: OoxmlXmlElement, attributeName: string, label: string) {
  const value = getOoxmlAttribute(element, undefined, attributeName);
  if (value === undefined) throw new TypeError(`PPTX changes information ${label} is required`);
  return unsignedIntValue(value, label);
}

function optionalUnsignedNumber(element: OoxmlXmlElement | undefined, attributeName: string, label: string) {
  const value = getOoxmlAttribute(element, undefined, attributeName);
  return value === undefined ? undefined : unsignedIntValue(value, label);
}

function unsignedIntValue(value: string, label: string) {
  if (!/^\+?\d+$/u.test(value)) {
    throw new RangeError(`PPTX changes information ${label} is outside unsignedInt: ${value}`);
  }
  const parsed = Number(value);
  if (!Number.isInteger(parsed) || parsed < 0 || parsed > UINT32_MAX) {
    throw new RangeError(`PPTX changes information ${label} is outside unsignedInt: ${value}`);
  }
  return parsed;
}

function assertOptionalSingleton(nodes: readonly OoxmlXmlElement[], label: string) {
  if (nodes.length > 1) throw new Error(`PPTX changes information ${label} has multiple elements`);
}

function assertRequiredSingleton(nodes: readonly OoxmlXmlElement[], label: string) {
  if (nodes.length !== 1) throw new Error(`PPTX changes information ${label} is required`);
}

function parseChangesData(element: OoxmlXmlElement) {
  const createdAt = getOoxmlAttribute(element, undefined, 'dt');
  const version = getOoxmlAttribute(element, undefined, 'v');
  const id = getOoxmlAttribute(element, undefined, 'id');
  const actionId = getOoxmlAttribute(element, undefined, 'actId');
  if (createdAt !== undefined && !isXsdDateTime(createdAt)) {
    throw new TypeError(`PPTX changes information change date is invalid: ${createdAt}`);
  }
  if (id !== undefined && !ST_GUID.test(id)) {
    throw new TypeError(`PPTX changes information change id is not an ST_Guid: ${id}`);
  }
  const extensions = element.children.filter(node => node.kind === 'element');
  const unexpected = extensions.find(({ name }) => name.localName !== 'extLst'
    || name.namespaceUri !== OOXML_NAMESPACE.drawing2013Command && name.namespaceUri !== OOXML_NAMESPACE.drawingml);
  if (unexpected) throw new Error(`PPTX changes information metadata child is invalid: ${unexpected.name.qualifiedName}`);
  if (extensions.length > 1) throw new Error('PPTX changes information metadata has multiple extension lists');
  return Object.freeze(compact({
    name: getOoxmlAttribute(element, undefined, 'name'),
    userId: getOoxmlAttribute(element, undefined, 'userId'),
    providerId: getOoxmlAttribute(element, undefined, 'providerId'),
    clientId: getOoxmlAttribute(element, undefined, 'clId'),
    email: getOoxmlAttribute(element, undefined, 'email'),
    createdAt,
    version: version === undefined ? undefined : changeUnsignedInt(version),
    id,
    actionId: actionId === undefined ? undefined : signedInt(actionId),
    hasExtensions: extensions.length === 1,
  }));
}

function orderedChildren(parent: OoxmlXmlElement, descriptors: readonly OrderedChildDescriptor[], label: string) {
  const elements = parent.children.filter((node) => node.kind === 'element');
  let previous = -1;
  for (const element of elements) {
    const descriptor = descriptors.find(([namespaceUri, localName]) => (
      element.name.localName === localName && (element.name.namespaceUri === namespaceUri
        || (localName === 'chgData' || localName === 'extLst') && element.name.namespaceUri === changeOwnerNamespace(parent)
        || Object.hasOwn(OBJECT_CHANGE_SPECS, localName) && element.name.namespaceUri === OOXML_NAMESPACE.powerpoint2013Command)
    ));
    if (!descriptor) throw new Error(`PPTX changes information ${label} child is invalid: ${element.name.qualifiedName}`);
    if (descriptor[2] < previous) throw new Error(`PPTX changes information ${label} child order is invalid`);
    previous = descriptor[2];
  }
  return elements;
}

function matchingChildren(children: OoxmlXmlElement[], namespaceUri: string, localName: string) {
  return children.filter(({ name }) => name.namespaceUri === namespaceUri && name.localName === localName);
}

function changeOwnerNamespace(owner: OoxmlXmlElement) {
  return Object.hasOwn(OBJECT_CHANGE_SPECS, owner.name.localName)
    ? OOXML_NAMESPACE.drawing2013Command : owner.name.namespaceUri;
}

function matchingOwnedChangeChildren(owner: OoxmlXmlElement, children: OoxmlXmlElement[], compatibilityNamespace: string, localName: string) {
  return children.filter(({ name }) => name.localName === localName
    && (name.namespaceUri === changeOwnerNamespace(owner) || name.namespaceUri === compatibilityNamespace));
}

function changeUnsignedInt(value: string) {
  if (!/^\+?\d+$/u.test(value)) {
    throw new RangeError(`PPTX changes information change version is outside unsignedInt: ${value}`);
  }
  const parsed = Number(value);
  if (!Number.isInteger(parsed) || parsed < 0 || parsed > UINT32_MAX) {
    throw new RangeError(`PPTX changes information change version is outside unsignedInt: ${value}`);
  }
  return parsed;
}

function signedInt(value: string) {
  if (!/^[+-]?\d+$/u.test(value)) {
    throw new RangeError(`PPTX changes information action id is outside int: ${value}`);
  }
  const parsed = Number(value);
  if (!Number.isInteger(parsed) || parsed < INT32_MIN || parsed > INT32_MAX) {
    throw new RangeError(`PPTX changes information action id is outside int: ${value}`);
  }
  return parsed;
}

function compact<T extends object>(value: T): T {
  const fields = { ...value };
  for (const key in fields) if (fields[key] === undefined) delete fields[key];
  return fields;
}

function parseClientRevision(element: OoxmlXmlElement) {
  if (element.children.some((node) => node.kind === 'element')) {
    throw new Error('PPTX revision information client must not have child elements');
  }
  const id = getOoxmlAttribute(element, undefined, 'id');
  const createdAt = getOoxmlAttribute(element, undefined, 'dt');
  if (id === undefined) throw new TypeError('PPTX revision information client id is required');
  if (createdAt === undefined) throw new TypeError('PPTX revision information client date is required');
  if (!isXsdDateTime(createdAt)) {
    throw new TypeError(`PPTX revision information client date is invalid: ${createdAt}`);
  }
  return Object.freeze({
    id,
    revision: unsignedInt(getOoxmlAttribute(element, undefined, 'v') ?? '0', 'client revision'),
    wetRevision: unsignedInt(getOoxmlAttribute(element, undefined, 'vWet') ?? '0', 'client wet revision'),
    createdAt,
  });
}

function assertRevisionInfoChildren(root: OoxmlXmlElement) {
  const elements = root.children.filter((node) => node.kind === 'element');
  const allowed = new Set(['revLst', 'extLst']);
  for (const element of elements) {
    if (element.name.namespaceUri !== OOXML_NAMESPACE.powerpoint2015Revision || !allowed.has(element.name.localName)) {
      throw new Error(`PPTX revision information child is invalid: ${element.name.qualifiedName}`);
    }
  }
  const revisionIndex = elements.findIndex(({ name }) => name.localName === 'revLst');
  const extensionIndex = elements.findIndex(({ name }) => name.localName === 'extLst');
  if (revisionIndex >= 0 && extensionIndex >= 0 && revisionIndex > extensionIndex) {
    throw new Error('PPTX revision information child order is invalid');
  }
}

function assertRevisionListChildren(list: OoxmlXmlElement | undefined) {
  if (!list) return;
  for (const element of list.children.filter((node) => node.kind === 'element')) {
    if (element.name.namespaceUri !== OOXML_NAMESPACE.powerpoint2015Revision || element.name.localName !== 'client') {
      throw new Error(`PPTX revision information list child is invalid: ${element.name.qualifiedName}`);
    }
  }
}

function unsignedInt(value: string, label: string) {
  if (!/^\+?\d+$/u.test(value)) {
    throw new RangeError(`PPTX revision information ${label} is outside unsignedInt: ${value}`);
  }
  const parsed = Number(value);
  if (!Number.isInteger(parsed) || parsed < 0 || parsed > UINT32_MAX) {
    throw new RangeError(`PPTX revision information ${label} is outside unsignedInt: ${value}`);
  }
  return parsed;
}

function isXsdDateTime(value: string) {
  const match = /^(-?)(\d{4,})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(\.\d+)?(Z|([+-])(\d{2}):(\d{2}))?$/u.exec(value);
  if (!match) return false;
  const [, , yearDigits, monthText, dayText, hourText, minuteText, secondText, fraction, zone, , zoneHourText, zoneMinuteText] = match;
  if (!yearDigits || /^0+$/u.test(yearDigits)) return false;
  const month = Number(monthText);
  const day = Number(dayText);
  const hour = Number(hourText);
  const minute = Number(minuteText);
  const second = Number(secondText);
  if (month < 1 || month > 12 || minute > 59 || second > 60) return false;
  if (hour > 24 || (hour === 24 && (minute !== 0 || second !== 0 || (fraction && /[1-9]/u.test(fraction))))) return false;
  if (day < 1 || day > daysInMonth(yearDigits, month)) return false;
  if (zone && zone !== 'Z') {
    const zoneHour = Number(zoneHourText);
    const zoneMinute = Number(zoneMinuteText);
    if (zoneHour > 14 || zoneMinute > 59 || (zoneHour === 14 && zoneMinute !== 0)) return false;
  }
  return true;
}

function daysInMonth(yearDigits: string, month: number) {
  if (month === 2) return isLeapYear(yearDigits) ? 29 : 28;
  return [4, 6, 9, 11].includes(month) ? 30 : 31;
}

function isLeapYear(yearDigits: string) {
  const year = BigInt(yearDigits);
  return year % 4n === 0n && (year % 100n !== 0n || year % 400n === 0n);
}
