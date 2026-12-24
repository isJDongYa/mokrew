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
import { optionalField } from '@mokrew/contracts/field-values';
import type { SlideTextSource, SlideMediaSource, TextInheritance } from '../presentation/presentationModel.js';
import { pptxDictionary } from '../ast/dictionary.js';
import type { PresentationDrawing } from '../presentationTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { PPTX_EDITOR_STANDARD_PROFILE } from '@mokrew/document/opc/ooxml/index';
import { firstOoxmlElement, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { PPTX_MAX_SHAPE_ID, pptxNativeId } from '../ast/nodeIdentity.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { PPTX_PRESENTATION_AST_KIND } from '../ast/model.js';
import { inspectPptxPackage } from '../presentation/package.js';
import { finishSteps } from '../workSteps.js';
import { parsePptxPresentationModelSteps } from '../presentation/presentationModel.js';
import { processPptxMarkup, readPptxMarkupPart, sourcePptxSlideMarkup, type PptxOpaqueMarkup } from './markup.js';
import { capturePptxTypefaces, pptxPartTypefaces } from './typefaces.js';
import { captureComparisonExtensions, type ComparisonExtension } from '../ast/comparisonExtensions.js';
import { parsePptxModificationVerifier } from './modifyVerifier.js';

export function parsePptxPresentationAst(...args: Parameters<typeof parsePptxPresentationAstSteps>) {
  return finishSteps(parsePptxPresentationAstSteps(...args));
}

export function* parsePptxPresentationAstSteps(entries: ReadonlyMap<string, Uint8Array>, inspection = inspectPptxPackage(entries),
  selectedSlideIds?: ReadonlySet<string>, incomingMarkup?: ReadonlyMap<string, OoxmlXmlDocument>,
  inspectSlide?: (partPath: string, syntax: OoxmlXmlDocument) => void) {
  const resourcePaths = new Set<string>();
  const typefaces = new Map<string, readonly string[]>();
  const resourceMimeTypes: Record<string, string> = {};
  const opaqueMarkup: PptxOpaqueMarkup[] = [];
  const comparisonExtensions: ComparisonExtension[] = [];
  const indexedParts = new Set<string>();
  const capture = (document: OoxmlXmlDocument, path: string) => {
    if (indexedParts.has(path)) return;
    indexedParts.add(path);
    captureComparisonExtensions(document,path,comparisonExtensions);
  };
  const textBodiesBySlide = pptxDictionary<SlideTextSource>();
  const mediaSourcesBySlide = pptxDictionary<SlideMediaSource>();
  let textInheritance: TextInheritance | undefined;
  let modifyVerifier: ReturnType<typeof parsePptxModificationVerifier>;
  const authoredShapeIdsBySlide = pptxDictionary<readonly string[]>();
  const authoredGroupShapeIdsBySlide = pptxDictionary<ReturnType<typeof rawDrawingIdentities>['groups']>();
  const drawingWrappers = pptxDictionary<readonly (readonly string[])[]>();
  const masterDesignIdentities = pptxDictionary<{ shapeIds: readonly string[]; indices: readonly number[] }>();
  const layoutParts = new Set(inspection.parts.slideLayouts.map(({ partPath }) => partPath));
  const slideIdsByPart = new Map<string, string>(inspection.parts.slides.map(({ id, partPath }) => [partPath, id]));
  const readMarkup = (partPath: string) => {
    const syntax = incomingMarkup?.get(partPath);
    const document = syntax ? processPptxMarkup(syntax, partPath)
      : readPptxMarkupPart(entries, partPath, item => opaqueMarkup.push(item), (document, raw) => {
        if (slideIdsByPart.has(partPath)) inspectSlide?.(partPath, document);
        else if (raw.includes('extLst')) capture(document,partPath);
        typefaces.set(partPath, /\btypeface\s*=/u.test(raw) ? pptxPartTypefaces(document) : []);
      });
    if (partPath === inspection.parts.presentation) {
      const namespace = inspection.profile.presentationml;
      const root = firstOoxmlElement(document, namespace, 'presentation');
      if (root) modifyVerifier = parsePptxModificationVerifier(root, namespace, inspection.profile.conformance === 'transitional');
    }
    const slideId = slideIdsByPart.get(partPath);
    if (slideId !== undefined || layoutParts.has(partPath)) {
      const root = document.children.find(node => node.kind === 'element');
      if (!root) throw new Error('Missing root element for ' + partPath);
      const identities = rawDrawingIdentities(sourcePptxSlideMarkup(root), inspection.profile.presentationml);
      if (slideId !== undefined) {
        authoredShapeIdsBySlide[slideId] = identities.shapeIds;
        const wrappers: (readonly string[])[] = [];
        // Capture indivisible runs while the parser still has the original compatibility tree.
        visitOoxmlElements(sourcePptxSlideMarkup(root), parent => {
          if (!['spTree', 'grpSp'].includes(parent.name.localName)) return;
          for (const child of parent.children) {
            if (child.kind !== 'element' || child.name.namespaceUri === inspection.profile.presentationml) continue;
            const members = rawDrawingIdentities(child, inspection.profile.presentationml).shapeIds;
            if (members.length > 1) wrappers.push(members);
          }
        });
        if (wrappers.length) drawingWrappers[slideId] = Object.freeze(wrappers);
        authoredGroupShapeIdsBySlide[slideId] = identities.groups;
      } else masterDesignIdentities[partPath] = Object.freeze({ shapeIds: identities.shapeIds, indices: identities.placeholders });
    }
    return document;
  };
  const presentationModel = yield* parsePptxPresentationModelSteps(entries, (partPath: string, mimeType?: string) => {
    const normalized = normalizePartPath(partPath);
    if (!normalized) return '';
    resourcePaths.add(normalized);
    if (mimeType) resourceMimeTypes[normalized] = mimeType;
    return normalized;
  }, inspection, readMarkup,
  (slideId, text) => { textBodiesBySlide[slideId] = text; },
  (slideId, media) => { mediaSourcesBySlide[slideId] = media; },
  inherited => { textInheritance = inherited; }, selectedSlideIds, incomingMarkup, capture);
  const slides = Object.freeze(presentationModel.slides.map((slide) => Object.freeze({
    ...slide,
    elements: decorateElements(slide.elements, slide),
    comments: Object.freeze(slide.comments.map(comment => Object.freeze({
      ...comment,
      meta: cleanNodeMeta(`pptx:comment:${slide.id}:${comment.authorId}:${comment.id}`, `${comment.partPath}#author=${comment.authorId}&comment=${comment.id}`),
    }))),
    modernComments: Object.freeze(slide.modernComments.map((thread) => Object.freeze({
      ...thread,
      meta: cleanNodeMeta(`pptx:modern-comment:${slide.id}:${thread.id}`, `${thread.partPath}#comment=${thread.id}`),
      replies: Object.freeze(thread.replies.map(reply => Object.freeze({
        ...reply,
        meta: cleanNodeMeta(`pptx:modern-reply:${slide.id}:${reply.id}`, `${thread.partPath}#comment=${thread.id}&reply=${reply.id}`),
      }))),
    }))),
    meta: cleanNodeMeta(`pptx:slide:${slide.id}`, slide.partPath),
  })));
  const presentation = Object.freeze({
    ...presentationModel,
    slides,
    commentAuthors: Object.freeze(presentationModel.commentAuthors.map((author) => Object.freeze({
      ...author,
      meta: cleanNodeMeta(`pptx:comment-author:${author.id}`, `${author.partPath}#author=${author.id}`),
    }))),
    modernCommentAuthors: Object.freeze(presentationModel.modernCommentAuthors.map((author) => Object.freeze({
      ...author,
      meta: cleanNodeMeta(`pptx:modern-comment-author:${author.id}`, `${author.partPath}#author=${author.id}`),
    }))),
    meta: cleanNodeMeta('pptx:presentation', presentationModel.partPath),
  });
  const source = buildPptxSource(entries, inspection, resourcePaths, resourceMimeTypes, opaqueMarkup, comparisonExtensions);
  return Object.freeze({
    kind: PPTX_PRESENTATION_AST_KIND,
    meta: presentation.meta,
    presentation,
    textBodiesBySlide: Object.freeze(textBodiesBySlide),
    textInheritance,
    mediaSourcesBySlide: Object.freeze(mediaSourcesBySlide),
    drawingWrappers: Object.freeze(drawingWrappers),
    authoredShapeIdsBySlide: Object.freeze(authoredShapeIdsBySlide),
    authoredGroupShapeIdsBySlide: Object.freeze(authoredGroupShapeIdsBySlide),
    masterDesignIdentities: Object.freeze(masterDesignIdentities),
    retiredIdentities: Object.freeze({
      slides: inspection.retiredSlideIds,
      shapes: Object.freeze(Object.fromEntries(inspection.parts.slides
        .flatMap(slide => slide.retiredShapeIds?.length ? [[slide.id, slide.retiredShapeIds] as const] : []))),
    }),
    source,
    ...(modifyVerifier ? { modifyVerifier } : {}),
    ...capturePptxTypefaces(entries, source.parts, typefaces),
    resourcePaths: Object.freeze([...resourcePaths].sort()),
    resourceMimeTypes: Object.freeze(resourceMimeTypes),
    dirtyNodeIds: Object.freeze([]),
    dirtyFields: Object.freeze({}),
    slideOrderDirty: false,
    tableEdits: Object.freeze([]),
    commentEdits: Object.freeze([]),
    modernCommentEdits: Object.freeze([]),
    chartDataEdits: Object.freeze([]),
    shapeStructureEdits: Object.freeze([]),
    auxiliaryPaperEdits: Object.freeze([]),
    structuralEdits: Object.freeze([]),
  });
}

// Retain identities even when the current MCE projection does not select their drawing.
function rawDrawingIdentities(root: OoxmlXmlElement, namespace: string) {
  const shapeIds = new Set<string>();
  const groups = new Map<string, Set<string>>();
  const placeholders = new Set<number>();
  const readId = (node: OoxmlXmlElement | undefined) => node?.attributes.find(({ name }) => name.namespaceUri === '' && name.localName === 'id')?.value;
  const valid = (id: string | undefined): id is string => id !== undefined && pptxNativeId(id, 1, PPTX_MAX_SHAPE_ID) !== undefined;
  visitOoxmlElements(root, node => {
    if (node.name.namespaceUri !== namespace) return;
    if (node.name.localName === 'cNvPr') {
      const id = readId(node);
      if (valid(id)) shapeIds.add(id);
    }
    if (node.name.localName === 'ph') {
      const index = Number(node.attributes.find(({ name }) => name.namespaceUri === '' && name.localName === 'idx')?.value ?? 0);
      if (Number.isSafeInteger(index) && index >= 0 && index <= 0xffffffff) placeholders.add(index);
    }
    // A graphic frame can own nested native drawings too (OLE preview p:pic).
    // Reserve their identities in the AST before any copy is serialized.
    if (node.name.localName === 'grpSp' || node.name.localName === 'graphicFrame') {
      const grouped = node.name.localName === 'grpSp';
      const container = firstOoxmlElement(node, namespace, grouped ? 'nvGrpSpPr' : 'nvGraphicFramePr');
      const identity = container && firstOoxmlElement(container, namespace, 'cNvPr');
      const groupId = readId(identity);
      if (!valid(groupId)) return;
      const descendants = groups.get(groupId) ?? new Set<string>();
      visitOoxmlElements(node, child => {
        if (child.name.namespaceUri !== namespace || child.name.localName !== 'cNvPr') return;
        const id = readId(child);
        if (valid(id)) descendants.add(id);
      });
      if (grouped || descendants.size > 1) groups.set(groupId, descendants);
    }
  });
  return {
    shapeIds: Object.freeze([...shapeIds]),
    placeholders: Object.freeze([...placeholders]),
    groups: Object.freeze(Object.fromEntries([...groups].map(([id, members]) => [id, Object.freeze([...members])]))),
  };
}

function cleanNodeMeta(nodeId: string, locator: string) {
  return createNodeMeta({
    nodeId,
    sourceAnchor: { containerId: 'pptx-package', locator },
    dirtyState: 'clean',
    extensionSlots: [],
  });
}

function decorateElements(elements: readonly PresentationDrawing[], slide: { id: string; partPath: string }): readonly PresentationDrawing[] {
  return Object.freeze(elements.map((element) => Object.freeze({
    ...element,
    ...(element.children ? { children: decorateElements(element.children, slide) } : {}),
    meta: cleanNodeMeta(`pptx:shape:${slide.id}:${element.id}`, `${slide.partPath}#shape=${element.id}`),
  })));
}

export type PptxSource = ReturnType<typeof buildPptxSource>;

function buildPptxSource(entries: ReadonlyMap<string, Uint8Array>, inspection: ReturnType<typeof inspectPptxPackage>,
  resources: ReadonlySet<string>, mimeTypes: Readonly<Record<string, string>>, opaqueMarkup: PptxOpaqueMarkup[],
  comparisonExtensions: ComparisonExtension[]) {
  const { packageModel, profile, identity, contentType, parts } = inspection;
  const { defaults, overrides } = packageModel.contentTypes;
  const standard = PPTX_EDITOR_STANDARD_PROFILE.ecma;
  const contentTypes = Object.freeze({ defaults, overrides });
  const partRecords = Object.freeze([...entries].map(([partPath, bytes]) => Object.freeze({
    partPath, bytes: bytes.byteLength,
    ...optionalField('contentType', ooxmlContentTypeForPart(packageModel.contentTypes, partPath)),
  })));
  const resourceRecords = Object.freeze([...resources].sort().map(partPath => Object.freeze({
    partPath, ...optionalField('contentType', mimeTypes[partPath] ?? ooxmlContentTypeForPart(packageModel.contentTypes, partPath)),
    ...optionalField('bytes', entries.get(partPath)?.byteLength), decode: 'deferred',
  })));
  return Object.freeze({
    format: identity, contentType,
    conformance: profile.conformance,
    standard: profile.conformance === 'strict'
      ? Object.freeze({ part1: standard.part1, part2: standard.part2, part3: standard.part3 }) : standard,
    presentationPart: parts.presentation,
    presentationPropertiesPart: parts.presentationProperties?.partPath,
    viewPropertiesPart: parts.viewProperties?.partPath,
    contentTypes, parts: partRecords, resources: resourceRecords,
    relationshipSets: packageModel.relationshipSets,
    opaqueMarkup: Object.freeze(opaqueMarkup),
    comparisonExtensions: Object.freeze(comparisonExtensions),
  });
}
