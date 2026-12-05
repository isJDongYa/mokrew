// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { PPTX_EDITOR_STANDARD_PROFILE } from '@mokrew/document/opc/ooxml/index';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { PPTX_PRESENTATION_AST_KIND } from '../ast/model.js';
import { inspectPptxPackage } from '../presentation/package.js';
import { parsePptxPresentationModel } from '../presentation/presentationModel.js';
import { readPptxMarkupPart, type PptxOpaqueMarkup } from './markup.js';

export function parsePptxPresentationAst(entries: ReadonlyMap<string, Uint8Array>, inspection = inspectPptxPackage(entries)) {
  const resourcePaths = new Set<string>();
  const resourceMimeTypes: Record<string, string> = {};
  const opaqueMarkup: PptxOpaqueMarkup[] = [];
  const textBodiesBySlide = Object.create(null);
  const mediaSourcesBySlide = Object.create(null);
  const presentationModel = parsePptxPresentationModel(entries, (partPath: string, mimeType?: string) => {
    const normalized = normalizePartPath(partPath);
    if (!normalized) return '';
    resourcePaths.add(normalized);
    if (mimeType) resourceMimeTypes[normalized] = mimeType;
    return normalized;
  }, inspection, partPath => readPptxMarkupPart(entries, partPath, item => opaqueMarkup.push(item)),
  (slideId, text) => { textBodiesBySlide[slideId] = text; },
  (slideId, media) => { mediaSourcesBySlide[slideId] = media; });
  const slides = Object.freeze(presentationModel.slides.map((slide) => Object.freeze({
    ...slide,
    elements: decorateElements(slide.elements, slide),
    comments: Object.freeze(slide.comments.map((comment) => Object.freeze({
      ...comment,
      meta: cleanNodeMeta(`pptx:comment:${slide.id}:${comment.authorId}:${comment.id}`, `${comment.partPath}#author=${comment.authorId}&comment=${comment.id}`),
    }))),
    modernComments: Object.freeze(slide.modernComments.map((thread) => Object.freeze({
      ...thread,
      meta: cleanNodeMeta(`pptx:modern-comment:${slide.id}:${thread.id}`, `${thread.partPath}#comment=${thread.id}`),
      replies: Object.freeze(thread.replies.map((reply) => Object.freeze({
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
  return Object.freeze({
    kind: PPTX_PRESENTATION_AST_KIND,
    meta: presentation.meta,
    presentation,
    textBodiesBySlide: Object.freeze(textBodiesBySlide),
    mediaSourcesBySlide: Object.freeze(mediaSourcesBySlide),
    retiredIdentities: Object.freeze({
      slides: inspection.retiredSlideIds,
      shapes: Object.freeze(Object.fromEntries(inspection.parts.slides
        .filter(slide => slide.retiredShapeIds.length).map(slide => [slide.id, slide.retiredShapeIds]))),
    }),
    source: buildPptxSource(entries, inspection, resourcePaths, resourceMimeTypes, opaqueMarkup),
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
    structuralEdits: Object.freeze([]),
  });
}

function cleanNodeMeta(nodeId, locator) {
  return createNodeMeta({
    nodeId,
    sourceAnchor: { containerId: 'pptx-package', locator },
    dirtyState: 'clean',
    extensionSlots: [],
  });
}

function decorateElements(elements, slide) {
  return Object.freeze(elements.map((element) => Object.freeze({
    ...element,
    ...(element.children ? { children: decorateElements(element.children, slide) } : {}),
    meta: cleanNodeMeta(`pptx:shape:${slide.id}:${element.id}`, `${slide.partPath}#shape=${element.id}`),
  })));
}

function buildPptxSource(entries: ReadonlyMap<string, Uint8Array>, inspection: ReturnType<typeof inspectPptxPackage>,
  resources: ReadonlySet<string>, mimeTypes: Readonly<Record<string, string>>, opaqueMarkup: PptxOpaqueMarkup[]) {
  const { packageModel, profile, identity, contentType, parts } = inspection;
  const { defaults, overrides } = packageModel.contentTypes;
  const standard = PPTX_EDITOR_STANDARD_PROFILE.ecma;
  const contentTypes = Object.freeze({ defaults, overrides });
  const partRecords = Object.freeze([...entries].map(([partPath, bytes]) => Object.freeze({
    partPath, bytes: bytes.byteLength,
    contentType: ooxmlContentTypeForPart(packageModel.contentTypes, partPath),
  })));
  const resourceRecords = Object.freeze([...resources].sort().map(partPath => Object.freeze({
    partPath, contentType: mimeTypes[partPath] ?? ooxmlContentTypeForPart(packageModel.contentTypes, partPath),
    bytes: entries.get(partPath)?.byteLength, decode: 'deferred',
  })));
  return Object.freeze({
    format: identity, contentType,
    conformance: profile.conformance,
    standard: profile.conformance === 'strict'
      ? Object.freeze({ part1: standard.part1, part2: standard.part2, part3: standard.part3 }) : standard,
    presentationPart: parts.presentation,
    presentationPropertiesPart: parts.presentationProperties?.partPath,
    contentTypes, parts: partRecords, resources: resourceRecords,
    relationshipSets: packageModel.relationshipSets,
    opaqueMarkup: Object.freeze(opaqueMarkup),
  });
}
