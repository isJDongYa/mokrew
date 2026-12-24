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
import { resolveDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry';
import { ooxmlName, ooxmlElement } from '@mokrew/document/opc/ooxml/xmlAst';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';

export const PPTX_OLE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.oleObject';
export const PPTX_OLE_GRAPHIC_URI = 'http://schemas.openxmlformats.org/presentationml/2006/ole';
export const PPTX_ATTACHMENT_PNG_TYPE = 'image/png';

export type PptxAttachmentAsset = Readonly<{
  partPath: string;
  relationshipId: string;
  mimeType: string;
  dataBase64: string;
  byteLength: number;
}>;

export type PptxAttachmentInsertion = Readonly<{
  kind: 'insertAttachment';
  slideId: string;
  shapeId: string;
  fallbackId: string;
  name: string;
  bounds: Readonly<{ x: number; y: number; width: number; height: number }>;
  source: PptxAttachmentAsset;
  thumbnail: PptxAttachmentAsset;
}>;

type Profile = { presentationml: string; drawingml: string; relationshipAttributes: string };

export function attachmentPictureFill(profile: Profile, id: string) {
  const drawing = (local: string) => ooxmlName('a', local, profile.drawingml);
  return ooxmlElement(ooxmlName('p', 'blipFill', profile.presentationml), [], [
    ooxmlElement(drawing('blip'), [{ name: ooxmlName('r', 'embed', profile.relationshipAttributes), value: id }]),
    ooxmlElement(drawing('stretch'), [], [ooxmlElement(drawing('fillRect'))]),
  ]);
}

export function createPptxAttachmentShape(insertion: PptxAttachmentInsertion, picture: {
  target: string;
  naturalSize?: Readonly<{ width: number; height: number }>;
}, profile: Profile) {
  const relationshipType = profile.relationshipAttributes + '/oleObject';
  const { slideId, shapeId, fallbackId, name, bounds, source, thumbnail } = insertion;
  const drawing = { name, description: name, bounds, rotation: 0, flipHorizontal: false, flipVertical: false,
    transformExplicit: true, locks: Object.freeze({}) };
  const embedded = Object.freeze({ relationshipId: thumbnail.relationshipId, target: picture.target,
    targetMode: 'Internal', resourceId: thumbnail.partPath, mimeType: thumbnail.mimeType, byteLength: thumbnail.byteLength });
  const fallback = Object.freeze({
    ...drawing, id: fallbackId, type: 'image', resourceId: thumbnail.partPath, relationshipId: thumbnail.relationshipId,
    mimeType: thumbnail.mimeType, pictureSources: Object.freeze({ embedded }), fillMode: 'stretch', effects: Object.freeze([]),
    crop: Object.freeze({ left: 0, top: 0, right: 0, bottom: 0 }), canEditPictureEffects: true,
    canEditShapeEffects: true,
    pictureEffectMarkup: { namespace: profile.drawingml, children: [], effects: [] },
    pictureFillMarkup: { syntax: attachmentPictureFill(profile, thumbnail.relationshipId), relationships: [
      { id: thumbnail.relationshipId, type: profile.relationshipAttributes + '/image', target: picture.target,
        targetMode: 'Internal' as const, resolvedTarget: thumbnail.partPath },
    ] },
    geometry: resolveDrawingShapeGeometry({ kind: 'preset', preset: 'rect', adjustments: [] }, bounds.width, bounds.height),
    ...(picture.naturalSize ? { naturalSize: picture.naturalSize } : {}),
  });
  return Object.freeze({
    ...drawing, id: shapeId, type: 'embedded-object', graphicUri: PPTX_OLE_GRAPHIC_URI,
    meta: createNodeMeta({ nodeId: `pptx:shape:${slideId}:${shapeId}`, dirtyState: 'created' }),
    embeddedObject: Object.freeze({
      kind: 'embedded', name, programId: 'Package', showAsIcon: true, thumbnailWidth: bounds.width, thumbnailHeight: bounds.height,
      relationshipId: source.relationshipId, sourceRelationshipType: relationshipType, sourcePartPath: source.partPath,
      mimeType: source.mimeType, byteLength: source.byteLength, fallback,
    }),
  });
}

type AttachmentShape = {
  readonly embeddedObject?: { readonly sourcePartPath?: string; readonly fallback?: { readonly resourceId?: string } };
  readonly children?: readonly AttachmentShape[];
};
type AttachmentSnapshot = {
  readonly attachmentAssets?: Readonly<Record<string, PptxAttachmentAsset>>;
  readonly presentation: { readonly slides: readonly { readonly elements: readonly AttachmentShape[] }[] };
  readonly resourcePaths: readonly string[];
  readonly resourceMimeTypes: Readonly<Record<string, string>>;
};

export function pruneUnusedPptxAttachmentAssets<T extends AttachmentSnapshot>(ast: T): T {
  if (!ast.attachmentAssets) return ast;
  const unused = new Set(Object.keys(ast.attachmentAssets));
  if (!unused.size) return ast;
  const visit = (shapes: readonly AttachmentShape[]) => {
    for (const shape of shapes) {
      if (shape.embeddedObject?.sourcePartPath) unused.delete(shape.embeddedObject.sourcePartPath);
      if (shape.embeddedObject?.fallback?.resourceId) unused.delete(shape.embeddedObject.fallback.resourceId);
      if (shape.children) visit(shape.children);
    }
  };
  for (const slide of ast.presentation.slides) visit(slide.elements);
  if (!unused.size) return ast;
  return Object.freeze({ ...ast,
    attachmentAssets: Object.freeze(Object.fromEntries(Object.entries(ast.attachmentAssets).filter(([part]) => !unused.has(part)))),
    resourcePaths: Object.freeze(ast.resourcePaths.filter(part => !unused.has(part))),
    resourceMimeTypes: Object.freeze(Object.fromEntries(Object.entries(ast.resourceMimeTypes).filter(([part]) => !unused.has(part)))),
  });
}
