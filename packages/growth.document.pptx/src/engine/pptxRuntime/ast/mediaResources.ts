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
import { pptxDictionary } from './dictionary.js';
export type PptxMediaAsset = Readonly<{ mimeType: string; dataBase64: string }>;
export type PptxMediaLink = Readonly<{ relationshipId: string; resourceId: string }>;
/** Only the authored roles selected by the replacement are written back. */
export type PptxMediaSourceLink = Readonly<{
  legacyRelationshipId?: string; extensionRelationshipId?: string;
} & ({ resourceId: string; externalSource?: never } | { resourceId?: never; externalSource: string })>;
export type PptxMediaCaptionLink = PptxMediaLink & Readonly<{ id: string; label: string; language?: string }>;
export type PptxMediaChanges = Readonly<{
  inserted?: number;
  placeholder?: import('./chartInsertion.js').PptxChartInsertion['placeholder'];
  source?: PptxMediaSourceLink;
  poster?: PptxMediaLink | null;
  captions?: readonly PptxMediaCaptionLink[];
  captionOrder?: readonly string[];
  captionMediaRelationshipId?: string;
}>;

type Shape = {
  readonly id: string;
  readonly mediaExtensionRelationshipId?: string;
  readonly mediaLegacyRelationshipId?: string;
  readonly relationshipId?: string;
  readonly posterResourceId?: string;
  readonly resourceId?: string;
  readonly mediaCaptions?: readonly { resourceId?: string }[];
  readonly children?: readonly Shape[];
};

export type MediaRelationship = Readonly<{
  id: string;
  type: string;
  targetMode: string;
  target: string;
  resolvedTarget?: string;
}>;
export type MediaSource = Readonly<{
  relationships: readonly MediaRelationship[];
  references: Readonly<Record<string, number>>;
}>;
type MediaSnapshot = {
  readonly mediaResourceChanges?: Readonly<Record<string, Readonly<Record<string, PptxMediaChanges>>>>;
  readonly mediaAssets?: Readonly<Record<string, PptxMediaAsset>>;
  readonly presentation: { readonly slides: readonly { readonly id: string; readonly elements: readonly Shape[] }[] };
  readonly resourcePaths: readonly string[];
  readonly resourceMimeTypes?: Readonly<Record<string, string>>;
};

function collectShapeIds(elements: readonly Shape[], active: Set<string>): void {
  for (const element of elements) {
    active.add(element.id);
    if (element.children) collectShapeIds(element.children, active);
  }
}

/** The copy's authored resource identities include the source's staged relationships at the time of copying. */
export function copyPptxMediaSources(ast: MediaSnapshot & {
  readonly mediaSourcesBySlide?: Readonly<Record<string, MediaSource>>;
  readonly source: { readonly relationshipSets: readonly { sourcePart: string; relationships: readonly MediaRelationship[] }[] };
}, slide: { readonly id: string; readonly partPath: string; readonly elements: readonly Shape[] }): MediaSource | undefined {
  const source = ast.mediaSourcesBySlide?.[slide.id];
  const changes = ast.mediaResourceChanges?.[slide.id];
  if (!changes) return source;
  const links = new Map((source?.relationships ?? ast.source.relationshipSets.find(set => set.sourcePart === slide.partPath)?.relationships
    ?? []).map(link => [link.id, link]));
  const indexed = new Map<string, Shape>();
  const findShapes = (shapes: readonly Shape[]) => {
    for (const shape of shapes) {
      indexed.set(shape.id, shape);
      if (shape.children) findShapes(shape.children);
    }
  };
  findShapes(slide.elements);
  const retain = (id: string, role: string, part: string) => links.set(id, Object.freeze({
    id, type: 'pptx/' + role, targetMode: 'Internal', target: part, resolvedTarget: part,
  }));
  for (const [id, change] of Object.entries(changes)) {
    if (change.source) {
      const { legacyRelationshipId, extensionRelationshipId, resourceId } = change.source;
      if (legacyRelationshipId && change.source.externalSource !== undefined) {
        const target = change.source.externalSource;
        links.set(legacyRelationshipId, Object.freeze({ id: legacyRelationshipId, type: 'pptx/media', target, targetMode: 'External' }));
      } else if (legacyRelationshipId && resourceId) retain(legacyRelationshipId, 'media', resourceId);
      if (extensionRelationshipId && resourceId) retain(extensionRelationshipId, 'media', resourceId);
    }
    if (change.poster) retain(change.poster.relationshipId, 'image', change.poster.resourceId);
    for (const caption of change.captions ?? []) retain(caption.relationshipId, 'mediaTrack', caption.resourceId);
    const extension = change.captionMediaRelationshipId;
    const shape = indexed.get(id);
    if (extension && shape?.resourceId && !links.has(extension)) retain(extension, 'media', shape.resourceId);
    else if (extension && !links.has(extension)) {
      const primary = shape?.mediaLegacyRelationshipId ?? shape?.relationshipId;
      const original = primary ? links.get(primary) : undefined;
      if (original) links.set(extension, Object.freeze({ ...original, id: extension, type: 'pptx/media' }));
    }
  }
  return Object.freeze({ relationships: Object.freeze([...links.values()]), references: source?.references ?? Object.freeze({}) });
}

/** Keep only resources referenced by the latest media edit on an active shape. */
export function pruneUnusedPptxMediaAssets<T extends MediaSnapshot>(ast: T): T {
  if (!ast.mediaResourceChanges || !ast.mediaAssets) return ast;
  const changes: Record<string, Readonly<Record<string, PptxMediaChanges>>> = pptxDictionary();
  const used = new Set<string>();
  let removedChanges = false;
  const retainCurrentAssets = (shapes: readonly Shape[]) => {
    for (const shape of shapes) {
      const paths = [shape.resourceId, shape.posterResourceId, ...(shape.mediaCaptions ?? []).map(caption => caption.resourceId)];
      for (const path of paths) if (path && ast.mediaAssets && Object.hasOwn(ast.mediaAssets, path)) used.add(path);
      if (shape.children) retainCurrentAssets(shape.children);
    }
  };
  for (const slide of ast.presentation.slides) {
    retainCurrentAssets(slide.elements);
    const edits = ast.mediaResourceChanges[slide.id];
    if (!edits) continue;
    const ids = new Set<string>();
    collectShapeIds(slide.elements, ids);
    const activeEdits: Record<string, PptxMediaChanges> = pptxDictionary();
    for (const [id, edit] of Object.entries(edits)) {
      if (!ids.has(id)) {
        removedChanges = true;
        continue;
      }
      activeEdits[id] = edit;
      if (edit.source?.resourceId) used.add(edit.source.resourceId);
      if (edit.poster) used.add(edit.poster.resourceId);
      for (const caption of edit.captions ?? []) used.add(caption.resourceId);
    }
    if (Object.keys(activeEdits).length) changes[slide.id] = Object.freeze(activeEdits);
  }
  const removed = Object.keys(ast.mediaAssets).filter(id => !used.has(id));
  if (!removed.length && !removedChanges
    && Object.keys(changes).length === Object.keys(ast.mediaResourceChanges).length) return ast;
  const discarded = new Set(removed);
  return Object.freeze({
    ...ast,
    mediaResourceChanges: Object.freeze(changes),
    mediaAssets: Object.freeze(Object.fromEntries(Object.entries(ast.mediaAssets).filter(([id]) => used.has(id)))),
    resourcePaths: Object.freeze(ast.resourcePaths.filter(id => !discarded.has(id))),
    resourceMimeTypes: Object.freeze(Object.fromEntries(Object.entries(ast.resourceMimeTypes ?? {}).filter(([id]) => !discarded.has(id)))),
  });
}
