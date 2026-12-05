export type PptxMediaAsset = Readonly<{ mimeType: string; dataBase64: string }>;
export type PptxMediaLink = Readonly<{ relationshipId: string; resourceId: string }>;
export type PptxMediaSourceLink = PptxMediaLink & Readonly<{ extensionRelationshipId?: string }>;
export type PptxMediaCaptionLink = PptxMediaLink & Readonly<{ id: string; label: string; language?: string }>;
export type PptxMediaChanges = Readonly<{
  inserted?: number;
  source?: PptxMediaSourceLink;
  poster?: PptxMediaLink | null;
  captions?: readonly PptxMediaCaptionLink[];
  captionMediaRelationshipId?: string;
}>;

type Shape = { readonly id: string; readonly children?: readonly Shape[] };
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

/** Keep only resources referenced by the latest media edit on an active shape. */
export function pruneUnusedPptxMediaAssets<T extends MediaSnapshot>(ast: T): T {
  if (!ast.mediaResourceChanges || !ast.mediaAssets) return ast;
  const changes: Record<string, Readonly<Record<string, PptxMediaChanges>>> = Object.create(null);
  const used = new Set<string>();
  let removedChanges = false;
  for (const slide of ast.presentation.slides) {
    const edits = ast.mediaResourceChanges[slide.id];
    if (!edits) continue;
    const ids = new Set<string>();
    collectShapeIds(slide.elements, ids);
    const activeEdits: Record<string, PptxMediaChanges> = Object.create(null);
    for (const [id, edit] of Object.entries(edits)) {
      if (!ids.has(id)) {
        removedChanges = true;
        continue;
      }
      activeEdits[id] = edit;
      if (edit.source) used.add(edit.source.resourceId);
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
