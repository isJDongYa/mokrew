import { workbookPreview, type EmbeddedWorkbookEdit } from '../presentation/embeddedWorkbookPreview.js';

type StagedAssets = Readonly<Record<string, { readonly dataBase64: string }>>;
type ResourceSnapshot = {
  readonly embeddedWorkbookEdits?: Readonly<Record<string, EmbeddedWorkbookEdit>>;
  readonly pictureFillAssets?: StagedAssets;
  readonly mediaAssets?: StagedAssets;
  readonly textPictureAssets?: StagedAssets;
  readonly pictureAssets?: StagedAssets;
  readonly attachmentAssets?: StagedAssets;
  readonly transitionSoundAssets?: StagedAssets;
  readonly importedSlideAssets?: StagedAssets;
  readonly clipboardAssets?: StagedAssets;
};

export function readPptxResourceBytes(ast: ResourceSnapshot, sourceEntries: ReadonlyMap<string, Uint8Array> | undefined,
  resourceId: string | undefined): Uint8Array | undefined {
  if (!resourceId) return undefined;
  if (ast.embeddedWorkbookEdits) {
    const edit = Object.values(ast.embeddedWorkbookEdits).find(item => item.preview === resourceId);
    if (edit) return workbookPreview(edit);
  }
  const asset = ast.pictureFillAssets?.[resourceId] ?? ast.mediaAssets?.[resourceId]
    ?? ast.textPictureAssets?.[resourceId] ?? ast.pictureAssets?.[resourceId] ?? ast.attachmentAssets?.[resourceId]
    ?? ast.transitionSoundAssets?.[resourceId] ?? ast.importedSlideAssets?.[resourceId] ?? ast.clipboardAssets?.[resourceId];
  return asset ? Buffer.from(asset.dataBase64, 'base64') : sourceEntries?.get(resourceId);
}
