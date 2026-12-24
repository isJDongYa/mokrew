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
import { workbookPreview, type EmbeddedWorkbookEdit } from '../presentation/embeddedWorkbookPreview.js';

type StagedAssets = Readonly<Record<string, { readonly dataBase64: string; readonly byteLength?: number; readonly partPath?: string; readonly mimeType?: string; readonly slideIds?: readonly string[] }>>;
export type ResourceSnapshot = {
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

// A byte-identical input is enough to compare original resource references
// only if no staged collection can override a path in the input package.
const staged = {
  embeddedWorkbookEdits:true, pictureFillAssets:true, mediaAssets:true,
  textPictureAssets:true, pictureAssets:true, attachmentAssets:true,
  transitionSoundAssets:true, importedSlideAssets:true, clipboardAssets:true,
} satisfies Record<keyof ResourceSnapshot, true>;
const collections = Object.keys(staged).filter((key): key is keyof ResourceSnapshot => Object.hasOwn(staged, key));
export const hasPptxStagedResources = (ast:ResourceSnapshot) => collections.some(key=>!!ast[key]);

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
