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
type ImageReference = { readonly textPaint?: { readonly resourceId?: string; readonly kind?:string }; };
type TextShape = {
  readonly rows?: readonly { cells: readonly TextShape[] }[]; readonly children?: readonly TextShape[]; readonly textBody?: {
  readonly paragraphs: readonly {
    readonly runs: readonly ImageReference[];
    readonly bullet?: { readonly resourceId?: string; readonly kind?:string };
    readonly defaultRunProperties?: ImageReference;
    readonly endParagraphRunProperties?: ImageReference;
  }[];
}; };

export type PptxTextPictureAsset = Readonly<{
  slideIds: readonly string[];
  relationshipId: string;
  mimeType: string;
  dataBase64: string;
}>;

type TextAssetSnapshot = {
  readonly textPictureAssets?: Readonly<Record<string, PptxTextPictureAsset>>;
  readonly presentation: { readonly slides: readonly { readonly elements: readonly TextShape[] }[] };
  readonly resourcePaths: readonly string[];
  readonly resourceMimeTypes?: Readonly<Record<string, string>>;
};

export function pruneUnusedPptxTextPictures<T extends TextAssetSnapshot>(ast: T): T {
  const assets = ast.textPictureAssets;
  if (!assets) return ast;
  const used = new Set<string>();
  const add = (reference?: ImageReference) => {
    const id = reference?.textPaint?.resourceId;
    if (id && Object.hasOwn(assets, id)) used.add(id);
  };
  const visit = (elements: readonly TextShape[]) => {
    for (const shape of elements) {
      for (const paragraph of shape.textBody?.paragraphs ?? []) {
        const bullet = paragraph.bullet?.resourceId;
        if (bullet && Object.hasOwn(assets, bullet)) used.add(bullet);
        for (const run of paragraph.runs) add(run);
        add(paragraph.defaultRunProperties);
        add(paragraph.endParagraphRunProperties);
      }
      for (const row of shape.rows ?? []) visit(row.cells);
      if (shape.children) visit(shape.children);
    }
  };
  for (const slide of ast.presentation.slides) visit(slide.elements);
  const paths = Object.keys(assets);
  if (used.size === paths.length) return ast;
  const removed = new Set(paths.filter(id => !used.has(id)));
  return Object.freeze({
    ...ast,
    textPictureAssets: used.size ? Object.freeze(Object.fromEntries([...used].map(id => [id, assets[id]]))) : undefined,
    resourcePaths: Object.freeze(ast.resourcePaths.filter(id => !removed.has(id))),
    resourceMimeTypes: Object.freeze(Object.fromEntries(Object.entries(ast.resourceMimeTypes ?? {}).filter(([id]) => !removed.has(id)))),
  });
}
