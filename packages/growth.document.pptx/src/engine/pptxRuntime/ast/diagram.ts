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
export type PptxDiagramNode = Readonly<{
  id: string;
  type: string;
  text: string;
  association?: string;
  presentationName?: string;
  editable: boolean;
  extensionProperties?: Readonly<Record<string,unknown>>;
  drawingIds?: readonly string[];
  picture?: Readonly<{resourceId:string;drawingId:string}>;
}>;

export type PptxDiagramConnection = Readonly<{
  id: string;
  type: string;
  sourceId: string;
  destinationId: string;
  sourceOrder: number;
  destinationOrder: number;
}>;

type PptxDiagramLevel = Readonly<{
  id: string;
  depth: number;
  parentId?: string;
  canPromote: boolean;
  canDemote: boolean;
  canDelete: boolean;
  canInsertChild: boolean;
  canInsertSibling: boolean;
}>;

export type PptxDiagramProjection = Readonly<{
  parts: Readonly<Record<string, string>>;
  nodes: readonly PptxDiagramNode[];
  connections: readonly PptxDiagramConnection[];
  extensionProperties?: Readonly<Record<string,unknown>>;
  semanticOrder: readonly string[];
  readOnlyReason?: string;
  appearance?: Readonly<{ layout?: string; palette?: string; reset?: boolean }>;
  hierarchy?: readonly PptxDiagramLevel[];
  layout?: Readonly<{ id?: string; name?: string }>;
  styleName?: string;
  colorName?: string;
  canInsert: boolean;
  canDelete: boolean;
  canSplit: boolean;
}>;
