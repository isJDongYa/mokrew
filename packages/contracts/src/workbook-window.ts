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
// Window messages coordinate views of a shared workbook. Edits and history
// are always owned by the document service.
export interface SheetWindowInfo {
  id: number;
  title: string;
  bounds: { x: number; y: number; width: number; height: number };
  windowGroup?: string;
  current: boolean;
  ready: boolean;
  paired: boolean;
  linked: boolean;
  focused: boolean;
}
export type SheetWindowFrame<Tab> = { slot: number; tab: Tab };
export type SheetTabAction = 'save' | 'saveAs' | 'versions' | 'properties' | 'pdf' | 'image';
export type SheetArrangement = 'horizontal' | 'vertical' | 'cascade';
export type SheetWindowMessage = { x: number; y: number } | { zoom: number } | { revision: number };
type Request<Tab> =
  | [action: 'bind' | 'open', tab: Tab]
  | [action: 'unbind', resource: string]
  | [action: 'focus', windowId: number]
  | [action: 'pair', options: { target?: number; zoom?: number }]
  | [action: 'scroll', offset: { x: number; y: number }]
  | [action: 'changed', revision: number]
  | [action: SheetArrangement | 'reset' | 'sync' | 'list' | 'close'];

export interface SheetWindowBridge<Tab> {
  sheetWindow?(...request: Request<Tab>): Promise<SheetWindowInfo[]>;
  onSheetScroll?(move: (message: SheetWindowMessage) => void, link: (windows: SheetWindowInfo[]) => void): () => void;
}
