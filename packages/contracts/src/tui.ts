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
import { trait } from '@mokrew/trait';

export interface Tty {
  size(): { columns: number; rows: number };
  colorDepth(): number;
  enhancedKeyboard?(): boolean;
  write(text: string): boolean;
  raw(enabled: boolean): void;
  listen(handlers: {
    data(bytes: Uint8Array): void;
    resize(): void;
    drain(): void;
    close(): void;
    error(error: Error): void;
  }): () => void;
  close(): void;
}

export interface TuiTextStyle {
  bold?: boolean;
  italic?: boolean;
  dim?: boolean;
  underline?: boolean;
}

export interface TuiStyle extends TuiTextStyle {
  fg?: string;
  bg?: string;
}

export interface TuiFrame {
  columns: number;
  rows: number;
  fill(style: TuiStyle): void;
  put(x: number, y: number, text: string, width: number, style?: TuiStyle): void;
  cursor?(x: number, y: number): void;
  hideCursor?(): void;
}

export type TuiInput =
  | { kind: 'key'; name: string; text?: string; ctrl?: boolean; shift?: boolean; alt?: boolean; meta?: boolean; sequence: string }
  | { kind: 'paste'; text: string; sequence: string }
  | { kind: 'mouse'; button: number; x: number; y: number };

export interface TuiLineViewport<T> {
  readonly length: number;
  append(lines: readonly T[]): void;
  slice(start: number, end: number): T[];
}

export interface TuiStreamingText {
  readonly length: number;
  update(value: string): void;
  slice(start: number, end: number): string[];
}

export type TuiDirection = 'up' | 'down' | 'left' | 'right';
export interface TuiRect { x: number; y: number; width: number; height: number }
export interface TuiFocusTarget extends TuiRect { id: string; disabled?: boolean }
export interface TuiNavigation {
  readonly activeId: string | null;
  layout(targets: readonly TuiFocusTarget[], preferred?: string): void;
  focus(id: string): boolean;
  direction(direction: TuiDirection): string | null;
  focusNext(): string | null;
  focusPrevious(): string | null;
  hit(x: number, y: number): string | undefined;
}
export interface TuiPage {
  index: number;
  count: number;
  start: number;
  end: number;
}

export interface TuiTextEditor {
  value: string;
  cursor: number;
  readonly selection: { start: number; end: number };
  setCursor(cursor: number, extend?: boolean): void;
  rows(columns: number): { text: string; start: number }[];
  offsetAt(row: { text: string; start: number }, column: number): number;
  edit(input: TuiInput, multiline: boolean, columns?: number): boolean;
}

export interface TuiMarkdownRow {
  text: string;
  wide?: boolean;
  spans: { text: string; style: TuiTextStyle; code?: boolean }[];
}

export interface TuiSurface {
  copy(text: string): boolean;
  textWidth(text: string): number;
  wrap(text: string, width: number): string[];
  graphemes(text: string): string[];
  columns(text: string, start: number, width: number): string;
  page(length: number, size: number, index: number): TuiPage;
  navigation(): TuiNavigation;
  editor(value: string, cursor?: number): TuiTextEditor;
  overlay(viewport: TuiRect, anchor: TuiRect, width: number, height: number, minHeight: number): TuiRect;
  markdown(value: string, width: number): TuiMarkdownRow[];
  lineViewport<T>(): TuiLineViewport<T>;
  streamingText(width: number): TuiStreamingText;
  size(): { columns: number; rows: number };
  run(handlers: { render(frame: TuiFrame): void; input(event: TuiInput): void }, signal: AbortSignal): Promise<void>;
  repaint(priority?: 'input' | 'normal'): void;
}

export interface TuiFramework {
  createSurface(): TuiSurface;
}

export interface TuiFrontend extends TuiFramework {
  readAttachment(path: string): { name: string; base64: string };
}

export const tty = trait<{ open(): Tty }>('sand.tty', 'mixed', 'open');
export const tuiFramework = trait<TuiFramework>('mokrew.tui.framework', 'mixed', 'createSurface');
