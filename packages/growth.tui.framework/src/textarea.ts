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
import { itemAt } from '@mokrew/contracts/field-values';
import type { TuiInput } from '@mokrew/contracts/tui';
import { measureGraphemeWidth, measureTextWidth, segmentGraphemes, wrapText } from './width.js';
import { Buffer } from './buffer.js';
import { type Rect } from './geometry.js';
import type { KeyEvent } from './key.js';
import { ScrollState } from './scroll.js';
import { DEFAULT_STYLE, mergeStyle, type Style } from './style.js';
import { padLineText } from './text.js';

export interface TextareaModelOptions {
  value?: string;
  cursor?: number;
  placeholder?: string;
}

export type TextareaKeyResult = 'handled' | 'newline' | 'submit' | 'ignored';

export class TextareaModel {
  value: string;
  cursor: number;
  placeholder: string;
  private anchor: number | undefined;
  private wantedColumn: number | undefined;
  private wrapped?: { value: string; columns: number; rows: { text: string; start: number }[] };

  constructor(options: TextareaModelOptions = {}) {
    this.value = options.value ?? '';
    this.cursor = clamp(options.cursor ?? this.value.length, 0, this.value.length);
    this.placeholder = options.placeholder ?? '';
  }

  insert(text: string): void {
    const { start, end } = this.selection;
    this.value = this.value.slice(0, start) + text + this.value.slice(end);
    this.setCursor(start + text.length);
  }

  newline(): void {
    this.insert('\n');
  }

  backspace(): void {
    if (this.selection.start === this.selection.end) {
      const glyph = segmentGraphemes(this.value.slice(0, this.cursor)).at(-1);
      if (glyph) this.setCursor(this.cursor - glyph.length, true);
    }
    this.insert('');
  }

  deleteForward(): void {
    if (this.selection.start === this.selection.end) {
      const glyph = segmentGraphemes(this.value.slice(this.cursor))[0];
      if (glyph) this.setCursor(this.cursor + glyph.length, true);
    }
    this.insert('');
  }

  moveLeft(): void {
    this.edit({ kind: 'key', name: 'left', sequence: '' }, true);
  }

  moveRight(): void {
    this.edit({ kind: 'key', name: 'right', sequence: '' }, true);
  }

  moveToStart(): void {
    this.setCursor(0);
  }

  moveToEnd(): void {
    this.setCursor(this.value.length);
  }

  get selection(): { start: number; end: number } {
    const anchor = this.anchor ?? this.cursor;
    return { start: Math.min(anchor, this.cursor), end: Math.max(anchor, this.cursor) };
  }

  setCursor(cursor: number, extend = false): void {
    this.anchor = extend ? this.anchor ?? this.cursor : undefined;
    this.cursor = clamp(cursor, 0, this.value.length);
    this.wantedColumn = undefined;
  }

  rows(columns: number): { text: string; start: number }[] {
    if (this.wrapped?.value === this.value && this.wrapped.columns === columns) return this.wrapped.rows;
    const result: { text: string; start: number }[] = [];
    let start = 0;
    for (const line of this.value.split('\n')) {
      for (const text of wrapText(line, columns)) {
        result.push({ text, start });
        start += text.length;
      }
      start++;
    }
    this.wrapped = { value: this.value, columns, rows: result };
    return result;
  }

  offsetAt(row: { text: string; start: number }, column: number): number {
    let offset = row.start;
    let x = 0;
    for (const glyph of segmentGraphemes(row.text)) {
      const width = measureGraphemeWidth(glyph);
      if (column < x + Math.max(1, width / 2)) break;
      x += width;
      offset += glyph.length;
    }
    return offset;
  }

  edit(input: TuiInput, multiline: boolean, columns?: number): boolean {
    if (input.kind === 'mouse') return false;
    if (input.kind === 'paste') {
      this.insert(multiline ? input.text.replace(/\r\n|\r/g, '\n') : input.text.replace(/[\r\n]+/g, ' '));
      return true;
    }
    if (input.ctrl && input.name === 'j' && multiline) { this.newline(); return true }
    const before = this.value.slice(0, this.cursor);
    const after = this.value.slice(this.cursor);
    const extend = Boolean(input.shift);
    const { start, end } = this.selection;
    if ((input.ctrl || input.meta) && input.name === 'a') {
      this.setCursor(0);
      this.setCursor(this.value.length, true);
      return true;
    }
    switch (input.name) {
      case 'home': this.setCursor(input.ctrl ? 0 : before.lastIndexOf('\n') + 1, extend); return true;
      case 'end': this.setCursor(input.ctrl ? this.value.length : this.cursor + (after.indexOf('\n') < 0 ? after.length : after.indexOf('\n')), extend); return true;
      case 'left':
        this.setCursor(!extend && start !== end ? start : this.cursor - (segmentGraphemes(before).at(-1)?.length ?? 0), extend);
        return true;
      case 'right':
        this.setCursor(!extend && start !== end ? end : this.cursor + (segmentGraphemes(after)[0]?.length ?? 0), extend);
        return true;
      case 'up':
      case 'down': {
        const rows = this.rows(columns ?? Number.MAX_SAFE_INTEGER);
        const row = Math.max(0, rows.findLastIndex(line => line.start <= this.cursor));
        const targetIndex = row + (input.name === 'up' ? -1 : 1);
        const target = rows[targetIndex];
        if (target) {
          const wanted = this.wantedColumn ?? measureTextWidth(this.value.slice(itemAt(rows, row).start, this.cursor));
          let offset = this.offsetAt(target, wanted);
          // A wrapped boundary belongs to the next visual row.
          if (rows[targetIndex + 1]?.start === offset) {
            offset -= segmentGraphemes(target.text).at(-1)?.length ?? 0;
          }
          this.setCursor(offset, extend);
          this.wantedColumn = wanted;
        }
        return true;
      }
      case 'backspace': this.backspace(); return true;
      case 'delete': this.deleteForward(); return true;
      case 'enter': if (multiline) { this.newline(); return true } return false;
      default:
        if (!input.text || input.ctrl || input.alt || input.meta) return false;
        this.insert(input.text);
        return true;
    }
  }

  handleKey(event: KeyEvent): TextareaKeyResult {
    if (event.kind !== 'key') return 'ignored';
    if (event.name === 'enter' && event.alt) return 'submit';
    if (event.name === 'enter') {
      this.newline();
      return 'newline';
    }
    if (event.name === 'backspace') {
      this.backspace();
      return 'handled';
    }
    if (event.name === 'delete') {
      this.deleteForward();
      return 'handled';
    }
    if (event.name === 'left') {
      this.moveLeft();
      return 'handled';
    }
    if (event.name === 'right') {
      this.moveRight();
      return 'handled';
    }
    if (event.text && !event.ctrl && !event.alt) {
      this.insert(event.text);
      return 'handled';
    }
    return 'ignored';
  }

  cursorPoint(): { row: number; column: number } {
    const before = this.value.slice(0, this.cursor);
    const lines = before.split('\n');
    return {
      row: lines.length - 1,
      column: lines.at(-1)?.length ?? 0,
    };
  }

  lines(): string[] {
    return this.value.length > 0 ? this.value.split('\n') : [''];
  }
}

export interface TextareaOptions {
  style?: Style;
  placeholderStyle?: Style;
  cursorStyle?: Style;
  scroll?: ScrollState;
}

export class Textarea {
  constructor(
    private readonly model: TextareaModel,
    private readonly options: TextareaOptions = {},
  ) {}

  render(buffer: Buffer, area: Rect): void {
    if (area.width <= 0 || area.height <= 0) return;
    const baseStyle = this.options.style ?? DEFAULT_STYLE;
    const lines = this.model.lines();
    const cursor = this.model.cursorPoint();
    const scroll = this.options.scroll ?? new ScrollState({
      viewportSize: area.height,
      contentSize: lines.length,
    });
    scroll.updateViewportSize(area.height);
    scroll.updateContentSize(lines.length);

    if (!this.model.value && this.model.placeholder) {
      buffer.writeText(
        area.x,
        area.y,
        padLineText(this.model.placeholder, area.width),
        mergeStyle(baseStyle, this.options.placeholderStyle ?? DEFAULT_STYLE),
      );
      return;
    }

    for (let row = 0; row < area.height; row += 1) {
      const lineIndex = scroll.offset + row;
      const text = padLineText(lines[lineIndex] ?? '', area.width);
      buffer.writeText(area.x, area.y + row, text, baseStyle);
    }

    const cursorRow = cursor.row - scroll.offset;
    if (cursorRow >= 0 && cursorRow < area.height && cursor.column < area.width) {
      const x = area.x + cursor.column;
      const y = area.y + cursorRow;
      const cell = buffer.cellAt(x, y);
      buffer.setCell(x, y, {
        ...cell,
        style: mergeStyle(cell.style, this.options.cursorStyle ?? { inverse: true }),
      });
    }
  }
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value));
}
