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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { Buffer } from './buffer.js';
import { insetRect, type Rect } from './geometry.js';
import { type Style, DEFAULT_STYLE } from './style.js';
import {
  normalizeText,
  renderLine,
  wrapLine,
  type TextAlign,
  type TextInput,
} from './text.js';
import { measureTextWidth, segmentGraphemes } from './width.js';

export interface Widget {
  render(buffer: Buffer, area: Rect): void;
}

export class Text implements Widget {
  constructor(
    private readonly text: string,
    private readonly textStyle: Style = DEFAULT_STYLE,
  ) {}

  render(buffer: Buffer, area: Rect): void {
    if (area.width <= 0 || area.height <= 0) return;
    const clipped = clipTextToWidth(this.text, area.width);
    buffer.writeText(area.x, area.y, clipped, this.textStyle);
  }
}

export interface ParagraphOptions {
  wrap?: boolean;
  align?: TextAlign;
  style?: Style;
}

export class Paragraph implements Widget {
  constructor(
    private readonly text: TextInput,
    private readonly options: ParagraphOptions = {},
  ) {}

  render(buffer: Buffer, area: Rect): void {
    if (area.width <= 0 || area.height <= 0) return;
    const normalized = normalizeText(this.text, this.options.style ?? DEFAULT_STYLE);
    const lines = normalized.lines.flatMap((entry) => this.options.wrap ? wrapLine(entry, area.width) : [entry]);

    for (let index = 0; index < Math.min(area.height, lines.length); index += 1) {
      renderLine(buffer, {
        x: area.x,
        y: area.y + index,
        width: area.width,
        height: 1,
      }, itemAt(lines, index), omitUndefined({
        align: this.options.align,
        baseStyle: this.options.style,
      }));
    }
  }
}

export interface BoxOptions {
  border?: boolean;
  title?: string;
  style?: Style;
  child?: Widget;
}

export class Box implements Widget {
  private readonly border: boolean;
  private readonly title: string | undefined;
  private readonly boxStyle: Style;
  private readonly child: Widget | undefined;

  constructor(options: BoxOptions = {}) {
    this.border = Boolean(options.border);
    this.title = options.title;
    this.boxStyle = options.style ?? DEFAULT_STYLE;
    this.child = options.child;
  }

  render(buffer: Buffer, area: Rect): void {
    if (area.width <= 0 || area.height <= 0) return;

    if (this.border) {
      drawBorder(buffer, area, this.boxStyle, this.title);
      this.child?.render(buffer, insetRect(area, 1));
      return;
    }

    this.child?.render(buffer, area);
  }
}

export interface ListOptions {
  items: string[];
  selectedIndex?: number;
  style?: Style;
  selectedStyle?: Style;
}

export class List implements Widget {
  private readonly items: string[];
  private readonly selectedIndex: number;
  private readonly listStyle: Style;
  private readonly selectedStyle: Style;

  constructor(options: ListOptions) {
    this.items = options.items;
    this.selectedIndex = options.selectedIndex ?? -1;
    this.listStyle = options.style ?? DEFAULT_STYLE;
    this.selectedStyle = options.selectedStyle ?? this.listStyle;
  }

  render(buffer: Buffer, area: Rect): void {
    for (let row = 0; row < Math.min(area.height, this.items.length); row += 1) {
      const itemStyle = row === this.selectedIndex ? this.selectedStyle : this.listStyle;
      const text = clipTextToWidth(itemAt(this.items, row), area.width).padEnd(area.width, ' ');
      buffer.writeText(area.x, area.y + row, text, itemStyle);
    }
  }
}

export interface InputModelOptions {
  value?: string;
  cursor?: number;
  placeholder?: string;
}

export class InputModel {
  value: string;
  cursor: number;
  placeholder: string;

  constructor(options: InputModelOptions = {}) {
    this.value = options.value ?? '';
    this.cursor = Math.max(0, Math.min(options.cursor ?? this.value.length, this.value.length));
    this.placeholder = options.placeholder ?? '';
  }

  insert(text: string): void {
    this.value = `${this.value.slice(0, this.cursor)}${text}${this.value.slice(this.cursor)}`;
    this.cursor += text.length;
  }

  backspace(): void {
    if (this.cursor <= 0) return;
    this.value = `${this.value.slice(0, this.cursor - 1)}${this.value.slice(this.cursor)}`;
    this.cursor -= 1;
  }

  deleteForward(): void {
    if (this.cursor >= this.value.length) return;
    this.value = `${this.value.slice(0, this.cursor)}${this.value.slice(this.cursor + 1)}`;
  }

  move(delta: number): void {
    this.cursor = Math.max(0, Math.min(this.value.length, this.cursor + delta));
  }
}

function drawBorder(buffer: Buffer, area: Rect, borderStyle: Style, title?: string): void {
  if (area.width < 2 || area.height < 2) return;

  buffer.writeText(area.x, area.y, '+', borderStyle);
  buffer.writeText(area.x + area.width - 1, area.y, '+', borderStyle);
  buffer.writeText(area.x, area.y + area.height - 1, '+', borderStyle);
  buffer.writeText(area.x + area.width - 1, area.y + area.height - 1, '+', borderStyle);

  for (let x = area.x + 1; x < area.x + area.width - 1; x += 1) {
    buffer.writeText(x, area.y, '-', borderStyle);
    buffer.writeText(x, area.y + area.height - 1, '-', borderStyle);
  }

  for (let y = area.y + 1; y < area.y + area.height - 1; y += 1) {
    buffer.writeText(area.x, y, '|', borderStyle);
    buffer.writeText(area.x + area.width - 1, y, '|', borderStyle);
  }

  if (title && area.width > 4) {
    const available = area.width - 4;
    buffer.writeText(area.x + 1, area.y, ` ${clipTextToWidth(title, available)} `, borderStyle);
  }
}

function clipTextToWidth(text: string, maxWidth: number): string {
  let output = '';
  let width = 0;

  for (const grapheme of segmentGraphemes(text)) {
    const nextWidth = measureTextWidth(grapheme);
    if (width + nextWidth > maxWidth) break;
    output += grapheme;
    width += nextWidth;
  }

  return output;
}
