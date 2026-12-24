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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import { Buffer } from './buffer.js';
import { rect, type Rect } from './geometry.js';
import { DEFAULT_STYLE, mergeStyle, type Style } from './style.js';
import {
  clipLine,
  line,
  normalizeText,
  padLineText,
  renderLine,
  type TextInput,
} from './text.js';
import type { Widget } from './widgets.js';
import { measureTextWidth, segmentGraphemes } from './width.js';

export type AnchoredOverlayPlacement = 'bottom' | 'top';
export type AnchoredOverlayPreferredPlacement = AnchoredOverlayPlacement | 'auto';

export interface ComponentPalette {
  surface?: Style;
  text?: Style;
  muted?: Style;
  accent?: Style;
  focus?: Style;
  border?: Style;
  danger?: Style;
  success?: Style;
  warning?: Style;
}

export interface AnchoredOverlayLayoutOptions {
  width: number;
  preferredHeight: number;
  minHeight?: number;
  placement?: AnchoredOverlayPreferredPlacement;
  gap?: number;
  viewportPadding?: number;
  matchAnchorWidth?: boolean;
}

export interface AnchoredOverlayLayout {
  rect: Rect;
  placement: AnchoredOverlayPlacement;
  maxHeight: number;
}

export function resolveAnchoredOverlayRect(
  viewport: Rect,
  anchor: Rect,
  options: AnchoredOverlayLayoutOptions,
): AnchoredOverlayLayout {
  const padding = Math.max(0, Math.floor(options.viewportPadding ?? 0));
  const gap = Math.max(0, Math.floor(options.gap ?? 0));
  const minHeight = Math.max(1, Math.floor(options.minHeight ?? 1));
  const preferredHeight = Math.max(minHeight, Math.floor(options.preferredHeight));
  const width = Math.min(
    Math.max(0, viewport.width - padding * 2),
    Math.max(1, Math.floor(options.matchAnchorWidth ? Math.max(anchor.width, options.width) : options.width)),
  );
  const preferred = options.placement ?? 'bottom';

  const belowTop = anchor.y + anchor.height + gap;
  const aboveBottom = anchor.y - gap;
  const availableBelow = viewport.y + viewport.height - padding - belowTop;
  const availableAbove = aboveBottom - (viewport.y + padding);
  const placement = choosePlacement(preferred, availableBelow, availableAbove, minHeight, preferredHeight);
  const availableHeight = placement === 'bottom' ? availableBelow : availableAbove;
  const height = Math.max(0, Math.min(preferredHeight, Math.max(0, availableHeight)));
  const fallbackHeight = height >= minHeight ? height : Math.min(preferredHeight, Math.max(0, viewport.height - padding * 2));
  const y = placement === 'bottom'
    ? belowTop
    : aboveBottom - fallbackHeight;
  const x = clamp(anchor.x, viewport.x + padding, viewport.x + viewport.width - padding - width);

  return {
    rect: rect(x, clamp(y, viewport.y + padding, viewport.y + viewport.height - padding - fallbackHeight), width, fallbackHeight),
    placement,
    maxHeight: fallbackHeight,
  };
}

export interface SurfacePanelOptions {
  title?: string;
  active?: boolean;
  activeLabel?: string;
  palette?: ComponentPalette;
  child?: Widget;
}

export class SurfacePanel implements Widget {
  constructor(private readonly options: SurfacePanelOptions = {}) {}

  render(buffer: Buffer, area: Rect): void {
    const palette = normalizePalette(this.options.palette);
    fillRect(buffer, area, palette.surface);
    drawBorder(buffer, area, omitUndefined({
      style: this.options.active ? palette.accent : palette.border,
      title: this.options.title,
      titleStyle: this.options.active ? palette.accent : palette.text,
      rightLabel: this.options.active ? this.options.activeLabel : undefined,
      rightLabelStyle: palette.accent,
    }));
    this.options.child?.render(buffer, inset(area, 1));
  }
}

export interface CardOptions {
  title?: string;
  subtitle?: string;
  lines?: TextInput;
  palette?: ComponentPalette;
  selected?: boolean;
  padding?: number;
}

export class Card implements Widget {
  constructor(private readonly options: CardOptions = {}) {}

  render(buffer: Buffer, area: Rect): void {
    const palette = normalizePalette(this.options.palette);
    fillRect(buffer, area, palette.surface);
    const borderStyle = this.options.selected ? palette.focus : palette.border;
    drawBorder(buffer, area, omitUndefined({
      style: borderStyle,
      title: this.options.title,
      titleStyle: this.options.selected ? palette.focus : palette.text,
      rightLabel: this.options.subtitle,
      rightLabelStyle: palette.muted,
    }));

    const padding = Math.max(0, Math.floor(this.options.padding ?? 1));
    const content = inset(area, 1 + padding);
    renderTextLines(buffer, content, this.options.lines ?? [], palette.text);
  }
}

export interface DrawerOptions {
  title?: string;
  side?: 'right' | 'left';
  width: number;
  palette?: ComponentPalette;
  child?: Widget;
}

export class Drawer implements Widget {
  constructor(private readonly options: DrawerOptions) {}

  render(buffer: Buffer, area: Rect): void {
    const palette = normalizePalette(this.options.palette);
    const width = Math.min(area.width, Math.max(1, Math.floor(this.options.width)));
    const drawer = this.options.side === 'left'
      ? rect(area.x, area.y, width, area.height)
      : rect(area.x + area.width - width, area.y, width, area.height);
    fillRect(buffer, drawer, palette.surface);
    drawBorder(buffer, drawer, {
      style: palette.accent,
      ...optionalField('title', this.options.title),
      titleStyle: palette.accent,
    });
    this.options.child?.render(buffer, inset(drawer, 1));
  }
}

export interface AnchoredOverlayOptions extends Partial<AnchoredOverlayLayoutOptions> {
  anchor: Rect;
  lines: TextInput;
  palette?: ComponentPalette;
  selectedIndex?: number;
  bordered?: boolean;
}

export class AnchoredOverlay implements Widget {
  constructor(private readonly options: AnchoredOverlayOptions) {}

  render(buffer: Buffer, area: Rect): void {
    const normalized = normalizeText(this.options.lines, normalizePalette(this.options.palette).text);
    const width = this.options.width ?? Math.max(12, ...normalized.lines.map((entry) => entry.width + 2));
    const bordered = Boolean(this.options.bordered);
    const contentPreferredHeight = this.options.preferredHeight ?? normalized.lines.length;
    const preferredHeight = contentPreferredHeight + (bordered ? 2 : 0);
    const layout = resolveAnchoredOverlayRect(area, this.options.anchor, omitUndefined({
      width,
      preferredHeight,
      minHeight: this.options.minHeight,
      placement: this.options.placement,
      gap: this.options.gap,
      viewportPadding: this.options.viewportPadding,
      matchAnchorWidth: this.options.matchAnchorWidth,
    }));
    const palette = normalizePalette(this.options.palette);
    fillRect(buffer, layout.rect, palette.surface);
    if (bordered) {
      drawBorder(buffer, layout.rect, { style: palette.border });
    }
    const contentRect = bordered ? inset(layout.rect, 1) : layout.rect;
    normalized.lines.slice(0, contentRect.height).forEach((entry, index) => {
      const rowStyle = index === this.options.selectedIndex ? palette.focus : palette.text;
      renderLine(buffer, row(contentRect, index), line(entry.spans.map((nextSpan) => ({
        text: nextSpan.text,
        style: mergeStyle(nextSpan.style, rowStyle),
      }))), { baseStyle: rowStyle });
    });
  }
}

export interface RichComposerSuggestion {
  label: string;
  detail?: string;
}

export interface RichComposerOptions {
  value: string;
  cursor?: number;
  placeholder?: string;
  inputMode?: string;
  chips?: string[];
  suggestions?: RichComposerSuggestion[];
  selectedSuggestion?: number;
  metaLeft?: string[];
  metaRight?: string[];
  sending?: boolean;
  palette?: ComponentPalette;
  minInputRows?: number;
  maxInputRows?: number;
}

export class RichComposer implements Widget {
  constructor(private readonly options: RichComposerOptions) {}

  render(buffer: Buffer, area: Rect): void {
    if (area.width <= 0 || area.height <= 0) return;
    const palette = normalizePalette(this.options.palette);
    fillRect(buffer, area, palette.surface);
    let cursorY = area.y;

    if (this.options.chips?.length && cursorY < area.y + area.height) {
      renderChipRow(buffer, row(area, cursorY - area.y), this.options.chips, palette);
      cursorY += 1;
    }

    const metaHeight = 1;
    const inputRows = Math.max(
      Math.floor(this.options.minInputRows ?? 2),
      Math.min(Math.floor(this.options.maxInputRows ?? 4), area.y + area.height - cursorY - metaHeight - 2),
    );
    const boxHeight = Math.max(3, inputRows + 2);
    const box = rect(area.x, cursorY, area.width, Math.min(boxHeight, area.y + area.height - cursorY - metaHeight));
    drawBorder(buffer, box, {
      style: palette.border,
      title: 'Composer',
      titleStyle: palette.accent,
    });
    renderComposerInput(buffer, inset(box, 1), this.options, palette);
    cursorY += box.height;

    if (cursorY < area.y + area.height) {
      renderComposerMeta(buffer, row(area, cursorY - area.y), this.options, palette);
    }
  }
}

function renderComposerInput(
  buffer: Buffer,
  area: Rect,
  options: RichComposerOptions,
  palette: Required<ComponentPalette>,
): void {
  const lines = options.value.length > 0 ? options.value.split('\n') : [options.placeholder ?? ''];
  const style = options.value.length > 0 ? palette.text : palette.muted;
  for (let index = 0; index < area.height; index += 1) {
    const text = lines[index] ?? '';
    buffer.writeText(area.x, area.y + index, padLineText(clipText(text, area.width), area.width), style);
  }
  if (!options.value || options.cursor === undefined) return;
  const cursor = cursorPoint(options.value, options.cursor);
  if (cursor.row >= area.height || cursor.column >= area.width) return;
  const x = area.x + cursor.column;
  const y = area.y + cursor.row;
  const cell = buffer.cellAt(x, y);
  buffer.setCell(x, y, {
    ...cell,
    style: mergeStyle(cell.style, { underline: true }),
  });
}

function renderChipRow(buffer: Buffer, area: Rect, chips: string[], palette: Required<ComponentPalette>): void {
  let x = area.x;
  for (const chip of chips) {
    const text = `[${chip}]`;
    if (x + measureTextWidth(text) > area.x + area.width) break;
    buffer.writeText(x, area.y, text, palette.accent);
    x += measureTextWidth(text) + 1;
  }
}

function renderComposerMeta(buffer: Buffer, area: Rect, options: RichComposerOptions, palette: Required<ComponentPalette>): void {
  const left = [options.inputMode?.toUpperCase(), ...(options.metaLeft ?? [])].filter(Boolean).join('  ');
  const right = [...(options.metaRight ?? []), options.sending ? 'Sending' : null].filter(Boolean).join('  ');
  const rightWidth = measureTextWidth(right);
  const leftWidth = Math.max(0, area.width - rightWidth - (right ? 2 : 0));
  buffer.writeText(area.x, area.y, padLineText(clipText(left, leftWidth), leftWidth), palette.muted);
  if (right) {
    buffer.writeText(area.x + area.width - rightWidth, area.y, right, palette.accent);
  }
}

function renderTextLines(buffer: Buffer, area: Rect, input: TextInput, baseStyle: Style): void {
  const lines = normalizeText(input, baseStyle).lines;
  lines.slice(0, area.height).forEach((entry, index) => {
    renderLine(buffer, row(area, index), clipLine(entry, area.width), { baseStyle });
  });
}

function drawBorder(
  buffer: Buffer,
  area: Rect,
  options: {
    style: Style;
    title?: string;
    titleStyle?: Style;
    rightLabel?: string;
    rightLabelStyle?: Style;
  },
): void {
  if (area.width <= 0 || area.height <= 0) return;
  if (area.width < 2 || area.height < 2) {
    buffer.writeText(area.x, area.y, clipText(options.title ?? '', area.width), options.titleStyle ?? options.style);
    return;
  }

  buffer.writeText(area.x, area.y, '+', options.style);
  buffer.writeText(area.x + area.width - 1, area.y, '+', options.style);
  buffer.writeText(area.x, area.y + area.height - 1, '+', options.style);
  buffer.writeText(area.x + area.width - 1, area.y + area.height - 1, '+', options.style);
  for (let x = area.x + 1; x < area.x + area.width - 1; x += 1) {
    buffer.writeText(x, area.y, '-', options.style);
    buffer.writeText(x, area.y + area.height - 1, '-', options.style);
  }
  for (let y = area.y + 1; y < area.y + area.height - 1; y += 1) {
    buffer.writeText(area.x, y, '|', options.style);
    buffer.writeText(area.x + area.width - 1, y, '|', options.style);
  }

  if (options.title) {
    buffer.writeText(
      area.x + 2,
      area.y,
      ` ${clipText(options.title, Math.max(0, area.width - 8))} `,
      options.titleStyle ?? options.style,
    );
  }
  if (options.rightLabel && area.width > 6) {
    const label = ` ${clipText(options.rightLabel, Math.max(0, area.width - 6))} `;
    buffer.writeText(area.x + area.width - label.length - 1, area.y, label, options.rightLabelStyle ?? options.style);
  }
}

function fillRect(buffer: Buffer, area: Rect, fillStyle: Style): void {
  buffer.clearRect(area.x, area.y, area.width, area.height, fillStyle);
}

function row(area: Rect, index: number): Rect {
  return rect(area.x, area.y + index, area.width, 1);
}

function inset(area: Rect, amount: number): Rect {
  return rect(area.x + amount, area.y + amount, Math.max(0, area.width - amount * 2), Math.max(0, area.height - amount * 2));
}

function choosePlacement(
  preferred: AnchoredOverlayPreferredPlacement,
  availableBelow: number,
  availableAbove: number,
  minHeight: number,
  preferredHeight: number,
): AnchoredOverlayPlacement {
  if (preferred === 'auto') {
    const belowFits = availableBelow >= preferredHeight;
    const aboveFits = availableAbove >= preferredHeight;
    if (belowFits && aboveFits) return availableBelow >= availableAbove ? 'bottom' : 'top';
    if (belowFits) return 'bottom';
    if (aboveFits) return 'top';
    return availableBelow >= availableAbove ? 'bottom' : 'top';
  }
  if (preferred === 'bottom') {
    if (availableBelow >= preferredHeight) return 'bottom';
    if (availableAbove >= preferredHeight) return 'top';
    return availableBelow >= minHeight && availableBelow >= availableAbove ? 'bottom' : 'top';
  }
  if (availableAbove >= preferredHeight) return 'top';
  if (availableBelow >= preferredHeight) return 'bottom';
  return availableAbove >= minHeight && availableAbove >= availableBelow ? 'top' : 'bottom';
}

function clamp(value: number, min: number, max: number): number {
  if (max < min) return min;
  return Math.max(min, Math.min(max, value));
}

function clipText(value: string, width: number): string {
  if (width <= 0) return '';
  let output = '';
  let used = 0;
  for (const grapheme of segmentGraphemes(value)) {
    const nextWidth = measureTextWidth(grapheme);
    if (used + nextWidth > width) break;
    output += grapheme;
    used += nextWidth;
  }
  return output;
}

function cursorPoint(value: string, cursor: number): { row: number; column: number } {
  const before = value.slice(0, Math.max(0, Math.min(cursor, value.length)));
  const lines = before.split('\n');
  return {
    row: lines.length - 1,
    column: measureTextWidth(lines.at(-1) ?? ''),
  };
}

function normalizePalette(palette: ComponentPalette | undefined): Required<ComponentPalette> {
  return {
    surface: palette?.surface ?? DEFAULT_STYLE,
    text: palette?.text ?? DEFAULT_STYLE,
    muted: palette?.muted ?? palette?.text ?? DEFAULT_STYLE,
    accent: palette?.accent ?? palette?.text ?? DEFAULT_STYLE,
    focus: palette?.focus ?? palette?.accent ?? palette?.text ?? DEFAULT_STYLE,
    border: palette?.border ?? palette?.muted ?? DEFAULT_STYLE,
    danger: palette?.danger ?? palette?.text ?? DEFAULT_STYLE,
    success: palette?.success ?? palette?.text ?? DEFAULT_STYLE,
    warning: palette?.warning ?? palette?.accent ?? DEFAULT_STYLE,
  };
}
