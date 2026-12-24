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
import { omitUndefined, optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { TuiFocusTarget, TuiFrame, TuiMarkdownRow, TuiNavigation, TuiPage, TuiRect, TuiStyle, TuiSurface, TuiTextEditor } from '@mokrew/contracts/tui';

export interface Marker { text: string; tone: Tone; open?: boolean }

export interface Choice {
  id: string;
  label: string;
  detail?: string;
  use(): unknown | Promise<unknown>;
  disabled?: boolean;
  close?: boolean;
  tone?: Tone;
  marker?: Marker;
}
export interface Pages { v: number; h: number; follow?: boolean }
export interface PageRegion {
  id: string;
  area: TuiRect;
  pages: Pages;
  vertical: number;
  horizontal: number;
  headerY?: number;
  field?: boolean;
}

export type Tone = 'normal' | 'muted' | 'accent' | 'danger' | 'user' | 'assistant' | 'detail' | 'secondary' | 'success' | 'warning' | 'info';
export type ViewStyles = Record<Tone | 'focus' | 'input', TuiStyle>;

const panelLabelShare = .55;
const panelMarks = (current?: string) => current === undefined ? 2 : 4;

export class View {
  private readonly controls = new Map<string, { target: TuiFocusTarget; choice: Choice; text?: string; draw?(focused: boolean): void }>();
  private readonly fields = new Map<string, { offset(x: number, y: number): number; width: number; caret?: TuiRect }>();
  private readonly pageButtons: { x: number; y: number; region: PageRegion; step: number }[] = [];
  readonly regions: PageRegion[] = [];
  bounds?: TuiRect;

  constructor(readonly frame: TuiFrame, readonly surface: TuiSurface, private readonly navigation: TuiNavigation,
    private readonly styles: ViewStyles) {}

  get focused(): Choice | undefined { return this.controls.get(this.navigation.activeId ?? '')?.choice }
  get focusId(): string | null { return this.navigation.activeId }
  get defaultRegion(): PageRegion | undefined { return this.regions[0] }
  region(id: string): PageRegion | undefined { return this.regions.find(item => item.id === id) }
  pageAt(x: number, y: number) { return this.pageButtons.find(button => button.x === x && button.y === y) }
  hit(x: number, y: number): Choice | undefined {
    return this.controls.get(this.navigation.hit(x, y) ?? '')?.choice;
  }
  anchor(id?: string): TuiRect | undefined { return this.controls.get(id ?? this.focusId ?? '')?.target }
  contains(x: number, y: number): boolean {
    const area = this.bounds;
    return !area || x >= area.x && x < area.x + area.width && y >= area.y && y < area.y + area.height;
  }
  fieldAt(id: string) { return this.fields.get(id) }
  focus(id: string): boolean { return this.navigation.focus(id) }
  regionAt(x: number, y: number): PageRegion | undefined {
    return this.regions.find(({ area, headerY }) => x >= area.x && x < area.x + area.width
      && y >= Math.min(area.y - 1, headerY ?? area.y - 1) && y < area.y + area.height);
  }
  regionForFocus(): PageRegion | undefined {
    const target = this.controls.get(this.navigation.activeId ?? '')?.target;
    return target ? this.regions.find(region => target.id === region.id + ':horizontal' || target.id === region.id)
      ?? this.regionAt(target.x, target.y) : undefined;
  }
  firstInRegion(id: string): string | undefined {
    for (const { target } of this.controls.values()) {
      if (!target.disabled && this.regionAt(target.x, target.y)?.id === id) return target.id;
    }
    return undefined;
  }

  focusablePager(id: string, turn: (region: PageRegion, step: number) => void): void {
    for (const { x, y, region, step } of this.pageButtons) {
      if (region.id !== id || region.pages.v + step < 0 || region.pages.v + step >= region.vertical) continue;
      const label = step < 0 ? '-' : '+';
      this.control(x, y, 1, { id: `${id}:page:${step}`, label, tone: 'accent', use: () => turn(region, step) });
    }
  }

  text(x: number, y: number, text: string, width: number, tone: Tone = 'normal'): void {
    this.put(x, y, text, width, this.styles[tone]);
  }

  private put(x: number, y: number, text: string, width: number, style: TuiStyle): void {
    if (width > 0) this.frame.put(x, y, text.replace(/[\x00-\x1f\x7f-\x9f]/g, ' '), width, style);
  }

  markdown(area: TuiRect, row: TuiMarkdownRow, left = 0, tone?: Tone): void {
    let column = 0;
    for (const { text, style, code } of row.spans) {
      const end = column + this.surface.textWidth(text);
      const start = Math.max(column, left);
      const width = Math.min(end, left + area.width) - start;
      if (width > 0) this.frame.put(area.x + start - left, area.y, this.surface.columns(text, start - column, width), width,
        { ...this.styles[tone ?? 'normal'], ...(code && tone !== 'muted' ? { fg: this.styles.info.fg } : {}), ...style });
      column = end;
      if (column >= left + area.width) break;
    }
  }

  clear(area: TuiRect): void {
    for (let y = area.y; y < area.y + area.height; y++) this.text(area.x, y, ' '.repeat(Math.max(0, area.width)), area.width);
  }

  box(area: TuiRect, title: string, tone: Tone = 'accent', reserveRight = 0): void {
    const { x, y, width, height } = area;
    if (width < 3 || height < 3) return;
    this.text(x, y, '┌' + '─'.repeat(width - 2) + '┐', width, tone);
    if (title) this.text(x + 2, y, ' ' + title + ' ', width - 4 - reserveRight, 'accent');
    for (let line = 1; line < height - 1; line++) {
      this.text(x, y + line, '│', 1, tone);
      this.text(x + width - 1, y + line, '│', 1, tone);
    }
    this.text(x, y + height - 1, '└' + '─'.repeat(width - 2) + '┘', width, tone);
  }

  field(area: TuiRect, choice: Choice, model: TuiTextEditor, pages: Pages,
    options: { editing?: boolean; placeholder?: string; label?: string; prefix?: string; secret?: boolean; bar?: boolean } = {}): void {
    const { editing, label = '', prefix = '', placeholder = '', bar = false } = options;
    const bordered = area.height >= 3;
    const margin = bordered && area.width >= 12 ? 2 : 1;
    const prefixWidth = this.surface.textWidth(prefix);
    const body = { x: area.x + margin + prefixWidth, y: area.y + Number(bordered),
      width: Math.max(1, area.width - margin * 2 - prefixWidth), height: Math.max(1, area.height - 2 * Number(bordered)) };
    const width = prefix ? Number.MAX_SAFE_INTEGER : Math.max(1, body.width - 1);
    const lines = model.rows(width);
    const row = Math.max(0, lines.findLastIndex(line => line.start <= model.cursor));
    const cursorColumn = this.surface.textWidth(model.value.slice(itemAt(lines, row).start, model.cursor));
    const left = prefix ? Math.max(0, cursorColumn - body.width + 1) : 0;
    if (editing && pages.follow !== false) pages.v = Math.floor(row / body.height);
    const visible = this.surface.page(lines.length, body.height, pages.v);
    pages.v = visible.index;
    const region = { id: choice.id, area, pages, vertical: visible.count, horizontal: 1, field: true };
    this.regions.push(region);
    const counter = `${visible.index + 1}/${visible.count}`;
    const counterX = area.x + area.width - counter.length - 6;
    const hasPager = bordered && visible.count > 1 && counterX >= area.x + 2;
    const caret = row >= visible.start && row < visible.end ? {
      x: body.x + Math.min(body.width - 1, cursorColumn - left), y: body.y + row - visible.start, width: 1, height: 1,
    } : undefined;
    this.fields.set(choice.id, { ...(caret !== undefined && { caret }), width,
      offset: (x, y) => model.offsetAt(itemAt(lines, Math.max(visible.start, Math.min(visible.end - 1, visible.start + y - body.y))),
        Math.max(0, x - body.x + left)) });
    this.controls.set(choice.id, { target: { ...area, id: choice.id, ...optionalField('disabled', choice.disabled) }, choice,
      draw: focused => {
        const tone = editing || focused ? 'accent' : 'muted';
        const style = bar ? this.styles.input : this.styles.normal;
        if (bar) this.put(area.x, area.y, ' '.repeat(area.width), area.width, style);
        if (bordered) this.box(area, label, tone);
        else if (!bar) this.text(area.x, area.y, focused ? '›' : '│', 1, tone);
        if (prefix) this.put(body.x - prefixWidth, body.y, prefix, prefixWidth, omitUndefined({ ...this.styles[tone], bg: style.bg }));
        if (hasPager) this.pager(region, counterX, area.y + area.height - 1, counter);
        if (!model.value) this.put(body.x, body.y, placeholder, body.width, omitUndefined({ ...this.styles.muted, bg: style.bg }));
        const selected = model.selection;
        for (let i = visible.start; i < visible.end && model.value; i++) {
          const line = itemAt(lines, i);
          const y = body.y + i - visible.start;
          const value = options.secret ? '•'.repeat(this.surface.textWidth(line.text)) : line.text;
          this.put(body.x, y, this.surface.columns(value, left, body.width), body.width, style);
          if (!editing || !focused || selected.start === selected.end) continue;
          const start = Math.max(selected.start - line.start, 0);
          const end = Math.min(selected.end - line.start, line.text.length);
          if (start >= end) continue;
          const at = this.surface.textWidth(line.text.slice(0, start));
          const chosen = this.surface.columns(options.secret ? value.slice(at, this.surface.textWidth(line.text.slice(0, end))) : line.text.slice(start, end),
            Math.max(0, left - at), body.width - Math.max(0, at - left));
          if (chosen) this.frame.put(body.x + Math.max(0, at - left), y, chosen, this.surface.textWidth(chosen), this.styles.focus);
        }
        if (editing && focused && caret) this.frame.cursor?.(caret.x, caret.y);
      },
    });
  }

  control(x: number, y: number, width: number, choice: Choice, text = choice.label, align: 'left' | 'right' = 'left'): void {
    width = Math.min(width, this.frame.columns - x);
    if (width < 1 || y < 0 || y >= this.frame.rows) return;
    const visible = this.surface.columns(text, 0, width);
    const inset = align === 'right' ? Math.max(0, width - this.surface.textWidth(visible)) : 0;
    this.controls.set(choice.id, { target: { id: choice.id, x: x + inset, y, width: width - inset, height: 1, ...optionalField('disabled', choice.disabled) },
      choice, text: visible });
  }

  buttons(area: Pick<TuiRect, 'x' | 'y' | 'width'>, choices: readonly Choice[]): number {
    let used = 0;
    let y = area.y;
    for (const choice of choices) {
      const text = ' ' + choice.label + ' ';
      const width = Math.min(area.width, this.surface.textWidth(text));
      if (used && used + width > area.width) { used = 0; y++ }
      this.control(area.x + used, y, width, choice, text);
      used += width + 1;
    }
    return y + (choices.length ? 1 : 0);
  }

  page(id: string, area: TuiRect, rows: number, columns: number | TuiPage, pages: Pages, title: string,
    openHorizontal: ((region: PageRegion) => void) | undefined, headerY = area.y - 1, showKeys = true) {
    const vertical = this.surface.page(rows, area.height, pages.follow ? Number.MAX_SAFE_INTEGER : pages.v);
    const horizontal = typeof columns === 'number' ? this.surface.page(columns, area.width, pages.h) : columns;
    pages.v = vertical.index;
    pages.h = horizontal.index;
    const region = { id, area, pages, vertical: vertical.count, horizontal: horizontal.count, headerY };
    this.regions.push(region);
    const counter = `${pages.v + 1}/${vertical.count}`;
    const verticalLabel = vertical.count > 1 ? showKeys ? `- ${counter} +` : counter : '';
    const horizontalLabel = horizontal.count > 1 ? `↔ ${pages.h + 1}/${horizontal.count}` : '';
    const horizontalRoom = area.width - verticalLabel.length - (verticalLabel ? 2 : 0);
    const h = horizontalRoom >= horizontalLabel.length ? horizontalLabel : horizontalRoom > 0 && horizontalLabel ? '↔' : '';
    const right = area.x + area.width;
    const verticalEnd = right - (!h ? 0 : h.length + 2);
    const verticalX = Math.max(area.x, verticalEnd - verticalLabel.length);
    const headerWidth = Math.max(0, (verticalLabel ? verticalX - 1 : h ? right - h.length - 1 : right) - area.x);
    this.text(area.x, headerY, title, headerWidth, 'accent');
    if (verticalLabel && showKeys && verticalEnd - verticalX >= verticalLabel.length) this.pager(region, verticalX, headerY, counter);
    else this.text(verticalX, headerY, verticalLabel, verticalEnd - verticalX, 'muted');
    if (h && openHorizontal) this.control(right - h.length, headerY, h.length,
      { id: id + ':horizontal', label: horizontalLabel, use: () => openHorizontal(region) }, h);
    return { start: vertical.start, end: vertical.end, left: horizontal.start, headerWidth };
  }

  private pager(region: PageRegion, x: number, y: number, counter: string): void {
    this.text(x, y, `- ${counter} +`, counter.length + 4, 'muted');
    const next = x + counter.length + 3;
    if (region.pages.v > 0) this.text(x, y, '-', 1, 'accent');
    if (region.pages.v < region.vertical - 1) this.text(next, y, '+', 1, 'accent');
    this.pageButtons.push({ x, y, region, step: -1 }, { x: next, y, region, step: 1 });
  }

  panelWidth(choices: readonly Choice[], current?: string): number {
    let label = 0;
    let detail = 0;
    for (const choice of choices) {
      label = Math.max(label, this.surface.textWidth(choice.label));
      if (choice.detail) detail = Math.max(detail, this.surface.textWidth(choice.detail));
    }
    const first = panelMarks(current) + label;
    // All rows share the same column boundary, even when the longest label and detail occur on different rows.
    return detail ? Math.max(24, Math.ceil((first + 1) / panelLabelShare), first + 2 + Math.min(35, detail)) : first;
  }

  panelRows(id: string, area: TuiRect, choices: readonly Choice[], selected: number,
    options: { current?: string; headerY?: number; title?: string; showKeys?: boolean; active?: boolean } = {}): void {
    const { current, headerY, title = '', showKeys = true, active = true } = options;
    const pages = { v: Math.floor(Math.max(0, selected) / area.height), h: 0 };
    const range = this.page(id, area, choices.length, 0, pages, title, undefined, headerY, showKeys);
    const marks = panelMarks(current);
    const hasDetails = area.width >= 24 && choices.some(choice => choice.detail);
    const widest = hasDetails ? choices.reduce((width, choice) => Math.max(width, this.surface.textWidth(choice.label)), 0) : 0;
    const labelWidth = hasDetails ? Math.min(Math.floor(area.width * panelLabelShare), marks + widest + 2) : area.width;
    for (let at = range.start; at < range.end; at++) {
      const choice = itemAt(choices, at);
      const row = { x: area.x, y: area.y + at - range.start, width: area.width, height: 1 };
      const focused = active && selected === at && !choice.disabled;
      const style = this.styles[focused ? 'focus' : choice.disabled ? 'muted' : 'normal'];
      const mark = current === undefined ? '' : choice.id === current ? '✓ ' : '  ';
      const prefix = (focused ? '› ' : '  ') + mark;
      const label = prefix + this.fit(choice.label, labelWidth - marks - Number(hasDetails));
      this.controls.set(choice.id, { choice, target: { ...row, id: choice.id, ...optionalField('disabled', choice.disabled) }, draw: () => {
        this.put(row.x, row.y, ' '.repeat(row.width), row.width, style);
        this.put(row.x, row.y, label, labelWidth, style);
        if (choice.detail && hasDetails) this.put(row.x + labelWidth, row.y, this.fit(choice.detail, row.width - labelWidth),
          row.width - labelWidth, focused ? style : this.styles.muted);
      } });
    }
  }

  fit(text: string, width: number): string {
    if (width <= 0) return '';
    return this.surface.textWidth(text) <= width ? text : this.surface.columns(text, 0, width - 1) + '…';
  }

  list(id: string, area: TuiRect, choices: readonly Choice[], pages: Pages, title: string,
    openHorizontal: (region: PageRegion) => void, headerY?: number): void {
    const width = choices.reduce((max, choice) => Math.max(max, this.surface.textWidth(choice.label)), 0);
    const range = this.page(id, area, choices.length, width + 2, pages, title, openHorizontal, headerY);
    for (let i = range.start; i < range.end; i++) {
      const choice = itemAt(choices, i);
      const text = '  ' + this.surface.columns(choice.label, range.left, area.width - 2);
      this.control(area.x, area.y + i - range.start, area.width, choice, text);
    }
  }

  finish(preferred?: string, active = true, focusRegion?: string): void {
    if (focusRegion) preferred = this.firstInRegion(focusRegion) ?? preferred;
    this.navigation.layout([...this.controls.values()].map(item => item.target), preferred ?? undefined);
    for (const { target, choice, text, draw } of this.controls.values()) {
      const focused = active && this.focusId === target.id;
      if (draw) { draw(focused); continue }
      if (text === undefined) continue;
      if (choice.marker) {
        const { text: marker, tone, open } = choice.marker;
        const arrow = open !== undefined;
        const offset = arrow ? 2 : 0;
        const width = this.surface.textWidth(marker);
        const focus = { ...this.styles.focus, underline: true };
        if (arrow) this.put(target.x, target.y, open ? '▾' : '▸', 1, focused ? focus : this.styles.muted);
        this.put(target.x + offset, target.y, marker, Math.min(target.width - offset, width),
          focused && !arrow ? focus : this.styles[tone]);
        const room = target.width - offset - width - 1;
        this.put(target.x + target.width - room, target.y, this.fit(text, room), room, this.styles[choice.tone ?? 'normal']);
        continue;
      }
      const value = focused && text.startsWith('  ') ? '› ' + text.slice(2) : text;
      this.frame.put(target.x, target.y, value.replace(/[\x00-\x1f\x7f-\x9f]/g, ' '), target.width,
        this.styles[focused ? 'focus' : choice.tone ?? (target.disabled ? 'muted' : 'normal')]);
    }
  }
}
