import type { TuiFocusTarget, TuiFrame, TuiNavigation, TuiRect, TuiStyle, TuiSurface } from '@mokrew/contracts/tui';

export interface Choice {
  id: string;
  label: string;
  use(): unknown | Promise<unknown>;
  disabled?: boolean;
  close?: boolean;
}
export interface Pages { v: number; h: number; follow?: boolean; size?: number }
export interface PageRegion {
  id: string;
  area: TuiRect;
  pages: Pages;
  vertical: number;
  horizontal: number;
}

export type Tone = 'normal' | 'muted' | 'accent' | 'danger';

export class View {
  private readonly controls = new Map<string, { target: TuiFocusTarget; choice: Choice; text: string }>();
  readonly regions: PageRegion[] = [];

  constructor(readonly frame: TuiFrame, readonly surface: TuiSurface, private readonly navigation: TuiNavigation,
    private readonly styles: Record<Tone | 'focus', TuiStyle>) {}

  get focused(): Choice | undefined { return this.controls.get(this.navigation.activeId ?? '')?.choice }
  get focusId(): string | null { return this.navigation.activeId }
  get defaultRegion(): PageRegion | undefined { return this.regions[0] }
  hit(x: number, y: number): Choice | undefined {
    return this.controls.get(this.navigation.hit(x, y) ?? '')?.choice;
  }
  focus(id: string): boolean { return this.navigation.focus(id) }
  regionAt(x: number, y: number): PageRegion | undefined {
    return this.regions.find(({ area }) => x >= area.x && x < area.x + area.width && y >= area.y - 1 && y < area.y + area.height);
  }
  regionForFocus(): PageRegion | undefined {
    const target = this.controls.get(this.navigation.activeId ?? '')?.target;
    return target ? this.regions.find(region => target.id === region.id + ':horizontal')
      ?? this.regionAt(target.x, target.y) : undefined;
  }

  text(x: number, y: number, text: string, width: number, tone: Tone = 'normal'): void {
    if (width > 0) this.frame.put(x, y, text.replace(/[\x00-\x1f\x7f-\x9f]/g, ' '), width, this.styles[tone]);
  }

  clear(area: TuiRect): void {
    for (let y = area.y; y < area.y + area.height; y++) this.text(area.x, y, ' '.repeat(Math.max(0, area.width)), area.width);
  }

  box(area: TuiRect, title: string): void {
    const { x, y, width, height } = area;
    if (width < 3 || height < 3) return;
    this.text(x, y, '┌' + '─'.repeat(width - 2) + '┐', width, 'accent');
    this.text(x + 2, y, ' ' + title + ' ', width - 4, 'accent');
    for (let line = 1; line < height - 1; line++) {
      this.text(x, y + line, '│', 1, 'accent');
      this.text(x + width - 1, y + line, '│', 1, 'accent');
    }
    this.text(x, y + height - 1, '└' + '─'.repeat(width - 2) + '┘', width, 'accent');
  }

  control(x: number, y: number, width: number, choice: Choice, text = choice.label, align: 'left' | 'right' = 'left'): void {
    width = Math.min(width, this.frame.columns - x);
    if (width < 1 || y < 0 || y >= this.frame.rows) return;
    const visible = this.surface.columns(text, 0, width);
    const inset = align === 'right' ? Math.max(0, width - this.surface.textWidth(visible)) : 0;
    this.controls.set(choice.id, { target: { id: choice.id, x: x + inset, y, width: width - inset, height: 1, disabled: choice.disabled },
      choice, text: visible });
  }

  buttons(area: Pick<TuiRect, 'x' | 'y' | 'width'>, choices: readonly Choice[]): number {
    let used = 0;
    let y = area.y;
    for (const choice of choices) {
      const text = '[' + choice.label + ']';
      const width = Math.min(area.width, this.surface.textWidth(text));
      if (used && used + width > area.width) { used = 0; y++ }
      this.control(area.x + used, y, width, choice, text);
      used += width + 1;
    }
    return y + (choices.length ? 1 : 0);
  }

  page(id: string, area: TuiRect, rows: number, columns: number, pages: Pages, title: string,
    openHorizontal: (region: PageRegion) => void, headerY = area.y - 1): { start: number; end: number; left: number } {
    const vertical = this.surface.page(rows, area.height, pages.follow ? Number.MAX_SAFE_INTEGER : pages.v);
    const horizontal = this.surface.page(columns, area.width, pages.h);
    pages.v = vertical.index;
    pages.h = horizontal.index;
    const region = { id, area, pages, vertical: vertical.count, horizontal: horizontal.count };
    this.regions.push(region);
    const label = 'V ' + (pages.v + 1) + '/' + vertical.count + '  H ' + (pages.h + 1) + '/' + horizontal.count;
    const width = Math.min(area.width, label.length);
    this.text(area.x, area.y - 1, title, area.width - width - 1, 'accent');
    if (horizontal.count > 1) this.control(area.x + area.width - width, headerY, width,
      { id: id + ':horizontal', label, use: () => openHorizontal(region) }, label, 'right');
    else this.text(area.x + area.width - width, headerY, label, width, 'muted');
    return { start: vertical.start, end: vertical.end, left: horizontal.start };
  }

  list(id: string, area: TuiRect, choices: readonly Choice[], pages: Pages, title: string,
    openHorizontal: (region: PageRegion) => void, headerY?: number): void {
    const width = choices.reduce((max, choice) => Math.max(max, this.surface.textWidth(choice.label)), 0);
    const range = this.page(id, area, choices.length, width + 2, pages, title, openHorizontal, headerY);
    for (let i = range.start; i < range.end; i++) {
      const choice = choices[i]!;
      const text = '  ' + this.surface.columns(choice.label, range.left, area.width - 2);
      this.control(area.x, area.y + i - range.start, area.width, choice, text);
    }
  }

  finish(preferred?: string, active = true, focusRegion?: string): void {
    const region = this.regions.find(item => item.id === focusRegion);
    if (region) {
      const bounds = region.area;
      preferred = [...this.controls.values()].find(({ target }) => !target.disabled && target.x >= bounds.x
        && target.x < bounds.x + bounds.width && target.y >= bounds.y && target.y < bounds.y + bounds.height)?.choice.id ?? preferred;
    }
    this.navigation.layout([...this.controls.values()].map(item => item.target), preferred ?? undefined);
    for (const { target, text } of this.controls.values()) {
      const focused = active && this.focusId === target.id;
      const value = focused && text.startsWith('  ') ? '› ' + text.slice(2) : text;
      this.frame.put(target.x, target.y, value.replace(/[\x00-\x1f\x7f-\x9f]/g, ' '), target.width,
        this.styles[focused ? 'focus' : target.disabled ? 'muted' : 'normal']);
    }
  }
}
