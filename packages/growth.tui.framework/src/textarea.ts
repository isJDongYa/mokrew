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

  constructor(options: TextareaModelOptions = {}) {
    this.value = options.value ?? '';
    this.cursor = clamp(options.cursor ?? this.value.length, 0, this.value.length);
    this.placeholder = options.placeholder ?? '';
  }

  insert(text: string): void {
    this.value = `${this.value.slice(0, this.cursor)}${text}${this.value.slice(this.cursor)}`;
    this.cursor += text.length;
  }

  newline(): void {
    this.insert('\n');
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

  moveLeft(): void {
    this.cursor = clamp(this.cursor - 1, 0, this.value.length);
  }

  moveRight(): void {
    this.cursor = clamp(this.cursor + 1, 0, this.value.length);
  }

  moveToStart(): void {
    this.cursor = 0;
  }

  moveToEnd(): void {
    this.cursor = this.value.length;
  }

  edit(input: TuiInput, multiline: boolean, columns?: number): boolean {
    if (input.kind === 'mouse') return false;
    if (input.kind === 'paste') {
      this.insert(multiline ? input.text.replace(/\r\n|\r/g, '\n') : input.text.replace(/[\r\n]+/g, ' '));
      return true;
    }
    const before = this.value.slice(0, this.cursor);
    const after = this.value.slice(this.cursor);
    const previous = () => segmentGraphemes(before).at(-1)?.length ?? 0;
    const next = () => segmentGraphemes(after)[0]?.length ?? 0;
    switch (input.name) {
      case 'home': this.cursor = before.lastIndexOf('\n') + 1; return true;
      case 'end': this.cursor += after.indexOf('\n') < 0 ? after.length : after.indexOf('\n'); return true;
      case 'left': this.cursor -= previous(); return true;
      case 'right': this.cursor += next(); return true;
      case 'up':
      case 'down': {
        const rows: { text: string; start: number }[] = [];
        let start = 0;
        for (const line of this.value.split('\n')) {
          for (const text of columns ? wrapText(line, columns) : [line]) {
            rows.push({ text, start });
            start += text.length;
          }
          start++;
        }
        const row = Math.max(0, rows.findLastIndex(line => line.start <= this.cursor));
        const target = rows[row + (input.name === 'up' ? -1 : 1)];
        if (target) {
          const wanted = measureTextWidth(this.value.slice(rows[row]!.start, this.cursor));
          let width = 0;
          this.cursor = target.start;
          for (const glyph of segmentGraphemes(target.text)) {
            width += measureGraphemeWidth(glyph);
            if (width > wanted) break;
            this.cursor += glyph.length;
          }
        }
        return true;
      }
      case 'backspace': {
        this.cursor -= previous();
        this.value = before.slice(0, this.cursor) + after;
        return true;
      }
      case 'delete': this.value = before + after.slice(next()); return true;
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
