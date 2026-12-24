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
import { DEFAULT_STYLE, styleEquals, type Style } from './style.js';
import { measureGraphemeWidth, segmentGraphemes } from './width.js';

export interface Cell {
  symbol: string;
  style: Style;
  width: number;
  continuation: boolean;
}

export interface CellPatch {
  x: number;
  y: number;
  cell: Cell;
}

export class Buffer {
  readonly width: number;
  readonly height: number;
  private readonly cells: Cell[];

  private constructor(width: number, height: number, cells?: Cell[]) {
    this.width = Math.max(0, Math.floor(width));
    this.height = Math.max(0, Math.floor(height));
    this.cells = cells ?? Array.from({ length: this.width * this.height }, () => blankCell());
  }

  static empty(width: number, height: number, fillStyle: Style = DEFAULT_STYLE): Buffer {
    return new Buffer(
      width,
      height,
      Array.from({ length: Math.max(0, width) * Math.max(0, height) }, () => blankCell(fillStyle)),
    );
  }

  clone(): Buffer {
    return new Buffer(
      this.width,
      this.height,
      this.cells.map((cell) => cloneCell(cell)),
    );
  }

  cellAt(x: number, y: number): Cell {
    this.assertInBounds(x, y);
    return itemAt(this.cells, this.indexOf(x, y));
  }

  setCell(x: number, y: number, cell: Cell): void {
    if (!this.inBounds(x, y)) return;
    this.cells[this.indexOf(x, y)] = cloneCell(cell);
  }

  clearCell(x: number, y: number, nextStyle: Style = DEFAULT_STYLE): void {
    if (!this.inBounds(x, y)) return;
    this.eraseExistingCell(x, y);
    this.cells[this.indexOf(x, y)] = blankCell(nextStyle);
  }

  clearRect(x: number, y: number, width: number, height: number, nextStyle: Style = DEFAULT_STYLE): void {
    for (let row = y; row < y + height; row += 1) {
      for (let column = x; column < x + width; column += 1) {
        if (this.inBounds(column, row)) {
          this.cells[this.indexOf(column, row)] = blankCell(nextStyle);
        }
      }
    }
  }

  writeText(x: number, y: number, text: string, nextStyle: Style = DEFAULT_STYLE, maxColumns = this.width): { x: number; y: number } {
    let cursorX = x;
    let cursorY = y;
    const lineStartX = x;

    const limit = Math.min(this.width, x + maxColumns);
    for (const grapheme of segmentGraphemes(text)) {
      if (grapheme === '\n') {
        cursorX = lineStartX;
        cursorY += 1;
        if (cursorY >= this.height) break;
        continue;
      }

      const width = measureGraphemeWidth(grapheme);
      if (width <= 0) continue;
      if (cursorY < 0 || cursorY >= this.height) break;
      if (cursorX < 0) {
        cursorX += width;
        continue;
      }
      if (cursorX + width > limit) break;

      this.writeGrapheme(cursorX, cursorY, grapheme, width, nextStyle);
      cursorX += width;
    }

    return { x: cursorX, y: cursorY };
  }

  toPlainTextLines(): string[] {
    const lines: string[] = [];
    for (let y = 0; y < this.height; y += 1) {
      let line = '';
      for (let x = 0; x < this.width; x += 1) {
        const cell = this.cellAt(x, y);
        if (!cell.continuation) {
          line += cell.symbol || ' ';
        }
      }
      lines.push(line);
    }
    return lines;
  }

  patches(): CellPatch[] {
    const patches: CellPatch[] = [];
    for (let y = 0; y < this.height; y += 1) {
      for (let x = 0; x < this.width; x += 1) {
        patches.push({ x, y, cell: cloneCell(this.cellAt(x, y)) });
      }
    }
    return patches;
  }

  private writeGrapheme(x: number, y: number, symbol: string, width: number, nextStyle: Style): void {
    for (let offset = 0; offset < width; offset += 1) {
      this.eraseExistingCell(x + offset, y);
    }

    this.cells[this.indexOf(x, y)] = {
      symbol,
      style: { ...nextStyle },
      width,
      continuation: false,
    };

    for (let offset = 1; offset < width; offset += 1) {
      if (this.inBounds(x + offset, y)) {
        this.cells[this.indexOf(x + offset, y)] = {
          symbol: '',
          style: { ...nextStyle },
          width: 0,
          continuation: true,
        };
      }
    }
  }

  private eraseExistingCell(x: number, y: number): void {
    if (!this.inBounds(x, y)) return;
    const cell = this.cellAt(x, y);

    if (cell.continuation) {
      let start = x - 1;
      while (start >= 0 && this.cellAt(start, y).continuation) {
        start -= 1;
      }
      if (start >= 0) {
        this.eraseCellRange(start, y, Math.max(1, this.cellAt(start, y).width));
      }
      return;
    }

    this.eraseCellRange(x, y, Math.max(1, cell.width));
  }

  private eraseCellRange(x: number, y: number, width: number): void {
    for (let offset = 0; offset < width; offset += 1) {
      if (this.inBounds(x + offset, y)) {
        this.cells[this.indexOf(x + offset, y)] = blankCell();
      }
    }
  }

  private assertInBounds(x: number, y: number): void {
    if (!this.inBounds(x, y)) {
      throw new RangeError(`Cell out of bounds: ${x},${y} in ${this.width}x${this.height}`);
    }
  }

  private inBounds(x: number, y: number): boolean {
    return x >= 0 && y >= 0 && x < this.width && y < this.height;
  }

  private indexOf(x: number, y: number): number {
    return y * this.width + x;
  }
}

export function diffBuffers(previous: Buffer, next: Buffer): CellPatch[] {
  if (previous.width !== next.width || previous.height !== next.height) {
    return next.patches();
  }

  const patches: CellPatch[] = [];
  for (let y = 0; y < next.height; y += 1) {
    for (let x = 0; x < next.width; x += 1) {
      const before = previous.cellAt(x, y);
      const after = next.cellAt(x, y);
      if (!cellEquals(before, after)) {
        patches.push({ x, y, cell: cloneCell(after) });
      }
    }
  }
  return patches;
}

export function blankCell(nextStyle: Style = DEFAULT_STYLE): Cell {
  return {
    symbol: ' ',
    style: { ...nextStyle },
    width: 1,
    continuation: false,
  };
}

export function cloneCell(cell: Cell): Cell {
  return {
    symbol: cell.symbol,
    style: { ...cell.style },
    width: cell.width,
    continuation: cell.continuation,
  };
}

function cellEquals(left: Cell, right: Cell): boolean {
  return left.symbol === right.symbol
    && left.width === right.width
    && left.continuation === right.continuation
    && styleEquals(left.style, right.style);
}
