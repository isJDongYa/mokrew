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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { Buffer } from './buffer.js';
import { alignRect, type AlignRectOptions } from './layout.js';
import { type Rect } from './geometry.js';
import { ScrollState } from './scroll.js';
import { DEFAULT_STYLE, type Style } from './style.js';
import { padLineText } from './text.js';
import { Box, List, type Widget } from './widgets.js';

export interface ScrollViewOptions {
  lines: string[];
  offset?: number;
  style?: Style;
}

export class ScrollView implements Widget {
  private readonly state: ScrollState;

  constructor(private readonly options: ScrollViewOptions) {
    this.state = new ScrollState({
      viewportSize: 0,
      contentSize: options.lines.length,
    });
    if (options.offset !== undefined) this.state.scrollBy(options.offset);
  }

  render(buffer: Buffer, area: Rect): void {
    this.state.updateViewportSize(area.height);
    this.state.updateContentSize(this.options.lines.length);
    if (this.options.offset !== undefined) {
      this.state.scrollToStart();
      this.state.scrollBy(this.options.offset);
    }

    for (let row = 0; row < area.height; row += 1) {
      const text = this.options.lines[this.state.offset + row] ?? '';
      buffer.writeText(area.x, area.y + row, padLineText(text, area.width), this.options.style ?? DEFAULT_STYLE);
    }
  }
}

export interface OverlayOptions extends AlignRectOptions {
  child: Widget;
  border?: boolean;
  style?: Style;
}

export class Overlay implements Widget {
  constructor(private readonly options: OverlayOptions) {}

  render(buffer: Buffer, area: Rect): void {
    const overlayArea = alignRect(area, this.options);
    const child = this.options.border
      ? new Box({ border: true, ...optionalField('style', this.options.style), child: this.options.child })
      : this.options.child;
    child.render(buffer, overlayArea);
  }
}

export interface PickerOptions {
  items: string[];
  selectedIndex?: number;
  style?: Style;
  selectedStyle?: Style;
}

export class Picker extends List {
  constructor(options: PickerOptions) {
    super(options);
  }
}

export interface TreeNodeOptions {
  expanded?: boolean;
  children?: TreeNode[];
}

export class TreeNode {
  readonly expanded: boolean;
  readonly children: TreeNode[];

  constructor(readonly label: string, options: TreeNodeOptions = {}) {
    this.expanded = Boolean(options.expanded);
    this.children = options.children ?? [];
  }
}

export interface TreeOptions {
  nodes: TreeNode[];
  selectedPath?: number[];
  style?: Style;
  selectedStyle?: Style;
}

export class Tree implements Widget {
  constructor(private readonly options: TreeOptions) {}

  render(buffer: Buffer, area: Rect): void {
    const rows = flattenTree(this.options.nodes);
    const selected = this.options.selectedPath?.join('.');
    for (let row = 0; row < Math.min(area.height, rows.length); row += 1) {
      const entry = itemAt(rows, row);
      const isSelected = entry.path.join('.') === selected;
      const marker = entry.node.children.length > 0 ? (entry.node.expanded ? 'v' : '>') : '-';
      const text = `${'  '.repeat(entry.depth)}${marker} ${entry.node.label}`;
      buffer.writeText(
        area.x,
        area.y + row,
        padLineText(text, area.width),
        isSelected ? this.options.selectedStyle ?? DEFAULT_STYLE : this.options.style ?? DEFAULT_STYLE,
      );
    }
  }
}

export interface TableColumn {
  title: string;
  width: number;
}

export interface TableOptions {
  columns: TableColumn[];
  rows: string[][];
  selectedRow?: number;
  style?: Style;
  headerStyle?: Style;
  selectedStyle?: Style;
}

export class Table implements Widget {
  constructor(private readonly options: TableOptions) {}

  render(buffer: Buffer, area: Rect): void {
    if (area.height <= 0) return;
    renderTableRow(buffer, area, 0, this.options.columns.map((column) => column.title), this.options.columns, this.options.headerStyle ?? this.options.style ?? DEFAULT_STYLE);
    for (let index = 0; index < Math.min(this.options.rows.length, area.height - 1); index += 1) {
      const style = index === this.options.selectedRow
        ? this.options.selectedStyle ?? DEFAULT_STYLE
        : this.options.style ?? DEFAULT_STYLE;
      renderTableRow(buffer, area, index + 1, itemAt(this.options.rows, index), this.options.columns, style);
    }
  }
}

function renderTableRow(
  buffer: Buffer,
  area: Rect,
  row: number,
  cells: string[],
  columns: TableColumn[],
  rowStyle: Style,
): void {
  let x = area.x;
  columns.forEach((column, index) => {
    const width = Math.max(0, Math.min(column.width, area.x + area.width - x));
    if (width > 0) {
      buffer.writeText(x, area.y + row, padLineText(cells[index] ?? '', width), rowStyle);
    }
    x += width + 1;
  });
}

function flattenTree(nodes: TreeNode[], depth = 0, prefix: number[] = []): Array<{ node: TreeNode; depth: number; path: number[] }> {
  const rows: Array<{ node: TreeNode; depth: number; path: number[] }> = [];
  nodes.forEach((node, index) => {
    const path = [...prefix, index];
    rows.push({ node, depth, path });
    if (node.expanded) {
      rows.push(...flattenTree(node.children, depth + 1, path));
    }
  });
  return rows;
}
