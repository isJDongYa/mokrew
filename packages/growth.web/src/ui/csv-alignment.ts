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
import type { editor as Monaco } from 'monaco-editor';

type Cell = { start: number; end: number; width: number };
const maxRows = 3000;
const maxCells = 20_000;

function displayWidth(text: string): number {
  let width = 0;
  for (const character of text) {
    if (/\p{Mark}/u.test(character)) continue;
    width += /[\p{Script=Han}\p{Script=Hangul}\p{Script=Hiragana}\p{Script=Katakana}\uff01-\uff60\p{Extended_Pictographic}]/u.test(character)
      ? 2 : 1;
  }
  return width;
}

export function csvDecorations(model: Monaco.ITextModel): Monaco.IModelDeltaDecoration[] {
  const rows: { line: number; cells: Cell[] }[] = [];
  const widths: number[] = [];
  let quoted = false;
  let cellCount = 0;
  for (let line = 1; line <= Math.min(model.getLineCount(), maxRows) && cellCount < maxCells; line++) {
    const value = model.getLineContent(line);
    const continuation = quoted;
    const cells: Cell[] = [];
    let start = 0;
    for (let index = 0; index < value.length; index++) {
      if (value[index] === '"' && (quoted || index === start)) {
        if (quoted && value[index + 1] === '"') index++;
        else quoted = !quoted;
      } else if (!quoted && value[index] === ',') {
        cells.push({ start, end: index, width: displayWidth(value.slice(start, index)) });
        start = index + 1;
      }
    }
    if (quoted || continuation || !cells.length) continue;
    cells.push({ start, end: value.length, width: displayWidth(value.slice(start)) });
    cells.forEach(({ width }, column) => { widths[column] = Math.max(widths[column] ?? 0, width) });
    rows.push({ line, cells });
    cellCount += cells.length;
  }
  const decorations: Monaco.IModelDeltaDecoration[] = [];
  for (const { line, cells } of rows) {
    cells.forEach((cell, index) => {
      const color = 'csv-column-' + index % 10;
      const span = (start: number, end: number) => ({
        startLineNumber: line, endLineNumber: line, startColumn: start + 1, endColumn: end + 1,
      });
      if (cell.end > cell.start) decorations.push({ range: span(cell.start, cell.end), options: { inlineClassName: color } });
      if (index === cells.length - 1) return;
      const pad = Math.min(60, (widths[index] ?? cell.width) - cell.width + 1);
      decorations.push({
        range: span(cell.end, cell.end),
        options: {
          showIfCollapsed: true,
          after: { content: '\u00a0'.repeat(pad), inlineClassName: 'csv-padding ' + color, cursorStops: 3 },
        },
      });
    });
  }
  return decorations;
}
