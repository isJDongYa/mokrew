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
import type { DocxBlock, DocxParagraph, DocxRow, DocxTable, DocxCell } from './documentAst.js';
import type { WordSessionSnapshot } from '../wordTypes.js';

export type ParagraphAddress = {parents: [number, number, number][]; index: number};
type Blocks = readonly DocxBlock[];

// The index only contains addresses. It never holds old paragraph objects after an edit.
const addresses = new WeakMap<Blocks, Map<string, ParagraphAddress | null>>();
function paragraphAddresses(blocks: Blocks) {
  const cached = addresses.get(blocks);
  if (cached) return cached;
  const paths = new Map<string, ParagraphAddress | null>();
  function collect(nodes: Blocks, parents: ParagraphAddress['parents']) {
    for (const [index, block] of nodes.entries()) {
      if (block.type === 'paragraph') {
        const key = block.id.toLowerCase();
        paths.set(key, paths.has(key) ? null : { parents, index });
      }
      if (block.type !== 'table') continue;
      for (const [r, row] of block.rows.entries()) for (const [c, cell] of row.cells.entries()) {
        collect(cell.blocks, [...parents, [index, r, c]]);
      }
    }
  }
  collect(blocks, []);
  if (Object.isFrozen(blocks)) addresses.set(blocks, paths);
  return paths;
}

export function paragraphAddress(blocks: Blocks, id:string) {
  return paragraphAddresses(blocks).get(id.toLowerCase());
}

// Rebuild only the ancestors of the changed paragraph, preserving the
// identity of untouched tables, rows and cells in the projection cache.
export function replaceParagraphAt(blocks: Blocks, location: ParagraphAddress, paragraph: DocxParagraph): Blocks {
  function replace(nodes: Blocks, depth:number):Blocks {
    const copy = [...nodes];
    const coordinates = location.parents[depth];
    if (coordinates) {
      const [tableIndex,rowIndex,cellIndex] = coordinates;
      const table=nodes[tableIndex];
      if (table?.type!=='table') throw new Error('Expected table on DOCX paragraph path');
      const row=table.rows[rowIndex],cell=row?.cells[cellIndex];
      if (!row || !cell) throw new Error('Invalid DOCX paragraph cell path');
      const cells=[...row.cells],rows=[...table.rows];
      cells[cellIndex]=Object.freeze({...cell,blocks:replace(cell.blocks,depth+1)});
      rows[rowIndex]=Object.freeze({...row,cells:Object.freeze(cells)});
      copy[tableIndex]=Object.freeze({...table,rows:Object.freeze(rows)});
    } else {
      const previous=nodes[location.index];
      if (previous?.type!=='paragraph'||previous.id!==paragraph.id) throw new Error('Invalid DOCX paragraph path');
      copy[location.index]=paragraph;
    }
    return Object.freeze(copy);
  }
  return replace(blocks,0);
}

export function shareParagraphAddresses(original: Blocks, edited: Blocks) {
  const paths = addresses.get(original);
  if (paths) addresses.set(edited, paths);
}

export function findParagraph(blocks: Blocks, paragraphId: string) {
  const found = findParagraphLocation(blocks, paragraphId);
  return found && { paragraph: found.paragraph };
}

export function findParagraphLocation(blocks: Blocks, paragraphId: string | undefined) {
  if (typeof paragraphId !== 'string') return;
  const address = paragraphAddresses(blocks).get(paragraphId.toLowerCase());
  if (address === null) throw Object.assign(new Error('Ambiguous DOCX paragraph ID'),{code:'docx-ambiguous-reference'});
  if (!address) return;
  let container = blocks;
  let tableId: string | undefined, rowId: string | undefined, cellId: string | undefined;
  for (const [t,r,c] of address.parents) {
    const table = container[t];
    if (table?.type !== 'table') return;
    const row = table.rows[r];
    const cell = row?.cells[c];
    if (!row || !cell) return;
    tableId = table.id;
    rowId = row.id;
    cellId = cell.id;
    container = cell.blocks;
  }
  const { index } = address;
  const paragraph = container[index];
  if (paragraph?.type !== 'paragraph') return;
  return { paragraph, container, index, tableId, rowId, cellId };
}

export function replaceParagraph(blocks: Blocks, paragraphId: string, replacement: DocxParagraph): Blocks {
  const normalized = paragraphId.toLowerCase();
  return Object.freeze(blocks.map((block) => {
    if (block.type === 'paragraph') return block.id.toLowerCase() === normalized ? replacement : block;
    if (block.type !== 'table') return block;
    return Object.freeze({ ...block, rows: Object.freeze(block.rows.map(row => Object.freeze({
      ...row,
      cells: Object.freeze(row.cells.map(cell => Object.freeze({
        ...cell,
        blocks: replaceParagraph(cell.blocks, paragraphId, replacement),
      }))),
    }))) });
  }));
}

type PreviewCell = Omit<DocxCell, 'meta'|'directCellProperties'|'inheritedCellProperties'|'blocks'> & {
  directCellProperties?: Pick<DocxCell['directCellProperties'], 'margins'|'shading'|'borders'>;
  blocks: PreviewBlock[];
};
type PreviewRow = Omit<DocxRow, 'meta'|'directRowProperties'|'inheritedRowProperties'|'cells'> & {cells: PreviewCell[]};
type PreviewTable = Omit<DocxTable, 'meta'|'directTableProperties'|'inheritedTableProperties'|'rows'> & {
  directTableProperties?: Pick<DocxTable['directTableProperties'], 'cellMargins'>;
  rows: PreviewRow[];
};
type PreviewBlock = Omit<DocxParagraph, 'meta'> | PreviewTable | Exclude<DocxBlock, DocxParagraph | DocxTable>;

export function stripBlockMetadata(blocks: Blocks): PreviewBlock[] {
  return blocks.map((block) => {
    if (block.type === 'paragraph') {
      const {meta: _meta, ...plain} = block;
      return plain;
    }
    if (block.type !== 'table') return {...block};
    const {
      meta: _meta,
      directTableProperties: _directTableProperties,
      inheritedTableProperties: _inheritedTableProperties,
      ...plain
    } = block;
    return {
      ...plain,
      ...(_directTableProperties?.cellMargins && { directTableProperties: { cellMargins: _directTableProperties.cellMargins } }),
      rows: block.rows.map(row => {
        const {
          meta: _rowMeta,
          directRowProperties: _directRowProperties,
          inheritedRowProperties: _inheritedRowProperties,
          ...plainRow
        } = row;
        return { ...plainRow, cells: row.cells.map(cell => {
          const {
            meta: _cellMeta,
            directCellProperties: _directCellProperties,
            inheritedCellProperties: _inheritedCellProperties,
            ...plainCell
          } = cell;
          // Explicit overrides can equal the effective style. The properties
          // dialog and the style gallery need their origin, not just the value.
          const { margins, shading, borders } = _directCellProperties ?? {};
          return {
            ...plainCell,
            ...(margins || shading || borders ? { directCellProperties: {
              ...(margins && { margins }), ...(shading && { shading }), ...(borders && { borders }),
            } } : {}),
            blocks: stripBlockMetadata(cell.blocks),
          };
        }) };
      }),
    };
  });
}

export function stripSectionMetadata(sections: WordSessionSnapshot['word']['sections']) {
  return sections.map(({ meta: _meta, ...section }) => section);
}
