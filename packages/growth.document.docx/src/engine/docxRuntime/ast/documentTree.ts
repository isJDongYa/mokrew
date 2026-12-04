// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.docx/src/docxRuntime/ast/documentTree.mjs
export function findParagraph(blocks, paragraphId) {
  const normalized = paragraphId.toLowerCase();
  for (const block of blocks) {
    if (block.type === 'paragraph' && block.id.toLowerCase() === normalized) return { paragraph: block };
    if (block.type !== 'table') continue;
    for (const row of block.rows) for (const cell of row.cells) {
      const nested = findParagraph(cell.blocks, paragraphId);
      if (nested) return nested;
    }
  }
  return undefined;
}

export function findParagraphLocation(blocks, paragraphId) {
  const normalized = paragraphId.toLowerCase();
  for (const [index, block] of blocks.entries()) {
    if (block.type === 'paragraph' && block.id.toLowerCase() === normalized) {
      return { paragraph: block, container: blocks, index };
    }
    if (block.type !== 'table') continue;
    for (const row of block.rows) for (const cell of row.cells) {
      const nested = findParagraphLocation(cell.blocks, paragraphId);
      if (nested) return nested;
    }
  }
  return undefined;
}

export function replaceBlockContainer(blocks, target, replacement) {
  if (blocks === target) return replacement;
  let changed = false;
  const next = blocks.map((block) => {
    if (block.type !== 'table') return block;
    let tableChanged = false;
    const rows = block.rows.map((row) => {
      let rowChanged = false;
      const cells = row.cells.map((cell) => {
        const nested = replaceBlockContainer(cell.blocks, target, replacement);
        if (nested === cell.blocks) return cell;
        rowChanged = true;
        return Object.freeze({ ...cell, blocks: nested });
      });
      if (!rowChanged) return row;
      tableChanged = true;
      return Object.freeze({ ...row, cells: Object.freeze(cells) });
    });
    if (!tableChanged) return block;
    changed = true;
    return Object.freeze({ ...block, rows: Object.freeze(rows) });
  });
  return changed ? Object.freeze(next) : blocks;
}

export function replaceParagraph(blocks, paragraphId, replacement) {
  const normalized = paragraphId.toLowerCase();
  return Object.freeze(blocks.map((block) => {
    if (block.type === 'paragraph') return block.id.toLowerCase() === normalized ? replacement : block;
    if (block.type !== 'table') return block;
    return Object.freeze({ ...block, rows: Object.freeze(block.rows.map((row) => Object.freeze({
      ...row,
      cells: Object.freeze(row.cells.map((cell) => Object.freeze({
        ...cell,
        blocks: replaceParagraph(cell.blocks, paragraphId, replacement),
      }))),
    }))) });
  }));
}

export function stripBlockMetadata(blocks) {
  return blocks.map((block) => {
    const {
      meta: _meta,
      directTableProperties: _directTableProperties,
      inheritedTableProperties: _inheritedTableProperties,
      ...plain
    } = block;
    if (block.type !== 'table') return plain;
    return {
      ...plain,
      rows: block.rows.map((row) => {
        const {
          meta: _rowMeta,
          directRowProperties: _directRowProperties,
          inheritedRowProperties: _inheritedRowProperties,
          ...plainRow
        } = row;
        return { ...plainRow, cells: row.cells.map((cell) => {
          const {
            meta: _cellMeta,
            directCellProperties: _directCellProperties,
            inheritedCellProperties: _inheritedCellProperties,
            ...plainCell
          } = cell;
          return { ...plainCell, blocks: stripBlockMetadata(cell.blocks) };
        }) };
      }),
    };
  });
}

export function stripSectionMetadata(sections) {
  return sections.map(({ meta: _meta, ...section }) => section);
}
