// The index only contains addresses. It never holds old paragraph objects after an edit.
const addresses = new WeakMap();
function paragraphAddresses(blocks: readonly any[]) {
  let paths = addresses.get(blocks);
  if (paths) return paths;
  paths = new Map();
  function collect(nodes: Record<string, any>, parents: any[]) {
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

export function shareParagraphAddresses(original: any, edited: any) {
  const paths = addresses.get(original);
  if (paths) addresses.set(edited, paths);
}

export function findParagraph(blocks: any[], paragraphId: string) {
  const found = findParagraphLocation(blocks, paragraphId);
  return found && { paragraph: found.paragraph };
}

export function findParagraphLocation(blocks: readonly any[], paragraphId: string | undefined) {
  if (typeof paragraphId !== 'string') return;
  const address = paragraphAddresses(blocks).get(paragraphId.toLowerCase());
  if (address === null) throw Object.assign(new Error('Ambiguous DOCX paragraph ID'),{code:'docx-ambiguous-reference'});
  if (!address) return;
  let container = blocks;
  let tableId, rowId, cellId;
  for (const [t,r,c] of address.parents) {
    const table = container[t];
    const row = table.rows[r];
    const cell = row.cells[c];
    tableId = table.id;
    rowId = row.id;
    cellId = cell.id;
    container = cell.blocks;
  }
  const { index } = address;
  return { paragraph: container[index], container, index, tableId, rowId, cellId };
}

export function replaceParagraph(blocks: any[], paragraphId: string, replacement: Record<string, any>) {
  const normalized = paragraphId.toLowerCase();
  return Object.freeze(blocks.map((block) => {
    if (block.type === 'paragraph') return block.id.toLowerCase() === normalized ? replacement : block;
    if (block.type !== 'table') return block;
    return Object.freeze({ ...block, rows: Object.freeze(block.rows.map((row: Record<string, any>) => Object.freeze({
      ...row,
      cells: Object.freeze(row.cells.map((cell: Record<string, any>) => Object.freeze({
        ...cell,
        blocks: replaceParagraph(cell.blocks, paragraphId, replacement),
      }))),
    }))) });
  }));
}

export function stripBlockMetadata(blocks: any[]) {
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
      ...(_directTableProperties?.cellMargins && { directTableProperties: { cellMargins: _directTableProperties.cellMargins } }),
      rows: block.rows.map((row: Record<string, any>) => {
        const {
          meta: _rowMeta,
          directRowProperties: _directRowProperties,
          inheritedRowProperties: _inheritedRowProperties,
          ...plainRow
        } = row;
        return { ...plainRow, cells: row.cells.map((cell: Record<string, any>) => {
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

export function stripSectionMetadata(sections: any[]) {
  return sections.map(({ meta: _meta, ...section }) => section);
}
