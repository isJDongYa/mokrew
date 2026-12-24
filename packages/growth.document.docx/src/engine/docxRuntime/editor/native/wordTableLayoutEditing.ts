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
import { isList, itemAt } from '@mokrew/contracts/field-values';
import type { WordAstContext, WordCommand, WordTableBorderEdit } from '../../wordTypes.js';
import type { OoxmlXmlElement, OoxmlXmlParent } from '@mokrew/document/opc/ooxml/index';
import { nextDocumentIdentifierBytes, reidentifyWordText } from './wordIdentifiers.js';
import { reidentifyWordDrawing, remapCopiedDrawingExtensions } from './wordNativeVersions.js';
import { OOXML_NAMESPACE, childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { wordTableRowGrid, wordTableCellSpan } from '../../wordTableGrid.js';
import { wordMeasure } from '../../parser/wordSchemaValues.js';
import { cloneOoxmlNode } from './wordDocumentEditor.part03.js';
import { requireParagraph, requireTableCellPosition, requireTableRowIndex, tableRows } from './wordDocumentEditor.part04.js';
import { createParagraph, nextNumericId } from './wordDocumentEditor.part05.js';
import { insertWordPropertyChild, patchWordTableWidth, setWordTableProperties, setWordTableRowProperties } from './wordDocumentEditor.part06.js';
import { assertWordBlockRemoval, createTableCell, ensureWordTableGrid, tableCellVerticalMerge } from './wordDocumentEditor.part07.js';
import { directWordChild, ensureWordChild, findParent, insertAfter, isWord,
  assertGridSize, pointsToTwips, removeDirectWordChild, removeNode, visit, wordAttribute, wordElement, wordName } from './wordDocumentEditor.part09.js';

const commands = new Set(['word.deleteTable', 'word.deleteLastTableBand', 'word.reshapeTable', 'word.positionTable', 'word.splitTable', 'word.distributeTableRows', 'word.distributeTableColumns',
  'word.resizeTableColumn', 'word.resizeTable', 'word.moveTable', 'word.reorderTableBand', 'word.autoFitTable',
  'word.setTableOuterBorders', 'word.setTableBorderEdge']);
export const isWordTableLayoutEdit = <T extends {kind:string}>(command: T):command is T & {kind:'word.deleteTable' | 'word.deleteLastTableBand' | 'word.reshapeTable' | 'word.positionTable' | 'word.splitTable' | 'word.distributeTableRows' | 'word.distributeTableColumns' | 'word.resizeTableColumn' | 'word.resizeTable' | 'word.moveTable' | 'word.reorderTableBand' | 'word.autoFitTable' | 'word.setTableOuterBorders' | 'word.setTableBorderEdge'} => commands.has(command.kind);

export function writeWordTableLayoutEdit(context: WordAstContext, table: OoxmlXmlElement, command: WordCommand<'word.deleteTable' | 'word.deleteLastTableBand' | 'word.reshapeTable' | 'word.positionTable' | 'word.splitTable' | 'word.distributeTableRows' | 'word.distributeTableColumns' | 'word.resizeTableColumn' | 'word.resizeTable' | 'word.moveTable' | 'word.reorderTableBand' | 'word.autoFitTable' | 'word.setTableOuterBorders' | 'word.setTableBorderEdge'>) {
  switch (command.kind) {
    case 'word.deleteTable':
    case 'word.deleteLastTableBand': return removeSelectedTable(context, table, command);
    case 'word.reshapeTable': return reshapeTable(context,table,command);
    case 'word.positionTable': return positionTable(context,table,command.position);
    case 'word.splitTable': return splitTable(context, table, command.rowId);
    case 'word.distributeTableRows': return distributeRows(context, table, command);
    case 'word.distributeTableColumns': return distributeColumns(context, table, command);
    case 'word.resizeTableColumn': return resizeColumn(context, table, command);
    case 'word.resizeTable': return resizeTable(context, table, command);
    case 'word.moveTable': return moveTable(context, table, command.paragraphId ?? command.afterParagraphId,
      command.position ?? 'after', command.floatingPosition);
    case 'word.reorderTableBand': return reorderTableBand(context, table, command);
    case 'word.autoFitTable': return autoFit(context, table, command.mode, command.measuredColumns);
    case 'word.setTableOuterBorders': return outerBorders(context, table, command.border);
    case 'word.setTableBorderEdge': return outerBorders(context, table, command.border, [command.edge]);
  }
}

const tableBandBoundaries = new Set(['bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'permStart', 'permEnd',
  'sdt', 'customXml', 'ins', 'del', 'moveFrom', 'moveTo', 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd',
  'fldSimple', 'fldChar', 'instrText']);
const uniqueBandElements = new Set(['drawing', 'pict', 'object', 'footnoteReference', 'endnoteReference', 'commentReference', 'id']);

// Explicit table deletion and deletion of a last band remove one table only. Keep surrounding
// paragraphs separate, and refuse ambiguous, stale or range-bearing targets.
function removeSelectedTable(context: WordAstContext, table: OoxmlXmlElement, { kind, axis, rowId, cellId }: WordCommand<'word.deleteTable'|'word.deleteLastTableBand'>) {
  const parent=findParent(context.root,table);
  if (parent!==context.body) throw new Error('请先选择正文中的独立表格。');
  if (typeof rowId !== 'string' || typeof cellId !== 'string') throw new TypeError('请选择有效的表格行和单元格。');
  const rowIndex=requireTableRowIndex(table,rowId);
  const position=requireTableCellPosition(table,cellId);
  const grid=directWordChild(table,'tblGrid');
  const last=axis==='row' ? tableRows(table).length===1 : axis==='column' &&
    grid && childOoxmlElements(grid).filter(n=>isWord(n,'gridCol')).length===1;
  if (rowIndex!==position.rowIndex || (kind==='word.deleteLastTableBand' && !last))
    throw new Error('表格结构已改变，请重新选择表格或最后一行或一列。');
  visit(table,n=>{
    if (tableBandBoundaries.has(n.name.localName) || uniqueBandElements.has(n.name.localName) || isWord(n,'tbl')) {
      throw new Error('表格含嵌套对象、域或范围标记，不能直接删除整表或最后一行或一列。');
    }
  });
  const index = parent.children.indexOf(table);
  assertWordBlockRemoval(parent, index, index, 'table');
  if (!childOoxmlElements(parent).some(n=>isWord(n,'p'))) {
    insertAfter(context.root,table,createParagraph(context,[{text:''}]));
  }
  removeNode(parent,table);
}

function reorderTableBand(context: WordAstContext, table: OoxmlXmlElement, { axis, fromId, toId, position, copy = false }: WordCommand<'word.reorderTableBand'>) {
  if (!['row', 'column'].includes(axis) || !['before', 'after'].includes(position)
    || typeof fromId !== 'string' || typeof toId !== 'string' || typeof copy !== 'boolean') {
    throw new TypeError('Invalid DOCX table band operation');
  }
  const grid = directWordChild(table, 'tblGrid');
  const columns = grid ? childOoxmlElements(grid).filter(node => isWord(node, 'gridCol')) : [];
  const rows = tableRows(table);
  const cells = rows.map(row => wordTableRowGrid(row, columns.length));
  if (!columns.length || !rows.length || cells.some(row => row.before || row.after ||
    row.cells.reduce((n,cell) => n + wordTableCellSpan(cell),0) !== columns.length)) {
    throw new Error('此表格含有不规则单元格，无法拖动重排行列。');
  }
  let hasBoundaries = false;
  visit(table, node => { if (tableBandBoundaries.has(node.name.localName)) hasBoundaries = true });
  if (hasBoundaries) throw new Error('此表格含有需要保持位置的域或范围标记，无法拖动重排行列。');
  const byRow = axis === 'row';
  const find = (id: string) => byRow ? requireTableRowIndex(table, id) : requireTableCellPosition(table, id).gridColumnIndex;
  const source = find(fromId);
  const target = find(toId);
  const insertion = target + Number(position === 'after');
  // A row may carry horizontal merges and a column may carry vertical
  // merges. The source and insertion cuts must not bisect a merged area.
  const tracks = byRow ? [] : cells.map(row => {
    const slots = row.cells.flatMap((cell) => Array<OoxmlXmlElement>(wordTableCellSpan(cell)).fill(cell));
    if (!slots[source] || wordTableCellSpan(slots[source]) !== 1 ||
        insertion > 0 && insertion < slots.length && slots[insertion-1] === slots[insertion]) {
      throw new Error('移动列会拆开横向合并的单元格。');
    }
    return slots;
  });
  if (byRow && (itemAt(cells, source).cells.some((c) => tableCellVerticalMerge(c) !== 'none') ||
      cells[insertion]?.cells.some((c) => tableCellVerticalMerge(c) === 'continue'))) {
    throw new Error('移动行会拆开纵向合并的单元格。');
  }
  if (!copy && (insertion === source || insertion === source + 1)) return;
  assertGridSize(rows.length + Number(copy && byRow), columns.length + Number(copy && !byRow));
  if (byRow) {
    const repeated = rows.findLastIndex(row => {
      const properties = directWordChild(row, 'trPr');
      const header = properties && directWordChild(properties, 'tblHeader');
      return header && !['0', 'false', 'off'].includes(readValue(header, 'val') ?? '');
    });
    if (source <= repeated || insertion <= repeated) throw new Error('重复表头需要保留在表格顶部。');
  }
  const groups = byRow ? [{ parent: table, items: rows }] : [
    { parent: grid, items: columns }, ...rows.map((parent, index) => ({ parent, items: tracks[index] })),
  ];
  const locations = groups.map(({parent, items}) => {
    const original=items?.[source], anchor=items?.[target];
    if (!parent || !original || !anchor) throw new Error('Invalid DOCX table band location');
    return {parent, original, anchor};
  });
  const duplicate = copy ? copyTableBandNodes(context, locations.map(group => group.original)) : undefined;
  for (const [index, { parent, original, anchor }] of locations.entries()) {
    const node = duplicate?.[index] ?? original;
    if (!copy) removeNode(parent, node);
    if (position === 'before') parent.children.splice(parent.children.indexOf(anchor), 0, node);
    else insertAfter(parent, anchor, node);
  }
  if (!byRow && copy) {
    const properties = directWordChild(table, 'tblPr');
    const width = properties && directWordChild(properties, 'tblW');
    const current = authoredTwips(width);
    const added = authoredTwips(columns[source]);
    if (properties && readValue(width, 'type') === 'dxa' && positiveTwips(current) && positiveTwips(added)) {
      patchWordTableWidth(context, properties, 'tblW', { type: 'points', value: (current + added) / 20 });
    }
  }
}

// A pasted or split table is a new element. Emit the known properties
// in schema order even if their original order was nonconforming.
function orderTableProperties(context: WordAstContext, properties: OoxmlXmlElement) {
  const children = properties.children;
  properties.children = [];
  for (const child of children) {
    if (child.kind === 'element' && child.name.namespaceUri === context.wordNamespace) {
      insertWordPropertyChild(context, properties, child);
    } else properties.children.push(child);
  }
  return properties;
}

// Copy from the authorized live table, never arbitrary XML or relationship IDs.
// Source and destination share the main part, numbering, styles and media.
export function copyWordTable(context: WordAstContext, table: OoxmlXmlElement) {
  visit(table, node => {
    if (tableBandBoundaries.has(node.name.localName))
      throw new Error('Cannot paste a DOCX table with range markers, fields or tracked content');
  });
  const [copy] = copyTableBandNodes(context, [table], true);
  if (!copy) throw new Error('Missing DOCX table copy');
  return copy;
}

function copyTableBandNodes(context: WordAstContext, items: OoxmlXmlElement[], wholeTable = false) {
  const drawings = new Set<string>();
  if (wholeTable) visit(context.root, node => {
    const id = node.name.localName === 'docPr' ? getOoxmlAttribute(node, '', 'id') : undefined;
    if (id !== undefined) drawings.add(id);
  });
  const copies=items.map(item => {
    const node = cloneOoxmlNode(item);
    const assign = (copy: OoxmlXmlElement) => {
      if (uniqueBandElements.has(copy.name.localName) && !(wholeTable && isWord(copy, 'drawing')))
        throw new Error('此行或列含有带独立标识的对象，无法复制。');
      if (wholeTable && isWord(copy, 'tblPr')) orderTableProperties(context, copy);
      if (wholeTable && copy.name.localName === 'docPr') {
        const id = nextNumericId(drawings, 1);
        drawings.add(id);
        setOoxmlAttribute(copy, ooxmlName('', 'id', ''), id);
      }
      if (wholeTable) reidentifyWordDrawing(copy);
      if (isWord(copy, 'p') || isWord(copy, 'tr')) reidentifyWordText(copy);
      if (['tbl', 'tr', 'tc'].includes(copy.name.localName) && copy.name.namespaceUri === context.wordNamespace) {
        setOoxmlAttribute(copy, ooxmlName('mkid','id',OOXML_NAMESPACE.mokrewWordIdentifiers), nextDocumentIdentifierBytes(16).toString('hex'));
      }
    };
    assign(node);
    visit(node, assign);
    return node;
  });
  if (wholeTable) remapCopiedDrawingExtensions(copies);
  return copies;
}

function positionTable(context: WordAstContext, table: OoxmlXmlElement, position: WordCommand<'word.positionTable'>['position']) {
  if (findParent(context.root,table) !== context.body) throw new Error('嵌套表格不能浮动定位。');
  const props = ensureWordChild(context,table,'tblPr',0);
  removeDirectWordChild(props,'tblpPr');
  if (position === null) {
    removeDirectWordChild(props,'tblOverlap');
    return;
  }
  const distance = (value: number,negative=false) => {
    if (!Number.isFinite(value) || Math.abs(value)>1584 || !negative && value<0) throw new Error('表格位置或距正文距离超出范围。');
    return String(Math.round(value*20));
  };
  if (!['text','page','margin'].includes(position?.horizontal) || !['text','page','margin'].includes(position?.vertical))
    throw new Error('请选择表格的水平和垂直定位基准。');
  const attrs = [wordAttribute(context,'horzAnchor',position.horizontal), wordAttribute(context,'vertAnchor',position.vertical),
    wordAttribute(context,'tblpX',distance(position.x,true)),wordAttribute(context,'tblpY',distance(position.y,true))];
  for (const side of ['left','right','top','bottom'] as const) attrs.push(wordAttribute(context,side+'FromText',distance(position[side])));
  insertWordPropertyChild(context,props,wordElement(context,'tblpPr',attrs));
}

// Move whole tc elements, including relationships and formatting. Never split a merge or a range marker.
function reshapeTable(context: WordAstContext,table: OoxmlXmlElement,{action,cellId,repeatHeader}: WordCommand<'word.reshapeTable'>) {
  const rows = tableRows(table);
  const grid = directWordChild(table,'tblGrid');
  if (!grid) throw new Error('请先拆开合并单元格或补齐不规则的网格。');
  const columns = grid ? childOoxmlElements(grid).filter(n=>isWord(n,'gridCol')) : [];
  const nr=rows.length, nc=columns.length;
  const {rowIndex:r,gridColumnIndex:c}=requireTableCellPosition(table,cellId);
  const matrix = rows.map((row,i)=>{
    const shape = wordTableRowGrid(row,nc);
    // A horizontal shift only indexes that row. A vertical shift only indexes
    // the rows from the target down. Preserve complete merges outside the path.
    const affected = action==='insertRight'||action==='deleteLeft' ? i===r :
      action==='insertDown'||action==='deleteUp' ? i>=r : true;
    if (!nc || shape.before || shape.after || shape.cells.reduce((n,cell)=>n+wordTableCellSpan(cell),0)!==nc ||
        action!=='splitColumn' && affected && shape.cells.some((cell)=>wordTableCellSpan(cell)!==1 || tableCellVerticalMerge(cell)!=='none') ||
        childOoxmlElements(row).some(n=>!['tc','trPr','tblPrEx'].some(k=>isWord(n,k)))) {
      throw new Error('请先拆开合并单元格或补齐不规则的网格。');
    }
    return shape.cells as OoxmlXmlElement[];
  });
  if (!nr || childOoxmlElements(table).some(n=>!['tblPr','tblGrid','tr'].some(k=>isWord(n,k))))
    throw new Error('此表格的行包含包装对象。');
  // A complete nested table or annotation can travel with its containing
  // cell. Never split a range or field between cells that move independently.
  for (const cells of matrix) for (const cell of cells) {
    assertWordBlockRemoval({children:[cell]},0,0,'table cell');
    visit(cell,node=>{
      if (['ins','del','moveFrom','moveTo','sdt','customXml'].some(tag=>isWord(node,tag)))
        throw new Error('此表格含修订或内容控件，不能无损重排。');
    });
  }
  const width=columns.map(col=>authoredTwips(col) ?? 1440);
  const total=width.reduce((a,b)=>a+b,0);
  // Quantize cumulative grid positions, not each track independently.
  const fitWidths=(weights: number[])=>{
    const sum=weights.reduce((a,b)=>a+b,0);
    let before=0, accumulated=0;
    return weights.map(value=>{
      accumulated+=value;
      const after=Math.round(total*accumulated/sum);
      const size=after-before;
      if(size<1) throw new Error('拆分后的列宽过小。');
      before=after;
      return size;
    });
  };
  const fresh=(col: number)=>createTableCell(context,String(width[col] ?? width.at(-1)));
  const put=(row: OoxmlXmlElement,cells: OoxmlXmlElement[])=>{
    row.children=row.children.filter(node=>node.kind!=='element'||!isWord(node,'tc'));
    row.children.push(...cells);
  };
  const newRow=(original: OoxmlXmlElement,cells: OoxmlXmlElement[])=>wordElement(context,'tr',[],[
    ...childOoxmlElements(original).filter(n=>isWord(n,'trPr')||isWord(n,'tblPrEx')).map(cloneOoxmlNode),...cells]);
  const relayout=(target: OoxmlXmlElement,cols: OoxmlXmlElement[],widths: number[])=>{
    const sum=widths.reduce((a,b)=>a+b,0);
    writeColumnWidths(context,target,cols,widths,0,cols.length,{type:'points',value:sum/20});
  };
  if (action==='splitColumn') {
    if (c===0) throw new Error('请选择第二列或后续列。');
    const props=directWordChild(table,'tblPr');
    if (props && directWordChild(props,'tblpPr')) throw new Error('请先将浮动表格改为嵌入型。');
    // A grid boundary can have a different cell index in each row.
    // Keep complete horizontal and vertical merges together. Resolve every
    // cut before changing the grid so a crossing span aborts the operation.
    const cuts=matrix.map(cells=>{
      let at=0;
      for(const [index,cell] of cells.entries()){
        if(at===c)return index;
        at+=wordTableCellSpan(cell);
      }
      throw new Error('拆分位置穿过横向合并单元格，请选择其他列。');
    });
    const right=columns.splice(c);
    for (const column of right) removeNode(grid,column);
    const next=wordElement(context,'tbl',[],[...(props?[orderTableProperties(context,cloneOoxmlNode(props))]:[]),wordElement(context,'tblGrid',[],right)]);
    for (const [i,row] of rows.entries()) {
      const rest=itemAt(matrix, i).splice(itemAt(cuts, i));
      put(row,itemAt(matrix, i));
      next.children.push(newRow(row,rest));
    }
    const separator=createParagraph(context,[]);
    insertAfter(context.root,table,separator);
    insertAfter(context.root,separator,next);
    relayout(table,columns,width.slice(0,c));
    relayout(next,right,width.slice(c));
    return next;
  }
  if (action==='transpose') {
    assertGridSize(nc,nr);
    const props=directWordChild(table,'tblPr');
    const look=props && directWordChild(props,'tblLook');
    if (look) {
      const mask=readValue(look,'val');
      if (typeof mask==='string' && /^[0-9a-f]{1,4}$/iu.test(mask)) {
        let bits=parseInt(mask,16);
        for (const [a,b] of [[0x20,0x80],[0x40,0x100],[0x200,0x400]] as const) {
          if (Boolean(bits&a)!==Boolean(bits&b)) bits^=a|b;
        }
        setOoxmlAttribute(look,wordName(context,'val'),bits.toString(16).toUpperCase().padStart(4,'0'));
      }
      for (const [a,b] of [['firstRow','firstColumn'],['lastRow','lastColumn'],['noHBand','noVBand']] as const) {
        const x=readValue(look,a), y=readValue(look,b);
        setOoxmlAttribute(look,wordName(context,a),y);
        setOoxmlAttribute(look,wordName(context,b),x);
      }
    }
    const sizes=fitWidths(rows.map(()=>1));
    const revised=sizes.map(size=>wordElement(context,'gridCol',[wordAttribute(context,'w',String(size))]));
    grid.children=revised;
    for(const row of rows) removeNode(table,row);
    for(let j=0;j<nc;j++) {
      const row=wordElement(context,'tr',[],matrix.map(cells=>itemAt(cells, j)));
      if (j===0 && repeatHeader===true) {
        const properties=ensureWordChild(context,row,'trPr',0);
        ensureWordChild(context,properties,'tblHeader');
      }
      table.children.push(row);
    }
    relayout(table,revised,sizes);
    return;
  }
  if (action==='insertRight') {
    assertGridSize(nr,nc+1);
    const column = cloneOoxmlNode(itemAt(columns, nc - 1));
    columns.push(column);
    grid.children.push(column);
    width.push(itemAt(width, nc - 1));
    for (const [i,row] of matrix.entries()) row.splice(i===r ? c : nc,0,fresh(i===r ? c : nc));
    width.splice(0,width.length,...fitWidths(width));
  } else if (action==='insertDown') {
    assertGridSize(nr+1,nc);
    const row=wordElement(context,'tr');
    rows.push(row);
    table.children.push(row);
    matrix.push(columns.map((_,index)=>fresh(index)));
    for (let i=nr;i>r;i--) itemAt(matrix, i)[c]=itemAt(matrix, i-1)[c] as OoxmlXmlElement;
    itemAt(matrix, r)[c]=fresh(c);
  } else if (action==='deleteLeft' || action==='deleteUp') {
    visit(itemAt(matrix, r)[c] as OoxmlXmlElement,node=>{
      if (uniqueBandElements.has(node.name.localName) || isWord(node,'tbl') || tableBandBoundaries.has(node.name.localName))
        throw new Error('请先移除该格中的绘图、嵌套表格或引用对象。');
    });
    if (action==='deleteLeft') {
      itemAt(matrix, r).splice(c,1);
      itemAt(matrix, r).push(fresh(nc-1));
    } else {
      for (let i=r;i<nr-1;i++) itemAt(matrix, i)[c]=itemAt(matrix, i+1)[c] as OoxmlXmlElement;
      itemAt(matrix, nr-1)[c]=fresh(c);
    }
  } else throw new Error('Unknown cell shift direction');
  rows.forEach((row,i)=>put(row,itemAt(matrix, i)));
  relayout(table,columns,width);
}

function moveTable(context: WordAstContext, table: OoxmlXmlElement, paragraphId: string | undefined, position: string, placement: WordCommand<'word.moveTable'>['floatingPosition']) {
  const parent = findParent(context.root, table);
  const floating = directWordChild(directWordChild(table, 'tblPr') ?? table, 'tblpPr');
  if (placement !== undefined) {
    if (parent !== context.body || !floating || !placement || paragraphId !== undefined) {
      throw new Error('Place a floating table at a position on the same body page');
    }
    const x = pointsToTwips(placement.x), y = pointsToTwips(placement.y);
    for (const [offset, axis, coordinate] of [
      [x, 'horzAnchor', 'tblpX'], [y, 'vertAnchor', 'tblpY'],
    ]) {
      setOoxmlAttribute(floating, wordName(context, axis as string), 'page');
      setOoxmlAttribute(floating, wordName(context, coordinate as string), String(offset));
      setOoxmlAttribute(floating, wordName(context, coordinate + 'Spec'), undefined);
    }
    return;
  }
  if (!paragraphId) throw new Error('Missing DOCX table destination');
  const paragraph = requireParagraph(context, paragraphId);
  const nested = parent && isWord(parent, 'tc');
  // Moving the anchor preserves tblpPr and all cell identities. An absolute
  // placement, handled above, changes the coordinates without moving the anchor.
  if (!parent || (!nested && parent !== context.body) || findParent(context.root, paragraph) !== parent
    || (floating && nested)) {
    throw new Error('Move a table within the same body, or an inline table within its own cell');
  }
  if (position !== 'before' && position !== 'after') throw new TypeError('Invalid DOCX table position');
  const blocks = childOoxmlElements(parent);
  const to = blocks.indexOf(paragraph);
  if (blocks[to + (position === 'after' ? 1 : -1)] === table) return;
  // Move just the table. Section breaks belong to their original paragraphs.
  // Both boundaries must be outside any open field or annotation.
  const source = parent.children.indexOf(table);
  const target = parent.children.indexOf(paragraph) + Number(position === 'after');
  assertWordBlockRemoval(parent, source, source, 'table');
  assertWordBlockRemoval(parent, target, target - 1, 'table destination');
  removeNode(parent, table);
  if (position === 'before') parent.children.splice(parent.children.indexOf(paragraph), 0, table);
  else insertAfter(parent, paragraph, table);
  if (nested && childOoxmlElements(parent).at(-1) === table) parent.children.push(createParagraph(context, []));
}

function resizeTable(context: WordAstContext, table: OoxmlXmlElement, { measuredColumns, measuredRows, widthScale, heightScale }: WordCommand<'word.resizeTable'>) {
  if (![widthScale, heightScale].every(value => Number.isFinite(value) && value > 0 && value <= 100)
    || !isList(measuredColumns) || !isList(measuredRows)) throw new Error('Invalid DOCX table dimensions');
  const columns = childOoxmlElements(ensureWordTableGrid(context, table)).filter(node => isWord(node, 'gridCol'));
  const widths = measuredColumns.map(value => measurementTwips(value * widthScale));
  if (widths.length !== columns.length || !widths.every(positiveTwips)) throw new Error('Invalid DOCX table widths');
  if (widthScale !== 1) writeColumnWidths(context, table, columns, widths, 0, columns.length,
    { type: 'points', value: widths.reduce((sum, width) => sum + width, 0) / 20 });
  if (heightScale === 1) return;
  const rows = tableRows(table);
  if (measuredRows.length !== rows.length) throw new Error('Resize the full height of a single-page table');
  for (const { rowId, height } of measuredRows) {
    const index = requireTableRowIndex(table, rowId);
    if (!measurementTwips(height * heightScale)) throw new Error('Invalid DOCX row height');
    const properties = directWordChild(itemAt(rows, index), 'trPr');
    const rule = readValue(properties && directWordChild(properties, 'trHeight'), 'hRule');
    setWordTableRowProperties(context, table, index, { height: height * heightScale, heightRule: rule === 'exact' ? 'exact' : 'at-least' }, false);
  }
}

function splitTable(context: WordAstContext, table: OoxmlXmlElement, rowId: string) {
  const rows = tableRows(table);
  const index = requireTableRowIndex(table, rowId);
  if (index < 1) throw new Error('Select a row below the first row to split a DOCX table');
  const parent = findParent(context.root, table);
  if (!parent) throw new Error('Cannot find the selected DOCX table');
  const properties = directWordChild(table, 'tblPr');
  const grid = ensureWordTableGrid(context, table);
  const copies = [properties, grid].filter(node => node !== undefined).map(node => cloneOoxmlNode(node));
  if (properties) {
    removeDirectWordChild(itemAt(copies, 0), 'tblPrChange');
    orderTableProperties(context,itemAt(copies, 0));
  }
  removeDirectWordChild(itemAt(copies, copies.length - 1), 'tblGridChange');
  const first = itemAt(rows, index);
  if (!table.children.includes(first)) throw new Error('不能在行容器内部拆分表格。');
  if (wordTableRowGrid(first).cells.some((node) => tableCellVerticalMerge(node) === 'continue'))
    throw new Error('拆分位置穿过纵向合并的单元格。');
  const moved = table.children.splice(table.children.indexOf(first));
  const separator = createParagraph(context, [{ text: '' }]);
  const next = wordElement(context, 'tbl', [], [...copies, ...moved]);
  insertAfter(context.root, table, separator);
  insertAfter(context.root, separator, next);
  return next;
}

function distributeRows(context: WordAstContext, table: OoxmlXmlElement, command: WordCommand<'word.distributeTableRows'>) {
  const first = requireTableRowIndex(table, command.startRowId);
  const last = requireTableRowIndex(table, command.endRowId);
  const low = Math.min(first, last);
  const high = Math.max(first, last);
  if (high === low) throw new Error('Select at least two DOCX rows to distribute');
  const items = tableRows(table).slice(low, high + 1);
  const measurements = new Map(isList(command.measuredRows) ? command.measuredRows.map(entry => [entry.rowId, entry.height]) : []);
  const read = (row: OoxmlXmlElement) => readValue(directWordChild(directWordChild(row, 'trPr') ?? row, 'trHeight'), 'val');
  const authored = items.map(row => directWordChild(directWordChild(row, 'trPr') ?? row, 'trHeight'));
  const heights = items.map((row, index) => {
    const known = Number(read(row));
    const exact = readValue(authored[index], 'hRule') === 'exact';
    const stableId = 'word:row:' + getOoxmlAttribute(row, OOXML_NAMESPACE.mokrewWordIdentifiers, 'id');
    if (exact && positiveTwips(known)) return known;
    const measurement = measurementTwips(measurements.get(stableId));
    return measurement ?? (positiveTwips(known) ? known : undefined);
  });
  if (!heights.every(positiveTwips)) throw new Error('Select DOCX rows with measurable or authored heights');
  const total = heights.reduce((sum, value) => sum + value, 0);
  const average = Math.floor(total / heights.length);
  const heightRule = authored.every(node => readValue(node, 'hRule') === 'exact') ? 'exact' : 'at-least';
  for (let index = low; index <= high; index += 1) {
    // Split the remainder in integer twips so the selected band keeps its total height.
    const height = (average + Number(index - low < total % heights.length)) / 20;
    setWordTableRowProperties(context, table, index, { height, heightRule }, false);
  }
}

function distributeColumns(context: WordAstContext, table: OoxmlXmlElement, command: WordCommand<'word.distributeTableColumns'>) {
  const first = requireTableCellPosition(table, command.startCellId);
  const last = requireTableCellPosition(table, command.endCellId);
  const left = Math.min(first.gridColumnIndex, last.gridColumnIndex);
  const right = Math.max(first.gridColumnIndex + wordTableCellSpan(first.cell), last.gridColumnIndex + wordTableCellSpan(last.cell));
  if (right - left < 2) throw new Error('Select at least two DOCX columns to distribute');
  const grid = ensureWordTableGrid(context, table);
  const columns = childOoxmlElements(grid).filter(column => isWord(column, 'gridCol'));
  const widths = columns.map((column, index) => {
    const authored = authoredTwips(column);
    return positiveTwips(authored) ? authored : measurementTwips(command.measuredColumns?.[index]);
  });
  const selectedWidths = widths.slice(left, right);
  if (!selectedWidths.every(positiveTwips)) throw new Error('Select DOCX columns with measurable or authored widths');
  const span = right - left;
  const total = selectedWidths.reduce((sum, width) => sum + width, 0);
  const mean = Math.floor(total / span);
  for (let index = left; index < right; index += 1) widths[index] = mean + Number(index - left < total % span);
  writeColumnWidths(context, table, columns, widths, left, right);
}

function resizeColumn(context: WordAstContext, table: OoxmlXmlElement, { column, delta, measuredColumns, growTable, edge }: WordCommand<'word.resizeTableColumn'>) {
  const grid = ensureWordTableGrid(context, table);
  const columns = childOoxmlElements(grid).filter(node => isWord(node, 'gridCol'));
  if (!Number.isSafeInteger(column) || column < 0 || column >= columns.length
    || !Number.isFinite(delta) || !isList(measuredColumns) || measuredColumns.length !== columns.length) {
    throw new TypeError('Invalid DOCX column resize');
  }
  const widths = measuredColumns.map(measurementTwips);
  const shift = Math.round(delta * 20);
  if (!widths.every(positiveTwips) || !Number.isSafeInteger(shift)) {
    throw new TypeError('Invalid DOCX column widths');
  }
  if (!shift) return;
  widths[column] = itemAt(widths, column) + shift;
  const outer = column === columns.length - 1 || growTable === true || edge === 'start' && column === 0;
  if (!outer) widths[column + 1] = itemAt(widths, column + 1) - shift;
  if (!widths.every(positiveTwips)) throw new RangeError('The DOCX columns must retain a positive width');
  writeColumnWidths(context, table, columns, widths, 0, columns.length, outer
    ? { type: 'points', value: widths.reduce((sum, width) => sum + width, 0) / 20 } : undefined);
  if (edge === 'start' && column === 0) {
    const properties = directWordChild(table, 'tblPr');
    const indent = Number(readValue(properties && directWordChild(properties, 'tblInd'), 'w')) || 0;
    setWordTableProperties(context, table, { indent: Math.max(0, indent - shift) / 20 }, false);
  }
}

function writeColumnWidths(context: WordAstContext, table: OoxmlXmlElement, columns: OoxmlXmlElement[], widths: (number | undefined)[], left: number, right: number, width?: {type: 'points'; value: number}) {
  columns.forEach((column, index) => {
    if (widths[index] !== undefined) setOoxmlAttribute(column, wordName(context, 'w'), String(widths[index]));
  });
  const changeWidth = (parent: OoxmlXmlElement, tag: Parameters<typeof patchWordTableWidth>[2], start: number, end: number) => {
    const sizes = widths.slice(start, end);
    if (sizes.length !== end - start || !sizes.every(value => value !== undefined)) return;
    const twips = sizes.reduce<number>((total, value) => total + value, 0);
    patchWordTableWidth(context, parent, tag, { type: 'points', value: twips / 20 });
  };
  for (const row of tableRows(table)) {
    const shape = wordTableRowGrid(row, columns.length);
    const properties = directWordChild(row, 'trPr');
    if (shape.before && left < shape.before && properties) changeWidth(properties, 'wBefore', 0, shape.before);
    let cursor = shape.before;
    for (const cell of shape.cells) {
      const end = cursor + wordTableCellSpan(cell);
      if (cursor < right && end > left) changeWidth(ensureWordChild(context, cell, 'tcPr', 0), 'tcW', cursor, end);
      cursor = end;
    }
    if (shape.after && right > cursor && properties) changeWidth(properties, 'wAfter', cursor, cursor + shape.after);
  }
  setWordTableProperties(context, table, { layout: 'fixed', ...(width ? { width } : {}) }, false);
}

function autoFit(context: WordAstContext, table: OoxmlXmlElement, mode: string, measuredColumns: number[] | undefined) {
  if (!['contents', 'window', 'fixed'].includes(mode)) throw new TypeError('Invalid DOCX AutoFit mode');
  const columns = childOoxmlElements(ensureWordTableGrid(context, table)).filter(node => isWord(node, 'gridCol'));
  const measured = isList(measuredColumns) ? measuredColumns.map(measurementTwips) : [];
  const valid = (values: (number | undefined)[]): values is number[] => values.length > 0 && values.length === columns.length && values.every(positiveTwips);
  if (mode === 'fixed') {
    if (!valid(measured)) throw new Error('Measure the entire table before fixing column widths');
    return writeColumnWidths(context, table, columns, measured, 0, columns.length,
      { type: 'points', value: measured.reduce((sum, width) => sum + width, 0) / 20 });
  }
  const window = mode === 'window';
  const grid = columns.map(authoredTwips);
  const widths = valid(grid) ? grid : measured;
  const proportional = window && valid(widths);
  const width = window ? { type: 'percent', value: 100 } : { type: 'auto' };
  setWordTableProperties(context, table, { layout: 'autofit', width: width as {type:'points'; value:number} }, false);
  // A fixed grid cannot follow a changing text area. Retain its proportions in
  // the cells, rounding shared edges once so each full row still sums to 100%.
  const edges = [0];
  if (proportional) {
    const total = widths.reduce((sum, n) => sum + n, 0);
    let offset = 0;
    for (const n of widths) edges.push(Math.round((offset += n) * 5000 / total));
  }
  for (const column of columns) setOoxmlAttribute(column, wordName(context, 'w'), undefined);
  for (const row of tableRows(table)) {
    const shape = wordTableRowGrid(row, columns.length);
    let index = shape.before;
    for (const cell of shape.cells) {
      const end = index + wordTableCellSpan(cell);
      const properties = directWordChild(cell as OoxmlXmlParent, 'tcPr');
      if (proportional && end < edges.length) {
        patchWordTableWidth(context, properties ?? ensureWordChild(context, cell, 'tcPr', 0), 'tcW',
          { type: 'percent', value: (itemAt(edges, end) - itemAt(edges, index)) / 50 });
      } else if (properties && directWordChild(properties, 'tcW')) {
        patchWordTableWidth(context, properties, 'tcW', { type: 'auto' });
      }
      index = end;
    }
  }
}

const tableBorderEdges: Record<string, [string, string?]> = {
  top: ['top'], left: ['left', 'start'], bottom: ['bottom'], right: ['right', 'end'],
  insideHorizontal: ['insideH'], insideVertical: ['insideV'],
};
function outerBorders(context: WordAstContext, table: OoxmlXmlElement, border: WordTableBorderEdit, edges = ['top', 'left', 'bottom', 'right']) {
  if (!border || !['single', 'double', 'thick', 'dotted', 'dashed', 'nil'].includes(border.style)) throw new TypeError('Invalid DOCX outer border style');
  if (edges.some(edge => !Object.hasOwn(tableBorderEdges, edge))) throw new TypeError('Select a valid DOCX table border');
  if (border.style !== 'nil' && (border.size === undefined || !Number.isFinite(border.size) || border.size < .25 || border.size > 12
      || typeof border.color !== 'string' || !/^#[0-9a-f]{6}$/iu.test(border.color))) throw new TypeError('Invalid DOCX outer border width or color');
  const properties = ensureWordChild(context, table, 'tblPr', 0);
  const existing = directWordChild(properties, 'tblBorders');
  const borders = existing ?? wordElement(context, 'tblBorders');
  const order = new Map([['top', 0], ['left', 1], ['start', 1], ['bottom', 2], ['right', 3], ['end', 3], ['insideH', 4], ['insideV', 5]]);
  const strict = context.wordNamespace === OOXML_NAMESPACE.strictWordprocessingml;
  for (const edge of edges) {
    const mapping = tableBorderEdges[edge];
    if (!mapping) throw new TypeError('Select a valid DOCX table border');
    const [primary, alias] = mapping;
    const existingSide = directWordChild(borders, primary) ?? (alias ? directWordChild(borders, alias) : undefined);
    const name = existingSide?.name.localName ?? (strict && alias ? alias : primary);
    const attrs = [wordAttribute(context, 'val', border.style)];
    if (border.style !== 'nil' && border.size !== undefined && border.color !== undefined) attrs.push(wordAttribute(context, 'sz', String(Math.round(border.size * 8))),
      wordAttribute(context, 'color', border.color.slice(1).toUpperCase()));
    const replacement = wordElement(context, name, attrs);
    removeDirectWordChild(borders, primary);
    if (alias) removeDirectWordChild(borders, alias);
    const after = borders.children.findIndex(node => node.kind === 'element' && (order.get(node.name.localName) ?? 99) > (order.get(name) ?? 99));
    borders.children.splice(after < 0 ? borders.children.length : after, 0, replacement);
  }
  if (!existing) insertWordPropertyChild(context, properties, borders);
}

const readValue = (node: OoxmlXmlElement | undefined, name: string | undefined) => node && name !== undefined ? getOoxmlAttribute(node, node.name.namespaceUri, name) : undefined;
const positiveTwips = (value: number | undefined): value is number => value !== undefined && Number.isSafeInteger(value) && value > 0 && value <= 20_000_000;
const measurementTwips = (point: number | undefined) => typeof point === 'number' && positiveTwips(Math.round(point * 20)) ? Math.round(point * 20) : undefined;
const authoredTwips = (node: OoxmlXmlElement | undefined) => measurementTwips(wordMeasure(readValue(node, 'w'), 20, { signed: false }));
