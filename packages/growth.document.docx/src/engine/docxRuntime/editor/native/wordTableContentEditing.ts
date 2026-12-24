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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { WordAstContext, WordCommand } from '../../wordTypes.js';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';
import { splitWordChildrenAtOffset } from './wordDocumentEditor.part02.js';
import { createReplacementRun, requireParagraph, requireTable, requireTableCellPosition, tableRows } from './wordDocumentEditor.part04.js';
import { createParagraph, wordVisibleTextValue } from './wordDocumentEditor.part05.js';
import { copyWordTable } from './wordTableLayoutEditing.js';
import { wordTableRowGrid, wordTableCellSpan } from '../../wordTableGrid.js';
import { createTable, insertWordTableRow } from './wordDocumentEditor.part06.js';
import { insertBodyBlock } from './wordDocumentEditor.part07.js';
import { directWordChild, findParent, isWord } from './wordDocumentEditor.part09.js';

const editKinds = new Set(['word.sortTableRows', 'word.sortParagraphs', 'word.convertTextToTable', 'word.convertTableToText', 'word.pasteTable']);
export const isWordTableContentEdit = <T extends {kind:string}>(command: T):command is T & {kind:'word.sortTableRows' | 'word.sortParagraphs' | 'word.convertTextToTable' | 'word.convertTableToText' | 'word.pasteTable'} => editKinds.has(command.kind);
const child = (node: OoxmlXmlElement | undefined, name: string) => node && directWordChild(node, name);

export function writeWordTableContentEdit(context: WordAstContext, command: WordCommand<'word.sortTableRows' | 'word.sortParagraphs' | 'word.convertTextToTable' | 'word.convertTableToText' | 'word.pasteTable'>) {
    if (command.kind === 'word.pasteTable') {
        if (command.tableId !== undefined && command.text === undefined) {
            const source = requireTable(context, command.tableId);
            const copy = copyWordTable(context, source);
            insertBodyBlock(context, command.afterParagraphId, copy);
            return;
        }
        if (typeof command.text !== 'string' || command.text.length > 1_000_000 || !command.text.includes('\t')) {
            throw new TypeError('Clipboard must contain tab-separated table cells');
        }
        const values = command.text.replace(/\r\n?/gu, '\n').replace(/\n$/u, '').split('\n').map(line => line.split('\t'));
        const width = tableDimensions(values);
        if (command.startCellId !== undefined) {
            pasteTableIntoCells(context, command, values, width);
            return;
        }
        const rows = values.map(row => row.map(text => createParagraph(context, text ? [{ text }] : [])));
        insertBodyBlock(context, command.afterParagraphId, makeTable(context, rows));
        return;
    }
    if (command.kind === 'word.sortParagraphs' || command.kind === 'word.convertTextToTable') {
        const first = requireParagraph(context, command.startParagraphId);
        const last = requireParagraph(context, command.endParagraphId);
        const start = context.body.children.indexOf(first);
        const end = context.body.children.indexOf(last);
        if (start < 0 || end < start) throw new Error('Select a range of consecutive body paragraphs');
        const paragraphs = childOoxmlElements({ children: context.body.children.slice(start, end + 1) });
        for (const paragraph of paragraphs) assertPlainParagraph(paragraph, command.kind==='word.sortParagraphs'?context.wordNamespace:undefined);
        if (command.kind === 'word.sortParagraphs') {
            if (paragraphs.length < 2) throw new Error('Select at least two paragraphs to sort');
            const skip = command.headers === 'first' ? 1 : 0;
            const ordered = [...paragraphs.slice(0,skip), ...sortBy(paragraphs.slice(skip), wordVisibleTextValue, command)];
            let next = 0;
            for (let index = start; index <= end; index++) {
                if (itemAt(context.body.children, index).kind === 'element') context.body.children[index] = itemAt(ordered, next++);
            }
            return;
        }
        const separator = requiredSeparator(command.separator);
        const firstLength = wordVisibleTextValue(first).length;
        const lastLength = wordVisibleTextValue(last).length;
        const beginning = command.startOffset ?? 0;
        const ending = command.endOffset ?? lastLength;
        if (!Number.isSafeInteger(beginning) || !Number.isSafeInteger(ending) || beginning < 0 || beginning > firstLength
            || ending < 0 || ending > lastLength || (first === last && ending <= beginning)) {
            throw new RangeError('DOCX table conversion selection offsets are invalid');
        }
        if (paragraphs.length > 1000) throw new RangeError('DOCX table conversion has too many rows');
        const left = splitWordChildrenAtOffset(context, paragraphRuns(first), beginning);
        const right = splitWordChildrenAtOffset(context, first === last ? left.after : paragraphRuns(last), first === last ? ending - beginning : ending);
        const rows = paragraphs.map((paragraph, index) => {
            const runs = paragraph === last ? right.before : index === 0 ? left.after : paragraphRuns(paragraph);
            return splitCells(context, paragraph, runs, separator);
        });
        const table = makeTable(context, rows);
        const before = beginning ? [paragraphWithRuns(context, first, left.before, first)] : [];
        const after = ending < lastLength ? [paragraphWithRuns(context, last, right.after, before.length && first === last ? undefined : last)] : [];
        const retained = context.body.children.slice(start, end + 1)
            .filter(node => node.kind === 'comment' || node.kind === 'processing-instruction');
        context.body.children.splice(start, end - start + 1, ...before, ...retained, table, ...after);
        return;
    }

    const table = requireTable(context, command.tableId);
    const rows = tableRows(table);
    if (!rows.length || childOoxmlElements(table).some(node => !['tblPr', 'tblGrid', 'tr'].some(name => isWord(node, name)))) {
        throw new Error('DOCX table contains unsupported wrapped rows');
    }
    const cells = rows.map(row => childOoxmlElements(row).filter(node => isWord(node, 'tc')));
    if (rows.some(row => childOoxmlElements(row).some(node => !['tc', 'trPr', 'tblPrEx'].some(name => isWord(node, name))))
        || cells.some(row => !row.length || row.some(cell => child(child(cell, 'tcPr'), 'vMerge')))) {
        throw new Error('DOCX table contains wrapped rows or a vertical merge');
    }
    if (command.kind === 'word.sortTableRows') {
        const column = command.column;
        const widths = childOoxmlElements(directWordChild(table, 'tblGrid') ?? { children: [] }).filter(node => isWord(node, 'gridCol'));
        const nonrectangular = cells.some(row => row.length !== widths.length || row.some(cell => child(child(cell, 'tcPr'), 'gridSpan')))
            || rows.some(row => ['gridBefore', 'gridAfter'].some(name => child(child(row, 'trPr'), name)));
        if (!Number.isSafeInteger(column) || column < 0 || column >= widths.length || nonrectangular) {
            throw new RangeError('Choose a column in a rectangular DOCX table');
        }
        // Move only self-contained annotations. A start in a different row,
        // an external end or a detached reference cannot travel with the row.
        assertSortableRows(rows);
        let headers = 0;
        while (headers < rows.length && on(child(child(rows[headers], 'trPr'), 'tblHeader'))) headers++;
        if (command.headers === 'first') headers = 1;
        if (command.headers === 'none') headers = 0;
        const keys = new Map(rows.map((row, index) => [row, itemAt(itemAt(cells, index), column).children.map(wordVisibleTextValue).join('\n')]));
        const ordered = [...rows.slice(0, headers), ...sortBy(rows.slice(headers), node => keys.get(node) ?? '', command)];
        let next = 0;
        table.children = table.children.map(node => isWord(node, 'tr') ? itemAt(ordered,next++) : node);
        return;
    }
    const separator = requiredSeparator(command.separator);
    const parent = findParent(context.root, table);
    if (!parent) throw new Error('DOCX table parent was not found');
    const result: OoxmlXmlElement[] = [];
    for (const row of cells) {
        const paragraphs = row.map(cell => childOoxmlElements(cell).filter(node => !isWord(node, 'tcPr')));
        paragraphs.flat().forEach(paragraph=>assertPlainParagraph(paragraph));
        if (separator === '\n') {
            result.push(...paragraphs.flat());
            continue;
        }
        const runs: OoxmlXmlElement['children'][number][] = [];
        for (const [index, group] of paragraphs.entries()) {
            if (index) runs.push(...createParagraph(context, [{ text: separator }]).children);
            for (const [part, block] of group.entries()) {
                if (part) runs.push(...createParagraph(context, [{ text: '\n' }]).children);
                runs.push(...paragraphRuns(block));
            }
        }
        const first = paragraphs.flat()[0];
        result.push(paragraphWithRuns(context, first, runs, first));
    }
    parent.children.splice(parent.children.indexOf(table), 1, ...result);
}

// A caret can grow the bottom of the table. A rectangular selection is
// a hard boundary, even when the two corners were picked in reverse order.
function pasteTableIntoCells(context: WordAstContext, command: WordCommand<'word.pasteTable'>, values: string[][], width: number) {
    if (!command.tableId || !command.startCellId) throw new Error('Missing DOCX table paste target');
    const table = requireTable(context, command.tableId);
    const first = requireTableCellPosition(table, command.startCellId);
    const last = command.endCellId === undefined ? first : requireTableCellPosition(table, command.endCellId);
    const top = Math.min(first.rowIndex, last.rowIndex);
    const left = Math.min(first.gridColumnIndex, last.gridColumnIndex);
    if (values.some(row => row.length !== width)) throw new Error('每行的粘贴列数必须相同。');
    if (first.cell !== last.cell && (values.length !== Math.abs(first.rowIndex - last.rowIndex) + 1
        || width !== Math.abs(first.gridColumnIndex - last.gridColumnIndex) + 1)) {
        throw new RangeError('粘贴数据的行列数需要与所选区域一致。');
    }
    const grid = child(table, 'tblGrid');
    const columns = grid && childOoxmlElements(grid).filter(node => isWord(node, 'gridCol')).length;
    if (!columns || left + width > columns) throw new RangeError('粘贴数据超出表格右边界。');
    const rows = tableRows(table);
    const growth = top + values.length - rows.length;
    if (growth > 0 && (top + values.length > 1000 || growth * columns > 20000)) {
        throw new RangeError('新增表格行超出允许范围。');
    }
    for (let owner = findParent(context.root, table); owner && owner !== context.body; owner = findParent(context.root, owner)) {
        if (isWord(owner, 'sdt')) throw new Error('无法在内容控件中覆盖表格区域。');
    }
    const edits: {cell:OoxmlXmlElement; blocks:OoxmlXmlElement[]; text:string}[] = [];
    const plan = (row: OoxmlXmlElement | undefined, line: string[] | undefined) => {
        if (!row || !line || !table.children.includes(row) || childOoxmlElements(row).some(n => isWord(n, 'sdt') || isWord(n, 'customXml')))
            throw new Error('无法覆盖带内容控件或自定义标记的行。');
        const { cells, before } = wordTableRowGrid(row, columns);
        let column = before;
        for (const cell of cells) {
            const start = column;
            column += wordTableCellSpan(cell);
            if (column <= left || start >= left + width) continue;
            const props = child(cell, 'tcPr');
            if (column !== start + 1 || child(props, 'vMerge') || child(props, 'hMerge'))
                throw new Error('粘贴区域不能包含合并单元格。');
            const blocks = childOoxmlElements(cell).filter(node => node !== props);
            if (!blocks.length || blocks.some(p => !isWord(p, 'p') || child(p, 'hyperlink')))
                throw new Error('无法覆盖含有嵌套表格、链接或控件的单元格。');
            for (const block of blocks) assertPlainParagraph(block);
            edits.push({cell, blocks, text:line[start - left] ?? ''});
        }
        if (before > left || column < left + width) throw new Error('粘贴区域缺少单元格。');
    };
    for (let y = top; y < Math.min(rows.length, top + values.length); y++) plan(rows[y], values[y - top]);
    for (let n = 0; n < growth; n++) insertWordTableRow(context, table, rows.length + n, rows.length - 1);
    if (growth > 0) tableRows(table).slice(rows.length).forEach((row, n) => plan(row, values[rows.length + n - top]));
    for (const {cell, blocks, text} of edits) {
        const [first, ...removed] = blocks;
        const run = child(first, 'r');
        paragraphWithRuns(context, first, text || run ? [createReplacementRun(context, text, run)] : [], first);
        if (removed.length) cell.children = cell.children.filter(node => node.kind!=='element' || !removed.includes(node));
    }
}

function on(element: OoxmlXmlElement | undefined) {
    return !!element && !['false', 'off', '0'].includes(element.attributes.find(attribute => attribute.name.localName === 'val')?.value ?? '');
}

function requiredSeparator(separator: unknown) {
    if (separator === 'tab') return '\t';
    if (separator === 'comma') return ',';
    if (separator === 'paragraph') return '\n';
    if (typeof separator==='string' && separator.length===1 && !/[\u0000-\u001f\ud800-\udfff]/u.test(separator)) return separator;
    throw new TypeError('请选择制表符、段落、逗号或一个自定义分隔字符。');
}

function assertSortableRows(rows: OoxmlXmlElement[]) {
    const blocked=new Set(['permStart','permEnd','moveFromRangeStart','moveFromRangeEnd','moveToRangeStart',
        'moveToRangeEnd','moveFrom','moveTo','ins','del','tbl','sdt']);
    const marks=new Map<string,{row:OoxmlXmlElement;tags:Set<string>}>();
    const reject=()=>{throw new Error('Resolve DOCX review ranges, nested tables or locked controls before sorting the table')};
    function visit(node: OoxmlXmlElement,row: OoxmlXmlElement) {
        const tag=node.name.localName;
        if (blocked.has(tag) && isWord(node,tag)) reject();
        if (['bookmarkStart','bookmarkEnd','commentRangeStart','commentRangeEnd','commentReference'].includes(tag) && isWord(node,tag)) {
            const id=node.attributes.find(a=>a.name.localName==='id')?.value;
            if (!id) reject();
            const key=(tag.startsWith('bookmark')?'b':'c')+id;
            const record=marks.get(key)??{row,tags:new Set<string>()};
            if(record.row!==row || record.tags.has(tag)) reject();
            record.tags.add(tag);
            marks.set(key,record);
        }
        for(const child of childOoxmlElements(node))visit(child,row);
    }
    for(const row of rows)visit(row,row);
    for(const [key,{tags}] of marks){
        if(key.startsWith('b')?tags.size!==2:tags.size!==3)reject();
    }
}

function assertPlainParagraph(paragraph: OoxmlXmlElement, bookmarkNamespace?: string) {
    // Sorting moves whole paragraphs. Only ranges closed within that same
    // paragraph can travel safely, never an endpoint of a spanning bookmark.
    const bookmarks = new Set<OoxmlXmlElement>();
    if (typeof bookmarkNamespace==='string') {
        const starts = new Set<string>(),seen = new Set<string>();
        for (const mark of childOoxmlElements(paragraph)) {
            const first=isWord(mark,'bookmarkStart');
            if (!first&&!isWord(mark,'bookmarkEnd')) continue;
            const id=getOoxmlAttribute(mark,bookmarkNamespace,'id');
            if (!id || (first ? seen.has(id) : !starts.has(id))) throw new Error('Invalid bookmark in sorted paragraph');
            if (first) {starts.add(id);seen.add(id)}
            else starts.delete(id);
            bookmarks.add(mark);
        }
        if (starts.size) throw new Error('Cannot sort a bookmark spanning paragraphs');
    }
    const props = child(paragraph, 'pPr');
    const unsupportedRun = (node: OoxmlXmlElement) => isWord(node, 'rPr') ? Boolean(child(node, 'rPrChange'))
        : !['t', 'tab', 'cr', 'br', 'noBreakHyphen', 'softHyphen'].some(name => isWord(node, name));
    const editable=(node: OoxmlXmlElement)=>isWord(node,'r') && !childOoxmlElements(node).some(unsupportedRun);
    if (!isWord(paragraph, 'p') || child(props, 'sectPr') || child(props, 'pPrChange')
        || childOoxmlElements(paragraph).some(node => node !== props && !bookmarks.has(node) && !editable(node)
            && !(isWord(node,'hyperlink') && childOoxmlElements(node).every(editable)))) {
        throw new Error('This operation requires ordinary text paragraphs without section breaks or embedded objects');
    }
}

function paragraphRuns(paragraph: OoxmlXmlElement) {
    return paragraph.children.filter(node => !isWord(node, 'pPr'));
}

function paragraphWithRuns(context: WordAstContext, original: OoxmlXmlElement | undefined, runs: OoxmlXmlNode[], reuse?: ReturnType<typeof createParagraph>) {
    const paragraph = reuse ?? createParagraph(context, []);
    const properties = directWordChild(original, 'pPr');
    paragraph.children = properties ? [structuredClone(properties), ...runs] : runs;
    return paragraph;
}

function splitCells(context: WordAstContext, paragraph: OoxmlXmlElement, nodes: OoxmlXmlNode[], separator: string) {
    if (separator === '\n') return [paragraphWithRuns(context, paragraph, nodes)];
    const lengths = nodes.map(wordVisibleTextValue).join('').split(separator).map(field => field.length);
    if (lengths.length > 63) throw new RangeError('A DOCX table cannot have more than 63 columns');
    let remaining = nodes;
    return lengths.map((length, index) => {
        if (index === lengths.length - 1) return paragraphWithRuns(context, paragraph, remaining);
        const { before, after } = splitWordChildrenAtOffset(context, remaining, length);
        remaining = splitWordChildrenAtOffset(context, after, 1).after;
        return paragraphWithRuns(context, paragraph, before);
    });
}

function tableDimensions<T>(rows: readonly (readonly T[])[]) {
    const columns = rows.reduce((maximum, row) => Math.max(maximum, row.length), 0);
    if (!rows.length || rows.length > 1000 || columns < 1 || columns > 63 || rows.length * columns > 20_000) {
        throw new RangeError('DOCX table conversion exceeds supported dimensions');
    }
    return columns;
}

function makeTable(context: WordAstContext, rows: OoxmlXmlElement[][]) {
    const columns = tableDimensions(rows);
    const table = createTable(context, rows.length, columns);
    for (const [index, row] of tableRows(table).entries()) {
        for (const [column, cell] of childOoxmlElements(row).entries()) {
            const paragraph = rows[index]?.[column];
            if (paragraph) cell.children.splice(1, 1, paragraph);
        }
    }
    return table;
}

// Only sort unambiguous calendar dates. Invalid dates keep their input order at the end.
function dateKey(text: string) {
    const match = /^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$/u.exec(text);
    if (!match) return NaN;
    const year = Number(match[1]), month = Number(match[2]), day = Number(match[3]);
    const date = new Date(0);
    date.setUTCFullYear(year, month - 1, day);
    return date.getUTCFullYear() === year && date.getUTCMonth() + 1 === month && date.getUTCDate() === day
        ? date.getTime() : NaN;
}

function sortBy(values: OoxmlXmlElement[], key: (element:OoxmlXmlElement) => string, command: WordCommand<'word.sortTableRows' | 'word.sortParagraphs'>) {
    // Decorate once. Equal records retain the paragraph's original order, including its pPr.
    const fields = command.keys ?? [{ column: 0, ...optionalField('order', command.order), ...optionalField('dataType', command.dataType) }];
    if (!isList(fields) || !fields.length || fields.length > 3) throw new TypeError('Invalid DOCX sort keys');
    const separator = requiredSeparator(command.separator ?? 'tab');
    const keys = fields.map(field => {
        if (!Number.isInteger(field.column) || field.column < 0 || field.column > 256) throw new TypeError('Invalid DOCX sort column');
        return {column:field.column,...sortKey({ ...field, ...optionalField('caseSensitive', command.caseSensitive), ...optionalField('locale', command.locale) })};
    });
    const decorated = values.map(value => {
        const text = key(value);
        const parts = text.split(separator);
        return { value, keys: keys.map(k => k.read(k.column ? parts[k.column - 1] ?? '' : text)) };
    });
    return decorated.sort((a,b) => {
        for (let i=0; i<keys.length; i++) {
            const order = itemAt(keys, i).compare(itemAt(a.keys, i),itemAt(b.keys, i));
            if (order) return order;
        }
        return 0;
    }).map(item=>item.value);
}

function sortKey(command: Pick<WordCommand<'word.sortTableRows'>, 'order'|'dataType'|'caseSensitive'|'locale'>) {
    if (command.order !== 'ascending' && command.order !== 'descending') throw new TypeError('Invalid DOCX sort order');
    if (!command.dataType || !['text','number','date','pinyin','stroke'].includes(command.dataType)) throw new TypeError('Invalid DOCX sort data type');
    const direction = command.order === 'ascending' ? 1 : -1;
    const locale = command.dataType === 'stroke' ? 'zh-Hans-u-co-stroke'
        : command.dataType === 'pinyin' ? 'zh-Hans-u-co-pinyin' : command.locale || 'en';
    const collator = new Intl.Collator(locale, { sensitivity: command.caseSensitive === true ? 'variant' : 'base' });
    const numeric = command.dataType === 'number' || command.dataType === 'date';
    const read = (raw: string) => {
        const text = raw.trim();
        const number = command.dataType === 'date' ? dateKey(text) : text ? Number(text) : NaN;
        return { text, number, empty: numeric ? !Number.isFinite(number) : !text };
    };
    return { read, compare: (a: ReturnType<typeof read>,b: ReturnType<typeof read>) => Number(a.empty) - Number(b.empty)
        || (a.empty ? 0 : direction * (numeric ? a.number - b.number : collator.compare(a.text, b.text))) };
}
