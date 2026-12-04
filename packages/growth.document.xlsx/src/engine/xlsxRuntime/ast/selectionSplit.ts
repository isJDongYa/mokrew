import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';

type Sheet = { sheetId?: number; id: string; name: string };
type Row = { cells: readonly { column: number; value?: unknown; occupied?: boolean }[] };
type Run = { first: number; last: number };
type Group = { name: string; rows: number; ranges: Run[] };

export function planXlsxWorksheetSplit(sheets: readonly Sheet[], sheet: Sheet,
  rows: ReadonlyMap<number,Row>, request: DocumentFields) {
  const range = typeof request.range==='string' ? sheetRange(request.range) : undefined;
  const column = Number(request.keyColumn);
  const header = request.header !== false;
  if (!range || range.sheet || !Number.isSafeInteger(column) || column<1
    || range.start.column+column-1>range.end.column || range.end.row-range.start.row<(header?2:1)) {
    throw new Error('请选择包含至少两行数据的范围，并指定分组列。');
  }
  const width = range.end.column-range.start.column+1;
  if ((range.end.row-range.start.row+1)*width>1_000) throw new RangeError('分拆范围最多包含 1000 个单元格。');
  const first = range.start.row + (header?1:0);
  const groupBy = range.start.column+column-1;
  const names = new Set(sheets.map(row=>row.name.toLocaleLowerCase('und')));
  const prefix = typeof request.prefix==='string' ? request.prefix.trim() : '';
  const groups = new Map<string,Group>();
  for (let row=first; row<=range.end.row; row++) {
    const cells = rows.get(row)?.cells ?? [];
    if (!cells.some(cell=>cell.column>=range.start.column && cell.column<=range.end.column
      && (cell.occupied || cell.value!==undefined && cell.value!==''))) continue;
    const key = String(cells.find(cell=>cell.column===groupBy)?.value ?? '').trim();
    let group = groups.get(key);
    if (!group) {
      const caption = (prefix ? prefix+' '+key : key).replace(/[\\/?:*\[\]\u0000-\u001f]+/gu,' ')
        .trim().replace(/^'+|'+$/gu,'');
      const base = (caption || 'Blank').slice(0,31).trimEnd().replace(/'+$/u,'');
      let name = base.toLocaleLowerCase('und')==='history' ? 'History (2)' : base;
      let suffix = 2;
      while (names.has(name.toLocaleLowerCase('und'))) {
        const extension = ' ('+suffix+')';
        suffix += 1;
        name = base.slice(0,31-extension.length)+extension;
      }
      names.add(name.toLocaleLowerCase('und'));
      group = {name,rows:0,ranges:[]};
      groups.set(key,group);
    }
    const run = group.ranges.at(-1);
    if (run?.last===row-1) run.last = row;
    else group.ranges.push({first:row,last:row});
    group.rows++;
  }
  if (groups.size<2) return { groups:[],commands:[] };
  if (groups.size>50) throw new RangeError('一次分拆最多创建 50 张工作表。');
  let id = Math.max(0,...sheets.map(item=>item.sheetId ?? 0));
  const commands: DocumentFields[] = [];
  for (const group of groups.values()) {
    if (id>=0xFFFF_FFFF) throw new RangeError('工作簿没有可用的工作表编号。');
    const target = 'workbook:sheet:'+(++id);
    commands.push({kind:'workbook.addSheet',name:group.name});
    let destination = 1;
    const runs = header ? [{first:range.start.row,last:range.start.row},...group.ranges] : group.ranges;
    for (const run of runs) {
      commands.push({kind:'sheet.copyRange',sourceSheetId:sheet.id,destinationSheetId:target,
        range:sheetColumn(range.start.column)+run.first+':'+sheetColumn(range.end.column)+run.last,destinationCell:'A'+destination});
      destination += run.last-run.first+1;
    }
  }
  if (commands.length>1_000) throw new RangeError('请缩小分拆范围。');
  return {groups:[...groups.values()].map(({name,rows})=>({name,rows})),commands};
}
