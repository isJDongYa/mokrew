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
import { sheetAddress, sheetAxes, sheetLimits, sheetPaperDimensions } from '@mokrew/document/sheet-layout';
import type { SheetLayout, SheetPageBoundary, SheetPrintPage } from '@mokrew/document/sheet-layout';

type Band = { first: number; last: number };
type Region = { rows: Band; columns: Band };
type PageWindow = Omit<SheetPrintPage,'number'>;
type Axis = ReturnType<typeof sheetAxes>['rows'];
type ManualBreaks = { breaks?: readonly { position: number; manual: boolean }[] };
interface PrintSettings {
  margins?: { top: number; right: number; bottom: number; left: number; header: number; footer: number };
  options?: { headings?: boolean; gridLines?: boolean; horizontalCentered?: boolean; verticalCentered?: boolean };
  pageSetup?: { paperSize?: number; paperWidth?: Measure; paperHeight?: Measure; orientation?: string; scale?: number;
    fitToWidth?: number; fitToHeight?: number; pageOrder?: string; errors?: string; cellComments?: string; firstPageNumber?: number; useFirstPageNumber?: boolean; blackAndWhite?: boolean };
  headerFooter?: { differentFirst?: boolean; differentOddEven?: boolean; oddHeader?: Header; oddFooter?: Header;
    evenHeader?: Header; evenFooter?: Header; firstHeader?: Header; firstFooter?: Header };
  paperImages?: PaperImage[];
  rowBreaks?: ManualBreaks;
  columnBreaks?: ManualBreaks;
}
type Measure = { value: number; unit: string };
type Zone = 'left' | 'center' | 'right';
type HeaderToken = { kind: string; text?: string; field?: string; formatting?: string; offset?: number;
  name?: string; style?: string; points?: number; color?: { kind: string; rgb?: string } };
type Header = { raw: string; sections?: readonly { position: Zone; tokens: readonly HeaderToken[] }[] };
type PaperImage = { position: Zone; section: 'header' | 'footer'; variant: 'odd' | 'even' | 'first';
  resourceId: string; width?: number; height?: number; consumesPictureToken: boolean };
type HeaderAppearance = { name?: string; points?: number; color?: string; bold?: boolean; italic?: boolean;
  underline?: 'single' | 'double'; strikethrough?: boolean; script?: 'superscript' | 'subscript' };
type HeaderRun = HeaderAppearance & ({ text: string; image?: never } | { text?: never; image: PaperImage });
type NotePoint = { column:number; row:number; columnOffset:number; rowOffset:number };
type PrintNote = { ref:string; text:string; author?:string; visible?:boolean; anchor?:{from:NotePoint;to:NotePoint} };
type PrintSource = { notes?: PrintNote[]; name: string; maxRow: number; maxColumn: number; layout?: SheetLayout; area?: string;
  titles?: string; bottomTitles?:string; fitToPage: boolean; autoPageBreaks?: boolean; rightToLeft?: boolean; printSettings?: PrintSettings };

function references(formula = ''): string[] {
  // Quoted worksheet names can contain commas and escaped apostrophes.
  return formula.split(/,(?=(?:[^']*'[^']*')*[^']*$)/u).map(term => term.slice(term.lastIndexOf('!') + 1).trim());
}
function extent(start: number, end: number): Band {
  return { first: Math.min(start, end), last: Math.max(start, end) };
}
function regions(source: PrintSource): Region[] {
  const areas = references(source.area).flatMap(reference => {
    const [from, to = from] = reference.split(':');
    const first = from ? sheetAddress(from) : undefined;
    const last = to ? sheetAddress(to) : undefined;
    if (!first || !last) return [];
    return [{ rows: extent(first.row, last.row), columns: extent(first.column, last.column) }];
  });
  return areas.length ? areas : [{ rows: extent(1, Math.min(source.maxRow, sheetLimits.rows)),
    columns: extent(1, Math.min(source.maxColumn, sheetLimits.columns)) }];
}
function repetitions(formula?: string): { rows?: Band; columns?: Band } {
  const result: { rows?: Band; columns?: Band } = {};
  for (const reference of references(formula)) {
    const rows = /^\$?(\d+):\$?(\d+)$/u.exec(reference);
    if (rows && [rows[1],rows[2]].every(i=>Number(i)>=1&&Number(i)<=sheetLimits.rows)) result.rows = extent(Number(rows[1]), Number(rows[2]));
    const cols = /^(\$?[A-Z]{1,3}):(\$?[A-Z]{1,3})$/iu.exec(reference);
    if (cols) {
      const a = sheetAddress(cols[1] + '1');
      const b = sheetAddress(cols[2] + '1');
      if (a && b) result.columns = extent(a.column, b.column);
    }
  }
  return result;
}

function lastFittingIndex(axis: Axis, first: number, budget: number, repeat?: Band, footer?:Band) {
  const reserved = repeat && repeat.first < first ? axis.offset(Math.min(first, repeat.last + 1)) - axis.offset(repeat.first) : 0;
  const trailing=footer?axis.offset(footer.last+1)-axis.offset(footer.first):0;
  let edge=axis.offset(first)+Math.max(1,budget-reserved-trailing);
  // A repeated bottom row consumes space once, including on its original page.
  if(footer&&first<=footer.last&&edge>=axis.offset(footer.first)){
    edge+=axis.offset(footer.last+1)-axis.offset(Math.max(first,footer.first));
  }
  return edge >= axis.total ? Number.MAX_SAFE_INTEGER : axis.at(edge) - 1;
}

// A ratio based only on the total width/height can produce an extra page
// when a repeated title takes space, or a row cannot be split. Check the
// same boundaries as the paginator without allocating trial page lists.
function fitScale(scale: number, range: Band, axis: Axis, space: number, limit: number, repeat?: Band, footer?:Band) {
  if (!limit || scale <= .1) return scale;
  let high = Math.min(scale, space * limit / Math.max(1, axis.offset(range.last + 1) - axis.offset(range.first)));
  const fits = (candidate: number) => {
    let first = range.first;
    for (let index = 0; index < limit && first <= range.last; index++) {
      const last = lastFittingIndex(axis, first, space / candidate, repeat,footer);
      if (last < first) return false;
      first = last + 1;
    }
    return first > range.last;
  };
  if (high <= .1) return .1;
  if (fits(high)) return high;
  let low = .1;
  while (high - low > 1e-7) {
    const mid = (high + low) / 2;
    if (fits(mid)) low = mid;
    else high = mid;
  }
  return low;
}

function bands(range: Band, axis: Axis, budget: number, breaks: ManualBreaks | undefined, repeat?: Band,footer?:Band): Band[] {
  const manual = (breaks?.breaks ?? []).filter(item => item.manual).map(item => item.position + 1).sort((a, b) => a - b);
  const result: Band[] = [];
  let breakIndex = 0;
  for (let first = range.first; first <= range.last;) {
    while (manual[breakIndex] !== undefined && itemAt(manual, breakIndex) <= first) breakIndex++;
    if(footer&&result.length&&first>=footer.first&&first<=footer.last){
      first=footer.last+1;
      continue;
    }
    const fit = lastFittingIndex(axis, first, budget, repeat,footer);
    const last = Math.max(first, Math.min(range.last, fit, (manual[breakIndex] ?? Infinity) - 1));
    result.push({ first, last });
    first = last + 1;
  }
  return result;
}
function sizes(axis: Axis, band: Band, scale: number, repeat?: Band,footer?:Band): { index: number; size: number }[] {
  const items: { index: number; size: number; }[] = [];
  const ranges = repeat && repeat.first < band.first ? [{ first: repeat.first, last: Math.min(repeat.last, band.first - 1) }, band] : [band];
  if(footer)ranges.push(footer);
  for (const range of ranges) {
    for (let index = range.first; index <= range.last;) {
      if(footer&&range!==footer&&index>=footer.first&&index<=footer.last){index=footer.last+1;continue}
      const distance = axis.offset(index);
      const size = axis.size(index);
      if (size > 0) {
        items.push({ index, size: size * scale });
        index++;
      } else if (distance < axis.total) {
        index = Math.max(index + 1, axis.at(distance));
      } else break;
    }
  }
  return items;
}
function pageHeader(raw: string, page: number, count: number, name: string): string {
  return raw.replace(/&&|&P[+-]\d+|&[PNALCR]|&"[^"]*"|&\d+|&[BIOUESXY]/gu, field => field.startsWith('&P') ? String(page + Number(field.slice(2))) : ({
    '&&': '&', '&N': String(count), '&A': name, '&L': '  ', '&R': '  ', '&C': '  ',
  })[field] ?? '').trim();
}

export function headerSections(header: Header | undefined, page: number, count: number, name: string,
  images: readonly PaperImage[], section: PaperImage['section'], variant: PaperImage['variant']) {
  const zones: Record<Zone, HeaderRun[]> = { left: [], center: [], right: [] };
  const current = images.filter(image => image.section === section && image.variant === variant);
  for (const image of current.filter(value => !value.consumesPictureToken)) zones[image.position].push({ image });
  const fields: Record<string, string> = { sheetName: name, totalPages: String(count) };
  for (const { position, tokens } of header?.sections ?? []) {
    const style: HeaderAppearance = {};
    for (const token of tokens) {
      if (token.kind === 'font') {
        if (token.name === undefined) delete style.name; else style.name = token.name;
        style.bold = /bold/iu.test(token.style ?? '');
        style.italic = /italic/iu.test(token.style ?? '');
      } else if (token.kind === 'fontSize') {
        if (token.points === undefined) delete style.points; else style.points = token.points;
      }
      else if (token.kind === 'color' && token.color?.kind === 'rgb') style.color = '#' + token.color.rgb;
      else if (token.kind === 'toggle') {
        switch (token.formatting) {
          case 'bold': style.bold = !style.bold; break;
          case 'italic': style.italic = !style.italic; break;
          case 'strikethrough': style.strikethrough = !style.strikethrough; break;
          case 'singleUnderline':
            if (style.underline === 'single') delete style.underline; else style.underline = 'single';
            break;
          case 'doubleUnderline':
            if (style.underline === 'double') delete style.underline; else style.underline = 'double';
            break;
          case 'superscript':
            if (style.script === 'superscript') delete style.script; else style.script = 'superscript';
            break;
          case 'subscript':
            if (style.script === 'subscript') delete style.script; else style.script = 'subscript';
            break;
        }
      } else if (token.kind === 'field' && token.field === 'picture') {
        const image = current.find(item => item.position === position && item.consumesPictureToken)
          ?? images.find(item => item.section === section && item.position === position && item.variant === 'odd' && item.consumesPictureToken);
        if (image) zones[position].push({ image });
      } else {
        const text = token.kind === 'text' ? token.text : token.kind === 'pageNumber' ? String(page + (token.offset ?? 0))
          : token.kind === 'field' ? fields[token.field ?? ''] : undefined;
        if (text) zones[position].push({ ...style, text });
      }
    }
  }
  return zones;
}

function paginateNotes(notes: PrintNote[], width: number, height: number) {
  const pages: string[][] = [];
  const lineCount = Math.max(1, Math.floor(height / 18));
  const lineWidth = Math.max(2, Math.floor(width / 8));
  function add(line: string) {
    if (!pages.length || itemAt(pages,pages.length-1).length >= lineCount) pages.push([]);
    itemAt(pages,pages.length-1).push(line);
  }
  for (const note of notes) {
    const text = [note.ref, note.author, note.text].filter(Boolean).join('  ');
    let line = '', size = 0;
    for (const c of text.replace(/\r\n?/gu, '\n')) {
      const units = c.charCodeAt(0) < 128 ? 1 : 2;
      if (c === '\n' || size + units > lineWidth) {
        add(line);
        size = 0;
        line = '';
      }
      if (c !== '\n') { line += c; size += units }
    }
    add(line);
  }
  return pages.map(lines => lines.join('\n'));
}

export function createSheetPrintLayout(source: PrintSource) {
  const settings = source.printSettings ?? {};
  const setup = settings.pageSetup ?? {};
  const paper = sheetPaperDimensions(settings.pageSetup??{paperSize:9});
  // Reverse the authored inch-to-mm conversion before applying the CSS
  // resolution. An exact 4-inch sheet must still be 384 CSS pixels wide.
  const width = paper.width / 25.4 * 96;
  const height = paper.height / 25.4 * 96;
  const margins = settings.margins ?? { top: .75, bottom: .75, left: .7, right: .7, header: .3, footer: .3 };
  const pixels=(value:number)=>Math.max(0,value)*96;
  const padding = { left:pixels(margins.left),right:pixels(margins.right),top:pixels(margins.top),
    bottom:pixels(margins.bottom),header:pixels(margins.header),footer:pixels(margins.footer) };
  const availableWidth = Math.max(1, width - padding.left - padding.right - (settings.options?.headings ? 38 : 0));
  const availableHeight = Math.max(1, height - padding.top - padding.bottom - (settings.options?.headings ? 20 : 0));
  const repeat = repetitions(source.titles);
  const axes = sheetAxes(source.layout);
  const areas = regions(source);
  const bottom=repetitions(source.bottomTitles).rows;
  // Ignore malformed or unprintably tall repeat ranges without modifying the source name.
  const bottomBand=bottom&&bottom.first<=bottom.last&&
    axes.rows.offset(bottom.last+1)-axes.rows.offset(bottom.first)<availableHeight*10?bottom:undefined;
  const scaleTargets = source.fitToPage ? [setup.fitToWidth ?? 1, setup.fitToHeight ?? 1] : [0, 0];
  // Fit-to-page overrides the stored scale only when a target is active.
  let scale = scaleTargets.some(Boolean) ? 1 : Math.max(.1, Math.min(4, (setup.scale ?? 100) / 100));
  if (source.fitToPage) for (const area of areas) {
    scale = fitScale(scale, area.columns, axes.columns, availableWidth, itemAt(scaleTargets, 0), repeat.columns);
    scale = fitScale(scale, area.rows, axes.rows, availableHeight, itemAt(scaleTargets, 1), repeat.rows,bottomBand);
  }
  const groups = areas.map(area => {
    const rows = bands(area.rows, axes.rows, availableHeight / scale, source.fitToPage ? undefined : settings.rowBreaks, repeat.rows,bottomBand);
    const columns = bands(area.columns, axes.columns, availableWidth / scale, source.fitToPage ? undefined : settings.columnBreaks, repeat.columns);
    return { rows, columns, count: rows.length * columns.length };
  });
  const gridCount = groups.reduce((sum, group) => sum + group.count, 0);
  const notes = (setup.cellComments === 'atEnd' || setup.cellComments === 'asDisplayed')
    ? (source.notes ?? []).filter(note => {
      const address = sheetAddress(note.ref);
      return address && axes.rows.size(address.row) > 0 && axes.columns.size(address.column) > 0 &&
        areas.some(({rows,columns}) => address.row >= rows.first && address.row <= rows.last &&
          address.column >= columns.first && address.column <= columns.last);
    }) : [];
  const endPages = setup.cellComments === 'atEnd' ? paginateNotes(notes,availableWidth,availableHeight) : [];
  const count = gridCount + endPages.length;
  const firstNumber = setup.useFirstPageNumber ? setup.firstPageNumber ?? 1 : 1;
  const across = setup.pageOrder === 'overThenDown';
  function pageContaining(reference: string) {
    const address = sheetAddress(reference);
    if (!address) return undefined;
    let offset = 0;
    for (const group of groups) {
      const row = group.rows.findIndex(band => address.row >= band.first && address.row <= band.last);
      const column = group.columns.findIndex(band => address.column >= band.first && address.column <= band.last);
      if (row >= 0 && column >= 0) {
        return offset + (across ? row * group.columns.length + column : column * group.rows.length + row) + 1;
      }
      offset += group.count;
    }
    return undefined;
  }
  function pageRegions(window: PageWindow): SheetPrintPage[] {
    const result: SheetPrintPage[] = [];
    const intersecting = (partitions: Band[],first: number,last: number) => {
      let low = 0, high = partitions.length;
      while (low<high) {
        const center = (low+high)>>>1;
        if (itemAt(partitions, center).last<first) low=center+1;
        else high=center;
      }
      const matches: {band:Band;index:number}[] = [];
      for (let index=low;index<partitions.length && itemAt(partitions, index).first<=last;index++) {
        matches.push({index,band:itemAt(partitions, index)});
      }
      return matches;
    };
    let offset = 0;
    for (const group of groups) {
      const rows = intersecting(group.rows,window.top,window.bottom);
      const columns = intersecting(group.columns,window.left,window.right);
      for (const row of rows) for (const column of columns) {
        const index = across ? row.index*group.columns.length+column.index : column.index*group.rows.length+row.index;
        result.push({number:firstNumber+offset+index,top:row.band.first,bottom:row.band.last,
          left:column.band.first,right:column.band.last});
      }
      offset += group.count;
    }
    return result.sort((a,b)=>a.number-b.number);
  }
  function boundaries(window: PageWindow): SheetPageBoundary[] {
    const result: SheetPageBoundary[] = [];
    const explicitRows = new Set((settings.rowBreaks?.breaks ?? []).filter(value => value.manual).map(value => value.position));
    const explicitColumns = new Set((settings.columnBreaks?.breaks ?? []).filter(value => value.manual).map(value => value.position));
    const add = (axis: SheetPageBoundary['axis'], partitions: Band[], from: number, to: number,
      start: number, stop: number, explicit: ReadonlySet<number>) => {
      if (start > stop) return;
      let low = 1;
      let high = partitions.length;
      while (low < high) {
        const center = (low + high) >>> 1;
        if (itemAt(partitions, center).first < from) low = center + 1;
        else high = center;
      }
      for (let index = low; index < partitions.length && itemAt(partitions, index).first <= to; index++) {
        const position = itemAt(partitions, index).first - 1;
        const manual = !source.fitToPage && explicit.has(position);
        if (manual || source.autoPageBreaks !== false) result.push({ axis, position, start, stop, manual });
      }
    };
    for (const group of groups) {
      const left = Math.max(window.left, itemAt(group.columns, 0).first);
      const right = Math.min(window.right, itemAt(group.columns,group.columns.length-1).last);
      const top = Math.max(window.top, itemAt(group.rows, 0).first);
      const bottom = Math.min(window.bottom, itemAt(group.rows,group.rows.length-1).last);
      add('row', group.rows, top, bottom, left, right, explicitRows);
      add('column', group.columns, left, right, top, bottom, explicitColumns);
    }
    return result;
  }
  function page(requested: number) {
    const index = Math.max(1, Math.min(count, Math.floor(requested) || 1));
    const endNotes = endPages[index - gridCount - 1];
    let within = Math.min(index, gridCount) - 1;
    let group = itemAt(groups, 0);
    for (const candidate of groups) {
      group = candidate;
      if (within < group.count) break;
      within -= group.count;
    }
    const rowBand = itemAt(group.rows, across ? Math.floor(within / group.columns.length) : within % group.rows.length);
    const columnBand = itemAt(group.columns, across ? within % group.columns.length : Math.floor(within / group.rows.length));
    const rows = endNotes === undefined ? sizes(axes.rows, rowBand, scale, repeat.rows,bottomBand) : [];
    const columns = endNotes === undefined ? sizes(axes.columns, columnBand, scale, repeat.columns) : [];
    const displayNotes = setup.cellComments === 'asDisplayed' ? notes.flatMap(note => {
      if (!note.visible) return [];
      const point=sheetAddress(note.ref);
      if (!point) return [];
      const {row,column} = point;
      if (row < rowBand.first || row > rowBand.last || column < columnBand.first || column > columnBand.last) return [];
      const x = columns.reduce((total,col) => total + (col.index < column ? col.size : 0),0);
      const y = rows.reduce((total,item) => total + (item.index < row ? item.size : 0),0);
      const position = (point: NotePoint) => ({
        x:x + scale * (axes.columns.offset(point.column+1) - axes.columns.offset(column)
          + axes.columns.size(point.column+1) * point.columnOffset / 1024),
        y:y + scale * (axes.rows.offset(point.row+1) - axes.rows.offset(row)
          + axes.rows.size(point.row+1) * point.rowOffset / 256),
      });
      const from = note.anchor ? position(note.anchor.from) : {x:x+scale*(axes.columns.size(column)+8),y};
      const to = note.anchor ? position(note.anchor.to) : {x:from.x+188*scale,y:from.y+84*scale};
      const w = Math.min(availableWidth,Math.max(84*scale,to.x-from.x));
      const h = Math.min(availableHeight,Math.max(36*scale,to.y-from.y));
      return [{ref:note.ref,text:note.text,author:note.author,width:w,height:h,
        x:Math.max(0,Math.min(availableWidth-w,from.x)),y:Math.max(0,Math.min(availableHeight-h,from.y))}];
    }) : [];
    const headers = settings.headerFooter;
    const variant = index === 1 && headers?.differentFirst ? 'first' : index % 2 === 0 && headers?.differentOddEven ? 'even' : 'odd';
    const number = firstNumber + index - 1;
    const header = headers?.[`${variant}Header`];
    const footer = headers?.[`${variant}Footer`];
    return { index, number, width, height, scale, padding, rows, columns,
      ...(paper.paperSizeDiagnostic && {paperSizeDiagnostic: paper.paperSizeDiagnostic}),
      ...(endNotes !== undefined && {endNotes}), ...(displayNotes.length && {displayNotes}), rightToLeft: source.rightToLeft === true,
      gridStart: { row: rowBand.first, column: columnBand.first },
      gridEnd: { row: rowBand.last, column: columnBand.last },
      gridLines: settings.options?.gridLines ?? false,
      headings: settings.options?.headings ?? false, monochrome: setup.blackAndWhite ?? false,
      horizontalCentered: settings.options?.horizontalCentered ?? false, verticalCentered: settings.options?.verticalCentered ?? false,
      header: pageHeader(header?.raw ?? '', number, count, source.name),
      footer: pageHeader(footer?.raw ?? '', number, count, source.name),
      headerSections: headerSections(header, number, count, source.name, settings.paperImages ?? [], 'header', variant),
      footerSections: headerSections(footer, number, count, source.name, settings.paperImages ?? [], 'footer', variant),
      columnSet: new Set(columns.map(item => item.index)),
    };
  }
  return { count, page, pageContaining, pageRegions, boundaries };
}

export function createSheetSelectionImage(source: PrintSource, range: string, gridLines: boolean) {
  const region = itemAt(regions({ ...source, area: range }), 0);
  const axes = sheetAxes(source.layout);
  const rows = sizes(axes.rows, region.rows, 1);
  const columns = sizes(axes.columns, region.columns, 1);
  if (!rows.length || !columns.length) throw new Error('The selection has no visible cells.');
  const width = columns.reduce((total, item) => total + item.size, 0);
  const height = rows.reduce((total, item) => total + item.size, 0);
  const page = () => ({ index: 1, number: 1, width, height, scale: 1,
    gridStart: { row: region.rows.first, column: region.columns.first },
    gridEnd: { row: region.rows.last, column: region.columns.last },
    padding: { left: 0, right: 0, top: 0, bottom: 0, header: 0, footer: 0 },
    rows, columns, rightToLeft: source.rightToLeft === true, gridLines,
    headings: false, monochrome: false, horizontalCentered: false, verticalCentered: false,
    header: '', footer: '',
    headerSections: headerSections(undefined, 1, 1, source.name, [], 'header', 'odd'),
    footerSections: headerSections(undefined, 1, 1, source.name, [], 'footer', 'odd'),
    columnSet: new Set(columns.map(item => item.index)),
  });
  const bounds = {number:1,top:region.rows.first,bottom:region.rows.last,left:region.columns.first,right:region.columns.last};
  const pageRegions = (window: PageWindow) => window.top<=bounds.bottom && window.bottom>=bounds.top &&
    window.left<=bounds.right && window.right>=bounds.left ? [bounds] : [];
  return {count:1,page,pageContaining:()=>undefined,pageRegions,boundaries:()=>[]};
}
