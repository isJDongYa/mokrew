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
import type { WordCommand, WordTableBorderEdit } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { wordSplitButton } from './word-split-button.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, object, records, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';

const edges = [
  ['top', ['上边框', 'Top border']], ['right', ['右边框', 'Right border']],
  ['bottom', ['下边框', 'Bottom border']], ['left', ['左边框', 'Left border']],
  ['insideHorizontal', ['内部横线', 'Inside horizontal borders']],
  ['insideVertical', ['内部竖线', 'Inside vertical borders']],
] as const;
type Edge = typeof edges[number][0];
const presets = [
  ['outside',['外侧边框','Outside borders']], ['inside',['内部边框','Inside borders']],
  ...edges, ['all',['所有边框','All borders']], ['none',['无边框','No borders']],
] as const;
type Preset = typeof presets[number][0];
export function isWordTableBorderPreset(value:string):value is Preset {
  return presets.some(([id])=>id===value);
}
export type WordTablePen = { border?: Border; preset?: Preset; start: () => void };
type Border = { style: string; size: number; color: string };
export type WordPreviewTableBorder = (tableId: string, edge?: Edge, border?: Border) => void;

// A shared edge has two owners in OOXML. Write both in one edit, skipping lines inside a merged cell.
export function wordTableBorderCommands(table: Fields, cells: Fields[], preset: Preset, ink: Border): WordCommand<'word.patchTableCellBorders'>[] {
  const selected = new Set(cells.map(cell=>cell.id));
  if (!selected.size) return [];
  const border = preset==='none' ? {style:'nil'} : ink;
  type Sides = Partial<Record<'left'|'right'|'top'|'bottom', WordTableBorderEdit>>;
  const patches = new Map<string,Sides>();
  const patch = (cell:Fields, edge:keyof Sides) => {
    const properties = patches.get(stringValue(cell.id)) ?? {};
    properties[edge] = border;
    patches.set(stringValue(cell.id),properties);
  };
  const rows = records(table.rows);
  const starts = (cell:Fields) => numeric(cell.gridColumnIndex);
  const ends = (cell:Fields) => starts(cell) + Math.max(1,numeric(cell.colSpan));
  const boundaries = new Set(rows.flatMap(row=>records(row.cells).flatMap(cell=>[starts(cell),ends(cell)])));
  const index = new Map([...boundaries].sort((a,b)=>a-b).map((point,i)=>[point,i]));
  const grid:Fields[][] = [];
  for (const [i,row] of rows.entries()) {
    const slots:Fields[] = [];
    for (const cell of records(row.cells)) {
      const from = index.get(starts(cell)), to = index.get(ends(cell));
      if (from===undefined || to===undefined) continue;
      const owner = cell.verticalMerge==='continue' ? grid[i-1]?.[from] ?? cell : cell;
      for (let col=from; col<to; col++) slots[col] = owner;
    }
    grid.push(slots);
  }
  const directions = [
    [-1,0,'top','bottom'], [1,0,'bottom','top'], [0,-1,'left','right'], [0,1,'right','left'],
  ] as const;
  grid.forEach((slots,i)=>slots.forEach((cell,j)=>{
    if (!selected.has(cell.id)) return;
    for (const [dy,dx,side,opposite] of directions) {
      const next = grid[i+dy]?.[j+dx];
      if (next===cell) continue;
      const inside = !!next && selected.has(next.id);
      if (preset!=='all' && preset!=='none' && (inside
        ? preset!=='inside' && preset!==(dy?'insideHorizontal':'insideVertical')
        : preset!=='outside' && preset!==side)) continue;
      patch(cell,side);
      if (next) patch(next,opposite);
    }
  }));
  return [...patches].map(([cellId,borders])=>({kind:'word.patchTableCellBorders' as const,tableId:stringValue(table.id),cellId,borders}));
}

export function wordTableBorderSplit(tools: WordTools, table: Fields, cells: Fields[], pen?: WordTablePen) {
  const current = pen?.preset ?? 'outside';
  const enabled = (id:Preset) => !!pen && cells.length>0 && (!id.startsWith('inside') ||
    (id==='insideVertical' ? new Set(cells.map(c=>c.gridColumnIndex)).size>1 :
      id==='insideHorizontal' ? new Set(cells.map(c=>c.gridColumnIndex)).size<cells.length : cells.length>1));
  function apply(id:Preset) {
    if (!pen || !enabled(id)) return;
    const commands = wordTableBorderCommands(table,cells,id,pen.border??{style:'single',size:.5,color:'#000000'});
    if (!commands.length) return;
    pen.preset = id;
    tools.app.act(()=>tools.dispatch(commands.length===1 ? itemAt(commands, 0) : {kind:'document.batch',commands}));
  }
  const main = tools.action(['边框','Borders'],'grid-2x2',()=>apply(current),{compact:true,disabled:!enabled(current)});
  const preset=presets.find(([id])=>id===current);
  if(preset){
    main.dataset.hint = tools.label(preset[1]);
    main.setAttribute('aria-description',main.dataset.hint);
  }
  const menu = tools.menu(['边框选项','Border options'],'square',pen && cells.length ? presets.map(([id,label])=>({
    label:tools.label(label),checked:id===current,disabled:!enabled(id),run:()=>apply(id),
  })) : [],true);
  return wordSplitButton(main, menu);
}

export function openWordTableBorderPanel(tools: WordTools, anchor: HTMLElement, table: Fields, preview: WordPreviewTableBorder, pen:WordTablePen): void {
  const id = stringValue(table.id);
  const borders = object(table.borders);
  const sample = pen.border ?? edges.map(([edge]) => object(borders[edge])).find(border => border.style && border.style !== 'nil') ?? {};
  const panel = element('div', 'menu word-table-border-panel');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', tools.label(['表格边框面板', 'Table borders panel']));
  const diagram = element('div', 'word-table-border-diagram');
  const kind = element('select');
  const styles: readonly [string, Caption][] = [
    ['single', ['单线', 'Single']], ['double', ['双线', 'Double']], ['thick', ['粗线', 'Thick']],
    ['dotted', ['点线', 'Dotted']], ['dashed', ['虚线', 'Dashed']],
  ];
  for (const [value, label] of styles) kind.append(new Option(tools.label(label), value));
  kind.value = styles.some(([value]) => value === sample.style) ? stringValue(sample.style) : 'single';
  const size = input(tools.label(['线宽（pt）', 'Line width (pt)']), String(numeric(sample.size) || .75), 'number');
  size.min = '.25'; size.max = '12'; size.step = '.125';
  const color = input(tools.label(['边框颜色', 'Border color']), solidColor(sample.color) || '#405a73', 'color');
  const labels = { kind: tools.label(['线型', 'Line style']), size: tools.label(['线宽（pt）', 'Line width (pt)']),
    color: tools.label(['边框颜色', 'Border color']) };
  kind.setAttribute('aria-label', labels.kind);
  panel.append(field(labels.kind, kind), field(labels.size, size), field(labels.color, color), diagram);
  const draw = button(tools.label(['使用此线型绘制边框','Draw with this pen']),()=>{
    if (!size.reportValidity() || !Number.isFinite(size.valueAsNumber)) return;
    pen.border={style:kind.value,size:size.valueAsNumber,color:color.value};
    tools.app.popups.close();
    pen.start();
  },'pencil-line','word-table-pen-start');
  const swatch = element('div');
  swatch.setAttribute('aria-hidden','true');
  swatch.style.margin = '4px 0';
  const lineSample = () => {
    if (!size.validity.valid || !Number.isFinite(size.valueAsNumber)) { swatch.style.borderTop=''; return }
    const style = ['double','dotted','dashed'].includes(kind.value) ? kind.value : 'solid';
    const width = Math.max(kind.value==='double'?3:1,size.valueAsNumber*(kind.value==='thick'?8/3:4/3));
    swatch.style.borderTop = width+'px '+style+' '+color.value;
  };
  lineSample();
  panel.append(swatch,draw);
  let customizing = false;
  function active(edge: Edge): boolean {
    const style = object(borders[edge]).style;
    return Boolean(style && style !== 'nil' && style !== 'none');
  }
  function read(edge: Edge): Border {
    return { style: active(edge) && !customizing ? 'nil' : kind.value, size: size.valueAsNumber, color: color.value };
  }
  let hovered: Edge | undefined;
  function paint() {
    if (!hovered || !size.validity.valid || !Number.isFinite(size.valueAsNumber)) preview(id);
    else preview(id, hovered, read(hovered));
  }
  const update = () => { customizing = true; lineSample(); paint() };
  for (const control of [kind, size, color]) {
    control.addEventListener('input', update);
    control.addEventListener('change', update);
  }
  for (const [edge, caption] of edges) {
    const control = button(tools.label(caption), () => {
      if (!size.reportValidity() || !Number.isFinite(size.valueAsNumber)) return;
      const border = read(edge);
      if (customizing && border.style!=='nil') pen.border=border;
      tools.app.popups.close();
      tools.app.act(() => tools.dispatch({ kind: 'word.setTableBorderEdge', tableId: id, edge, border }));
    }, undefined, 'word-table-border-side');
    control.textContent = '';
    control.dataset.wordTableBorderSide = edge;
    control.setAttribute('aria-pressed', String(active(edge)));
    const show = () => { hovered = edge; paint() };
    const clear = () => { if (hovered === edge) { hovered = undefined; paint() } };
    control.addEventListener('pointerenter', show);
    control.addEventListener('pointerleave', clear);
    control.addEventListener('focus', show);
    control.addEventListener('blur', clear);
    diagram.append(control);
  }
  tools.app.popups.open(anchor.getBoundingClientRect(), panel, true, false, 'bottom', () => preview(id));
}

export function wordTableBorderPreview(root: HTMLElement): WordPreviewTableBorder {
  const overlay = element('div', 'word-table-border-format-preview');
  overlay.setAttribute('aria-hidden', 'true');
  overlay.contentEditable = 'false';
  return (id, edge, border) => {
    overlay.replaceChildren();
    overlay.remove();
    if (!edge || !border) return;
    const view = root.getBoundingClientRect();
    const insets = [view.top, innerWidth - view.right, innerHeight - view.bottom, view.left];
    overlay.style.clipPath = 'inset(' + insets.map(value => Math.max(0, value) + 'px').join(' ') + ')';
    const horizontal = edge === 'top' || edge === 'bottom' || edge === 'insideHorizontal';
    for (const table of root.querySelectorAll<HTMLTableElement>('table[data-word-table="' + CSS.escape(id) + '"]')) {
      const bounds = table.getBoundingClientRect();
      if (bounds.bottom <= view.top || bounds.top >= view.bottom) continue;
      const grid = [...table.querySelectorAll<HTMLElement>(':scope > colgroup > col')];
      const locations = edge === 'insideHorizontal' ? [...table.rows].slice(0, -1).map(row => row.getBoundingClientRect().bottom)
        : edge === 'insideVertical' ? grid.slice(0, -1).map(col => col.getBoundingClientRect().right)
        : [bounds[edge]];
      const style = border.style === 'nil' ? 'dashed' : ['single', 'thick'].includes(border.style) ? 'solid' : border.style;
      const color = border.style === 'nil' ? 'var(--word-error-ink)' : border.color;
      for (const position of locations) {
        const line = element('span');
        if (horizontal) {
          Object.assign(line.style, { top: position + 'px', left: bounds.left + 'px', width: bounds.width + 'px',
            borderTop: border.size * 4 / 3 + 'px ' + style + ' ' + color });
        } else {
          Object.assign(line.style, { left: position + 'px', top: bounds.top + 'px', height: bounds.height + 'px',
            borderLeft: border.size * 4 / 3 + 'px ' + style + ' ' + color });
        }
        overlay.append(line);
      }
    }
    overlay.dataset.wordTableBorderPreview = edge;
    if (overlay.childElementCount) root.append(overlay);
  };
}
