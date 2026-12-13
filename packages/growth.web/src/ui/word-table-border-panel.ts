import { button, element, field, input } from './dom.js';
import { numeric, object, solidColor, stringValue, type Caption, type Fields, type OfficeTools } from './office-ribbon.js';

const edges = [
  ['top', ['上边框', 'Top border']], ['right', ['右边框', 'Right border']],
  ['bottom', ['下边框', 'Bottom border']], ['left', ['左边框', 'Left border']],
  ['insideHorizontal', ['内部横线', 'Inside horizontal borders']],
  ['insideVertical', ['内部竖线', 'Inside vertical borders']],
] as const;
type Edge = typeof edges[number][0];
export type WordTablePen = { border?: Border; start: () => void };
type Border = { style: string; size: number; color: string };
export type WordPreviewTableBorder = (tableId: string, edge?: Edge, border?: Border) => void;

export function openWordTableBorderPanel(tools: OfficeTools, anchor: HTMLElement, table: Fields, preview: WordPreviewTableBorder, pen:WordTablePen): void {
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
  panel.append(draw);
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
  const update = () => { customizing = true; paint() };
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
