import { button, element } from './dom.js';
import { numeric, object, records, stringValue, type Fields, type OfficeOption, type OfficeTools } from './office-ribbon.js';
import { slideTableAppearance } from './slide-table-appearance.js';
import { alignments } from './office-workbench.js';

export function tableAlignments(tools: OfficeTools, cells: Fields[], horizontal: (value: string) => Fields | undefined,
  vertical: (value: string) => Fields | undefined) {
  const paragraphs = cells.flatMap(cell => records(object(cell.textBody).paragraphs));
  const rows = alignments.slice(0, 3).map(([value, label, glyph]) =>
    tools.command(label, glyph, horizontal(value), { compact: true,
      pressed: paragraphs.length > 0 && paragraphs.every(item => (item.alignment ?? 'left') === value) }));
  const options = [
    ['top', ['顶端对齐', 'Align top'], 'align-vertical-justify-start'],
    ['middle', ['垂直居中', 'Align middle'], 'align-vertical-justify-center'],
    ['bottom', ['底端对齐', 'Align bottom'], 'align-vertical-justify-end'],
  ] as const;
  return tools.group(['对齐方式', 'Alignment'], tools.rows(rows, options.map(([value, label, glyph]) =>
    tools.command(label, glyph, vertical(value), { compact: true,
      pressed: cells.length > 0 && cells.every(cell => (cell.verticalAlignment ?? 'middle') === value) }))));
}

export function tableSelectionTools(tools: OfficeTools, shape: Fields, pivot: string | undefined,
  select: (first: string, last: string) => void) {
  const cells = records(shape.rows).flatMap(row => records(row.cells)).filter(item => !item.horizontalMerge && !item.verticalMerge);
  const active = cells.find(item => item.id === pivot);
  const choose = (matches: Fields[]) => {
    if (matches.length) select(stringValue(matches[0]!.id), stringValue(matches.at(-1)!.id));
  };
  const contains = (cell: Fields, key: 'row' | 'column') => numeric(active?.[key]) >= numeric(cell[key])
    && numeric(active?.[key]) < numeric(cell[key]) + Math.max(1, numeric(cell[key + 'Span']));
  return tools.menu(['选择', 'Select'], 'mouse-pointer-2', [
    { label: tools.label(['选择行', 'Select row']), disabled: !active, run: () => choose(cells.filter(item => contains(item, 'row'))) },
    { label: tools.label(['选择列', 'Select column']), disabled: !active, run: () => choose(cells.filter(item => contains(item, 'column'))) },
    { label: tools.label(['选择整表', 'Select table']), run: () => choose(cells) },
  ]);
}

export function tableStyleGallery(tools: OfficeTools, presentation: Fields, slide: Fields, table: Fields,
  options: readonly OfficeOption[], selected: string, choose: (id: string) => void) {
  const strip = element('div', 'office-slide-themes');
  const visible = options.slice(0, 5);
  const current = options.find(([id]) => id === selected);
  if (current && !visible.includes(current)) visible[visible.length - 1] = current;
  for (const [id, name] of visible) {
    const candidate = { ...table, styleId: id || table.styleId, inlineTableStyle: id ? undefined : table.inlineTableStyle,
      bounds: { width: 4000000, height: 2200000 }, tableFill: undefined,
      rows: Array.from({ length: 5 }, () => ({ height: 440000, cells: Array.from({ length: 4 }, () => ({})) })),
      columns: Array.from({ length: 4 }, () => ({ width: 1000000 })) };
    const appearance = slideTableAppearance(presentation, slide, candidate, {}, () => '1px', async () => '');
    const nameText = tools.label(name);
    const card = button(nameText, () => { if (id && id !== selected) choose(id) }, undefined, 'office-mini-table');
    card.dataset.tableStyle = id;
    card.title = nameText;
    card.setAttribute('aria-pressed', String(selected === id));
    card.replaceChildren();
    appearance.paintFrame(card);
    for (let row = 0; row < 5; row++) for (let col = 0; col < 4; col++) {
      const cell = element('span');
      appearance.paintCell(cell, row, col);
      card.append(cell);
    }
    card.append(appearance.borders);
    strip.append(card);
  }
  return strip;
}
