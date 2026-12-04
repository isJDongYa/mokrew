import { object, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeField, OfficeOption, OfficeTools } from './office-ribbon.js';
import { alignments } from './office-workbench.js';

const styleTypes: readonly OfficeOption[] = [
  ['paragraph', ['段落', 'Paragraph']], ['character', ['字符', 'Character']],
  ['table', ['表格', 'Table']], ['numbering', ['编号', 'Numbering']],
];
const inheritance: OfficeOption = ['', ['继承', 'Inherit']];
const toggleOptions: readonly OfficeOption[] = [inheritance, ['on', ['开启', 'On']], ['off', ['关闭', 'Off']]];
const noParent: OfficeOption = ['', ['无父样式', 'No parent style']];
const styleOption = (style: Fields): OfficeOption => {
  const name = stringValue(style.name ?? style.id);
  return [stringValue(style.id), [name, name]];
};
const toggleValue = (value: unknown) => value === true ? 'on' : value === false ? 'off' : '';

export function wordStyleControls(tools: OfficeTools, word: Fields, currentStyleId: string): HTMLElement[] {
  const definitions = records(object(word.styleSheet).styles);
  const sorted = [...definitions].sort((a, b) => Number(Boolean(b.customStyle)) - Number(Boolean(a.customStyle))
    || stringValue(a.name).localeCompare(stringValue(b.name)));
  const named = sorted.map(styleOption);
  const displayName = (style: Fields) => {
    const type = styleTypes.find(([id]) => id === style.type)?.[1];
    return stringValue(style.name ?? style.id) + (type ? ' · ' + tools.label(type) : '');
  };
  const create = tools.form(['新建样式', 'New style'], 'plus', [
    { id: 'name', label: ['样式名称', 'Style name'] },
    { id: 'type', label: ['样式类型', 'Style type'], value: 'paragraph', options: styleTypes },
  ], fields => ({ kind: 'word.createStyle', name: fields.name, styleType: fields.type, ...(fields.type === 'paragraph' ? { quickFormat: true } : {}) }));

  const edit = tools.action(['修改样式', 'Modify style'], 'pencil', anchor => {
    tools.app.popups.menu(anchor, sorted.map(style => ({ label: displayName(style), run: () => {
      const fields = editFields(style, definitions);
      tools.app.form(anchor, fields.map(field => ({ ...field, label: tools.label(field.label),
        step: field.type === 'number' ? 'any' : undefined,
        options: field.options?.map(([value, label]) => ({ value, label: tools.label(label) })),
      })), values => tools.dispatch(styleUpdate(style, fields, values)));
    } })));
  }, { disabled: !sorted.length });

  const deletable = sorted.filter(style => style.default !== true);
  const remove = tools.form(['删除未使用样式', 'Delete unused style'], 'trash-2', [
    { id: 'id', label: ['要删除的样式', 'Style to delete'], value: '', options: [['', ['选择样式', 'Choose a style']], ...deletable.map(styleOption)] },
  ], deletable.length ? fields => {
    if (!deletable.some(style => style.id === fields.id)) throw new Error(tools.label(['请选择未使用的样式', 'Choose an unused style']));
    return { kind: 'word.deleteStyle', styleId: fields.id };
  } : undefined);
  const cycles = Array.isArray(object(word.styleSheet).inheritanceCycles) ? object(word.styleSheet).inheritanceCycles as unknown[][] : [];
  const diagnosis = tools.menu(['样式继承问题', 'Style inheritance issues'], 'triangle-alert', cycles.map(cycle => ({
    label: [...cycle, cycle[0]].map(id => named.find(([value]) => value === id)?.[1][0] ?? String(id)).join(' → '),
    disabled: true, run: () => {},
  })));
  const current = definitions.find(style => style.id === currentStyleId);
  if (current?.inheritanceCycle) edit.dataset.hint = tools.label(['所选样式存在继承环', 'The selected style has an inheritance cycle']);
  return [create, edit, remove, ...(cycles.length ? [diagnosis] : [])];
}

function editFields(style: Fields, definitions: Fields[]): OfficeField[] {
  const r = object(style.runFormat);
  const p = object(style.paragraphFormat);
  const type = stringValue(style.type);
  const id = stringValue(style.id);
  const named = (choose: (item: Fields) => boolean): OfficeOption[] => definitions.filter(choose).map(styleOption);
  const relation = (id: string, label: Caption, value: unknown, options: OfficeOption[]): OfficeField => ({
    id, label, value: options.some(([valueOption]) => valueOption === value) ? stringValue(value) : '', options,
  });
  return [
    { id: 'name', label: ['样式名称', 'Style name'], value: stringValue(style.name) },
    ...(type === 'numbering' ? [] : [relation('basedOn', ['父样式', 'Parent style'], style.basedOn,
      [noParent, ...named(item => item.id !== id && item.type === type)])]),
    ...(type === 'paragraph' ? [relation('next', ['后续段落样式', 'Following paragraph style'], style.next,
      [['', ['无', 'None']], ...named(item => item.type === 'paragraph')])] : []),
    ...(['paragraph', 'character'].includes(type) ? [relation('link', ['链接样式', 'Linked style'], style.link,
      [['', ['无链接', 'Unlinked']], ...named(item => item.type === (type === 'paragraph' ? 'character' : 'paragraph') && (!item.link || item.link === id))])] : []),
    ...(type === 'character' ? [] : [
      relation('alignment', ['样式段落对齐', 'Paragraph alignment'], p.alignment,
        [inheritance, ...alignments.map(([id, label]): OfficeOption => [id, label]), ['start', ['起始', 'Start']], ['end', ['末尾', 'End']]]),
      { id: 'spaceBefore', label: ['样式段前距（pt）', 'Space before (pt)'] as Caption, type: 'number', value: stringValue(p.spaceBefore) },
      { id: 'spaceAfter', label: ['样式段后距（pt）', 'Space after (pt)'] as Caption, type: 'number', value: stringValue(p.spaceAfter) },
    ]),
    { id: 'fontFamily', label: ['样式字体', 'Style font'], value: stringValue(r.fontFamily) },
    { id: 'fontSize', label: ['样式字号（pt）', 'Style font size (pt)'], type: 'number', value: stringValue(r.fontSize) },
    { id: 'color', label: ['样式字体颜色（#RRGGBB）', 'Style font color (#RRGGBB)'], value: stringValue(r.color) },
    { id: 'bold', label: ['样式粗体', 'Style bold'], value: toggleValue(r.bold), options: toggleOptions },
    { id: 'italic', label: ['样式斜体', 'Style italic'], value: toggleValue(r.italic), options: toggleOptions },
    { id: 'quickFormat', label: ['快速样式', 'Quick style'], value: toggleValue(style.quickFormat), options: toggleOptions },
  ];
}

function styleUpdate(style: Fields, fields: readonly OfficeField[], values: Record<string, string>): Fields {
  const command: Fields = { kind: 'word.updateStyle', styleId: style.id };
  const runFormat: Fields = {};
  const paragraphFormat: Fields = {};
  for (const { id, value, type } of fields) {
    const next = values[id]?.trim() ?? '';
    if (next === (value ?? '')) continue;
    const patch = !next ? null : type === 'number' ? Number(next) : ['bold', 'italic', 'quickFormat'].includes(id) ? next === 'on' : next;
    if (['alignment', 'spaceBefore', 'spaceAfter'].includes(id)) paragraphFormat[id] = patch;
    else if (['fontFamily', 'fontSize', 'color', 'bold', 'italic'].includes(id)) runFormat[id] = patch;
    else command[id] = id === 'name' ? next : patch;
  }
  if (Object.keys(runFormat).length) command.runFormat = runFormat;
  if (Object.keys(paragraphFormat).length) command.paragraphFormat = paragraphFormat;
  return command;
}
