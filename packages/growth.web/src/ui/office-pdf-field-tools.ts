import type { Caption, Fields, OfficeField, OfficeOption } from './office-ribbon.js';
import { numeric, object, records, stringValue } from './office-ribbon.js';
import type { OfficeView } from './office-workbench.js';

const fieldTypes: readonly [type: string, label: Caption, icon: string][] = [
  ['text', ['文本域', 'Text field'], 'type'], ['choice', ['下拉选择域', 'Dropdown'], 'list'],
  ['checkbox', ['复选框', 'Checkbox'], 'square-check'], ['radio', ['单选按钮组', 'Radio group'], 'circle-dot'],
  ['signature', ['签名域', 'Signature field'], 'signature'], ['button', ['按钮', 'Pushbutton'], 'square'],
];

export function pdfFieldTools(view: OfficeView, fields: Fields[], pageNumber: number, point: { x: number; y: number },
  fieldOptions: (field: Fields) => OfficeOption[]) {
  const { tools } = view;
  const dispatch = (kind: string, values: Fields) => tools.dispatch({ kind, pageNumber, ...values });
  const text = (id: string, label: Caption, value = ''): OfficeField => ({ id, label, value });
  const size = (id: string, label: Caption, value: number): OfficeField => ({ id, label, type: 'number', value: String(value) });
  const controls = (spec: OfficeField[]) => spec.map(item => ({ ...item, label: tools.label(item.label), step: item.type === 'number' ? 'any' : undefined,
    options: item.options?.map(([value, label]) => ({ value, label: tools.label(label) })) }));
  const addField = tools.action(['添加表单字段', 'Add form field'], 'plus', anchor => tools.app.popups.menu(anchor,
    fieldTypes.map(([type, label, icon]) => ({ label: tools.label(label), icon,
      run: () => {
        const input = [text('name', ['字段名', 'Field name']), text('description', ['字段说明', 'Field description']),
          size('width', ['宽度（pt）', 'Width (pt)'], type === 'checkbox' ? 24 : 148),
          size('height', ['高度（pt）', 'Height (pt)'], type === 'signature' ? 48 : 26)];
        if (type === 'choice' || type === 'radio') input.push({ id: 'options', label: ['选项（每行一个）', 'Options (one per line)'],
          type: 'textarea', value: type === 'radio' ? 'Option 1\nOption 2' : '' });
        if (type === 'button') input.push(text('caption', ['按钮文字', 'Button caption'], 'Button'));
        tools.app.form(anchor, controls(input), values => dispatch('pdf.addFormField', { ...point, fieldType: type,
          name: values.name, description: values.description, width: Number(values.width), height: Number(values.height),
          ...(values.caption === undefined ? {} : { caption: values.caption }),
          ...(values.options === undefined ? {} : { options: values.options.split(/\r?\n/u).map(value => value.trim()).filter(Boolean) }),
        }));
      },
    }))));
  addField.setAttribute('aria-haspopup', 'menu');

  const targets = fields.filter(field => typeof field.ref === 'string' && typeof field.name === 'string');
  type Entry = { label: string; field: Fields; widget?: Fields };
  const entries = (items: Fields[]): Entry[] => items.map(field => ({ label: stringValue(field.name), field }));
  const edit = (label: Caption, icon: string, items: Entry[], specs: (entry: Entry) => OfficeField[],
    command: (entry: Entry, values: Record<string, string>) => Fields) => {
    const button = tools.action(label, icon, anchor => tools.app.popups.menu(anchor, items.map(entry => ({ label: entry.label,
      run: () => tools.app.form(anchor, controls(specs(entry)), values => dispatch('pdf.updateFormField', {
        fieldId: entry.field.id, ...command(entry, values),
      })),
    }))), { disabled: items.length === 0 });
    button.setAttribute('aria-haspopup', 'menu');
    return button;
  };
  const rename = edit(['重命名字段', 'Rename field'], 'pencil', entries(targets), ({ field }) => [
    text('name', ['字段名', 'Field name'], stringValue(field.partialName)),
  ], (_, values) => ({ partialName: values.name }));
  const description = edit(['编辑字段说明', 'Edit field description'], 'message-square', entries(targets), ({ field }) => [
    text('description', ['字段说明', 'Field description'], stringValue(field.alternateName)),
  ], (_, values) => ({ alternateName: values.description }));
  const multi = (field: Fields) => field.type === 'Ch' && Boolean(numeric(field.flags) & (1 << 21));
  const defaultable = targets.filter(field => field.terminal !== false && ['Tx', 'Ch', 'Btn'].includes(stringValue(field.type))
    && !(field.type === 'Btn' && (numeric(field.flags) & (1 << 16))));
  const defaultValue = edit(['编辑字段默认值', 'Edit field default'], 'rotate-ccw', entries(defaultable), ({ field }) => {
    const options = fieldOptions(field);
    if (field.type === 'Btn' && !options.some(([value]) => value === 'Off')) options.unshift(['Off', ['关闭', 'Off']]);
    const value = Array.isArray(field.defaultValue) ? field.defaultValue.join('\n') : stringValue(field.defaultValue);
    const selectValue = options.length && !multi(field) && !(field.type === 'Ch' && (numeric(field.flags) & (1 << 18)));
    return [{ id: 'mode', label: ['默认值操作', 'Default value action'], value: 'set', options: [
      ['set', ['设置默认值', 'Set default']], ['clear', ['移除本字段的默认值', 'Remove this default']],
    ] }, { id: 'value', label: multi(field) ? ['默认值（每行一个）', 'Default values (one per line)'] : ['默认值', 'Default value'],
      value: selectValue && !options.some(([key]) => key === value) ? options[0]![0] : value,
      type: multi(field) ? 'textarea' : 'text', options: selectValue ? options : undefined }];
  }, ({ field }, values) => ({ defaultValue: values.mode === 'clear' ? null
    : multi(field) ? (values.value ?? '').split(/\r?\n/u).filter(value => value.length) : values.value }));
  const widgets = targets.flatMap<Entry>(field => records(field.widgets).filter(widget => widget.pageNumber === pageNumber && typeof widget.ref === 'string' && Array.isArray(widget.rect))
    .map((widget, index, matches) => {
      const choice = records(object(widget.appearance).normal).map(state => stringValue(state.state)).find(state => state && state !== 'Off');
      return { label: stringValue(field.name) + (matches.length > 1 ? ' · ' + (choice || index + 1) : ''), field, widget };
    }));
  const resize = edit(['调整字段尺寸', 'Resize field'], 'move', widgets, ({ widget }) => {
    const [left, bottom, right, top] = widget!.rect as number[];
    return [size('width', ['宽度（pt）', 'Width (pt)'], right! - left!), size('height', ['高度（pt）', 'Height (pt)'], top! - bottom!)];
  }, ({ widget }, values) => ({ widgetId: widget!.id, width: Number(values.width), height: Number(values.height) }));
  const pushbuttons = widgets.filter(({ field }) => field.type === 'Btn' && Boolean(numeric(field.flags) & (1 << 16)));
  const configure = tools.action(['配置表单动作', 'Configure form action'], 'mouse-pointer-2', anchor => tools.app.popups.menu(anchor,
    pushbuttons.map(({ label, field, widget }) => ({ label, run: () => {
      const current = object(widget!.action);
      const references = Array.isArray(current.fieldRefs) ? current.fieldRefs : [];
      const fieldNames = [...(Array.isArray(current.fieldNames) ? current.fieldNames : []),
        ...fields.filter(field => references.includes(field.ref)).map(field => stringValue(field.name))];
      const actions: OfficeOption[] = [['none', ['不触发动作', 'No action']], ['all', ['重置所有字段', 'Reset all fields']],
        ['include', ['只重置指定字段', 'Reset selected fields']], ['exclude', ['重置其他字段', 'Reset other fields']]];
      tools.app.form(anchor, controls([
        { id: 'action', label: ['表单动作', 'Form action'], options: actions,
          value: current.type !== 'ResetForm' ? 'none' : !current.fieldsSpecified ? 'all' : current.exclude ? 'exclude' : 'include' },
        { id: 'fields', label: ['限定字段名（每行一个）', 'Qualified field names (one per line)'], type: 'textarea', value: fieldNames.join('\n') },
      ]), values => {
        const selected = values.action === 'include' || values.action === 'exclude';
        const names = (values.fields ?? '').split(/\r?\n/u).map(value => value.trim()).filter(Boolean);
        if (selected && !names.length) throw new Error(tools.label(['请输入至少一个字段名', 'Enter at least one field name']));
        return dispatch('pdf.setFormAction', { fieldId: field.id, widgetId: widget!.id,
          action: values.action === 'none' ? 'none' : 'reset', ...(selected ? { fieldNames: names, exclude: values.action === 'exclude' } : {}) });
      });
    } }))), { disabled: !pushbuttons.length });
  return { addField, rename, description, defaultValue, resize, configure };
}
