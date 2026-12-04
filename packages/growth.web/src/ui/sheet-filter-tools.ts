import { sheetColumn } from '@mokrew/document/sheet-layout';
import { button, element, icon } from './dom.js';
import type { Workbench } from './web.js';
import type { Fields } from './office-ribbon.js';

type FilterCriteria = {
  kind: string; values?: string[]; blank?: boolean; conditions?: { operator: string; value?: string }[];
  dateGroups?: ({ year: number; grouping: string } & Partial<Record<'month' | 'day' | 'hour' | 'minute' | 'second',number>>)[];
  type?: string; value?: number; maximumValue?: number; valueIso?: string; maximumValueIso?: string; top?: boolean; percent?: boolean; filterValue?: number;
  iconSet?: string; iconId?: number; displayColor?: string; differentialFormatId?: number; cellColor?: boolean;
};
export type WorksheetAutoFilter = { reference?: string; columns: {
  columnId: number; hiddenButton?: boolean; showButton?: boolean; criteria?: FilterCriteria;
}[] };

export function numericFilterCriteria(lower: string | undefined, upper: string | undefined): Fields {
  const min = lower?.trim() || undefined;
  const max = upper?.trim() || undefined;
  if ((!min && !max) || min !== undefined && !Number.isFinite(Number(min))
      || max !== undefined && !Number.isFinite(Number(max)) || min && max && Number(min) > Number(max)) {
    throw new RangeError('请输入有效的数值区间 / Enter a valid numeric range');
  }
  const conditions = [];
  if (min) conditions.push({ operator: 'greaterThanOrEqual', value: min });
  if (max) conditions.push({ operator: 'lessThanOrEqual', value: max });
  return { kind: 'custom', and: true, conditions };
}

export function worksheetFilterControl(app: Workbench, sheetId: string, filter: WorksheetAutoFilter, column: number,
  columnId: number, dispatch?: (command: Fields) => Promise<void>): HTMLElement | undefined {
  const current = filter.columns.find(item => item.columnId === columnId);
  if (current?.hiddenButton || current?.showButton === false || !filter.reference) return;
  const criteria = current?.criteria;
  const label = (zh: string, en: string) => app.language.startsWith('zh') ? zh : en;
  const letter = sheetColumn(column);
  const caption = label(`筛选 ${letter} 列`, `Filter column ${letter}`);
  const glyph = criteria ? 'filter' : 'chevron-down';
  const description = filterDescription(criteria,label);
  if (!dispatch && !description) {
    const indicator = icon(glyph);
    indicator.classList.add('worksheet-filter-indicator');
    indicator.title = caption;
    return indicator;
  }
  const commit = async (next: Fields | null, color?: string) => dispatch?.({
    kind: 'sheet.setAutoFilterColumn', sheetId, reference: filter.reference, columnId, criteria: next,
    ...(color ? { color } : {}),
  });
  function inspect() {
    if (!description) return;
    const panel = element('div','menu worksheet-filter-details');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',caption);
    panel.dataset.criteria = description[0];
    panel.append(element('strong','',caption),element('span','',description[1]));
    app.popups.open(control,panel);
  }
  const control = button(caption, () => {
    if (!dispatch) { inspect(); return; }
    const anchor = control.getBoundingClientRect();
    app.popups.menu(anchor, [...(description ? [{
      icon:'info', label:label('当前筛选条件','Current filter'), run:inspect,
    }] : []), {
      icon: 'list-checks',
      label: label('按值筛选', 'Filter values'),
      run: () => app.form(anchor, [{
        id: 'values', label: label('保留值（每行一个）', 'Values to keep, one per line'), type: 'textarea',
        value: criteria?.kind === 'values' ? criteria.values?.join('\n') : '',
      }, {
        id: 'blank', label: label('保留空白', 'Include blanks'), value: criteria?.blank ? 'yes' : 'no',
        options: [{ value: 'yes', label: label('是', 'Yes') }, { value: 'no', label: label('否', 'No') }],
      }], async values => {
        const accepted = values.values?.split(/\r?\n/u).filter(Boolean) ?? [];
        if (!accepted.length && values.blank !== 'yes') throw new Error(label('请选择保留值或空白', 'Choose values or include blanks'));
        await commit({ kind: 'values', values: accepted, blank: values.blank === 'yes' });
      }),
    }, {
      icon: 'sliders-horizontal',
      label: label('按数值区间筛选', 'Filter numeric range'),
      run: () => app.form(anchor, [{
        id: 'minimum', label: label('最小值（含）', 'Minimum, inclusive'), type: 'number', step: 'any',
        value: criteria?.conditions?.find(({ operator }) => operator === 'greaterThanOrEqual')?.value,
      }, {
        id: 'maximum', label: label('最大值（含）', 'Maximum, inclusive'), type: 'number', step: 'any',
        value: criteria?.conditions?.find(({ operator }) => operator === 'lessThanOrEqual')?.value,
      }], values => commit(numericFilterCriteria(values.minimum, values.maximum))),
    }, {
      icon:'paint-bucket',
      label:label('按颜色筛选','Filter by color'),
      run:() => app.form(anchor,[{
        id:'color',label:label('颜色','Color'),type:'color',value:criteria?.displayColor ?? '#ffff00',
      },{
        id:'source',label:label('颜色类型','Color type'),value:criteria?.cellColor === false ? 'font' : 'fill',
        options:[{value:'fill',label:label('填充色','Cell fill')},{value:'font',label:label('字体色','Font color')}],
      }],values => commit({kind:'color',cellColor:values.source==='fill'},values.color)),
    }, {
      icon: 'filter-x', label: label('清除本列筛选', 'Clear this column filter'), disabled: !criteria,
      run: () => app.act(() => commit(null)),
    }]);
  }, glyph, 'worksheet-filter-button');
  control.setAttribute('aria-haspopup', 'menu');
  control.dataset.filtered = String(Boolean(criteria));
  control.addEventListener('pointerdown', event => event.stopPropagation());
  control.addEventListener('click', event => event.stopPropagation());
  return control;
}

function filterDescription(criteria: FilterCriteria | undefined, local: (zh:string,en:string)=>string): [string,string] | undefined {
  if (!criteria) return;
  if (criteria.kind === 'values' && criteria.dateGroups?.length) {
    const groups = criteria.dateGroups.map(date => {
      const part = (value:number | undefined) => String(value).padStart(2,'0');
      const ymd = [date.year, ...[date.month,date.day].filter(item => item !== undefined).map(part)].join('-');
      const time = [date.hour,date.minute,date.second].filter(item => item !== undefined).map(part).join(':');
      return [ymd,time].filter(Boolean).join(' ');
    });
    return ['date',local('日期分组 ','Date group ') + groups.join(' / ')];
  }
  if (criteria.kind === 'color') return ['color',(criteria.cellColor === false ? local('字体色 ','Font color ') : local('填充色 ','Cell fill '))
    + (criteria.displayColor ?? (criteria.differentialFormatId === undefined ? local('无颜色','No color') : 'DXF ' + criteria.differentialFormatId))];
  if (criteria.kind === 'icon') return ['icon',local('图标集 ','Icon set ') + criteria.iconSet
    + (criteria.iconId === undefined ? '' : ' · ' + local('第 ','Index ') + (criteria.iconId+1))];
  if (criteria.kind === 'top10') return ['rank',(criteria.top ? local('前 ','Top ') : local('后 ','Bottom ')) + criteria.value
    + (criteria.percent ? '%' : local(' 项',' items')) + (criteria.filterValue === undefined ? '' : ' · '+ local('界值 ','Cutoff ')+criteria.filterValue)];
  if (criteria.kind === 'dynamic') return ['dynamic',local('动态时段 ','Dynamic period ') + criteria.type
    + ([criteria.valueIso ?? criteria.value,criteria.maximumValueIso ?? criteria.maximumValue].filter(value => value !== undefined).map(value => ' · ' + value).join(''))];
}
