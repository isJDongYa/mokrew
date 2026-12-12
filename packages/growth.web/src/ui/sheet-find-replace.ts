import { button, element, input } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { SheetSelection } from './office-workbench.js';
import type { Workbench } from './web.js';

export type SheetFindHit = { sheet: string; name: string; ref: string; text: string; formula: boolean;
  replacement?: string; issue?: 'protected' | 'formula-syntax' | 'unsupported' | 'unchanged' | 'validation';
  detail?: string; command?: Fields };
type SheetSearch = {
  initial?: string;
  selection?: SheetSelection;
  search: (criteria: Fields) => Promise<{ revision: number; matches: SheetFindHit[]; truncated: boolean }>;
  locate: (sheet: string, cell: string) => void;
  write: (revision: number, commands: Fields[]) => Promise<boolean>;
};
export type SheetFindSnapshot = {
  replace:boolean; selection?:SheetSelection; query:string; replacement:string; mode:string; scope:string;
  matchCase:boolean; whole:boolean; format:boolean; sample:string; revision:number; matches:SheetFindHit[];
  truncated:boolean; selected?:SheetFindHit;
};
const issues: Record<NonNullable<SheetFindHit['issue']>, Caption> = {
  'protected': ['单元格受保护', 'Protected cell'],
  'formula-syntax': ['公式语法无效', 'Invalid formula syntax'],
  'unsupported': ['当前存储类型不可直接替换', 'This cell type cannot be replaced directly'],
  'unchanged': ['内容相同', 'Unchanged'],
  'validation': ['不符合数据验证规则', 'Value does not meet validation rules'],
};

export function openSheetFindReplace(app: Workbench, host: HTMLElement, replace: boolean, source: SheetSearch,
  restored?:SheetFindSnapshot) {
  const label = (caption: Caption) => officeLabel(app, caption);
  const title = label(replace ? ['查找和替换', 'Find and replace'] : ['工作表查找', 'Find in worksheet']);
  const dialog = element('dialog', 'sheet-find-dialog');
  dialog.setAttribute('aria-label',title);
  const header = element('header','sheet-find-title');
  header.append(element('strong','',title),button(label(['关闭','Close']),()=>dialog.close(),'x'));
  const form = element('form','sheet-find-form');
  const field = (caption: Caption, control: HTMLInputElement | HTMLSelectElement) => {
    const row = element('label','sheet-find-field');
    row.append(element('span','',label(caption)),control);
    return row;
  };
  const query = input(label(['查找内容','Find what']),source.initial ?? '', 'search');
  const replacement = input(label(['替换为','Replace with']));
  const pick = (title: Caption, pairs: readonly (readonly [string, Caption])[]) => {
    const select = element('select');
    select.setAttribute('aria-label', label(title));
    select.append(...pairs.map(([value,caption])=>new Option(label(caption),value)));
    return select;
  };
  const modes: readonly (readonly [string, Caption])[] = [
    ['value',['值','Values']], ['formula',['公式','Formulas']],
    ...(!replace ? [['annotation',['备注和批注','Notes and comments']] as const] : []),
  ];
  const mode = pick(['查找对象','Look in'],modes);
  const scope = pick(['范围','Within'],[
    ['workbook',['整个工作簿','Workbook']], ['sheet',['当前工作表','Current worksheet']], ['selection',['当前选区','Selection']],
  ]);
  if (!source.selection) {
    scope.options[1]!.disabled = true;
    scope.options[2]!.disabled = true;
  } else scope.value = 'sheet';
  const flags = element('div','sheet-find-flags');
  const flag = (caption: Caption) => {
    const control = input(label(caption),'','checkbox');
    flags.append(field(caption,control));
    return control;
  };
  const matchCase = flag(['区分大小写','Match case']);
  const whole = flag(['匹配整个单元格','Match entire cell']);
  const format = flag(['匹配示例格式','Match cell format']);
  format.disabled = !source.selection;
  const sample = input(label(['示例单元格','Format sample cell']),source.selection?.cell ?? '');
  const sampleRow = field(['示例单元格','Sample cell'],sample);
  sampleRow.hidden = true;
  sample.spellcheck = false;
  if (restored) {
    query.value=restored.query;
    replacement.value=restored.replacement;
    mode.value=restored.mode;
    scope.value=restored.scope;
    matchCase.checked=restored.matchCase;
    whole.checked=restored.whole;
    format.checked=restored.format;
    sample.value=restored.sample;
    sampleRow.hidden=!format.checked;
  }
  const status = element('output','sheet-find-status');
  status.setAttribute('aria-live','polite');
  const results = element('div','sheet-find-results');
  results.setAttribute('role','listbox');
  results.setAttribute('aria-label',label(['查找结果','Find results']));
  const footer = element('div','sheet-find-actions');
  const preview = button(label(replace ? ['预览替换','Preview replacements'] : ['查找匹配项','Find matches']),
    () => app.act(refresh), undefined, 'primary-button');
  const one = button(label(['替换所选','Replace selected']),()=>app.act(()=>write(false)));
  const all = button(label(['全部替换','Replace all']),()=>app.act(()=>write(true)));
  footer.append(preview);
  if (replace) footer.append(one,all);
  form.append(field(['查找','Find'],query));
  if (replace) form.append(field(['替换为','Replace with'],replacement));
  form.append(field(['查找对象','Look in'],mode),field(['范围','Within'],scope),flags,sampleRow,footer,status,results);
  dialog.append(header,form);
  host.append(dialog);

  let pending = false;
  let generation = 0;
  let revision = restored?.revision ?? -1;
  let truncated = restored?.truncated ?? false;
  let current: SheetFindHit[] = restored?.matches ?? [];
  let selected = restored?.selected;
  function sync(): void {
    preview.disabled = pending || (!query.value && !format.checked);
    one.disabled = pending || !selected?.command;
    all.disabled = pending || truncated || !current.some(hit => hit.command)
      || current.some(hit => !hit.command && hit.issue !== 'unchanged');
  }
  function clear(): void {
    generation++;
    current = [];
    selected = undefined;
    truncated = false;
    status.textContent = '';
    delete status.dataset.sheetFindCount;
    delete status.dataset.sheetReplaceableCount;
    results.replaceChildren();
    sync();
  }
  function render(): void {
    results.replaceChildren(...current.map(hit => {
      const address = hit.name + '!' + hit.ref;
      const row = button(address,() => {
        selected = hit;
        source.locate(hit.sheet,hit.ref);
        for (const option of results.querySelectorAll('[aria-selected=true]')) option.setAttribute('aria-selected','false');
        row.setAttribute('aria-selected','true');
        sync();
      },undefined,'sheet-find-hit');
      row.dataset.sheetFindCell = hit.ref;
      row.dataset.sheetFindSheet = hit.sheet;
      row.setAttribute('role','option');
      row.setAttribute('aria-selected',String(selected===hit));
      const before = element('span','sheet-find-before',hit.text);
      before.title = hit.text;
      row.replaceChildren(element('strong','sheet-find-address',address),before);
      if (hit.replacement !== undefined) {
        const after = element('span','sheet-find-after',hit.replacement);
        after.title = hit.replacement;
        row.append(after);
      }
      if (hit.issue) row.append(element('small','sheet-find-issue',[label(issues[hit.issue]),hit.detail].filter(Boolean).join(' · ')));
      return row;
    }));
    const writable = current.filter(hit=>hit.command).length;
    status.textContent = current.length + ' ' + label(['项匹配','matches'])
      + (truncated ? ' · ' + label(['结果已截断，请缩小范围','Narrow the scope to see all matches']) : '')
      + (replace ? ' · ' + writable + ' ' + label(['项可替换','replaceable']) : '');
    status.dataset.sheetFindCount = String(current.length);
    status.dataset.sheetReplaceableCount = String(writable);
  }
  async function refresh(): Promise<void> {
    if (!dialog.open || pending || preview.disabled) return;
    clear();
    const tick = generation;
    const selection = source.selection;
    const criteria = {
      query: query.value, queryMode: mode.value, matchCase: matchCase.checked, wholeCell: whole.checked,
      ...(replace ? { replacement: replacement.value } : {}),
      ...(scope.value !== 'workbook' && selection ? { sheet: selection.sheet } : {}),
      ...(scope.value === 'selection' && selection ? { ranges: selection.ranges ?? [selection.range] } : {}),
      ...(format.checked && selection ? { formatSample: { sheet: selection.sheet, cell: sample.value } } : {}),
    };
    pending = true;
    sync();
    try {
      const found = await source.search(criteria);
      if (tick !== generation || !dialog.open) return;
      revision = found.revision;
      current = found.matches;
      truncated = found.truncated;
      render();
    } finally { pending = false; sync() }
  }
  async function write(multiple: boolean): Promise<void> {
    if (pending || (multiple ? all.disabled : one.disabled)) return;
    const commands = (multiple ? current : selected ? [selected] : []).flatMap(hit=>hit.command ? [hit.command] : []);
    if (!commands.length) return;
    pending = true;
    sync();
    let applied = false;
    try {
      applied = await source.write(revision,commands);
      if (applied) clear();
    } finally { pending = false; sync() }
    if (applied) await refresh();
  }
  form.addEventListener('input',() => {
    format.disabled = !source.selection || mode.value === 'annotation';
    if (format.disabled) format.checked = false;
    sampleRow.hidden = !format.checked;
    clear();
  });
  form.addEventListener('submit',event=>{event.preventDefault();app.act(refresh)});
  dialog.addEventListener('keydown',event=>{
    if (event.key === 'Escape' && !event.isComposing) {
      event.preventDefault();
      event.stopPropagation();
      dialog.close();
    }
  });
  dialog.addEventListener('close',()=>dialog.remove(),{once:true});
  if (current.length) render();
  sync();
  dialog.show();
  query.focus();
  return {
    dialog,
    close:()=>dialog.close(),
    snapshot():SheetFindSnapshot {
      return {replace,selection:source.selection,query:query.value,replacement:replacement.value,mode:mode.value,scope:scope.value,
        matchCase:matchCase.checked,whole:whole.checked,format:format.checked,sample:sample.value,revision,matches:current,truncated,selected};
    },
  };
}
