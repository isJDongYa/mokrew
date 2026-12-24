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
import { wordDictionary } from './word-values.js';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, isList, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeField, OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { openWordSettings } from './word-settings.js';
import type { WordWorkbench } from './word-workbench.js';

type MergeSource = { kind: string; recipientProblem: string; sourceName: string; partPath: string; columns: string[]; rows: string[][]; mappings: Record<string,string>; excluded: Set<number> };
export type WordMergeActions = {
  snapshot: () => Fields;
  revision: () => number | undefined;
  reload: () => Promise<void>;
  shadeFields: (visible:boolean) => void;
  rememberSelection: () => (() => void) | undefined;
  pickSource: (revision: number | undefined, accept: (source: Fields) => Promise<void>) => void;
  worksheet: (request: Fields) => Promise<Fields>;
  separate: (request: Fields) => void;
  export: (request: Fields) => Promise<Fields>;
  print: (snapshot: Fields) => Promise<void>;
};
const roles = ['Title', 'First Name', 'Middle Name', 'Last Name', 'Suffix', 'Company', 'Address 1', 'Address 2', 'Address 3',
  'City', 'State', 'Postal Code', 'Country or Region', 'E-mail Address'];
const roleLabels: Record<string, string> = { Title: '称谓', 'First Name': '名字', 'Middle Name': '中间名', 'Last Name': '姓氏', Suffix: '姓名后缀',
  Company: '公司', 'Address 1': '地址第 1 行', 'Address 2': '地址第 2 行', 'Address 3': '地址第 3 行', City: '城市', State: '州或省',
  'Postal Code': '邮政编码', 'Country or Region': '国家或地区', 'E-mail Address': '电子邮件地址' };
const pageSize = 80;
const lower = (text: string) => text.toLowerCase();

function readSource(value: Fields): MergeSource {
  const source = object(value.mailMergeSource);
  return {
    kind: stringValue(source.kind), recipientProblem: stringValue(source.recipientProblem), sourceName: stringValue(source.sourceName), partPath: stringValue(source.partPath),
    columns: isList(source.columns) ? source.columns.filter(column => typeof column === 'string') : [],
    rows: isList(source.records) ? source.records.filter(isList)
      .map(row => row.map(stringValue)) : [],
    mappings: Object.fromEntries(Object.entries(object(source.mappings)).flatMap(([key,value]) => typeof value==='string' ? [[key,value]] : [])),
    excluded: new Set(isList(source.excludedRecords) ? source.excludedRecords.filter((index):index is number=>typeof index==='number' && Number.isSafeInteger(index)) : []),
  };
}

export function createWordMailMerge(view: WordWorkbench, actions: WordMergeActions) {
  const tools = view.tools;
  const local = tools.label.bind(tools);
  let sourcePath = '';
  let active = false;
  let previewRevision: number | undefined;
  let index = 0;
  let filterColumn = '';
  let filterValue = '';
  let sortColumn = '';
  let descending = false;
  let shaded = false;
  let restoreSelection: (()=>void) | undefined;
  const collator = new Intl.Collator(local(['zh-CN','en']), {numeric:true,sensitivity:'base'});
  function resetSelection() {
    active = false;
    restoreSelection = undefined;
    index = 0;
    filterColumn = filterValue = sortColumn = '';
    descending = false;
    if (shaded) { shaded = false; actions.shadeFields(false) }
  }
  function currentSource(): MergeSource {
    const source = readSource(actions.snapshot());
    if (sourcePath !== source.partPath) {
      sourcePath = source.partPath;
      resetSelection();
    }
    return source;
  }
  function matchingRows(source: MergeSource) {
    if (source.recipientProblem) return [];
    const column = source.columns.indexOf(filterColumn);
    const needle = lower(filterValue.trim());
    const rows = source.rows.flatMap((row, ordinal) => {
      const matches = !needle || (column < 0 ? row : [row[column] ?? '']).some(item => lower(item).includes(needle));
      return matches ? [ordinal] : [];
    });
    const sort = source.columns.indexOf(sortColumn);
    if (sort >= 0) rows.sort((a,b) => {
      const order = collator.compare(source.rows[a]?.[sort] ?? '', source.rows[b]?.[sort] ?? '');
      return descending ? -order : order;
    });
    return rows;
  }
  function selected(source: MergeSource) {
    return matchingRows(source).filter(ordinal=>!source.excluded.has(ordinal));
  }
  function choices(source: MergeSource): OfficeOption[] {
    return source.columns.map(column => [column, [column, column]]);
  }
  function request() {
    const source = currentSource();
    const rows = selected(source);
    if (!active || source.kind !== 'table' || !rows.length) return undefined;
    index = Math.min(index, rows.length - 1);
    return { rows, index, revision:previewRevision };
  }
  async function paint(next?: number) {
    const source = currentSource();
    const rows = selected(source);
    if (!rows.length) { active = false; index = 0 }
    else if (next !== undefined) { index = Math.max(0, Math.min(next, rows.length - 1)); active = true }
    previewRevision = active ? actions.revision() : undefined;
    await actions.reload();
  }
  function showRecipients(anchor: HTMLElement, source: MergeSource, protectedFile: boolean) {
    const panel = element('div', 'menu word-merge-recipient-panel');
    panel.setAttribute('aria-label', local(['邮件合并收件人', 'Mail merge recipients']));
    const context = element('div', 'word-merge-actions');
    const caption = element('strong', '', source.sourceName);
    const status = element('span');
    const list = element('div', 'word-merge-table-scroll');
    const table = element('table', 'grid-table word-merge-recipients');
    const columns = element('thead');
    const head = element('tr');
    head.append(element('th', '', local(['包含', 'Include'])), element('th', '', '#'), ...source.columns.map(name => element('th', '', name)));
    columns.append(head);
    const body = element('tbody');
    table.append(columns, body);
    list.append(table);
    let page = 0;
    const prev = button(local(['上一组', 'Previous group']), () => { page--; paintTable() }, 'chevron-left');
    const next = button(local(['下一组', 'Next group']), () => { page++; paintTable() }, 'chevron-right');
    context.append(caption, status, prev, next);
    panel.append(context, list);
    const paintTable = () => {
      const allMatches = matchingRows(source);
      const visible = allMatches.filter(ordinal=>!source.excluded.has(ordinal));
      status.textContent = String(visible.length) + ' / ' + allMatches.length;
      const start = page * pageSize;
      prev.disabled = !page;
      next.disabled = start + pageSize >= allMatches.length;
      body.replaceChildren(...allMatches.slice(start, start + pageSize).map(ordinal => {
        const row = element('tr');
        row.dataset.wordMergeRecipient = String(ordinal);
        const value = element('td');
        const include = element('input'); include.type = 'checkbox';
        include.checked = !source.excluded.has(ordinal);
        include.disabled = protectedFile;
        include.setAttribute('aria-label', local(['包含第 ', 'Include recipient ']) + (ordinal + 1));
        include.addEventListener('change', () => {
          include.disabled = true;
          const checked = include.checked;
          tools.app.act(async () => {
            const resumePreview = active;
            active = false;
            try {
              await tools.dispatch({ kind: 'word.setMailMergeRecipientIncluded', ordinal, include: checked });
            } finally {
              source = currentSource();
              if (panel.isConnected) paintTable();
              if (resumePreview) await paint(index);
            }
          });
        });
        value.append(include);
        row.append(value, element('td', '', String(ordinal + 1)), ...(source.rows[ordinal] ?? []).map(entry => element('td', '', entry)));
        return row;
      }));
    };
    paintTable();
    // The editing ribbon can repaint while focus moves into the recipient controls.
    tools.app.popups.open(anchor.getBoundingClientRect(), panel);
  }

  function download(output: Fields) {
    const bytes = decodeBase64(stringValue(output.base64));
    const file = new Blob([bytes], { type: stringValue(output.mime) });
    const url = URL.createObjectURL(file);
    const link = element('a');
    link.href = url;
    link.download = stringValue(output.name);
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }
  function showEmails(anchor: HTMLElement, messages: Fields[]) {
    const panel = element('div', 'menu word-merge-recipient-panel');
    panel.setAttribute('aria-label', local(['邮件发送预览', 'Preview merged email']));
    panel.append(element('strong', '', local(['邮件发送预览', 'Preview merged email'])));
    const select = element('select');
    select.setAttribute('aria-label', local(['邮件收件人', 'Email recipient']));
    select.append(...messages.map((message, index) => new Option(stringValue(message.to) || local(['无电子邮件地址', 'No email address']), String(index))));
    const subject = element('div');
    subject.dataset.wordMergeEmailSubject = '';
    const body = element('pre', 'word-merge-email-body');
    body.dataset.wordMergeEmailBody = '';
    const paintMessage = () => {
      const message = messages[Number(select.value)] ?? {};
      subject.textContent = stringValue(message.subject);
      body.textContent = stringValue(message.body);
    };
    select.addEventListener('change', paintMessage);
    paintMessage();
    panel.append(select, subject, body);
    // The editing ribbon can repaint while focus moves into the recipient controls.
    tools.app.popups.open(anchor.getBoundingClientRect(), panel);
  }

  function withAnswers(anchor: HTMLElement, word: Fields, rows: number[],
    finish: (fillInAnswers?: Record<string,string[]>) => Promise<void>) {
    const prompts = records(word.fields).filter(field => field.sourcePartPath === word.documentPart &&
      object(field.interactive).kind === 'fill' && !field.locked && !field.preserveReason && !field.hiddenByParent &&
      !(isList(field.nestedFieldIds) && field.nestedFieldIds.length));
    if (!prompts.length) return tools.app.act(() => finish());
    const repeated = prompts.filter(f => !object(f.interactive).once);
    const total = prompts.length + repeated.length * (rows.length - 1);
    const answers: Record<string,string[]> = wordDictionary();
    for (const field of prompts) answers[stringValue(field.id)] = [];
    let position = 0;
    const panel = element('div','menu form-popover');
    const form = element('form');
    form.setAttribute('aria-label',local(['合并填空提示','Merge prompts']));
    form.setAttribute('role','dialog');
    const progress = element('strong');
    progress.setAttribute('aria-live','polite');
    const label = element('label','field');
    const question = element('span');
    const input = element('textarea');
    input.maxLength = 100000;
    label.append(question,input);
    const back = button(local(['上一个','Previous']),()=>{ save(); position--; show() });
    const cancel = button(local(['取消','Cancel']),()=>tools.app.popups.close());
    const submit = element('button','primary-button');
    submit.type = 'submit';
    form.append(progress,label,back,cancel,submit);
    panel.append(form);
    function current() {
      const offset = position - prompts.length;
      const field = offset < 0 ? itemAt(prompts, position) : itemAt(repeated, offset % repeated.length);
      const row = offset < 0 ? 0 : 1 + Math.floor(offset / repeated.length);
      return {row, field, data:object(field.interactive), values:answers[stringValue(field.id)] ??= []};
    }
    function save() {
      const {values,row} = current();
      values[row] = input.value;
    }
    function show() {
      const {row,field,data,values} = current();
      const scope = data.once ? local(['所有收件人','All recipients'])
        : local(['收件人 ','Recipient '])+String(itemAt(rows, row)+1);
      progress.textContent = scope+' · '+(position+1)+' / '+total;
      question.textContent = stringValue(data.prompt) || local(['填写内容','Field value']);
      input.value = values[row] ?? stringValue(data.defaultValue ?? values[row-1] ?? field.result);
      back.disabled = !position;
      submit.textContent = position+1===total ? local(['完成合并','Finish merge']) : local(['下一个','Next']);
      input.focus();
      input.select();
    }
    form.addEventListener('submit',event=>{
      event.preventDefault();
      if (submit.disabled) return;
      save();
      if (position+1<total) { position++; show(); return }
      submit.disabled = back.disabled = true;
      tools.app.act(async()=>{
        try {
          await finish(answers);
          if (panel.isConnected) tools.app.popups.close();
        } finally {
          submit.disabled = false;
          back.disabled = !position;
        }
      });
    });
    show();
    tools.app.popups.open(anchor.getBoundingClientRect(), panel);
    input.focus();
    input.select();
  }

  function tab(word: Fields, insertion: {paragraphId:string;offset:number} | undefined) {
    const source = currentSource();
    const table = source.kind === 'table' && !source.recipientProblem;
    const revision = actions.revision();
    const protectedFile = object(object(word.settings).documentProtection).enforcement === true;
    const rows = selected(source);
    const problem = source.recipientProblem === 'ambiguous'
      ? local(['收件人选择有多份，请重新选择数据源', 'Multiple recipient lists. Choose the source again.'])
      : local(['无法读取收件人选择，请重新选择数据源', 'Cannot read recipient selection. Choose the source again.']);
    const sourceNotice = source.kind && !table
      ? element('span', 'word-merge-source-notice', source.recipientProblem ? problem : source.sourceName) : undefined;
    const imported = tools.action(['选择收件人数据源', 'Select recipient source'], 'database', anchor => {
      const connect = async ({sourceName, dataBase64}: Fields) => {
      if (typeof sourceName !== 'string' || typeof dataBase64 !== 'string') {
        throw new Error(local(['收件人数据源无效。', 'Invalid recipient data source.']));
      }
        if (actions.revision() !== revision) throw new Error(local(['文档已变更，请重新选择收件人。','The document changed. Select recipients again.']));
        const previous = currentSource().mappings;
        active = false;
        await tools.dispatch({ kind: 'word.setMailMergeSource', sourceName, dataBase64 });
        resetSelection();
        const next = currentSource().mappings;
        await paint();
        const reset = Object.keys(previous).filter(role => previous[role] !== next[role]);
        if (reset.length) tools.app.alert(local([
          '更换数据源后，请重新核对以下字段的映射。' + reset.map(role => roleLabels[role] ?? role).join('、'),
          'Check these field mappings after changing the source. ' + reset.join(', '),
        ]));
      };
      actions.pickSource(revision, async source => {
        if (!source.workbook) return connect(source);
        const sheets = records(source.sheets).map(sheet=>({value:stringValue(sheet.id),label:stringValue(sheet.name)}));
        tools.app.form(anchor, [{ id:'sheet',label:local(['工作表','Worksheet']),...optionalField('value', sheets[0]?.value),options:sheets }],
          async values => connect(await actions.worksheet({
            workbook:source.workbook, version:source.version, sheetId:values.sheet, revision,
          })));
      });
    }, { disabled: protectedFile });
    const disconnect = tools.action(['断开收件人数据源', 'Disconnect recipient source'], 'unlink', () => tools.app.act(async () => {
      active = false;
      await tools.dispatch({ kind: 'word.setMailMergeSource', clear: true });
    }), { disabled: protectedFile || !source.kind });
    const recipients = tools.action(['收件人表', 'Recipient table'], 'table-2', anchor => showRecipients(anchor, source, protectedFile), { disabled: !table });
    const filter = tools.action(['筛选收件人', 'Filter recipients'], 'list-filter', anchor => {
      tools.app.form(anchor, [
        { id: 'column', label: local(['筛选列', 'Filter column']), value: filterColumn,
          options: [{ value: '', label: local(['全部列', 'All columns']) }, ...source.columns.map(value => ({ value, label: value }))] },
        { id: 'value', label: local(['包含文字', 'Contains']), value: filterValue },
        { id: 'sort', label: local(['排序列','Sort by']), value:sortColumn,
          options:[{value:'',label:local(['原始顺序','Source order'])},...source.columns.map(value=>({value,label:value}))] },
        { id: 'direction', label: local(['排序方式','Order']), value:descending?'desc':'asc',
          options:[{value:'asc',label:local(['升序','Ascending'])},{value:'desc',label:local(['降序','Descending'])}] },
      ], async values => {
        filterColumn = values.column ?? '';
        filterValue = values.value ?? '';
        sortColumn = values.sort ?? '';
        descending = values.direction === 'desc';
        index = 0;
        await paint(active ? 0 : undefined);
      });
    }, { disabled: !table });
    const mappings = tools.form(['匹配域', 'Match fields'], 'list-tree', roles.map((role): OfficeField => ({
      id: role, label: [roleLabels[role] ?? role, role], value: stringValue(source.mappings[role]),
      options: [['', ['未匹配', 'Unmapped']], ...choices(source)],
    })), table && !protectedFile && !active ? values => ({
      kind: 'word.setMailMergeMappings', mappings: { ...source.mappings, ...values },
    }) : undefined);
    const bodyFields = records(word.fields).filter(field=>field.sourcePartPath===word.documentPart);
    const columnNames = new Set(source.columns.map(lower));
    const aliases = [...new Set(bodyFields.flatMap(field=>{
      const spec = object(field.mergeField);
      const name = stringValue(spec.name);
      return spec.kind==='column' && name && (spec.mapped || !columnNames.has(lower(name))) ? [name] : [];
    }))];
    const unmatched = aliases.filter(name=>!source.mappings[name]);
    const aliasFields = aliases.map((name,i)=>({
      id:'column'+i, label:[name,name] as const, value:stringValue(source.mappings[name]),
      options:[['',['未匹配','Unmapped']] as const,...choices(source)],
    }));
    const aliasTool = tools.form(['域映射','Map merge fields'],'list-tree',aliasFields,
      table && aliases.length && !protectedFile && !active ? values=>({
        kind:'word.setMailMergeMappings',
        mappings:{...source.mappings,...Object.fromEntries(aliases.map((name,i)=>[name,values['column'+i]??'']))},
      }) : undefined,'position',form=>{
        if (unmatched.length) {
          const notice=element('span','word-merge-unmapped',local(['未匹配的域：','Unmapped fields · '])+unmatched.join('、'));
          notice.setAttribute('role','status');
          form.prepend(notice);
        }
        return undefined;
      });
    const shade = tools.action(['合并域底纹','Highlight merge fields'],'highlighter',anchor=>{
      shaded = !shaded;
      actions.shadeFields(shaded);
      anchor.setAttribute('aria-pressed',String(shaded));
    }, { disabled:!table || !bodyFields.some(f=>object(f.mergeField).kind==='column'), pressed:shaded });
    const greetings = bodyFields.filter(f=>object(f.mergeField).kind==='greeting' &&
      !f.locked && !f.preserveReason && !f.hiddenByParent);
    const greetingOptions = greetings.map((f,i)=>{
      const label = (i+1)+' · '+stringValue(f.instruction);
      return [stringValue(f.id),[label,label]] as const;
    });
    const greetingSettings = greetings.length ? tools.form(['问候语设置','Greeting options'],'settings',[
      {id:'field',label:['问候语域','Greeting field'],options:greetingOptions},
      {id:'fallback',label:['缺少称谓时显示','Greeting for missing names']},
    ], table && !active && !protectedFile && word.trackChanges!==true ? values=>({
      kind:'word.setGreetingFallback',fieldId:values.field,fallback:values.fallback,
    }) : undefined,'position',form=>{
      const select=form.querySelector('select'),text=form.querySelector('input');
      if (!select || !text) return;
      const sync=()=>{
        const field=greetings.find(f=>f.id===select.value);
        text.value=stringValue(object(field?.mergeField).fallback);
        text.placeholder='Dear Sir or Madam,';
        text.maxLength=2048;
      };
      select.addEventListener('change',sync);
      sync();
      return undefined;
    }) : undefined;
    const insert = (instruction: string, result = '') => insertion && !protectedFile && !active
      ? { ...insertion, kind: 'word.insertField' as const, representation: 'simple' as const, instruction, result } : undefined;
    const mergeField = table ? tools.form(['插入合并域', 'Insert merge field'], 'braces', [{ id: 'name', label: ['合并列', 'Merge column'], options: choices(source) }],
      insertion && !active && !protectedFile ? values => ({...insertion, kind:'word.insertField', representation:'simple',
        instruction:'MERGEFIELD ' + JSON.stringify(values.name), result:'«' + values.name + '»'}) : undefined)
      : tools.action(['插入合并域', 'Insert merge field'], 'braces', anchor => {
          openWordSettings(tools, anchor, ['插入域', 'Insert field'], [{
            name: ['地址域', 'Address fields'], submitName: ['插入', 'Insert'], fields: [
              { key: 'role', title: ['地址域', 'Address field'], value: 'Unique Identifier',
                options: ['Unique Identifier', ...roles].map((id): OfficeOption =>
                  [id, [id === 'Unique Identifier' ? '唯一标识符' : roleLabels[id] ?? id, id]]) },
              { key: 'database', title: ['数据库域', 'Database fields'], value: local(['尚未选择数据源', 'No source selected']), disabled: () => true },
              { key: 'match', title: ['匹配域', 'Match fields'], type: 'check', disabled: () => true },
            ],
          }], values => insert('MERGEFIELD ' + JSON.stringify(values.role), '«' + values.role + '»'));
        }, { disabled: !insertion || protectedFile || active });
    const preview = tools.action(['预览合并结果', 'Preview merge results'], 'eye', () => tools.app.act(async () => {
      if (!active) restoreSelection = actions.rememberSelection();
      active = !active;
      await paint();
      if (!active) { restoreSelection?.(); restoreSelection = undefined }
    }), { disabled: !rows.length, pressed: active });
    const record = tools.action(['下一收件人', 'Next recipient'], 'chevron-right', () => tools.app.act(() => paint(index + 1)),
      { disabled: !active || index + 1 >= rows.length });
    const back = tools.action(['上一收件人', 'Previous recipient'], 'chevron-left', () => tools.app.act(() => paint(index - 1)),
      { disabled: !active || !index });
    const first=tools.action(['首记录','First record'],'chevrons-left',()=>tools.app.act(()=>paint(0)),
      {disabled:!active || !index,compact:true});
    const last=tools.action(['尾记录','Last record'],'chevrons-right',()=>tools.app.act(()=>paint(rows.length-1)),
      {disabled:!active || index+1>=rows.length,compact:true});
    const close=tools.action(['关闭邮件合并','Close mail merge'],'x',()=>tools.app.act(async()=>{
      const restore = active ? restoreSelection : actions.rememberSelection();
      if(active){active=false;await paint()}
      restoreSelection = undefined;
      view.wordSwitchTab?.('reference');
      restore?.();
    }));
    const status = element('span','word-merge-record');
    const jump = input('', active && rows.length ? String(index+1) : '');
    jump.setAttribute('aria-label',local(['记录号','Record number']));
    jump.inputMode = 'numeric';
    jump.disabled = !rows.length;
    if (active && rows.length) status.dataset.wordMergePosition = '';
    const clearError = () => { jump.removeAttribute('aria-invalid'); jump.setCustomValidity('') };
    jump.addEventListener('input', clearError);
    jump.addEventListener('focus',()=>jump.select());
    jump.addEventListener('keydown',event=>{
      if (event.isComposing || !['Enter','Escape'].includes(event.key)) return;
      event.preventDefault();
      event.stopPropagation();
      if (event.key==='Escape') {
        clearError();
        jump.value = active ? String(index+1) : '';
        jump.select();
        return;
      }
      const next = Number(jump.value);
      if (!/^\d+$/u.test(jump.value) || !Number.isSafeInteger(next) || next<1 || next>rows.length) {
        jump.setAttribute('aria-invalid','true');
        jump.setCustomValidity(local(['请输入记录号，范围为 ','Enter a record number from '])+'1 – '+rows.length);
        jump.reportValidity();
        jump.select();
        return;
      }
      if (!active) restoreSelection = actions.rememberSelection();
      tools.app.act(()=>paint(next-1));
    });
    status.append(jump,element('span','',rows.length?' / '+rows.length:''));
    const finish = (label: readonly [string, string], icon: string, destination: string) => tools.action(label, icon, anchor => withAnswers(anchor, word, rows, async fillInAnswers => {
      if (destination === 'directory') return actions.separate({ rows, revision, fillInAnswers });
      const output = await actions.export({ destination, rows, index, revision, fillInAnswers });
      if (destination === 'print') await actions.print(output); else download(output);
    }), { disabled: !rows.length || protectedFile });
    const emails = tools.action(['邮件发送预览', 'Preview merged email'], 'mail', anchor => {
      tools.app.form(anchor, [{ id: 'subject', label: local(['邮件主题', 'Subject']) }], values => withAnswers(anchor, word, rows, async fillInAnswers => {
        const result = await actions.export({ destination: 'email', rows, revision, subject: values.subject, fillInAnswers });
        showEmails(anchor, records(result.messages));
      }));
    }, { disabled: !rows.length || protectedFile || !source.mappings['E-mail Address'] });
    const envelope = tools.action(['生成信封', 'Create envelope'], 'mails', anchor => {
      tools.app.form(anchor, [{ id: 'sender', label: local(['寄件地址', 'Return address']), type: 'textarea' }], async values =>
        download(await actions.export({ destination: 'envelope', rows, index, revision, sender: values.sender })));
    }, { disabled: !rows.length || protectedFile || !source.mappings['Address 1'] });
    return tools.tab('mailings', ['邮件合并', 'Mailings'],
      tools.group(['收件人', 'Recipients'], imported, recipients, filter, mappings, aliasTool, disconnect, sourceNotice),
      tools.group(['合并域', 'Merge fields'], mergeField, shade,
        tools.command(['下一条记录域', 'Next Record field'], 'arrow-right-to-line', insert('NEXT')),
        tools.command(['地址块', 'Address block'], 'map-pin', table ? insert('ADDRESSBLOCK', '«AddressBlock»') : undefined),
        tools.command(['问候语', 'Greeting line'], 'quote', table ? insert('GREETINGLINE', '«GreetingLine»') : undefined), greetingSettings),
      tools.group(['预览', 'Preview'], preview,first,back,status,record,last),
      tools.group(['完成合并', 'Finish merge'], finish(['生成一个文档', 'Generate one document'], 'file-output', 'combined'),
        finish(['合并到不同新文档', 'Merge to separate files'], 'folder-output', 'directory'),
        finish(['生成独立文档', 'Generate separate documents'], 'files', 'separate'), finish(['打印所选收件人', 'Print selected recipients'], 'printer', 'print'),
        emails, envelope),tools.group(['关闭','Close'],close));
  }

  return { tab, request, leavePreview() { active = false; index = 0; restoreSelection = undefined; }, get previewing() { return active } };
}

export type WordMailMerge = ReturnType<typeof createWordMailMerge>;
