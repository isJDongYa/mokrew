import { button, element } from './dom.js';
import { object, records, stringValue, type Fields, type OfficeField, type OfficeOption } from './office-ribbon.js';
import { openWordSettings } from './word-settings.js';
import type { OfficeView } from './office-workbench.js';

type MergeSource = { kind: string; sourceName: string; partPath: string; columns: string[]; rows: string[][]; mappings: Fields; excluded: Set<number> };
type MergeActions = {
  snapshot: () => Fields;
  revision: () => number | undefined;
  reload: () => Promise<void>;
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
    kind: stringValue(source.kind), sourceName: stringValue(source.sourceName), partPath: stringValue(source.partPath),
    columns: Array.isArray(source.columns) ? source.columns.filter(column => typeof column === 'string') : [],
    rows: Array.isArray(source.records) ? source.records.filter(Array.isArray)
      .map(row => row.map(stringValue)) : [],
    mappings: object(source.mappings),
    excluded: new Set(Array.isArray(source.excludedRecords) ? source.excludedRecords.filter(Number.isSafeInteger) : []),
  };
}

export function createWordMailMerge(view: OfficeView, actions: MergeActions) {
  const tools = view.tools;
  const local = tools.label.bind(tools);
  let sourcePath = '';
  let active = false;
  let previewRevision: number | undefined;
  let index = 0;
  let filterColumn = '';
  let filterValue = '';
  function currentSource(): MergeSource {
    const source = readSource(actions.snapshot());
    if (sourcePath !== source.partPath) {
      sourcePath = source.partPath;
      active = false;
      index = 0;
      filterColumn = '';
      filterValue = '';
    }
    return source;
  }
  function selected(source: MergeSource) {
    const column = source.columns.indexOf(filterColumn);
    const needle = lower(filterValue.trim());
    return source.rows.flatMap((row, ordinal) => {
      const matches = !needle || (column < 0 ? row : [row[column] ?? '']).some(item => lower(item).includes(needle));
      return matches && !source.excluded.has(ordinal) ? [ordinal] : [];
    });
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
      const visible = selected(source);
      const allMatches = source.rows.flatMap((row, ordinal) => {
        const column = source.columns.indexOf(filterColumn);
        const needle = lower(filterValue.trim());
        return !needle || (column < 0 ? row : [row[column] ?? '']).some(value => lower(value).includes(needle)) ? [ordinal] : [];
      });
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
    const bytes = Uint8Array.from(atob(stringValue(output.base64)), character => character.charCodeAt(0));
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

  function tab(word: Fields, insertion: Fields | undefined) {
    const source = currentSource();
    const table = source.kind === 'table';
    const revision = actions.revision();
    const protectedFile = object(object(word.settings).documentProtection).enforcement === true;
    const rows = selected(source);
    const sourceNotice = source.kind && source.kind !== 'table' ? element('span', 'word-merge-source-notice', source.sourceName) : undefined;
    const imported = tools.action(['选择收件人数据源', 'Select recipient source'], 'database', anchor => {
      const caption = ['选择 CSV／TSV 收件人文件', 'Select a CSV or TSV recipient file'] as const;
      view.file(caption, anchor, ['csv', 'tsv'], async data => {
        const previous = currentSource().mappings;
        active = false;
        await tools.dispatch({ kind: 'word.setMailMergeSource', sourceName: data.name, dataBase64: data.base64 });
        const next = currentSource().mappings;
        const reset = Object.keys(previous).filter(role => previous[role] !== next[role]);
        if (reset.length) tools.app.alert(local([
          '更换数据源后，请重新核对以下字段的映射。' + reset.map(role => roleLabels[role] ?? role).join('、'),
          'Check these field mappings after changing the source. ' + reset.join(', '),
        ]));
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
      ], async values => { filterColumn = values.column ?? ''; filterValue = values.value ?? ''; index = 0; await paint(active ? 0 : undefined) });
    }, { disabled: !table });
    const mappings = tools.form(['匹配域', 'Match fields'], 'list-tree', roles.map((role): OfficeField => ({
      id: role, label: [roleLabels[role] ?? role, role], value: stringValue(source.mappings[role]),
      options: [['', ['未匹配', 'Unmapped']], ...choices(source)],
    })), table && !protectedFile && !active ? values => ({
      kind: 'word.setMailMergeMappings', mappings: { ...source.mappings, ...values },
    }) : undefined);
    const insert = (instruction: string, result = '') => insertion && !protectedFile && !active
      ? { ...insertion, kind: 'word.insertField', representation: 'simple', instruction, result } : undefined;
    const mergeField = table ? tools.form(['插入合并域', 'Insert merge field'], 'braces', [{ id: 'name', label: ['合并列', 'Merge column'], options: choices(source) }],
      insertion && !active && !protectedFile ? values => insert('MERGEFIELD ' + JSON.stringify(values.name), '«' + values.name + '»')! : undefined)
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
      active = !active;
      await paint();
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
      if(active){active=false;await paint()}
      view.wordSwitchTab?.('reference');
    }));
    const status = active && rows.length ? element('span', 'word-merge-record', String(index + 1) + ' / ' + rows.length) : undefined;
    if (status) status.dataset.wordMergePosition = '';
    const finish = (label: readonly [string, string], icon: string, destination: string) => tools.action(label, icon, () => tools.app.act(async () => {
      const output = await actions.export({ destination, rows, index, revision });
      if (destination === 'print') await actions.print(output); else download(output);
    }), { disabled: !rows.length || protectedFile });
    const emails = tools.action(['邮件发送预览', 'Preview merged email'], 'mail', anchor => {
      tools.app.form(anchor, [{ id: 'subject', label: local(['邮件主题', 'Subject']) }], async values => {
        const result = await actions.export({ destination: 'email', rows, revision, subject: values.subject });
        showEmails(anchor, records(result.messages));
      });
    }, { disabled: !rows.length || protectedFile || !source.mappings['E-mail Address'] });
    const envelope = tools.action(['生成信封', 'Create envelope'], 'mails', anchor => {
      tools.app.form(anchor, [{ id: 'sender', label: local(['寄件地址', 'Return address']), type: 'textarea' }], async values =>
        download(await actions.export({ destination: 'envelope', rows, index, revision, sender: values.sender })));
    }, { disabled: !rows.length || protectedFile || !source.mappings['Address 1'] });
    return tools.tab('mailings', ['邮件合并', 'Mailings'],
      tools.group(['收件人', 'Recipients'], imported, recipients, filter, mappings, disconnect, sourceNotice),
      tools.group(['合并域', 'Merge fields'], mergeField,
        tools.command(['下一条记录域', 'Next Record field'], 'arrow-right-to-line', insert('NEXT')),
        tools.command(['地址块', 'Address block'], 'map-pin', table ? insert('ADDRESSBLOCK', '«AddressBlock»') : undefined),
        tools.command(['问候语', 'Greeting line'], 'quote', table ? insert('GREETINGLINE', '«GreetingLine»') : undefined)),
      tools.group(['预览', 'Preview'], preview,first,back,status,record,last),
      tools.group(['完成合并', 'Finish merge'], finish(['生成一个文档', 'Generate one document'], 'file-output', 'combined'),
        finish(['生成独立文档', 'Generate separate documents'], 'files', 'separate'), finish(['打印所选收件人', 'Print selected recipients'], 'printer', 'print'),
        emails, envelope),tools.group(['关闭','Close'],close));
  }

  return { tab, request, leavePreview() { active = false; index = 0; }, get previewing() { return active } };
}

export type WordMailMerge = ReturnType<typeof createWordMailMerge>;
