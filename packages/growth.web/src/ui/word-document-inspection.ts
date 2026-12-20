import { button, element, field, input, textButton } from './dom.js';
import { object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';
import { openPathPicker } from './path-picker.js';
import { mountWordSourceAttributes } from './word-source-attributes.js';

type Apply = (command: Fields) => Promise<void>;

function openPanel(app: Workbench, caption: Caption, name: string, signal: AbortSignal) {
  if (signal.aborted || document.querySelector('.word-inspection-dialog[open]')) return;
  const local = (label: Caption) => officeLabel(app, label);
  const dialog = element('dialog', 'pdf-scan-preview pdf-signing-dialog word-inspection-dialog');
  dialog.setAttribute('aria-label', local(caption));
  const header = element('header');
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', local(caption)), element('small', 'muted', name));
  header.append(heading, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('div', 'pdf-signing-body');
  const controller = new AbortController();
  const active = AbortSignal.any([signal, controller.signal]);
  const remove = () => { controller.abort(); dialog.remove() };
  signal.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', remove); remove() }, { once: true });
  dialog.append(header, body);
  document.body.append(dialog);
  dialog.showModal();
  return { dialog, body, local, active };
}

export function openWordDocumentInspection(app: Workbench, scope: Fields, name: string, signal: AbortSignal,
  revisionCaption: (kind: string, author: string) => string, apply?: Apply,
  sourceFile?:{path:string;revision:number}): void {
  const panel = openPanel(app, ['检查文档', 'Inspect document'], name, signal);
  if (!panel) return;
  const { dialog, body: content, local, active } = panel;
  const body = element('div', 'word-inspection-report');
  const source = element('div', 'word-source-attributes');
  source.hidden = true;
  const navigation = element('nav', 'pdf-signing-navigation');
  navigation.setAttribute('aria-label', local(['检查文档视图', 'Document inspection views']));
  let mounted = false;
  const reportButton = button(local(['检查结果', 'Inspection results']), () => showSource(false), undefined, 'text-button');
  const sourceButton = button(local(['源 XML 属性', 'Source XML attributes']), () => showSource(true), undefined, 'text-button');
  function showSource(show: boolean) {
    reportButton.setAttribute('aria-pressed', String(!show));
    sourceButton.setAttribute('aria-pressed', String(show));
    body.hidden = show;
    source.hidden = !show;
    if (show && !mounted) {
      mounted = true;
      mountWordSourceAttributes(app, scope, source, active);
    }
  }
  navigation.append(reportButton, sourceButton);
  content.before(navigation);
  content.append(body, source);
  showSource(false);
  const status = element('p', 'muted', local(['正在检查文档…', 'Inspecting the document…']));
  status.setAttribute('role', 'status');
  body.append(status);
  void app.api('document.preview', { ...scope, view: 'word-document-inspection' }, active).then(reply => {
    if (active.aborted) return;
    const report = object(object(reply).content);
    const comments = records(report.comments);
    const revisions = records(report.revisions);
    const objects = records(report.legacyObjects);
    status.textContent = local([
      comments.length + ' 条批注 · ' + revisions.length + ' 项修订 · ' + objects.length + ' 个旧对象',
      comments.length + ' comments · ' + revisions.length + ' changes · ' + objects.length + ' legacy objects',
    ]);
    const scan=object(report.scope);
    if(Object.keys(scan).length){
      const group=element('section','word-inspection-section');
      const summary=element('p','word-inspection-scope',local([
        '审阅者 '+scan.reviewers+' 人 · 隐藏文字 '+scan.hiddenRuns+' 处 · 文档变量 '+scan.variables+' 项 · 外部关系 '+scan.external+' 个 · 引用域 '+scan.linkedFields+' 个',
        'Reviewers '+scan.reviewers+' · Hidden runs '+scan.hiddenRuns+' · Variables '+scan.variables+' · External relationships '+scan.external+' · Linked fields '+scan.linkedFields,
      ]));
      group.append(element('h3','',local(['副本处理范围','Copy options'])),summary);
      if(Array.isArray(scan.metadata)&&scan.metadata.length)group.append(element('p','muted',
        local(['文件属性和缩略图','Properties and thumbnail'])+' · '+scan.metadata.join('、')));
      const clean=local(['接受修订，删除批注、审阅记录、隐藏文字、文档变量、文件属性和缩略图。移除外部链接并保留显示内容。若无法完整处理，将停止另存。',
        'Accept changes. Remove comments, reviewer records, hidden text, document variables, properties and thumbnail. Keep displayed content without external links. Stop if incomplete.']);
      const anonymous=local(['仅替换审阅者姓名，移除首字母和在线标识。保留批注、修订、文件属性和链接。',
        'Only replace reviewer names and remove initials and presence IDs. Keep comments, changes, properties and links.']);
      group.append(element('p','muted',local(['请自行核对正文、图片、嵌入对象和自定义 XML 中的个人信息。原稿将保持打开。',
        'Check visible text, pictures, embedded objects and custom XML for personal information. The source stays open.'])));
      if(sourceFile){
        const receipt=element('p','word-inspection-receipt');
        receipt.setAttribute('aria-live','polite');
        const offer=(mode:'clean'|'reviewers',note:string,label:Caption)=>{
          const title=local(label);
          const control=button(title,()=>{
            const suffix=local(mode==='clean'?['-清理','-clean']:['-审阅匿名','-anonymous']);
            let saved:string|undefined;
            openPathPicker(app,{
              kind:'save',title,accept:title,notice:note,path:sourceFile.path,
              name:name.replace(/\.docx$/iu,suffix+'.docx'),
              workspace:typeof scope.workspace==='string'?scope.workspace:undefined,
              async confirm([path]){
                if(path===sourceFile.path)throw new Error(local(['请另选新文件名以保留原稿。','Choose a new name to keep the source.']));
                const result=await app.api<{path:string}>('document.save',
                  {...scope,path,copy:'word-inspection',mode,confirm:true,revision:sourceFile.revision},active);
                saved=result.path;
              },
              accepted(){
                if(!saved||active.aborted)return;
                app.refreshFiles([saved]);
                receipt.textContent=local(['已另存','Saved'])+' · '+saved;
                receipt.scrollIntoView({block:'nearest'});
              },
            });
          },'save-all','text-button');
          control.dataset.wordInspectionCopy=mode;
          group.append(element('p','',note),control);
        };
        if(scan.reviewers)offer('reviewers',anonymous,['另存审阅匿名副本','Save copy with anonymous reviewers']);
        offer('clean',clean,['另存清理副本','Save cleaned copy']);
        group.append(receipt);
      }
      body.append(group);
    }
    const table = (caption: Caption, rows: Fields[], kind: string) => {
      if (!rows.length) return;
      const group = element('section', 'word-inspection-section');
      group.append(element('h3', '', local(caption)));
      for (const row of rows) {
        const card = element('article', 'word-inspection-entry');
        card.dataset.wordInspectionKind = kind;
        card.dataset.entryId = stringValue(row.id);
        const author = stringValue(row.author);
        const label = kind === 'revision' ? revisionCaption(stringValue(row.type), author) : author;
        const detail = [label, stringValue(row.date)].filter(Boolean).join(' · ');
        if (detail) card.append(element('strong', '', detail));
        if (row.resolved === true) card.append(element('small', 'muted', local(['已解决', 'Resolved'])));
        if (row.text) card.append(element('p', '', stringValue(row.text)));
        group.append(card);
      }
      body.append(group);
    };
    table(['保存在文件中的批注', 'Comments in the source'], comments, 'comment');
    table(['保存在文件中的修订', 'Tracked changes in the source'], revisions, 'revision');
    if(apply && (comments.length || revisions.length || records(object(report.people).reviewers).length)) {
      body.append(element('p','muted',local(['替换批注和修订作者，清除姓名缩写和人员在线标识。保留正文、日期、文件属性和其他扩展。可撤销。',
        'Replace review authors and remove initials and presence IDs. Keep document text, dates, properties and other extensions. You can undo this.'])),
        button(local(['匿名化审阅者','Anonymize reviewers']),()=>app.act(async()=>{
          await apply({kind:'word.anonymizeReviewers',confirm:true});
          dialog.close();
        }),undefined,'text-button'));
    }
    const printFields = records(report.printFields);
    if (printFields.length) {
      const group = element('section', 'word-inspection-section');
      group.append(element('h3', '', local(['打印域指令', 'PRINT field instructions'])));
      for (const row of printFields) {
        const card = element('article', 'word-inspection-entry');
        card.dataset.wordInspectionKind = 'print-field';
        card.dataset.entryId = stringValue(row.id);
        card.append(element('small', 'muted', stringValue(row.partPath)),
          element('pre', 'word-inspection-field-source', stringValue(row.instruction)));
        const rectangles = Array.isArray(row.rectangles) ? row.rectangles.map(stringValue).filter(Boolean) : [];
        if (rectangles.length) {
          const description = local(['绘图区域', 'Drawing rectangles']) + ' · ' + rectangles.join(' → ');
          card.append(element('small', 'muted', description));
        }
        group.append(card);
      }
      body.append(group);
    }
    const people = object(report.people);
    const reviewers = records(people.reviewers);
    if (reviewers.length) {
      const group = element('section', 'word-inspection-section');
      group.append(element('h3', '', local(['审阅者与人员记录', 'Reviewers and people records'])),
        element('small', 'muted', stringValue(people.partPath)));
      for (const reviewer of reviewers) {
        const author = stringValue(reviewer.author);
        const card = element('article', 'word-inspection-entry');
        card.dataset.wordInspectionKind = 'person';
        card.dataset.wordPersonAuthor = author;
        card.append(element('strong', '', author || local(['未注明作者', 'Unnamed author'])));
        const comments = stringValue(reviewer.comments);
        const changes = stringValue(reviewer.changes);
        card.append(element('small', 'muted', local([comments + ' 条批注 · ' + changes + ' 项修订',
          comments + ' comments · ' + changes + ' changes'])));
        const presence = object(reviewer.presence);
        if (typeof presence.providerId === 'string' && typeof presence.userId === 'string') {
          card.append(element('p', '', [presence.providerId, presence.userId].filter(Boolean).join(' · ')));
        }
        group.append(card);
      }
      body.append(group);
    }
    if (objects.length) {
      const group = element('section', 'word-inspection-section');
      group.append(element('h3', '', local(['旧对象', 'Legacy objects'])));
      const checks: Array<[string, HTMLInputElement]> = [];
      const remove = textButton(local(['移除选中的旧对象', 'Remove selected legacy objects']), () => {
        const commands = checks.filter(([, control]) => control.checked).map(([drawingId]) => ({ kind: 'word.deleteDrawing', drawingId }));
        if (!commands.length || !apply) return;
        dialog.close();
        app.act(() => apply(commands.length === 1 ? commands[0]! : { kind: 'document.batch', commands }));
      }, 'trash-2');
      remove.disabled = true;
      for (const row of objects) {
        const id = stringValue(row.id);
        const label = [row.label, row.part].map(stringValue).filter(Boolean).join(' · ');
        const control = input(label, '', 'checkbox');
        control.disabled = !apply;
        control.addEventListener('change', () => { remove.disabled = !checks.some(([, box]) => box.checked) });
        checks.push([id, control]);
        const item = field(label, control);
        item.dataset.wordLegacyObject = id;
        group.append(item);
      }
      if (apply) group.append(remove);
      body.append(group);
    }
  }).catch(error => {
    if (!active.aborted) status.textContent = error instanceof Error ? error.message : String(error);
  });
}

const customTypes: ReadonlyArray<readonly [string, Caption]> = [
  ['lpwstr', ['文本', 'Text']], ['i4', ['整数', 'Integer']], ['r8', ['数字', 'Number']],
  ['bool', ['是或否', 'Yes or no']], ['filetime', ['日期和时间', 'Date and time']],
];

export function openOfficeCustomProperties(app: Workbench, name: string, values: Fields[], signal: AbortSignal, apply: Apply,
  kind: 'word.setCustomProperty' | 'presentation.setCustomProperty'): void {
  const panel = openPanel(app, ['自定义属性', 'Custom properties'], name, signal);
  if (!panel) return;
  const { dialog, body, local } = panel;
  const form = element('form', 'pdf-signing-form');
  const existingLabel = local(['现有属性', 'Existing properties']);
  const existing = element('select');
  existing.setAttribute('aria-label', existingLabel);
  existing.append(element('option', '', local(['新建属性', 'New property'])));
  for (const item of values) {
    const name = stringValue(item.name);
    const option = element('option', '', name);
    option.value = name;
    existing.append(option);
  }
  existing.options[0]!.value = '';
  const nameLabel = local(['属性名称', 'Property name']);
  const typeLabel = local(['属性类型', 'Property type']);
  const nameField = input(nameLabel);
  nameField.maxLength = 255;
  const typeField = element('select');
  typeField.setAttribute('aria-label', typeLabel);
  const valueLabel = local(['属性值', 'Property value']);
  const value = input(valueLabel);
  const status = element('p', 'muted');
  status.setAttribute('role', 'status');
  const actions = element('div', 'pdf-signing-actions');
  const submit = textButton(local(['应用属性', 'Apply property']), () => form.requestSubmit(), 'check', 'primary-button');
  const remove = textButton(local(['删除属性', 'Remove property']), () => finish({ name: existing.value, remove: true }), 'trash-2');
  actions.append(remove, submit);

  function selectProperty(): void {
    const selected = values.find(property => property.name === existing.value);
    const type = stringValue(selected?.valueType);
    typeField.replaceChildren();
    for (const [id, label] of customTypes) {
      const option = element('option', '', local(label));
      option.value = id;
      typeField.append(option);
    }
    if (type && !customTypes.some(([existing]) => existing === type)) {
      const inherited = element('option', '', type);
      inherited.value = type;
      if (type !== 'lpstr' && type !== 'bstr') inherited.disabled = true;
      typeField.prepend(inherited);
    }
    typeField.value = type || 'lpwstr';
    nameField.value = stringValue(selected?.name);
    nameField.readOnly = Boolean(selected);
    value.value = stringValue(selected?.value);
    remove.disabled = !selected;
    status.textContent = '';
  }
  function finish(command: Fields): void {
    const selected = values.find(property => property.name === existing.value);
    if (kind === 'presentation.setCustomProperty') {
      if (!selected && values.some(property => property.name === String(command.name).trim())) {
        status.textContent = local(['同名属性已存在，请在现有属性中选择。', 'Select the existing property to change it.']);
        return;
      }
      command = selected ? { ...command, expectedPropertyId: selected.propertyId, expectedValueType: selected.valueType }
        : { ...command, createOnly: true };
    }
    dialog.close();
    app.act(() => apply({ kind, ...command }));
  }
  existing.addEventListener('change', selectProperty);
  form.addEventListener('submit', event => {
    event.preventDefault();
    const type = typeField.value;
    const raw = value.value;
    const normalized = raw.trim().toLowerCase();
    const parsed = type === 'bool' ? normalized === 'true' || normalized === '1' ? true
      : normalized === 'false' || normalized === '0' ? false : undefined
      : type === 'i4' || type === 'r8' ? normalized ? Number(normalized) : undefined : raw;
    if (!nameField.value.trim() || parsed === undefined || typeof parsed === 'number' && !Number.isFinite(parsed)
      || typeField.selectedOptions[0]?.disabled) {
      status.textContent = local(['请填写属性名称和对应类型的值。', 'Enter a property name and a value of the selected type.']);
      return;
    }
    finish({ name: nameField.value, valueType: type, value: parsed });
  });
  form.append(field(existingLabel, existing), field(nameLabel, nameField), field(typeLabel, typeField),
    field(valueLabel, value), status, actions);
  body.append(form);
  selectProperty();
}

export function openWordCoreProperties(app:Workbench, name:string, values:Fields, signal:AbortSignal, apply:Apply) {
  const panel = openPanel(app,['标题和作者','Title and author'],name,signal);
  if (!panel) return;
  const {body,local,dialog} = panel;
  const form = element('form','pdf-signing-form');
  const controls = (['title','creator'] as const).map(key=>{
    const label = local(key==='title'?['标题','Title']:['作者','Author']);
    const original = stringValue(values[key]);
    const control = input(label,original);
    control.maxLength=32767;
    form.append(field(label,control));
    return {key,control,original};
  });
  const actions = element('div','pdf-signing-actions');
  const save = element('button','primary-button',local(['应用','Apply']));
  save.type='submit';
  actions.append(button(local(['取消','Cancel']),()=>dialog.close(),undefined,'flat-button'),save);
  form.addEventListener('submit',event=>{
    event.preventDefault();
    const commands = controls.flatMap(({key,control,original})=>control.value===original ? [] : [{
      kind:'word.setCoreProperty',name:key,...(control.value ? {value:control.value} : {remove:true}),
    }]);
    dialog.close();
    if (commands.length) app.act(()=>apply({kind:'document.batch',commands}));
  });
  form.append(actions);
  body.append(form);
  controls[0]?.control.focus();
}
