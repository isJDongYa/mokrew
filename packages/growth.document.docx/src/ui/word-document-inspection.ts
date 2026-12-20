import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { object, records, stringValue } from '@mokrew/contracts/field-values';
import { openOfficeInspection } from '@mokrew/document/ui/office-property-dialog';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { mountWordSourceAttributes } from './word-source-attributes.js';

type Apply = (command: Fields) => Promise<void>;

export function openWordDocumentInspection(app: Workbench, scope: Fields, name: string, signal: AbortSignal,
  revisionCaption: (kind: string, author: string) => string, apply?: Apply): void {
  const panel = openOfficeInspection(app, ['检查文档', 'Inspect document'], name, signal);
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

export function openWordCoreProperties(app:Workbench, name:string, values:Fields, signal:AbortSignal, apply:Apply) {
  const panel = openOfficeInspection(app,['标题和作者','Title and author'],name,signal);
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
