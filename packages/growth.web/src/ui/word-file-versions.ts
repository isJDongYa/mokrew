import { officeSourceVersionViews } from '@mokrew/contracts/document-version';
import type { WordFileVersion, WordSourceVersions } from '@mokrew/contracts/document-version';
import { button, element, textButton } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import { openPathPicker } from './path-picker.js';
import { openWordComparison, type WordComparison } from './word-compare-dialog.js';
import type { Workbench } from './web.js';

type Source = { path?: string; name: string; revision: number };
type Kind = 'word-backup' | 'word-reviewed' | 'xlsx-backup' | 'pptx-backup';
export type WordVersionPage = 'backup' | 'manage' | 'history';

export function confirmOfficeDraftRestore(app: Workbench, root: HTMLElement, versions: WordSourceVersions,
  signal: AbortSignal, format: keyof typeof officeSourceVersionViews): Promise<boolean> {
  if (signal.aborted) return Promise.resolve(false);
  const local = (label: Caption) => officeLabel(app, label);
  const status: Caption = versions.disk.state === 'missing' ? ['源文件已移除', 'Source file was removed']
    : versions.disk.state === 'unreadable' ? ['源文件不可读取', 'Source file is unreadable']
      : ['源文件已变更', 'Source file changed'];
  const title = local(status);
  const panel = element('section', format === 'docx' ? 'word-draft-gate' : 'word-draft-gate ' + format + '-draft-gate');
  panel.setAttribute('role', 'region');
  panel.setAttribute('aria-label', title);
  panel.dataset.wordDraftStatus = versions.disk.state;
  panel.append(element('h2', '', title),
    element('div', 'muted', versions.source.path ?? versions.source.name),
    element('p', '', local(['本地草稿已保留。打开后可以继续编辑或保存副本。', 'Your local draft is available to continue editing or save a copy.'])));
  return new Promise(resolve => {
    const finish = (accepted: boolean) => {
      signal.removeEventListener('abort', cancel);
      panel.remove();
      resolve(accepted);
    };
    const cancel = () => finish(false);
    const open = textButton(local(['打开本地草稿', 'Open local draft']), () => finish(true), 'file-pen-line');
    panel.append(open);
    signal.addEventListener('abort', cancel, { once: true });
    root.append(panel);
    open.focus({ preventScroll: true });
  });
}

export function saveOfficeVersionCopy(app: Workbench, scope: Fields, source: Source, kind: Kind, signal: AbortSignal,
  opened: (path: string) => Promise<void>, backup?: WordFileVersion): void {
  const local = (label: Caption) => officeLabel(app, label);
  const recover = kind !== 'word-reviewed';
  const label = local(recover ? ['恢复备份副本', 'Recover backup copy'] : ['保存审阅副本', 'Save reviewed copy']);
  const suffix = recover ? '-restored' : '-reviewed';
  let saved: { path: string } | undefined;
  openPathPicker(app, {
    kind: 'save', path: source.path, name: source.name.replace(/(\.[^.]+)$/u, suffix + '$1'),
    workspace: typeof scope.workspace === 'string' ? scope.workspace : undefined, title: label, accept: label,
    async confirm([path]) {
      if (kind==='word-backup' && path===source.path)
        throw new Error(local(['请选择与当前文档不同的副本路径。','Choose a different path for the recovered copy.']));
      try {
        saved = await app.api('document.save', {
          ...scope, path, copy: kind, revision: source.revision, ...(backup ? { version: backup.version } : {}),
        }, signal);
      } catch(error) {
        if (kind==='word-backup' && error instanceof Error && /\bEEXIST\b/u.test(error.message))
          throw new Error(local(['已有同名文件。请更换副本名称或保存位置。','A file with this name already exists. Choose another name or location.']));
        throw error;
      }
    },
    async accepted() { if (saved) await opened(saved.path) },
  });
}

export function openOfficeFileVersions(app: Workbench, scope: Fields, source: Source, signal: AbortSignal,
  opened: (path: string) => Promise<void>, format: 'docx' | 'xlsx' | 'pptx', compare?: (version: string) => void,
  page?: WordVersionPage): HTMLDialogElement | undefined {
  if (signal.aborted || document.querySelector('.word-file-versions[open]')) return;
  const local = (label: Caption) => officeLabel(app, label);
  const label = local(page==='backup' ? ['本地备份','Local backup'] : page==='manage' ? ['备份管理','Manage backups']
    : page==='history' ? ['本地历史版本','Local version history'] : ['文件版本', 'File versions']);
  const formatClass = format === 'docx' ? '' : ' ' + format + '-file-versions';
  const dialog = element('dialog', 'pdf-scan-preview pdf-signing-dialog word-file-versions' + formatClass);
  dialog.setAttribute('aria-label', label);
  const header = element('header');
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', label), element('small', 'muted', source.name));
  header.append(heading, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('div', 'pdf-signing-body');
  const status = element('p', 'muted', local(['正在读取来源版本…', 'Reading source versions…']));
  status.setAttribute('role', 'status');
  body.append(status);
  dialog.append(header, body);

  const controller = new AbortController();
  const active = AbortSignal.any([signal, controller.signal]);
  const remove = () => { controller.abort(); dialog.remove(); };
  signal.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', remove); remove(); }, { once: true });
  document.body.append(dialog);
  dialog.showModal();

  const row = (list: HTMLElement, caption: Caption, value: string) => {
    list.append(element('dt', 'muted', local(caption)), element('dd', '', value));
  };
  const stamp = (list: HTMLElement, caption: Caption, version: WordFileVersion) => {
    row(list, caption, version.version);
    if (version.modifiedAt) {
      row(list, ['文件时间', 'File timestamp'], new Date(version.modifiedAt).toLocaleString(app.language));
    }
  };
  const view = officeSourceVersionViews[format];
  const backupKind = { docx: 'word-backup', xlsx: 'xlsx-backup', pptx: 'pptx-backup' }[format] as Kind;
  void app.api<{ content: WordSourceVersions }>('document.preview', { ...scope, view }, active).then(({ content }) => {
    if (active.aborted) return;
    status.textContent = content.conflict ? local(['磁盘版本已变化', 'The disk version changed'])
      : content.dirty ? local(['编辑器有未保存的修改', 'The editor has unsaved changes'])
      : local(['当前文档已保存', 'The current document is saved']);
    const list = element('dl', 'word-versions-details');
    row(list, content.source.kind === 'resource' ? ['共享来源', 'Shared source'] : ['文件来源', 'File source'],
      content.source.path ?? content.source.name);
    if (content.source.resourceId) row(list, ['共享资源 ID', 'Shared resource ID'], content.source.resourceId);
    row(list, ['编辑器基准版本', 'Editor base version'], content.loadedVersion);
    if (content.disk.state === 'available') stamp(list, ['当前磁盘版本', 'Current disk version'], content.disk.file);
    else {
      const availability: Caption = content.disk.state === 'resource' ? ['共享资源快照', 'Shared resource snapshot']
        : content.disk.state === 'missing' ? ['文件已移除', 'File missing'] : ['文件不可读取', 'File unreadable'];
      row(list, ['磁盘状态', 'Disk status'], local(availability));
    }
    if (content.backup) stamp(list, ['上次保存前备份', 'Backup before last save'], content.backup);
    body.append(list);
    const actions = element('div', 'pdf-signing-actions');
    let restore: HTMLButtonElement | undefined;
    if (content.backup) {
      const backup = content.backup;
      if (format==='pptx') {
        const area=element('section','pptx-backup-preview');
        area.hidden=true;
        const image=element('img');
        image.alt=local(['上次保存前备份','Backup before last save']);
        const location=element('small','muted');
        const number=element('span');
        let current=1;
        const prev=button(local(['上一页','Previous page']),()=>void load(current-1),'chevron-left');
        const next=button(local(['下一页','Next page']),()=>void load(current+1),'chevron-right');
        const preview=textButton(local(['预览备份','Preview backup']),()=>void load(1),'eye');
        const load=async(page:number)=>{
          preview.disabled=prev.disabled=next.disabled=true;
          try {
            const result=await app.api<{content:{directory:string;page:number;count:number;image:string}}>(
              'document.preview',{...scope,view:'pptx-backup-page',version:backup.version,page},active);
            if (active.aborted) return;
            current=result.content.page;
            image.src='data:image/png;base64,'+result.content.image;
            number.textContent=current+' / '+result.content.count;
            location.textContent=local(['本地备份目录','Local backup directory'])+' · '+result.content.directory;
            area.hidden=false;
            prev.disabled=current===1;
            next.disabled=current===result.content.count;
          } catch(error) {
            if (!active.aborted)status.textContent=error instanceof Error?error.message:String(error);
          } finally {preview.disabled=false}
        };
        const controls=element('div','pdf-signing-actions');
        controls.append(prev,number,next);
        area.append(location,image,controls);
        body.append(area);
        actions.append(preview);
      }
      restore=textButton(local(['恢复备份副本', 'Recover backup copy']), () =>
        saveOfficeVersionCopy(app, scope, source, backupKind, active, async path => {
          dialog.close();
          await opened(path);
        }, backup), 'history');
      actions.append(restore);
    }
    if (format === 'docx' && content.source.kind==='file') {
      const versions=element('div','word-local-versions');
      versions.setAttribute('role','group');
      versions.setAttribute('aria-label',local(['选择预览版本','Select version to preview']));
      const entries: {kind:'backup'|'disk'; title:Caption; file:WordFileVersion}[]=[];
      if (content.backup) entries.push({kind:'backup',title:['上次保存前备份','Backup before last save'],file:content.backup});
      if (content.disk.state==='available') entries.push({kind:'disk',title:['当前磁盘版本','Current disk version'],file:content.disk.file});
      let selected=entries[0];
      const choices=entries.map(entry=>{
        const name=local(entry.title);
        const item=button(name,()=>{
          selected=entry;
          for (const other of choices) other.setAttribute('aria-pressed',String(other===item));
          if(restore)restore.hidden=entry.kind!=='backup';
        });
        item.dataset.wordVersion=entry.kind;
        item.setAttribute('aria-pressed',String(selected===entry));
        const time=entry.file.modifiedAt ? new Date(entry.file.modifiedAt).toLocaleString(app.language) : '';
        item.append(element('small','muted',[time,entry.file.size+' B',entry.file.version.slice(0,12)].filter(Boolean).join(' · ')));
        return item;
      });
      versions.append(...choices);
      if(!content.backup)body.append(element('p','muted',local(['尚无上次保存前的本地备份。','No previous local backup is available.'])));
      if(choices.length){
        body.append(versions);
        let preview:ReturnType<typeof openWordComparison>|undefined;
        active.addEventListener('abort',()=>preview?.dispose(),{once:true});
        actions.prepend(textButton(local(['预览所选版本','Preview selected version']),()=>{
          if(!selected || active.aborted)return;
          const {kind,title,file}=selected;
          preview=openWordComparison(app,{
            title:['本地版本预览','Local version preview'],columns:[['当前编辑稿','Current draft'],title],
            editable:()=>false,
            read:(granularity,signal)=>app.api<WordComparison>('document.preview',{
              ...scope,view:'compare-word-file-version',versionSource:kind,version:file.version,revision:content.revision,granularity,
            },signal),
          });
        },'eye'));
      }
    }
    if (compare && content.conflict && content.disk.state === 'available') {
      const version = content.disk.file.version;
      actions.append(textButton(local(['比对磁盘版本', 'Compare with disk version']), () => {
        dialog.close();
        compare(version);
      }, 'git-compare'));
    }
    if (actions.childElementCount) body.append(actions);
  }).catch(error => {
    if (!active.aborted) status.textContent = error instanceof Error ? error.message : String(error);
  });
  return dialog;
}
