import { officePasswordRequiredCode, pdfAccessPermissions, pdfCertificateRequiredCode } from '@mokrew/contracts/pdf-protection';
import type { PdfAccessPermission } from '@mokrew/contracts/pdf-protection';
import { pptxModifyPasswordRequiredCode } from '@mokrew/contracts/presentation-protection';
import type { PdfReadAccess } from '@mokrew/contracts/document-engine';
import { button, element, field, input, textButton } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import { openPathPicker } from './path-picker.js';
import type { Workbench } from './web.js';

type Captioner = (label: Caption) => string;
const permissions: Record<PdfAccessPermission, Caption> = {
  print: ['打印', 'Print'], printHigh: ['高质量打印', 'High-quality printing'],
  copy: ['复制文本和图形', 'Copy text and graphics'], content: ['修改内容', 'Modify contents'],
  annotations: ['添加或修改批注', 'Edit annotations'], form: ['填写表单', 'Fill forms'], assembly: ['重组页面', 'Assemble pages'],
};

function protectionDialog(local: Captioner, className: string, title: Caption, subject: string) {
  const dialog = element('dialog', 'pdf-scan-preview pdf-signing-dialog ' + className);
  const caption = local(title);
  dialog.setAttribute('aria-label', caption);
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', caption), element('small', 'muted', subject));
  const header = element('header');
  header.append(heading, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const body = element('div', 'pdf-signing-body');
  dialog.append(header, body);
  return { dialog, body };
}

function secret(label: string) {
  const control = input(label, '', 'password');
  control.autocomplete = 'off';
  control.maxLength = 4096;
  return control;
}

export function requestDocumentPassword<T>(app: Workbench, name: string, code: string,
  open: (password: string, signal: AbortSignal) => Promise<T>, parent?: AbortSignal): Promise<T | undefined> {
  if (parent?.aborted) return Promise.resolve(undefined);
  const local: Captioner = label => officeLabel(app, label);
  const modifyPresentation = code === pptxModifyPasswordRequiredCode;
  const workbook = /\.(?:xlsx|xlsm|xltx|xltm)$/iu.test(name);
  const presentation = /\.(?:pptx|pptm|potx|potm|ppsx|ppsm)$/iu.test(name);
  const { dialog, body } = modifyPresentation
    ? protectionDialog(local, 'presentation-modify-unlock-dialog', ['解锁演示文稿编辑', 'Unlock presentation editing'], name)
    : code === officePasswordRequiredCode
    ? workbook ? protectionDialog(local, 'workbook-unlock-dialog', ['打开受保护的工作簿', 'Open protected workbook'], name)
      : presentation ? protectionDialog(local, 'presentation-unlock-dialog', ['打开受保护的演示文稿', 'Open protected presentation'], name)
      : protectionDialog(local, 'word-unlock-dialog', ['打开受保护的 Word 文档', 'Open protected Word document'], name)
    : protectionDialog(local, 'pdf-unlock-dialog', ['打开受保护的 PDF', 'Open protected PDF'], name);
  const label = local(modifyPresentation ? ['修改密码', 'Modify password'] : ['打开密码', 'Open password']);
  const password = secret(label);
  const status = element('p', 'muted');
  status.setAttribute('role', 'status');
  const form = element('form', 'pdf-signing-form');
  const controller = new AbortController();
  const submit = textButton(local(['解锁', 'Unlock']), () => form.requestSubmit(), 'unlock', 'primary-button');
  form.append(field(label, password), status, submit);
  body.append(form);
  return new Promise(resolve => {
    let unlocked: T | undefined;
    form.addEventListener('submit', event => {
      event.preventDefault();
      if (submit.disabled) return;
      submit.disabled = true;
      status.textContent = '';
      void open(password.value, controller.signal).then(result => {
        if (controller.signal.aborted) return;
        unlocked = result;
        dialog.close();
      }).catch(error => {
        if (controller.signal.aborted) return;
        status.textContent = error instanceof Error && 'code' in error && error.code === code
          ? local(['密码不正确，请重试。', 'Incorrect password. Try again.']) : error instanceof Error ? error.message : String(error);
        password.select();
      }).finally(() => { submit.disabled = false });
    });
    dialog.addEventListener('close', () => {
      controller.abort();
      password.value = '';
      dialog.remove();
      resolve(unlocked);
    }, { once: true });
    parent?.addEventListener('abort', () => {
      controller.abort();
      dialog.close();
    }, { once: true, signal: controller.signal });
    document.body.append(dialog);
    dialog.showModal();
    password.focus();
  });
}

type Source = { name: string; path?: string; revision: number };
type Protection = { encrypted: boolean; certificateEncrypted?: boolean; access?: PdfReadAccess;
  protection?:{restricted:Record<string,string>} };

export function requestPdfCertificate<T>(app: Workbench, name: string, workspace: string | undefined,
  open: (path: string, password: string, signal: AbortSignal) => Promise<T>): Promise<T | undefined> {
  const local: Captioner = label => officeLabel(app, label);
  const { dialog, body } = protectionDialog(local, 'pdf-certificate-unlock-dialog', ['打开证书加密的 PDF', 'Open certificate-encrypted PDF'], name);
  const form = element('form', 'pdf-signing-form');
  const status = element('p', 'muted');
  status.setAttribute('role', 'status');
  const passwordLabel = local(['PKCS #12 密码', 'PKCS #12 password']);
  const password = secret(passwordLabel);
  password.setAttribute('aria-label', passwordLabel);
  const select = local(['选择收件人身份（.p12 或 .pfx）', 'Choose recipient identity (.p12 or .pfx)']);
  const controller = new AbortController();
  let path = '';
  const picker = textButton(select, () => {
    let chosen = '';
    openPathPicker(app, { kind:'file', workspace, title:select, accept:app.tr('confirm'),
      async confirm([candidate]) {
        if (!/\.p(?:12|fx)$/iu.test(candidate)) throw new Error(select);
        chosen = candidate;
      },
      accepted() {
        path = chosen;
        picker.querySelector('.recipient-file')?.remove();
        picker.append(element('span', 'recipient-file', ' · ' + (path.split(/[\\/]/u).at(-1) ?? '')));
        submit.disabled = false;
        password.focus();
      },
    });
  }, 'file-key');
  const submit = textButton(local(['解锁', 'Unlock']), () => form.requestSubmit(), 'unlock', 'primary-button');
  submit.disabled = true;
  form.append(picker, field(passwordLabel, password), status, submit);
  body.append(form);
  return new Promise(resolve => {
    let unlocked: T | undefined;
    form.addEventListener('submit', event => {
      event.preventDefault();
      if (submit.disabled || !path) return;
      picker.disabled = submit.disabled = true;
      status.textContent = '';
      void open(path, password.value, controller.signal).then(result => {
        unlocked = result;
        dialog.close();
      }).catch(error => {
        if (controller.signal.aborted) return;
        status.textContent = error instanceof Error && 'code' in error && error.code === pdfCertificateRequiredCode
          ? local(['无法用此身份解锁，请检查收件人身份和密码。', 'This identity could not unlock the PDF. Check the recipient identity and password.'])
          : error instanceof Error ? error.message : String(error);
        password.select();
      }).finally(() => { picker.disabled = submit.disabled = false });
    });
    dialog.addEventListener('close', () => {
      controller.abort();
      path = password.value = '';
      dialog.remove();
      resolve(unlocked);
    }, { once:true });
    document.body.append(dialog);
    dialog.showModal();
  });
}

export function openOfficePackageProtection(app: Workbench, scope: Record<string, unknown>, source: Source,
  signal: AbortSignal, openSaved: (path: string) => Promise<void>, format: 'docx' | 'xlsx' | 'pptx' = 'docx'): HTMLDialogElement | undefined {
  if (signal.aborted || document.querySelector('.office-package-protection[open]')) return;
  const local: Captioner = label => officeLabel(app, label);
  const [prefix, title]: [string, Caption] = format === 'xlsx' ? ['workbook', ['保护工作簿副本', 'Protect a workbook copy']]
    : format === 'pptx' ? ['presentation', ['保护演示文稿副本', 'Protect a presentation copy']]
      : ['word', ['保护 Word 副本', 'Protect a Word copy']];
  const { dialog, body } = protectionDialog(local, prefix + '-protection-dialog office-package-protection', title, source.name);
  const form = element('form', 'pdf-signing-form');
  const status = element('p', 'muted');
  status.setAttribute('role', 'status');
  const passwordLabel = local(['新打开密码', 'New open password']);
  const confirmLabel = local(['重复打开密码', 'Repeat open password']);
  const password = secret(passwordLabel);
  const confirmation = secret(confirmLabel);
  password.maxLength = confirmation.maxLength = 255;
  const controller = new AbortController();
  const active = AbortSignal.any([signal, controller.signal]);
  const saveLabel = local(['保存受保护副本', 'Save protected copy']);
  const save = textButton(saveLabel, () => form.requestSubmit(), 'save', 'primary-button');
  form.append(field(passwordLabel, password), field(confirmLabel, confirmation), status, save);
  form.addEventListener('submit', event => {
    event.preventDefault();
    if (!password.value || password.value !== confirmation.value) {
      status.textContent = local(['请填写相同的两次密码。', 'Enter the same password twice.']);
      (!password.value ? password : confirmation).focus();
      return;
    }
    status.textContent = '';
    let saved: { path: string } | undefined;
    openPathPicker(app, {
      kind: 'save', path: source.path, name: source.name.replace(/(\.[^.]+)$/u, '-protected$1'),
      workspace: typeof scope.workspace === 'string' ? scope.workspace : undefined,
      title: saveLabel, accept: saveLabel,
      async confirm([path]) {
        saved = await app.api('document.save', { ...scope, revision: source.revision, path, password: password.value }, active);
      },
      async accepted() { if (saved) { dialog.close(); await openSaved(saved.path) } },
    });
  });
  body.append(form);
  const remove = () => {
    controller.abort();
    password.value = confirmation.value = '';
    dialog.remove();
  };
  signal.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', remove); remove() }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
  password.focus();
  return dialog;
}

export function openPdfProtection(app: Workbench, scope: Record<string, unknown>, source: Source, state: Protection,
  signal: AbortSignal, openSaved: (path: string) => Promise<void>): void {
  if (signal.aborted || document.querySelector('.pdf-protection-dialog[open]')) return;
  const local: Captioner = label => officeLabel(app, label);
  const { dialog, body } = protectionDialog(local, 'pdf-protection-dialog', ['PDF 保护设置', 'PDF protection settings'], source.name);
  body.append(element('p','pdf-output-purpose',local(['设置打开凭据或限制后续编辑与打印。权限由阅读器执行，加密不会完成定稿、清理或脱敏。',
    'Set access credentials or restrict editing and printing in supporting readers. Encryption does not finalize, clean or redact a document.'])
    +' · '+source.name.replace(/\.pdf$/iu,'')+'-protected.pdf'));
  const form = element('form', 'pdf-signing-form');
  const status = element('p', 'muted');
  status.setAttribute('role', 'status');
  if (state.access) {
    const access = state.access;
    const role = access.authenticatedAs === 'owner' ? local(['所有者权限', 'Owner access']) : local(['用户权限', 'User access']);
    const cipher = access.method === 'AESV3' || access.method === 'AESV2' ? `AES-${access.keyLengthBits}` : access.method;
    const summary = element('p', 'muted', `${role} · ${cipher}`);
    summary.dataset.pdfCredentialRole = access.authenticatedAs;
    form.append(summary);
    if (state.protection?.restricted.fill==='owner-required') {
      form.append(element('p','muted',local(['文件允许填写表单。要保存加密表单的修改，请使用所有者权限重新打开。',
        'This file allows form filling. Reopen with owner access to save changes to the encrypted form.'])));
    }
  }
  if (state.certificateEncrypted) {
    const algorithm = state.access?.keyLengthBits === 128 ? 'AES-128' : 'AES-256';
    form.append(element('p', 'muted', local([`保护方式 · 收件人证书（${algorithm}）`, `Protection · Recipient certificates (${algorithm})`])));
    body.append(form);
    const close = () => dialog.remove();
    signal.addEventListener('abort', close, { once:true });
    dialog.addEventListener('close', () => { signal.removeEventListener('abort', close); close() }, { once:true });
    document.body.append(dialog);
    dialog.showModal();
    return;
  }
  const currentLabel = local(['当前所有者密码', 'Current owner password']);
  const userLabel = local(['新打开密码（可选）', 'New open password (optional)']);
  const ownerLabel = local(['新所有者密码', 'New owner password']);
  const current = secret(currentLabel), user = secret(userLabel), owner = secret(ownerLabel);
  if (state.encrypted) form.append(field(currentLabel, current));
  const methodLabel = local(['保护方式', 'Protection method']);
  const method = element('select', 'office-select');
  method.setAttribute('aria-label', methodLabel);
  method.add(new Option(local(['密码（AES-256）', 'Passwords (AES-256)']), 'password'));
  method.add(new Option(local(['收件人证书（AES-256）', 'Recipient certificates (AES-256)']), 'certificate'));
  const userField = field(userLabel, user), ownerField = field(ownerLabel, owner);
  let recipients: string[] = [];
  const recipientLabel = local(['选择收件人证书…', 'Choose recipient certificates…']);
  const workspace = typeof scope.workspace === 'string' ? scope.workspace : undefined;
  const recipientSummary = element('span', 'muted');
  const recipientPicker = textButton(recipientLabel, () => {
    let selected: string[] = [];
    openPathPicker(app, { kind:'file', multiple:true, workspace, title:recipientLabel, accept:app.tr('confirm'),
      async confirm(paths) {
        if (paths.length > 32 || paths.some(path => !/\.(?:cer|crt|der|pem)$/iu.test(path)))
          throw new Error(local(['请选择 1 至 32 个公开证书文件。', 'Choose one to 32 public certificate files.']));
        selected = [...paths];
      },
      accepted() {
        recipients = selected;
        recipientSummary.textContent = recipients.map(path => path.split(/[\\/]/u).at(-1)).join('、');
        syncPolicy();
      },
    });
  }, 'file-key');
  const recipientField = element('div', 'pdf-recipient-certificate-field');
  recipientField.append(recipientPicker, recipientSummary);
  form.append(field(methodLabel, method), userField, ownerField, recipientField);
  const selection = new Set(state.access?.permissions ?? pdfAccessPermissions);
  const controls = new Map<PdfAccessPermission, HTMLInputElement>();
  const group = element('fieldset', 'pdf-permission-fields');
  group.append(element('legend', '', local(['用户权限', 'User permissions'])));
  for (const key of pdfAccessPermissions) {
    const caption = local(permissions[key]);
    const checkbox = input(caption, '', 'checkbox');
    checkbox.checked = selection.has(key);
    controls.set(key, checkbox);
    group.append(checkLabel(checkbox, caption));
  }
  const metadataLabel = local(['加密文档元数据', 'Encrypt document metadata']);
  const metadata = input(metadataLabel, '', 'checkbox');
  metadata.checked = state.access?.encryptMetadata ?? true;
  const print = controls.get('print')!, high = controls.get('printHigh')!;
  const policy = element('section', 'pdf-protection-policy');
  policy.setAttribute('aria-label', local(['保存加密策略', 'Encryption policy to save']));
  const policySummary = element('p', 'muted');
  policySummary.setAttribute('aria-live', 'polite');
  policy.append(element('strong', '', local(['加密策略 · AES-256', 'Encryption policy · AES-256'])), policySummary);
  const selectedPermissions = () => [...controls].flatMap(([key, control]) => control.checked ? [key] : []);
  const syncPrint = () => { high.disabled = !print.checked; if (high.disabled) high.checked = false };
  const syncPolicy = () => {
    const byCertificate = method.value === 'certificate';
    userField.hidden = ownerField.hidden = byCertificate;
    recipientField.hidden = !byCertificate;
    const allowed = selectedPermissions().map(key => local(permissions[key])).join('、');
    const open = byCertificate ? local(['打开需收件人证书和私钥', 'Opens with a recipient certificate and private key'])
      : user.value ? local(['打开需密码', 'Open password required']) : local(['可直接打开', 'Opens without a password']);
    const metadataPolicy = metadata.checked ? local(['加密元数据', 'Metadata encrypted']) : local(['元数据可读取', 'Metadata remains readable']);
    policySummary.textContent = [open, metadataPolicy, allowed || local(['未授予额外用户权限', 'No additional user permissions'])].join(' · ');
  };
  print.addEventListener('change', syncPrint);
  form.addEventListener('change', syncPolicy);
  user.addEventListener('input', syncPolicy);
  syncPrint();
  syncPolicy();
  const controller = new AbortController();
  const active = AbortSignal.any([signal, controller.signal]);
  const save = textButton(local(['保存受保护副本', 'Save protected copy']), saveCopy, 'save', 'primary-button');
  if(state.encrypted){
    const canRemove=state.access?.authenticatedAs==='owner';
    const remove=textButton(local(['移除密码保护…','Remove password protection…']),saveWithoutPassword,'unlock');
    remove.disabled=!canRemove;
    const notice=element('p','muted',canRemove
      ?local(['输入当前所有者密码后，可另存任何人都能打开的未加密副本。原件的密码和权限保留。','Enter the current owner password to save a copy anyone can open. The original keeps its password and permissions.'])
      :local(['移除密码保护前，请使用所有者密码重新打开原 PDF。','Reopen the original PDF with its owner password to remove password protection.']));
    notice.id='pdf-remove-password-notice';
    remove.setAttribute('aria-describedby',notice.id);
    current.parentElement!.after(notice,remove);
  }
  form.append(group, checkLabel(metadata, metadataLabel), policy, status, save);
  form.addEventListener('submit', event => { event.preventDefault(); saveCopy() });
  body.append(form);

  function saveWithoutPassword() {
    if(!state.encrypted||state.access?.authenticatedAs!=='owner')return;
    if(!current.value){
      status.textContent=local(['请输入当前所有者密码。','Enter the current owner password.']);
      current.focus();
      return;
    }
    status.textContent='';
    let saved:{path:string}|undefined;
    const title=local(['保存未加密副本','Save unencrypted copy']);
    openPathPicker(app,{
      kind:'save',workspace,path:source.path,name:source.name.replace(/\.pdf$/iu,'')+'-unprotected.pdf',
      title,accept:title,
      async confirm([path]){
        saved=await app.api('document.pdfProtect',{
          ...scope,revision:source.revision,path,method:'remove-password',currentPassword:current.value,
        },active);
      },
      async accepted(){if(saved){dialog.close();await openSaved(saved.path)}},
    });
  }

  function saveCopy() {
    const byCertificate = method.value === 'certificate';
    if (!byCertificate && !owner.value || state.encrypted && !current.value) {
      status.textContent = local(['请填写所需的所有者密码。', 'Enter the required owner passwords.']);
      (state.encrypted && !current.value ? current : owner).focus();
      return;
    }
    if (byCertificate && !recipients.length) {
      status.textContent = local(['请先选择收件人公开证书。', 'Choose the recipients’ public certificates.']);
      recipientPicker.focus();
      return;
    }
    status.textContent = '';
    const settings = { ...(state.encrypted ? { currentPassword:current.value } : {}),
      ...(byCertificate ? {method:'certificate',recipients} : {userPassword:user.value,ownerPassword:owner.value}),
      encryptMetadata:metadata.checked, permissions:selectedPermissions() };
    let saved: { path: string } | undefined;
    openPathPicker(app, {
      kind: 'save', path: source.path, name: source.name.replace(/\.pdf$/iu, '') + '-protected.pdf',
      workspace,
      title: local(['保存受保护副本', 'Save protected copy']), accept: local(['保存受保护副本', 'Save protected copy']),
      async confirm([path]) {
        saved = await app.api('document.pdfProtect', {
          ...scope, revision: source.revision, path, ...settings,
        }, active);
      },
      async accepted() { if (saved) { dialog.close(); await openSaved(saved.path) } },
    });
  }
  const remove = () => {
    controller.abort();
    for (const control of [current, user, owner]) control.value = '';
    dialog.remove();
  };
  signal.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', remove); remove() }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
}

function checkLabel(checkbox: HTMLInputElement, label: string) {
  const control = element('label', 'pdf-permission-option');
  control.append(checkbox, document.createTextNode(label));
  return control;
}
