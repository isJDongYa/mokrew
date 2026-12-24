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
import { optionalField } from '@mokrew/contracts/field-values';
import { optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { officePasswordRequiredCode } from '@mokrew/contracts/pdf-protection';
import { pptxModifyPasswordRequiredCode } from '@mokrew/contracts/presentation-protection';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readSavedPath = reader(optional(shape({path: text})), 'document.save');

export type Captioner = (label: Caption) => string;
export function protectionDialog(local: Captioner, className: string, title: Caption, subject: string) {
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

export function secret(label: string) {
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
      }).catch((error: unknown) => {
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

export type Source = { name: string; path?: string; revision: number };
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
      kind: 'save', ...optionalField('path', source.path), name: source.name.replace(/(\.[^.]+)$/u, '-protected$1'),
      ...((typeof scope.workspace === 'string') && { workspace: scope.workspace }),
      title: saveLabel, accept: saveLabel,
      async confirm([path]) {
        saved = readSavedPath(await app.api('document.save', { ...scope, revision: source.revision, path, password: password.value }, active));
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
