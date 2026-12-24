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
import { choice, finite, flag, list, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import type { PdfSigningCertificate, PdfSigningTargets } from '@mokrew/contracts/document-engine';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readSaved = reader(shape<Saved>({ path: text, name: text }), 'signed file');
const isCertificate = shape<PdfSigningCertificate>({
  id: text, label: text, removalPending: optional(choice(true)), fingerprint: text, subject: text,
  issuer: text, validFrom: text, validUntil: text, algorithm: choice('RSA', 'EC'),
});
const readCertificates = reader(list(isCertificate), 'certificates');
const readTargets = reader(shape<PdfSigningTargets>({
  source: optional(shape({revision: finite, dirty: flag, sha256: text, size: finite})),
  fields: list(shape({
    id: text, label: text, staticDocumentCheck: optional(flag),
    seed: optional(shape({
      reasons: optional(strings), certification: optional(choice(0, 2, 1, 3)),
      timestampAuthority: optional(text), credentialEnrollment: optional(text),
      signaturePolicy: optional(shape({
        oid: text, confirmation: text, digest: optional(shape({algorithm: text, value: text})),
        commitments: strings, commitmentRequired: flag,
      })),
    })),
  })),
  canCertify: flag, canTimestamp: optional(flag), reason: optional(text),
}), 'document.pdfSigningTargets');

type Source = { name: string; path?: string; revision: number };
type Saved = { path: string; name: string };
const usable = (certificate: PdfSigningCertificate) => {
  const now = Date.now();
  return !certificate.removalPending && Date.parse(certificate.validFrom) <= now && now <= Date.parse(certificate.validUntil);
};

export async function openPdfSigning(app: Workbench, scope: Record<string, unknown>, source: Source,
  signal: AbortSignal, openSaved: (path: string) => Promise<void>): Promise<void> {
  if (document.querySelector('.pdf-signing-dialog[open]')) return;
  const [targets, initial] = await Promise.all([
    app.api('document.pdfSigningTargets', { ...scope, revision: source.revision }, signal).then(readTargets),
    app.api('document.pdfSigningCertificates', {}, signal).then(readCertificates),
  ]);
  signal.throwIfAborted();
  if (document.querySelector('.pdf-signing-dialog[open]')) return;

  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  let certificates = initial;
  let selectedCertificate = initial.find(usable)?.id ?? initial[0]?.id ?? '';
  const request = new AbortController();
  const active = AbortSignal.any([signal, request.signal]);
  const dialog = element('dialog', 'pdf-scan-preview pdf-signing-dialog');
  const title = local('PDF 签署', 'Sign PDF');
  dialog.setAttribute('aria-label', title);
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', title), element('small', 'muted', source.name));
  if (targets.source) {
    const revision=targets.source;
    const note=element('small','muted',
      (revision.dirty ? local('包含未保存的修改','Includes unsaved changes') : local('已保存版本','Saved revision'))+
      ' · '+local('修订 ','Revision ')+revision.revision+' · SHA-256 '+revision.sha256.slice(0,12));
    note.title=revision.sha256;
    heading.append(note);
  }
  const header = element('header');
  header.append(heading, button(local('关闭', 'Close'), () => dialog.close(), 'x'));

  const toolbar = element('nav', 'pdf-signing-navigation');
  const signTab = textButton(local('签名设置', 'Signature setup'), () => show('sign'), 'signature');
  const stampTab = textButton(local('文档时间戳', 'Document timestamp'), () => show('stamp'), 'clock-3');
  const manageTab = textButton(local('证书管理', 'Certificates'), () => show('manage'), 'badge-check');
  toolbar.append(signTab, stampTab, manageTab);
  const body = element('div', 'pdf-signing-body');

  const sign = element('form', 'pdf-signing-form');
  const which = select(local('签名证书', 'Signing certificate'), []);
  const where = select(local('签名域', 'Signature field'), targets.fields.map(item => [item.id, item.label]));
  const kind = select(local('签名类型', 'Signature type'), [
    ['approval', local('批准签名', 'Approval signature')],
    ...(targets.canCertify ? [['certification', local('认证签名', 'Certification signature')] as const] : []),
  ]);
  const permission = select(local('认证权限', 'Certification permissions'), [
    ['1', local('禁止修改文档', 'Prohibit document changes')],
    ['2', local('允许填表、使用页面模板和添加签名', 'Allow form fill, page templates, and signing')],
    ['3', local('同时允许修改批注', 'Also allow annotation changes')],
  ]);
  permission.value = '2';
  const permissionField = field(local('认证权限', 'Certification permissions'), permission);
  permissionField.hidden = true;
  const reason = input(local('签名原因（可选）', 'Signing reason (optional)'));
  reason.maxLength = 240;
  const reasonField = field(local('签名原因', 'Reason'), reason);
  const requiredReason = select(local('签名原因', 'Signing reason'), []);
  const requiredReasonField = field(local('签名原因', 'Reason'), requiredReason);
  const policyField = element('fieldset', 'pdf-signing-policy');
  const policyOid = element('code');
  const policyDigest = element('p', 'muted');
  const commitmentLabel = local('承诺类型', 'Commitment type');
  const commitment = select(commitmentLabel, []);
  const commitmentField = field(commitmentLabel, commitment);
  const allowPolicyLabel = local('我已核对并接受此签名策略', 'I have reviewed and accept this signature policy');
  const allowPolicy = element('input');
  allowPolicy.type = 'checkbox';
  allowPolicy.setAttribute('aria-label', allowPolicyLabel);
  const policyConfirmation = element('label', 'pdf-signing-policy-confirmation');
  policyConfirmation.append(allowPolicy, allowPolicyLabel);
  policyField.append(element('legend', '', local('签名策略', 'Signature policy')), policyOid, policyDigest,
    commitmentField, policyConfirmation);
  commitment.addEventListener('change', syncSign);
  allowPolicy.addEventListener('change', syncSign);
  const credentialEnrollment = element('details', 'pdf-signing-enrollment');
  const enrollmentAddress = element('p', 'muted');
  const enrollmentOpen = textButton(local('打开证书注册网站', 'Open certificate enrollment site'), () => {
    const address = fieldSeed()?.credentialEnrollment;
    if (address) window.open(address, '_blank', 'noopener,noreferrer');
  }, 'external-link');
  credentialEnrollment.append(element('summary','',local('申请签名证书', 'Enroll for a signing certificate')),
    element('p','muted',local('如果没有符合要求的证书，可访问签名域提供的注册网站。',
      'If you do not have a matching certificate, you can visit the enrollment site specified by the signature field.')),
    enrollmentAddress,enrollmentOpen);
  const formatLabel = local('批准签名格式', 'Approval signature format');
  const format = select(formatLabel, [['cades', 'CAdES']]);
  const staticFormat = new Option(local('CMS 与 PDF/SigQ 1-A 静态检查', 'CMS with PDF/SigQ 1-A static check'), 'sigq');
  format.add(staticFormat);
  const formatField = field(formatLabel, format);
  const password = secret(local('签名证书密码', 'Signing certificate password'));
  const timestamp = input(local('HTTPS 时间戳服务地址', 'HTTPS timestamp authority URL'), '', 'url');
  timestamp.placeholder = 'https://';
  timestamp.maxLength = 2048;
  const timestampOptions = element('details', 'pdf-signing-timestamp');
  const timestampSummary = element('summary', '', local('时间戳（可选）', 'Timestamp (optional)'));
  const timestampFromDocument = textButton(local('使用签名域指定的地址', 'Use the address specified by the signature field'), () => {
    const address = fieldSeed()?.timestampAuthority;
    if (address) timestamp.value = address;
    syncFormat();
  }, 'clock-3');
  timestampOptions.append(timestampSummary,
    field(local('HTTPS 时间戳服务地址', 'HTTPS timestamp authority URL'), timestamp),
    timestampFromDocument,
    element('p', 'muted', local('向指定服务发送签名摘要，验证回执后保存副本。',
      'Sends a signature digest to the specified service and verifies the receipt before saving.')));
  const noTarget = element('p', 'muted', targets.reason ?? local('此 PDF 没有可签署的签名域。', 'This PDF has no available signature fields.'));
  noTarget.hidden = targets.fields.length > 0;
  const signStatus = element('p', 'muted');
  signStatus.setAttribute('role', 'status');
  const save = textButton(local('保存签名副本', 'Save signed copy'), () => saveSignedCopy(), 'save', 'primary-button');
  sign.append(noTarget, field(local('签名证书', 'Signing certificate'), which), field(local('签名域', 'Signature field'), where),
    field(local('签名类型', 'Signature type'), kind), permissionField, formatField, reasonField, requiredReasonField, policyField,
    field(local('签名证书密码', 'Signing certificate password'), password), credentialEnrollment, timestampOptions, signStatus, save);
  kind.addEventListener('change', () => { permissionField.hidden = kind.value !== 'certification'; syncFormat() });
  format.addEventListener('change', syncFormat);
  timestamp.addEventListener('input', syncFormat);
  where.addEventListener('change', syncField);
  which.addEventListener('change', () => { selectedCertificate = which.value; password.value = ''; syncSign() });
  sign.addEventListener('submit', event => { event.preventDefault(); if (!save.disabled) saveSignedCopy() });

  const archive = element('form', 'pdf-signing-form');
  const authorityLabel = local('HTTPS 时间戳服务地址', 'HTTPS timestamp authority URL');
  const archiveAuthority = input(authorityLabel, '', 'url');
  archiveAuthority.required = true;
  archiveAuthority.maxLength = 2048;
  archiveAuthority.placeholder = 'https://';
  const saveTimestamp = textButton(local('保存时间戳副本', 'Save timestamped copy'), saveTimestampedCopy, 'save', 'primary-button');
  archiveAuthority.disabled = saveTimestamp.disabled = targets.canTimestamp !== true;
  archive.append(element('p', 'muted', targets.canTimestamp
    ? local('为整个 PDF 修订申请文档时间戳。指定服务只收到该修订的摘要。', 'Request a document timestamp for the full PDF revision. The authority receives only its digest.')
    : local('需要未加密的 PDF 2.0 或已声明 PAdES 的 PDF 1.7。', 'Requires an unencrypted PDF 2.0 or a PDF 1.7 with a PAdES extension.')),
    field(authorityLabel, archiveAuthority), saveTimestamp);
  archive.addEventListener('submit', event => { event.preventDefault(); saveTimestampedCopy() });

  const manager = element('section', 'pdf-signing-form');
  const listing = select(local('已导入的证书', 'Imported certificates'), []);
  const label = input(local('证书名称', 'Certificate name'));
  label.maxLength = 120;
  const details = element('dl', 'pdf-certificate-details');
  const hint = element('p', 'muted');
  hint.setAttribute('role', 'status');
  const picker = textButton(local('导入 PKCS #12', 'Import PKCS #12'), importCertificate, 'file-up');
  const rename = textButton(local('保存证书名称', 'Save certificate name'), () => app.act(async () => {
    certificates = readCertificates(await app.api('document.pdfSigningRename', { certificate: listing.value, label: label.value }, active));
    paint(); hint.textContent = local('证书名称已更新', 'Certificate name updated');
  }), 'check');
  const confirm = element('div', 'pdf-signing-delete');
  confirm.hidden = true;
  const remove = textButton(local('移除证书', 'Remove certificate'), () => { confirm.hidden = false }, 'trash-2');
  confirm.append(element('span', 'muted', local('移除此证书的本地凭据？', 'Remove this certificate and its local credentials?')),
    textButton(local('取消移除', 'Cancel removal'), () => { confirm.hidden = true }, 'x'),
    textButton(local('确认移除', 'Confirm removal'), () => app.act(async () => {
      const id = listing.value;
      certificates = readCertificates(await app.api('document.pdfSigningRemove', { certificate: id }, active));
      paint(); hint.textContent = local('证书已移除', 'Certificate removed');
    }), 'trash-2'));
  const certActions = element('div', 'pdf-signing-actions');
  certActions.append(picker, rename, remove);
  manager.append(field(local('已导入的证书', 'Imported certificates'), listing), details,
    field(local('证书名称', 'Certificate name'), label), certActions, confirm, hint);
  listing.addEventListener('change', () => { selectedCertificate = listing.value; paint() });

  function select(label: string, options: readonly (readonly [string, string])[]) {
    const control = element('select');
    control.setAttribute('aria-label', label);
    for (const [value, caption] of options) control.add(new Option(caption, value));
    return control;
  }

  function currentField() { return targets.fields.find(item=>item.id===where.value) }
  function fieldSeed() { return currentField()?.seed }

  function syncFormat() {
    const available = currentField()?.staticDocumentCheck === true && kind.value === 'approval';
    formatField.hidden = !available;
    staticFormat.disabled = !available || Boolean(timestamp.value.trim());
    if (staticFormat.disabled) format.value = 'cades';
    timestampOptions.hidden = timestamp.disabled = format.value === 'sigq';
  }

  let previousTimestamp: string | undefined;
  function syncField() {
    const seed = fieldSeed();
    const policy = seed?.certification;
    kind.disabled = policy !== undefined;
    permission.disabled = Boolean(policy);
    if (policy !== undefined) kind.value = policy ? 'certification' : 'approval';
    if (policy) permission.value = String(policy);
    permissionField.hidden = kind.value !== 'certification';
    reasonField.hidden = seed?.reasons !== undefined;
    requiredReasonField.hidden = requiredReason.disabled = !seed?.reasons?.length;
    requiredReason.required = Boolean(seed?.reasons?.length);
    requiredReason.replaceChildren(new Option(local('请选择签名原因', 'Choose a signing reason'), ''),
      ...(seed?.reasons ?? []).map(value=>new Option(value,value)));
    const address = seed?.timestampAuthority;
    if (previousTimestamp && previousTimestamp !== address) timestamp.value = '';
    previousTimestamp = address;
    timestamp.required = Boolean(address);
    timestamp.placeholder = address ?? 'https://';
    timestampFromDocument.hidden = !address;
    if (address) timestampOptions.open = true;
    timestampSummary.textContent = address ? local('时间戳（必填）', 'Timestamp (required)') : local('时间戳（可选）', 'Timestamp (optional)');
    const enrollment = seed?.credentialEnrollment;
    if (enrollmentAddress.textContent !== (enrollment ?? '')) credentialEnrollment.open = false;
    credentialEnrollment.hidden = !enrollment;
    enrollmentAddress.textContent = enrollment ?? '';
    const signaturePolicy = seed?.signaturePolicy;
    policyField.hidden = !signaturePolicy;
    policyOid.textContent = signaturePolicy?.oid ?? '';
    policyDigest.textContent = signaturePolicy?.digest
      ? signaturePolicy.digest.algorithm + ' ' + signaturePolicy.digest.value
      : local('该签名域未提供策略摘要。', 'This signature field does not provide a policy digest.');
    commitmentField.hidden = commitment.disabled = !signaturePolicy?.commitments.length;
    commitment.required = Boolean(signaturePolicy?.commitmentRequired);
    commitment.replaceChildren(new Option(commitment.required
      ? local('请选择承诺类型', 'Choose a commitment type') : local('不指定', 'None specified'), ''),
    ...(signaturePolicy?.commitments ?? []).map(value => new Option(value, value)));
    allowPolicy.checked = false;
    syncFormat();
    syncSign();
  }

  function secret(label: string) {
    const control = input(label, '', 'password');
    control.autocomplete = 'off';
    control.maxLength = 4096;
    return control;
  }

  function show(tab: 'sign' | 'stamp' | 'manage') {
    sign.hidden = tab !== 'sign';
    archive.hidden = tab !== 'stamp';
    manager.hidden = tab !== 'manage';
    signTab.setAttribute('aria-pressed', String(tab === 'sign'));
    stampTab.setAttribute('aria-pressed', String(tab === 'stamp'));
    manageTab.setAttribute('aria-pressed', String(tab === 'manage'));
    if (tab !== 'sign') password.value = '';
    paint();
  }

  function syncSign() {
    save.disabled = targets.fields.length === 0 || !which.value ||
      Boolean(fieldSeed()?.signaturePolicy && (!allowPolicy.checked || commitment.required && !commitment.value));
    signStatus.textContent = which.value ? '' : local('导入并选择可用于签署的证书。', 'Import and select a certificate for signing.');
  }

  function paint() {
    confirm.hidden = true;
    hint.textContent = '';
    const selected = certificates.find(item => item.id === selectedCertificate) ?? certificates[0];
    selectedCertificate = selected?.id ?? '';
    listing.replaceChildren(...certificates.map(item => new Option(item.label, item.id)));
    listing.value = selectedCertificate;
    label.value = selected?.label ?? '';
    details.replaceChildren();
    if (selected) {
      const rows = [
        [local('证书主体', 'Subject'), selected.subject], [local('签发者', 'Issuer'), selected.issuer],
        [local('生效时间', 'Valid from'), selected.validFrom], [local('到期时间', 'Valid until'), selected.validUntil],
        [local('算法', 'Algorithm'), selected.algorithm], [local('SHA-256 指纹', 'SHA-256 fingerprint'), selected.fingerprint],
      ];
      for (const [caption, value] of rows) details.append(element('dt', 'muted', caption), element('dd', '', value));
      if (selected.removalPending) hint.textContent = local('凭据移除尚未完成，可重试。', 'Credential removal is pending. You can retry.');
      else if (!usable(selected)) hint.textContent = local('证书不在有效期内。', 'The certificate is outside its validity period.');
    } else hint.textContent = local('还没有导入的签名证书。', 'No signing certificates have been imported.');
    label.disabled = rename.disabled = !selected || Boolean(selected.removalPending);
    remove.disabled = !selected;
    const ready = certificates.filter(usable);
    which.replaceChildren(...ready.map(item => new Option(item.label, item.id)));
    which.value = ready.find(item => item.id === selectedCertificate)?.id ?? ready[0]?.id ?? '';
    syncSign();
  }

  function importCertificate() {
    const prompt = local('PKCS #12 文件密码', 'PKCS #12 file password');
    const unlock = secret(prompt);
    const extra = field(prompt, unlock);
    openPathPicker(app, {
      kind: 'file', ...((typeof scope.workspace === 'string') && { workspace: scope.workspace }),
      title: local('选择 PKCS #12 证书文件', 'Choose a PKCS #12 certificate file'),
      accept: local('导入证书', 'Import certificate'), extra,
      async confirm([path]) {
        certificates = readCertificates(await app.api('document.pdfSigningImport', { ...scope, path, password: unlock.value }, active));
        unlock.value = '';
      },
      accepted() {
        const fresh = certificates.at(-1);
        if (fresh) selectedCertificate = fresh.id;
        paint();
        hint.textContent = local('证书列表已更新', 'Certificate list updated');
      },
    });
    extra.closest('dialog')?.addEventListener('close', () => { unlock.value = '' }, { once: true });
  }

  function saveSignedCopy() {
    if (save.disabled || !requiredReason.reportValidity() || !timestamp.reportValidity()) return;
    const staticDocumentCheck = format.value === 'sigq';
    const timestampAuthority = timestamp.value.trim();
    const approvedSignaturePolicy = allowPolicy.checked ? fieldSeed()?.signaturePolicy?.confirmation : undefined;
    const signatureCommitment = approvedSignaturePolicy ? commitment.value : '';
    const signingReason = reasonField.hidden ? requiredReason.value : reason.value.trim();
    let saved: Saved | undefined;
    openPathPicker(app, {
      kind: 'save', ...optionalField('path', source.path), name: source.name.replace(/\.pdf$/iu, '') + '-signed.pdf',
      ...((typeof scope.workspace === 'string') && { workspace: scope.workspace }),
      title: local('保存签名 PDF 副本', 'Save signed PDF copy'), accept: local('保存签名副本', 'Save signed copy'),
      async confirm([path]) {
        saved = readSaved(await app.api('document.pdfSign', {
          ...scope, revision: source.revision, sourceSha256:targets.source?.sha256, certificate: which.value, field: where.value, kind: kind.value,
          ...(kind.value === 'certification' ? { permission: Number(permission.value) } : {}),
          ...(staticDocumentCheck ? { staticDocumentCheck } : {}),
          ...(signingReason ? { reason: signingReason } : {}),
          ...(approvedSignaturePolicy ? { approvedSignaturePolicy } : {}),
          ...(signatureCommitment ? { signatureCommitment } : {}),
          ...(timestampAuthority ? { timestampAuthority } : {}), password: password.value, path,
        }, active));
      },
      async accepted() {
        if (!saved) return;
        dialog.close();
        await openSaved(saved.path);
      },
    });
  }

  function saveTimestampedCopy() {
    if (saveTimestamp.disabled || !archiveAuthority.reportValidity()) return;
    const timestampAuthority = archiveAuthority.value.trim();
    let saved: Saved | undefined;
    openPathPicker(app, {
      kind: 'save', ...optionalField('path', source.path), name: source.name.replace(/\.pdf$/iu, '') + '-timestamped.pdf',
      ...((typeof scope.workspace === 'string') && { workspace: scope.workspace }),
      title: local('保存带文档时间戳的副本', 'Save document timestamp copy'),
      accept: local('保存时间戳副本', 'Save timestamped copy'),
      async confirm([path]) {
        saved = readSaved(await app.api('document.pdfTimestamp', { ...scope, revision: source.revision, sourceSha256:targets.source?.sha256, timestampAuthority, path }, active));
      },
      async accepted() {
        if (!saved) return;
        dialog.close();
        await openSaved(saved.path);
      },
    });
  }

  dialog.append(header, toolbar, body);
  body.append(sign, archive, manager);
  const removeDialog = () => {
    password.value = '';
    request.abort();
    dialog.remove();
  };
  signal.addEventListener('abort', removeDialog, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', removeDialog); removeDialog() }, { once: true });
  document.body.append(dialog);
  syncField();
  show(initial.some(usable) ? 'sign' : targets.canTimestamp && !targets.fields.length ? 'stamp' : 'manage');
  dialog.showModal();
}
