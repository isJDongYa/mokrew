import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { records, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const integrityLabels: Record<string, Caption> = {
  valid: ['修订字节校验通过', 'Signed revision verified'],
  invalid: ['签名校验失败', 'Signature verification failed'],
  unverifiable: ['无法验证签名', 'Signature could not be verified'],
  unsupported: ['此签名类型暂不支持验证', 'This signature type cannot be verified'],
  unsigned: ['尚未签名', 'Unsigned'],
};
const kindLabels: Record<string, Caption> = {
  certification: ['认证签名', 'Certification signature'],
  approval: ['批准签名', 'Approval signature'],
  timestamp: ['文档时间戳', 'Document timestamp'],
  'usage-rights': ['Adobe Reader 扩展签名', 'Adobe Reader usage rights signature'],
  unbound: ['未绑定签名域', 'Unbound signature'],
};
const trustLabels: Record<string, Caption> = {
  trusted: ['证书链受本机或启动配置的根证书信任', 'Certificate chain trusted by local or configured roots'],
  untrusted: ['证书未获准用于 PDF 签名', 'Certificate is not trusted for PDF signing'],
  expired: ['签名证书已过期', 'Signer certificate expired'],
  'not-yet-valid': ['签名证书尚未生效', 'Signer certificate not yet valid'],
  unavailable: ['本机信任库不可用', 'Local trust store unavailable'],
};
const timestampLabels: Record<string, Caption> = {
  trusted: ['时间戳已验证，服务证书链受信任', 'Timestamp verified with a trusted authority chain'],
  untrusted: ['时间戳字节校验通过，服务证书链未获信任', 'Timestamp bytes verified, authority chain is untrusted'],
  invalid: ['时间戳校验失败', 'Timestamp verification failed'],
};
const evidenceLabels: Record<string, Caption> = {
  applicable: ['验证材料可用于核对该签名修订', 'Validation material applies to this signed revision'],
  'revoked-at-proof': ['在可信时间点证书已吊销', 'A certificate was revoked at the proven time'],
  insufficient: ['现有材料不足以验证该签名修订', 'Available material is insufficient for this signed revision'],
  'missing-trusted-time': ['缺少可验证的签名或文档时间戳', 'A verifiable signature or document timestamp is missing'],
};
const pathEvidenceLabels: Record<string, Caption> = {
  good: ['材料已核验，未发现吊销', 'Authenticated evidence shows no revocation'],
  revoked: ['证书已吊销', 'A certificate is revoked'],
  'untrusted-path': ['证书链未获信任', 'The certificate chain is not trusted'],
  unauthenticated: ['材料的签发者或签名校验失败', 'The evidence issuer or signature could not be verified'],
  'unavailable-date': ['材料不适用于该时间', 'The material does not apply at that time'],
  unknown: ['回执返回未知状态', 'The response reports unknown status'],
  unsupported: ['材料的适用范围无法验证', 'The evidence scope could not be verified'],
  missing: ['缺少该证书的验证材料', 'Evidence for this certificate is missing'],
};
const permissions: Record<number, Caption> = {
  1: ['禁止修改文档', 'Document changes are prohibited'],
  2: ['允许填写表单、从页面模板生成页面和添加签名', 'Allows form filling, page-template instantiation, and signing'],
  3: ['允许填写表单、从页面模板生成页面、添加签名和编辑批注', 'Allows form filling, page-template instantiation, signing, and annotation changes'],
};
const certificationChangeLabels: Record<string, Caption> = {
  unchanged: ['签名后无文档内容变化', 'No document changes after signing'],
  'approval-signatures': ['签名后仅追加了审批签名及对应签名域的值', 'Only approval signatures and their field values were added'],
  'permitted-form-fill': ['签名后仅填写了允许的表单字段', 'Later changes are limited to permitted field values'],
  'permitted-annotations': ['签名后只改动了允许编辑的批注', 'Later changes are limited to permitted annotations'],
  'forbidden-annotations': ['签名后的批注修改超出认证允许范围', 'Later annotation changes exceed the certification permissions'],
  'forbidden-page-content': ['签名后的页面内容修改超出认证允许范围', 'Later page content changes exceed the certification permissions'],
  inconclusive: ['现有资料无法确定签名后的全部修改范围', 'The full scope of later changes could not be determined'],
};
const fieldActions: Record<string, Caption> = {
  All: ['锁定所有字段', 'Locks all fields'],
  Include: ['锁定列出的字段', 'Locks the listed fields'],
  Exclude: ['锁定列出字段以外的字段', 'Locks all fields except those listed'],
};

type ReadSignedRevision = (reference: string, revision: number, page: number, signal: AbortSignal) => Promise<Fields>;

export function showPdfSignatures(app: Workbench, subject: string, report: Fields, signal: AbortSignal,
  sign?: () => Promise<void>, readRevision?: ReadSignedRevision): void {
  const local = (caption: Caption) => officeLabel(app, caption);
  const title = local(['数字签名', 'Digital signatures']);
  const dialog = element('dialog', 'pdf-scan-preview pdf-signatures-dialog');
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', title), element('small', 'muted', subject));
  const header = element('header');
  header.append(heading, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const content = element('div', 'pdf-signatures-body');
  const signatures = records(report.entries);
  const row = (definitions: HTMLElement, name: Caption, value: string | undefined, field?: string) => {
    if (!value) return;
    const label = element('dt', 'muted', local(name));
    const text = element('dd', '', value);
    if (field) text.dataset.signatureDetail = field;
    definitions.append(label, text);
  };

  for (const signature of signatures) {
    const integrity = stringValue(signature.integrity);
    const title = stringValue(signature.label ?? signature.name) || local(kindLabels[stringValue(signature.kind)] ?? ['签名域', 'Signature field']);
    const section = element('section', 'pdf-signature-entry');
    section.dataset.integrity = integrity;
    if (typeof signature.revision === 'number') section.dataset.revision = String(signature.revision);
    const heading = element('h3', '', title);
    const status = element('p', 'pdf-signature-integrity', local(integrityLabels[integrity] ?? integrityLabels.unverifiable!));
    section.append(heading, status);
    if (signature.rangeStatus === 'invalid')
      section.append(element('p', 'muted', local(['签名字节范围无法对应完整的原生修订。', 'The byte range does not match a complete native revision.'])));
    const properties = element('dl');
    const kind = kindLabels[stringValue(signature.kind)];
    if (kind) row(properties, ['类型', 'Type'], local(kind));
    if (typeof signature.revision === 'number') {
      row(properties, ['签名覆盖的修订', 'Covered revision'], signature.revision + ' / ' + String(report.revisions), 'revision');
      const later = Number(signature.laterRevisions);
      const suffix = signature.trailingUnsignedBytes === true;
      if (later > 0 || suffix) {
        const message = later > 0 ? local(['签名后有 ' + later + ' 次修订', later + ' later revision' + (later === 1 ? '' : 's')])
          : local(['签名后有未覆盖的字节', 'Unsigned bytes follow this revision']);
        row(properties, ['签名后的内容', 'After signing'], message, 'later');
      } else row(properties, ['签名后的内容', 'After signing'], local(['无后续修订', 'No later revisions']), 'later');
    }
    if (signature.attachedToCurrentField === false && signature.kind !== 'unbound' && signature.kind !== 'timestamp' && signature.kind !== 'usage-rights')
      row(properties, ['当前文档', 'Current document'], local(['签名已与当前表单域分离', 'Signature is no longer attached to its current form field']), 'attachment');
    row(properties, ['签名格式', 'Signature format'], stringValue(signature.subFilter));
    row(properties, ['摘要算法', 'Digest algorithm'], stringValue(signature.digest).toUpperCase());
    if (signature.declaredQuality && typeof signature.declaredQuality === 'object') {
      const quality = signature.declaredQuality as Fields;
      const descriptor = ['PDF/SigQ ' + String(quality.profileVersion), stringValue(quality.name),
        local(['检查器版本 ' + String(quality.checkerRevision), 'checker revision ' + String(quality.checkerRevision)])];
      if (Array.isArray(quality.operatingSystems)) descriptor.push(...quality.operatingSystems.map(stringValue));
      row(properties, ['签名声明的文档检查', 'Signature-declared document check'], descriptor.filter(Boolean).join(' · '), 'declared-quality');
    }
    const trust = trustLabels[stringValue(signature.trust)];
    if (trust) row(properties, ['证书信任', 'Certificate trust'], local(trust), 'trust');
    if (signature.kind === 'usage-rights' && signature.usageRights && typeof signature.usageRights === 'object') {
      const rights = signature.usageRights as Fields;
      row(properties, ['Reader 扩展规则版本', 'Reader extension policy version'], stringValue(rights.version), 'rights-version');
      const permissions = rights.permissions as Fields | undefined;
      const groups: Record<string, Caption> = { Document: ['文档','Document'], Form: ['表单','Form'], Annots: ['批注','Annotations'],
        Signature: ['签名','Signatures'], EF: ['附件','Attachments'] };
      for (const [group, caption] of Object.entries(groups)) {
        const actions = permissions?.[group];
        if (Array.isArray(actions)) row(properties, caption, actions.filter(action => typeof action === 'string').join(', '), 'rights-' + group);
      }
    }
    const offline=signature.offlineVerification as Fields|undefined;
    if (offline?.time==='missing') row(properties,['可信时间','Trusted time'],
      local(['缺少可验证的时间证据，签名声明时间未经核实','No trusted time evidence. The declared time is unverified.']),'time-evidence');
    if (offline?.revocationNow==='unknown' && !(signature.validationEvidence as Fields|undefined)?.current)
      row(properties,['证书吊销状态','Certificate revocation'],local(['离线材料不足，状态未知','Unknown due to insufficient offline evidence']),'offline-revocation');
    if (signature.timestamp && typeof signature.timestamp === 'object') {
      const timestamp = signature.timestamp as Fields;
      const state = timestampLabels[stringValue(timestamp.status)];
      if (state) row(properties, ['时间戳状态', 'Timestamp status'], local(state), 'timestamp-status');
      row(properties, ['时间戳时间（UTC）', 'Timestamp time (UTC)'], stringValue(timestamp.date), 'timestamp-time');
      row(properties, ['时间戳服务', 'Timestamp authority'], stringValue(timestamp.subject), 'timestamp-authority');
      row(properties, ['时间戳策略', 'Timestamp policy'], stringValue(timestamp.policy));
    }
    if (signature.validationIndexTimestamp && typeof signature.validationIndexTimestamp === 'object') {
      const stamp = signature.validationIndexTimestamp as Fields;
      const state = timestampLabels[stringValue(stamp.status)];
      if (state) row(properties, ['验证资料索引时间戳', 'Validation index timestamp'], local(state), 'vri-timestamp-status');
    }
    if (signature.validationEvidence && typeof signature.validationEvidence === 'object') {
      const evidence = signature.validationEvidence as Fields;
      const state = evidenceLabels[stringValue(evidence.status)];
      if (state) row(properties, ['长期验证材料', 'Long-term validation material'], local(state), 'validation-evidence');
      row(properties, ['评估时间（UTC）', 'Evidence evaluated at (UTC)'], stringValue(evidence.time), 'validation-time');
      if (evidence.timeSource)
        row(properties, ['时间来源', 'Source of proven time'], local(evidence.timeSource === 'document'
          ? ['文档时间戳', 'Document timestamp'] : evidence.timeSource === 'validation-index'
            ? ['验证资料索引时间戳', 'Validation index timestamp'] : ['签名时间戳', 'Signature timestamp']), 'validation-time-source');
      const paths: [string, Caption][] = [
        ['signature', ['签名证书（签名时）', 'Signing certificate at the proven time']],
        ['timestamp', ['时间戳证书（签名时）', 'Timestamp certificate at the proven time']],
        ['current', ['签名证书（当前）', 'Signing certificate now']],
      ];
      for (const [key, label] of paths) {
        const path = evidence[key] as Fields | undefined;
        const status = pathEvidenceLabels[stringValue(path?.status)];
        if (status) row(properties, label, local(status), 'validation-' + key);
      }
    }
    if (integrity === 'valid' && !report.validationStore)
      row(properties, ['长期验证材料', 'Long-term validation material'], local(['文档内无嵌入验证材料', 'No validation material is embedded in this document']),
        'validation-evidence');
    const permission = typeof signature.permission === 'number' ? permissions[signature.permission] : undefined;
    if (permission) row(properties, ['认证声明允许的操作', 'Changes allowed by certification'], local(permission), 'permission');
    if (signature.changeScope && typeof signature.changeScope === 'object') {
      const scope = signature.changeScope as Fields;
      const state = certificationChangeLabels[stringValue(scope.status)];
      if (state) row(properties, ['实际修改范围', 'Actual changes'], local(state), 'change-scope');
      if (Array.isArray(scope.pages) && scope.pages.length)
        row(properties, ['涉及的页', 'Affected pages'], scope.pages.filter(Number.isSafeInteger).join(', '), 'change-pages');
    }
    for (const lock of records(signature.fieldLocks)) {
      const action = fieldActions[stringValue(lock.action)];
      if (!action) continue;
      const fields = Array.isArray(lock.fields) ? lock.fields.filter(field => typeof field === 'string') : [];
      row(properties, ['字段限制', 'Field restrictions'], [local(action), ...fields].join(' · '));
    }
    row(properties, ['声明的签名人', 'Declared signer'], stringValue(signature.declaredSigner));
    row(properties, ['声明的签名时间', 'Declared signing time'], stringValue(signature.declaredDate));
    row(properties, ['签名原因', 'Reason'], stringValue(signature.reason));
    if (properties.children.length) section.append(properties);
    if (signature.certificate && typeof signature.certificate === 'object') {
      const certificate = signature.certificate as Fields;
      const details = element('details', 'pdf-signature-certificate');
      const definitions = element('dl');
      row(definitions, ['证书主体', 'Certificate subject'], stringValue(certificate.subject));
      row(definitions, ['签发者', 'Issuer'], stringValue(certificate.issuer));
      row(definitions, ['生效日期', 'Valid from'], stringValue(certificate.validFrom));
      row(definitions, ['到期日期', 'Valid until'], stringValue(certificate.validUntil));
      row(definitions, ['SHA-256 指纹', 'SHA-256 fingerprint'], stringValue(certificate.fingerprint));
      details.append(element('summary', '', local(['证书详情', 'Certificate details'])), definitions);
      section.append(details);
    }
    const {reference,revision} = signature;
    if (integrity === 'valid' && report.encrypted !== true && readRevision && typeof reference === 'string' && typeof revision === 'number') {
      section.append(textButton(local(['查看签名修订', 'View signed revision']), () =>
        showSignedRevision(app,subject,reference,revision,signal,readRevision), 'book-open','pdf-signature-revision-action'));
    }
    content.append(section);
  }
  if (!signatures.length) content.append(element('p', 'muted', local(['此文件没有签名域或数字签名。', 'This file has no signature fields or digital signatures.'])));
  if (report.validationStore && typeof report.validationStore === 'object') {
    const store = report.validationStore as Fields;
    const counts = store.counts as Fields;
    const indexes = records(store.vri);
    const section = element('section', 'pdf-signature-entry');
    section.dataset.signatureValidationStore = '';
    const inventory = element('dl');
    row(inventory, ['证书', 'Certificates'], String(counts.certificates), 'dss-certs');
    row(inventory, ['证书吊销列表', 'Certificate revocation lists'], String(counts.crls), 'dss-crls');
    row(inventory, ['在线状态回执', 'Online certificate status responses'], String(counts.ocsp), 'dss-ocsp');
    row(inventory, ['签名验证资料索引', 'Signature validation indexes'], String(indexes.length), 'dss-vri');
    if (Number(store.malformed) > 0)
      row(inventory, ['无法读取的条目', 'Unreadable entries'], String(store.malformed), 'dss-malformed');
    if (store.limited === true) section.append(element('p', 'muted', local(['部分资料超出读取限制。', 'Some entries exceeded the reading limits.'])));
    section.prepend(element('h3', '', local(['文档验证资料', 'Document validation material'])));
    section.append(inventory);
    content.append(section);
  }
  const footer = element('footer', 'pdf-signature-footer');
  const hasEvidence = signatures.some(signature => signature.validationEvidence);
  footer.append(element('span', 'muted', local(hasEvidence ? [
    '时间与验证材料仅适用于标明的签名修订。',
    'Proven time and validation material apply to the listed signed revisions.',
  ] : [
    '字节校验仅适用于标明的修订。证书链按当前时间检查，未核查吊销状态。',
    'Byte verification applies to the listed revision. Certificate chains are checked at the current time without checking revocation status.',
  ])));
  if (sign) footer.append(textButton(local(['签署 PDF', 'Sign PDF']), () => {
    dialog.close();
    app.act(sign);
  }, 'signature'));
  dialog.append(header, content, footer);
  const remove = () => dialog.remove();
  signal.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', () => { signal.removeEventListener('abort', remove); remove() }, { once: true });
  document.body.append(dialog);
  dialog.showModal();
}

function showSignedRevision(app: Workbench, subject: string, reference: string, revision: number, signal: AbortSignal,
  read: ReadSignedRevision): void {
  const local = (caption: Caption) => officeLabel(app,caption);
  const title = local(['签名修订 ' + revision,'Signed revision ' + revision]);
  const dialog = element('dialog','pdf-scan-preview pdf-signed-revision-dialog');
  dialog.setAttribute('aria-label',title);
  dialog.dataset.signedRevision = String(revision);
  const heading = element('div','pdf-signatures-heading');
  const origin=element('small','pdf-signed-revision-origin muted');
  heading.append(element('strong','',title+' · '+local(['只读','Read only'])),element('small','muted',subject),origin);
  const header = element('header');
  header.append(heading,button(local(['关闭','Close']),()=>dialog.close(),'x'));
  const body = element('div','pdf-signed-revision-pages');
  const pageImage = element('img','pdf-signed-revision-page') as HTMLImageElement;
  const status = element('p','muted');
  status.setAttribute('role','status');
  body.append(status,pageImage);
  pageImage.hidden = true;
  const footer = element('footer','pdf-signed-revision-controls');
  const position = element('output','');
  const controller = new AbortController();
  let page = 0;
  let total = 0;
  const previous = button(local(['上一页','Previous page']),()=>{ void load(page-1) },'chevron-left');
  const next = button(local(['下一页','Next page']),()=>{ void load(page+1) },'chevron-right');
  footer.append(previous,position,next);
  dialog.append(header,body,footer);

  async function load(target: number): Promise<void> {
    previous.disabled = next.disabled = true;
    status.textContent = local(['正在读取签名修订…','Reading signed revision…']);
    status.hidden = false;
    try {
      const result=await read(reference,revision,target,controller.signal);
      controller.signal.throwIfAborted();
      const {page:received,total:count,image,end,sha256}=result;
      if (result.readOnly!==true || result.reference!==reference || result.signedRevision!==revision || received!==target ||
          typeof count!=='number' || typeof image!=='string' || typeof end!=='number' || !Number.isSafeInteger(end) || end<=0 ||
          typeof sha256!=='string' || !/^[a-f0-9]{64}$/u.test(sha256) || origin.dataset.sha256 && origin.dataset.sha256!==sha256)
        throw new Error(local(['此修订的页面不可用。','The page in this revision is unavailable.']));
      origin.dataset.sha256=sha256;
      origin.textContent=local(['签名对象 ','Signature '])+reference+' · '+local(['修订字节 0–','Revision bytes 0–'])+
        (end-1)+' · SHA-256 '+sha256.slice(0,12)+'…';
      origin.title='SHA-256 '+sha256;
      page = received;
      total = count;
      position.textContent = page + ' / ' + total;
      pageImage.alt = local(['签名修订的第 ' + page + ' 页','Page ' + page + ' of the signed revision']);
      pageImage.src = 'data:image/png;base64,' + image;
      pageImage.hidden = false;
      status.hidden = true;
      body.scrollTop = 0;
    } catch (error) {
      if (!controller.signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    } finally {
      previous.disabled = page <= 1;
      next.disabled = page >= total;
    }
  }

  const remove = () => { controller.abort(); dialog.remove() };
  signal.addEventListener('abort',remove,{once:true});
  dialog.addEventListener('close',()=>{ signal.removeEventListener('abort',remove); remove() },{once:true});
  document.body.append(dialog);
  dialog.showModal();
  void load(1);
}
