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
import { tableKeys } from '@mokrew/contracts/field-values';
import { choice, either, finite, flag, list, nullable, optional, reader, shape, strings, text, valuesOf } from '@mokrew/contracts/response-checks';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const readInspection = reader(shape<{content: Result}>({
  content: shape({
    part: text, xmlParts: strings,
    rows: list(shape({key: text, detail: valuesOf(optional(nullable(either(flag, text, finite))))})),
    total: finite, offset: finite, pageSize: finite,
    signatureState: optional(choice('present', 'removal-pending', 'removed', 'unsigned')),
  }),
}), 'document.preview');

// Pin an edited property's identity to the selected AST entry. A name typed
// into a new row must never overwrite an existing entry.
export function presentationPropertyCommand(properties: readonly Fields[], draft: Fields, selected?: Fields) {
  if (!selected && properties.some(property => property.name === String(draft.name).trim())) return;
  if (selected) {
    const { propertyId, valueType } = selected;
    if (typeof propertyId !== 'number' || typeof valueType !== 'string') throw new TypeError('Invalid custom property identity');
    return { kind: 'presentation.setCustomProperty', ...draft, expectedPropertyId: propertyId, expectedValueType: valueType };
  }
  return { kind: 'presentation.setCustomProperty', ...draft, createOnly: true };
}

const sections = {
  overview: ['概况', 'Overview'], parts: ['部件', 'Parts'], relationships: ['关系', 'Relationships'],
  zip: ['源 ZIP 条目', 'Source ZIP entries'], compatibility: ['兼容性', 'Compatibility'],
  'source-elements': ['源元素', 'Source elements'], 'source-attributes': ['源属性', 'Source attributes'], signatures: ['签名', 'Signatures'],
  'relationship-rules': ['关系规则', 'Relationship rules'],
} satisfies Record<string, Caption>;
const details: Record<string, Caption> = {
  identity: ['文件身份', 'File identity'], family: ['一致性类别', 'Conformance'], contentType: ['内容类型', 'Content type'],
  partCount: ['部件数', 'Number of parts'], slideCount: ['幻灯片数', 'Number of slides'], signatureCount: ['签名数', 'Number of signatures'],
  ruleResult: ['关系规则检查', 'Relationship check'], roleIssues: ['待核字段', 'Fields for review'],
  sourceKind: ['来源角色', 'Source role'], targetRoot: ['目标根元素', 'Target root element'],
  allowedOwners: ['允许来源', 'Allowed sources'], allowedModes: ['允许模式', 'Allowed modes'],
  allowedTypes: ['允许的内容类型', 'Allowed content types'], expectedRoot: ['目标根要求', 'Expected target root'],
  relationshipUse: ['引用方式', 'Reference kind'], referenceElements: ['命中的引用属性', 'Matching reference attributes'],
  referenceCount: ['引用次数', 'Reference count'], roleCount: ['来源下同类关系数', 'Same-role links from this source'],
  roleLimit: ['来源下数量约束', 'Cardinality for this source'],
  thumbnailType: ['缩略图内容类型', 'Thumbnail content type'], thumbnailCount: ['包缩略图关系数', 'Package thumbnail links'],
  partThumbnailCount: ['部件缩略图关系数', 'Part thumbnail links'], thumbnailProblems: ['缩略图问题数', 'Thumbnail issues'],
  thumbnailPolicy: ['缩略图保存策略', 'Thumbnail save policy'], thumbnailRefreshed: ['本次重新生成缩略图', 'Thumbnail regenerated this session'],
  coverReplaced: ['首张幻灯片已更换', 'First slide replaced'],
  thumbnail: ['缩略图', 'Thumbnail'], mismatch: ['与封装不符的后缀', 'File extension differs from package'], bytes: ['字节数', 'Bytes'],
  source: ['来源', 'Source'], target: ['目标', 'Target'], part: ['部件', 'Part'], type: ['类型', 'Type'],
  resolvedTarget: ['解析后的目标', 'Resolved target'], mode: ['目标模式', 'Target mode'], diagnostic: ['诊断', 'Diagnostic'],
  compression: ['压缩方式', 'Compression'], compressedBytes: ['压缩后字节数', 'Compressed bytes'], crc32: ['CRC-32', 'CRC-32'],
  piece: ['分片序号', 'Piece number'], last: ['最后一片', 'Last piece'], value: ['值', 'Value'],
  kind: ['类别', 'Class'], position: ['源码位置', 'Source offset'], bindings: ['命名空间绑定', 'Namespace bindings'],
  namespace: ['命名空间', 'Namespace'], selected: ['选用', 'Active'], requires: ['要理解的前缀', 'Required prefixes'],
  supported: ['支持', 'Supported'], message: ['详情', 'Details'], status: ['状态', 'Status'],
  origin: ['签名源', 'Signature origin'], signingTime: ['签名时间', 'Signing time'], timeFormat: ['时间格式', 'Time format'],
  uri: ['引用 URI', 'Reference URI'], transforms: ['转换', 'Transforms'], selectedIds: ['关系 ID', 'Relationship IDs'],
  selectedTypes: ['关系类型', 'Relationship types'], subject: ['证书主题', 'Certificate subject'],
  issuer: ['签发者', 'Issuer'], fingerprint: ['证书指纹', 'Certificate fingerprint'],
  name: ['限定名称', 'Qualified name'], parent: ['所属元素', 'Owning element'], path: ['源路径', 'Source path'],
  line: ['源行', 'Source line'], column: ['源列', 'Source column'], end: ['源码末尾', 'Source end offset'],
  length: ['长度', 'Length'], quote: ['引号', 'Quote'], raw: ['未经解码的值', 'Raw value'], truncated: ['值预览截断', 'Value preview truncated'],
  rawLength: ['原值总长度', 'Raw value length'], valueLength: ['解码值总长度', 'Decoded value length'],
  rawOffset: ['原值读取位置', 'Raw value offset'], valueOffset: ['解码值读取位置', 'Decoded value offset'],
};
const values: Record<string, Caption> = {
  'integrity-valid': ['完整性通过，证书未验证', 'Integrity valid, certificate untrusted'],
  invalid: ['无效', 'Invalid'], unavailable: ['无法验证', 'Unavailable'], untrusted: ['证书未验证', 'Certificate untrusted'],
  match: ['摘要一致', 'Digest matches'], mismatch: ['摘要不一致', 'Digest mismatch'],
  'role-review': ['需复核', 'Needs review'], 'role-matched': ['符合已检查规则', 'Matches checked rules'],
  'role-unknown': ['未登记，原样保留', 'Unregistered, preserved'], 'per-object': ['按对象关联', 'Per object'],
  'package-or-part': ['包或部件', 'Package or part'], 'diagram-data-reference': ['图示数据引用', 'Diagram data reference'],
  'compatibility-only': ['兼容分支', 'Compatibility only'], example: ['示例拼写', 'Example spelling'],
  explicit: ['显式', 'Explicit'], implicit: ['隐式', 'Implicit'], package: ['包级', 'Package'],
  'thumbnail-preserve': ['保留原图，可能与当前封面不同', 'Preserve original, which may differ from the cover'],
  'thumbnail-no-create': ['不自动创建', 'Do not generate automatically'],
  'invalid-external-uri': ['外部关系的 URI 无效', 'Invalid external relationship URI'],
  fallback: ['回退分支', 'Fallback'], none: ['无', 'None'],
};
const relationshipWarnings:Record<string,Caption>={
  owner:['来源不符','Source mismatch'], mode:['目标模式不符','Mode mismatch'],
  'content-type':['内容类型不符','Content type mismatch'], 'target-root':['目标根不符','Target root mismatch'],
  cardinality:['超出数量限制','Cardinality exceeded'], reference:['未找到显式引用','No explicit reference found'],
  'missing-reference':['未找到属性引用的关系','Referenced relationship missing'],
  'missing-required':['缺少必需关系','Required relationship missing'], 'missing-target':['目标缺失','Missing target'],
};
type Row = { key: string; detail: Record<string, string | number | boolean | null | undefined> };
const signatureStates = {
  present: ['当前文稿包含包签名。签名移除后可以编辑文稿。', 'This presentation contains package signatures. Remove them to edit the presentation.'],
  'removal-pending': ['保存后将移除原签名。保存前可以撤销。', 'Saving will remove the original signatures. This change can be undone before saving.'],
  removed: ['已保存签名移除操作。', 'Signature removal was saved.'],
  unsigned: ['当前文稿没有包签名。', 'This presentation has no package signatures.'],
} satisfies Record<string, Caption>;
type Result = {
  part: string; xmlParts: string[]; rows: Row[]; total: number; offset: number; pageSize: number;
  signatureState?: keyof typeof signatureStates;
};
type Section = keyof typeof sections;
type SourceValueOffsets = { sourceRawOffset?: number; sourceValueOffset?: number };

export function openPresentationPackageInspection(app: Workbench, scope: Fields, name: string, parent: AbortSignal,
  removeSignatures?: () => Promise<void>): void {
  if (parent.aborted || document.querySelector('.presentation-package-dialog[open]')) return;
  const local = (caption: Caption) => officeLabel(app, caption);
  const title = local(['检查演示文稿封装', 'Inspect presentation package']);
  const dialog = element('dialog', 'pdf-scan-preview pdf-signing-dialog workbook-package-dialog presentation-package-dialog');
  dialog.setAttribute('aria-label', title);
  const heading = element('div', 'pdf-signatures-heading');
  heading.append(element('strong', '', title), element('small', 'muted', name));
  const header = element('header');
  header.append(heading, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  const nav = element('nav', 'pdf-signing-navigation');
  nav.setAttribute('aria-label', local(['封装视图', 'Package views']));
  const body = element('section', 'pdf-signing-body');
  const filter = element('form', 'workbook-package-filter');
  const query = input(local(['筛选封装记录', 'Filter package records']), '', 'search');
  const part = element('select');
  part.setAttribute('aria-label', local(['XML 部件', 'XML part']));
  filter.append(part, query, textButton(local(['查找', 'Find']), () => filter.requestSubmit(), 'search'));
  const status = element('p', 'muted workbook-package-status');
  status.setAttribute('role', 'status');
  const actions = element('div', 'pdf-signing-actions');
  const removeSignatureButton = textButton(local(['移除签名以编辑', 'Remove signatures to edit']), () => app.act(async () => {
    removeSignatureButton.disabled = true;
    try {
      await removeSignatures?.();
      if (!lifetime.signal.aborted) await load();
    } finally {
      removeSignatureButton.disabled = false;
    }
  }), 'shield-off');
  const records = element('div', 'workbook-package-records');
  const paging = element('footer', 'word-source-pager');
  const range = element('span', 'muted');
  const previous = button(local(['上页', 'Previous page']), () => void load(Math.max(0, start - pageSize)), 'chevron-left');
  const next = button(local(['下页', 'Next page']), () => void load(start + pageSize), 'chevron-right');
  paging.append(previous, range, next);
  const lifetime = new AbortController();
  let pending: AbortController | undefined;
  let section: Section = 'overview', start = 0, pageSize = 40;
  const remove = () => { lifetime.abort(); dialog.remove() };
  parent.addEventListener('abort', remove, { once: true });
  dialog.addEventListener('close', () => { parent.removeEventListener('abort', remove); remove() }, { once: true });
  const tabs = tableKeys(sections).map(access => {
    const caption = sections[access];
    const tab = button(local(caption), () => { section = access; query.value = ''; void load() }, undefined, 'text-button');
    tab.dataset.presentationPackageSection = access;
    nav.append(tab);
    return tab;
  });
  filter.addEventListener('submit', event => { event.preventDefault(); void load() });
  part.addEventListener('change', () => void load());
  body.append(filter, status, actions, records, paging);
  dialog.append(header, nav, body);
  document.body.append(dialog);
  dialog.showModal();
  void load();

  function display(row: Row) {
    const card = element('article', 'workbook-package-record');
    const data = element('dl', 'pdf-certificate-details workbook-package-fields');
    for (const [key, value] of Object.entries(row.detail)) {
      if (value === undefined || value === null || value === '' && !['raw', 'value'].includes(key)) continue;
      if (key === 'rawNextOffset' || key === 'valueNextOffset') continue;
      const caption = details[key];
      const label = caption ? local(caption) : key;
      const coded = typeof value === 'string' && Object.hasOwn(values, value) ? values[value] : undefined;
      const content = key==='roleIssues' && typeof value==='string' ? value.split(' ').map(code=>{
        const known = relationshipWarnings[code] ?? values[code];
        return known ? local(known) : code;
      }).join(' · ') : coded ? local(coded) : typeof value === 'boolean'
        ? value ? local(['是', 'Yes']) : local(['否', 'No']) : String(value);
      const item = element('dd', '', content);
      item.dataset.packageField = key;
      data.append(element('dt', 'muted', label), item);
    }
    card.append(element('code', 'workbook-package-key', row.key), data);
    if (section === 'source-attributes' && row.detail.truncated) {
      const { name, parent, path, rawLength, valueLength, rawOffset, valueOffset, rawNextOffset, valueNextOffset } = row.detail;
      const valueActions = element('div', 'pdf-signing-actions');
      if (rawLength === undefined && typeof path === 'string' && typeof name === 'string') {
        valueActions.append(textButton(local(['查看属性值', 'Inspect attribute value']), () => {
          query.value = `name=${name} parent=${parent} path=${path}`;
          void load();
        }, 'search'));
      }
      if (Number(rawOffset) > 0 || Number(valueOffset) > 0) {
        valueActions.append(textButton(local(['回到值开头', 'Start of value']), () => void load(), 'chevrons-left'));
      }
      if (typeof rawNextOffset === 'number' || typeof valueNextOffset === 'number') {
        valueActions.append(textButton(local(['读取值下一段', 'Next value segment']), () => void load(0, {
          sourceRawOffset: Number(rawNextOffset ?? rawLength), sourceValueOffset: Number(valueNextOffset ?? valueLength),
        }), 'chevron-right'));
      }
      card.append(valueActions);
    }
    return card;
  }

  async function load(offset = 0, sourceOffsets?: SourceValueOffsets) {
    pending?.abort();
    pending = new AbortController();
    const signal = AbortSignal.any([parent, lifetime.signal, pending.signal]);
    for (const tab of tabs) tab.setAttribute('aria-pressed', String(tab.dataset.presentationPackageSection === section));
    filter.hidden = paging.hidden = section === 'overview';
    const chooseXmlPart = section === 'compatibility' || section === 'source-elements' || section === 'source-attributes';
    if (section === 'source-elements' || section === 'source-attributes') query.removeAttribute('maxlength');
    else query.maxLength = 512;
    part.hidden = !chooseXmlPart;
    previous.disabled = next.disabled = true;
    status.textContent = local(['正在读取演示文稿封装…', 'Reading presentation package…']);
    delete status.dataset.signatureState;
    actions.replaceChildren();
    records.replaceChildren();
    range.textContent = '';
    try {
      const { content } = readInspection(await app.api('document.preview', {
        ...scope, view: 'presentation-package', section, query: query.value, offset, ...sourceOffsets,
        ...(chooseXmlPart && part.value ? { part: part.value } : {}),
      }, signal));
      if (signal.aborted) return;
      if (chooseXmlPart) {
        part.replaceChildren(...content.xmlParts.map(path => new Option(path, path)));
        part.value = content.part;
      }
      start = content.offset;
      pageSize = content.pageSize;
      status.textContent = content.total ? '' : local(['没有匹配的记录', 'No matching records']);
      if (section === 'signatures' && content.signatureState) {
        status.dataset.signatureState = content.signatureState;
        status.textContent = local(signatureStates[content.signatureState]);
        if (removeSignatures && content.signatureState === 'present') actions.append(removeSignatureButton);
      }
      range.textContent = content.total ? (start + 1) + '–' + (start + content.rows.length) + ' / ' + content.total : '';
      previous.disabled = start === 0;
      next.disabled = start + content.rows.length >= content.total;
      records.append(...content.rows.map(display));
      body.scrollTo({ top: 0 });
    } catch (error) {
      if (!signal.aborted) status.textContent = error instanceof Error ? error.message : String(error);
    }
  }
}
