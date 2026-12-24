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
import { object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';

type Property = (caption: Caption, value: string) => void;

export function wordAuxiliaryProperties(wordPackage: Fields, word: Fields, property: Property, local: (caption: Caption) => string): void {
  const source = object(wordPackage.auxiliary);
  const join = (...values: unknown[]) => values.map(stringValue).filter(Boolean).join(' · ');
  for (const item of records(source.subdocuments)) {
    property(['子文档', 'Subdocument'], join(item.target, item.id, item.part));
  }

  function showFrames(set: Fields): void {
    if (set.kind !== 'frameset') return;
    const layout: Caption = set.layout === 'rows' ? ['按行排列', 'Rows']
      : set.layout === 'cols' ? ['按列排列', 'Columns'] : ['未指定排列', 'Layout unspecified'];
    property(['框架集', 'Frameset'], join(set.title, local(layout), set.size));
    for (const child of records(set.children)) {
      if (child.kind === 'frameset') showFrames(child);
      else if (child.kind === 'frame') {
        const target = object(child.reference);
        property(['框架', 'Frame'], join(child.title || child.name, child.title && child.name !== child.title ? child.name : '',
          target.target, target.id, child.size));
        const description = object(child.description);
        property(['框架说明', 'Frame description'], join(description.target, description.id));
      }
    }
  }
  showFrames(object(source.frameset));
  const settings = object(word.settings), web = object(word.webSettings);
  const merge = object(settings.mailMerge), header = object(merge.headerSource);
  const transform = object(settings.saveTransform), data = object(merge.dataSource);
  property(['Web 设置部件', 'Web settings part'], stringValue(web.partPath));
  property(['网页编码', 'Web encoding'], stringValue(web.encoding));
  if (transform.target) {
    property(['XML 保存转换', 'XML save transform'], join(transform.target, transform.solutionId, transform.id));
    property(['另存为 XML 时使用转换', 'Apply when saving as XML'], object(settings.flags).useXSLTWhenSaving === true
      ? local(['已启用', 'Enabled']) : local(['未启用', 'Disabled']));
  }
  property(['邮件合并数据源', 'Mail merge data source'], join(data.target || merge.dataSourcePartPath, data.id));
  property(['邮件合并表头源', 'Mail merge header source'], join(header.target || merge.headerSourcePartPath, header.id));
  for (const issue of records(object(word.mailMergeSource).headerProblems).slice(0, 10)) {
    const label: Caption = issue.reason === 'missing-column' ? ['表头映射缺少数据列', 'Missing data column']
      : ['表头与数据列名称不同', 'Header and column names differ'];
    const column = Number(issue.column) + 1;
    property(label, join(header.id, local(['第 ' + column + ' 列', 'Column ' + column])));
  }

  const operators: Record<string, string> = { ge: '≥', le: '≤', gt: '>', lt: '<', eq: '=' };
  for (const item of records(source.characteristics)) {
    const characteristic = [item.key, operators[stringValue(item.relation)], item.value].map(stringValue).join(' ');
    property(['附加特性', 'Additional characteristic'], join(characteristic, item.vocabulary, item.part));
  }
  for (const item of records(source.attachments)) {
    const external = item.targetMode === 'External';
    const caption: Caption = item.kind === 'audio' ? (external ? ['外链音频','Linked audio'] : ['嵌入音频','Embedded audio'])
      : item.kind === 'video' ? (external ? ['外链视频','Linked video'] : ['嵌入视频','Embedded video'])
      : item.kind === 'printerSettings' ? ['打印机设置','Printer settings']
      : item.kind === 'control' ? ['嵌入控件','Embedded control']
      : external ? ['外链对象', 'Linked object']
      : item.kind === 'package' ? ['嵌入包', 'Embedded package'] : ['嵌入对象', 'Embedded object'];
    const sourceNote = item.contentTypeSource === 'path' ? local(['按扩展名推断', 'Inferred from extension']) : '';
    const warning = item.diagnostic === 'external-internal-part' ? local(['仅允许包内目标','Internal target required'])
      : item.diagnostic === 'missing-target' ? local(['目标不存在','Target missing'])
      : item.diagnostic === 'unexpected-content-type' ? local(['内容类型不匹配','Content type mismatch']) : '';
    property(caption, join(item.targetPart || item.target,
      item.contentType || local(['内容类型未声明', 'Content type undeclared']), sourceNote, item.id, warning));
  }
  const reason: Record<string, Caption> = {
    'missing-relationship': ['缺失外部关系', 'Missing external relationship'],
    'invalid-relationship': ['外部关系类型或模式不匹配', 'External relationship type or mode mismatch'],
    'invalid-external-uri': ['外部关系 URI 无效', 'Invalid external relationship URI'],
  };
  for (const issue of records(settings.diagnostics)) {
    if (issue.role !== 'transform' && issue.role !== 'mailMergeHeaderSource') continue;
    const label = reason[stringValue(issue.code)];
    const kind = issue.role === 'transform' ? local(['XML 保存转换', 'XML save transform'])
      : local(['邮件合并表头源', 'Mail merge header source']);
    if (label) property(label, join(kind, issue.id, issue.part));
  }
  for (const item of records(source.diagnostics)) {
    const label = reason[stringValue(item.reason)];
    if (label) property(label, join(item.id, item.relationshipPart, item.part, item.target));
  }
}
