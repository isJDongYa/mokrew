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
import { element } from '@mokrew/workbench/ui/elements';
import { records, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

type Label = (caption:Caption)=>string;
const features:Record<string,Caption>={
  'hint-cs':['字体提示 cs','Font hint cs'],
  'math-empty-delete':['公式属性中嵌套的空删除','Empty deletion in math control properties'],
  'strict-number-format':['页码格式 decimalFullWidth2','Page number format decimalFullWidth2'],
  'graphic-word-shape':['图形数据中的 Word 形状扩展','Word shape extension in graphical data'],
  'picture-office-child':['旧式图片中的 Office 扩展元素','Office extension in a legacy picture'],
  'picture-office-lock':['旧式图片的 o:lock 子项','Legacy picture child o:lock'],
};

export function schemaIssueLabel(issue:Fields,label:Label){
  if(issue.category==='lexical')return label(['属性值或字面值','Value or literal']);
  if(issue.category==='structure')return label(['元素或属性结构','Element or attribute structure']);
  return 'XML';
}

export function appendWordSchemaNotes(container:HTMLElement,report:Fields,label:Label){
  if(!report.edition)return;
  if(report.strictDefaultsAdjusted)container.append(element('p','muted',label([
    'Strict 校验器将旧模式中三个无效的 off 默认值按 false 处理。文档原值保持不变。',
    'The validator treats three invalid Strict schema defaults of off as false. Document values are unchanged.',
  ])));
  const changes=records(report.versionDifferences);
  if(!changes.length)return;
  container.append(element('p','muted',label([
    '版本差异仅列出已核对的规则。未对整份文档执行 ISO/IEC 29500:2026 校验。',
    'Only known rule differences are listed. The document has not been fully validated against ISO/IEC 29500:2026.',
  ])));
  const list=element('ul','word-schema-versions');
  for(const note of changes){
    const caption=features[stringValue(note.rule)];
    if(!caption)continue;
    if(note.rule==='picture-office-child'){
      list.append(element('li','',stringValue(note.part)+' · '+label(caption)+' · '+label([
        '2016 允许这个命名空间的子项，有声明时需校验。2026 移除了这个通配符。',
        '2016 allows children in this namespace and checks declared elements. 2026 removes the wildcard.',
      ])));
      continue;
    }
    if(note.rule==='graphic-word-shape'){
      list.append(element('li','',stringValue(note.part)+' · '+label(caption)+' · '+label([
        '2016 要求已声明的元素，2026 放宽为有声明时校验。仅凭此项无法确认形状内容受支持。',
        '2016 requires a declared element. 2026 checks it when a declaration exists. This does not establish shape support.',
      ])));
      continue;
    }
    const change=note.iso2026==='accepted'
      ?label(['2016 不接受，2026 接受','Rejected in 2016, accepted in 2026'])
      :label(['2016 接受，2026 不接受','Accepted in 2016, rejected in 2026']);
    list.append(element('li','',stringValue(note.part)+' · '+label(caption)+' · '+change));
  }
  container.append(list);
}
