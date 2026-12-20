import { object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

type Property = (caption: Caption, value: string) => void;

export function wordAuxiliaryProperties(wordPackage: Fields, property: Property, local: (caption: Caption) => string): void {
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
        property(['框架', 'Frame'], join(child.title || child.name, target.target, target.id, child.size));
      }
    }
  }
  showFrames(object(source.frameset));

  const operators: Record<string, string> = { ge: '≥', le: '≤', gt: '>', lt: '<', eq: '=' };
  for (const item of records(source.characteristics)) {
    const characteristic = [item.key, operators[stringValue(item.relation)], item.value].map(stringValue).join(' ');
    property(['附加特性', 'Additional characteristic'], join(characteristic, item.vocabulary, item.part));
  }
  for (const item of records(source.attachments)) {
    const caption: Caption = item.targetMode === 'External' ? ['外链对象', 'Linked object']
      : item.kind === 'package' ? ['嵌入包', 'Embedded package'] : ['嵌入对象', 'Embedded object'];
    const sourceNote = item.contentTypeSource === 'path' ? local(['按扩展名推断', 'Inferred from extension']) : '';
    property(caption, join(item.targetPart || item.target,
      item.contentType || local(['内容类型未声明', 'Content type undeclared']), sourceNote, item.id));
  }
  const reason: Record<string, Caption> = {
    'missing-relationship': ['缺失外部关系', 'Missing external relationship'],
    'invalid-relationship': ['外部关系类型或模式不匹配', 'External relationship type or mode mismatch'],
    'invalid-external-uri': ['外部关系 URI 无效', 'Invalid external relationship URI'],
  };
  for (const item of records(source.diagnostics)) {
    const label = reason[stringValue(item.reason)];
    if (label) property(label, join(item.id, item.relationshipPart, item.part, item.target));
  }
}
