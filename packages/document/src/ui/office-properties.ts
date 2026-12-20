import { object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';

type Entry = readonly [Caption, string];

// Keep the title and author together. A format can insert its own protected
// editing controls after them, without giving the inspector write access.
export function officePropertyRows(metadata: Fields): {
  identity: Entry[]; details: Entry[]; custom: Entry[];
} {
  const core = object(metadata.core);
  const custom: Entry[] = [];
  for (const item of records(metadata.custom)) {
    const name = stringValue(item.name);
    if (name && ['string', 'number', 'boolean'].includes(typeof item.value)) {
      custom.push([[name, name], String(item.value)]);
    }
  }
  return {
    identity: [
      [['标题', 'Title'], stringValue(core.title)],
      [['作者', 'Author'], stringValue(core.creator)],
    ],
    details: [
      [['主题', 'Subject'], stringValue(core.subject)],
      [['创建时间', 'Created'], stringValue(core.created)],
      [['最近修改', 'Modified'], stringValue(core.modified)],
      [['应用程序', 'Application'], stringValue(object(metadata.extended).Application)],
    ],
    custom,
  };
}
