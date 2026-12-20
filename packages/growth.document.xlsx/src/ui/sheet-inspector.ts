import { object as obj, records as list, numeric as number, stringValue as text } from '@mokrew/contracts/field-values';
import { sheetColumn } from '@mokrew/document/sheet-layout';
import { officePropertyRows } from '@mokrew/document/ui/office-properties';
import { element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { SelectionHost } from './sheet-workbench.js';

type Property = (caption: Caption, value: string, parent: HTMLElement) => void;

export function createSheetInspector(source: Pick<SelectionHost, 'selection' | 'workbook' | 'sheets'>,
  inspector: HTMLElement, local: (caption: Caption) => string) {
  const collapsed = new Set<string>();

  function remember(): void {
    for (const group of inspector.querySelectorAll<HTMLDetailsElement>('[data-sheet-property-group]')) {
      const key = group.dataset.sheetPropertyGroup!;
      if (group.open) collapsed.delete(key); else collapsed.add(key);
    }
  }

  function render(sheet: number, property: Property): void {
    const group = (key:string,caption:Caption) => {
      const details = element('details','worksheet-property-group');
      details.dataset.sheetPropertyGroup = key;
      details.open = !collapsed.has(key);
      details.append(element('summary','',local(caption)));
      inspector.append(details);
      return details;
    };
    const selectionGroup = group('selection',['所选单元格','Selected cells']);
    property(['选区', 'Selection'], source.selection?.range ?? '',selectionGroup);
    property(['活动格', 'Active cell'], source.selection?.value ?? '',selectionGroup);
    const workbookGroup = group('workbook',['工作簿','Workbook']);
    const book = source.workbook;
    const metadata = obj(book.documentProperties);
    const rows = officePropertyRows(metadata);
    property(['源文件类型', 'Source file type'], (text(book.identity) || 'xlsx').toUpperCase(),workbookGroup);
    for (const [label, value] of [...rows.identity, ...rows.details]) property(label, value, workbookGroup);
    property(['公司', 'Company'], text(obj(metadata.extended).Company),workbookGroup);
    for (const [label, value] of rows.custom) property(label, value, workbookGroup);
    const current = source.sheets()[sheet];
    const worksheetGroup = group('sheet',['当前工作表','Current worksheet']);
    const sheetKinds: Record<string, Caption> = { worksheet:['工作表', 'Worksheet'], chartSheet:['图表工作表', 'Chart sheet'],
      dialogSheet:['旧式对话表', 'Legacy dialog sheet'], macroSheet:['旧式宏表', 'Legacy macro sheet'] };
    const kind = sheetKinds[text(current?.kind)];
    if (kind) property(['工作表类型', 'Sheet type'], local(kind),worksheetGroup);
    if (current?.macroLocale) property(['宏表区域设置', 'Macro sheet locale'], current.macroLocale === 'international'
      ? local(['国际通用', 'International']) : local(['本地', 'Local']),worksheetGroup);
    for (const item of list(current?.customProperties)) {
      property(['工作表自定义属性', 'Sheet custom property'], [item.name, item.partPath].map(text).filter(Boolean).join(' · '),worksheetGroup);
    }
    const positions = list(current?.paneOrigins).flatMap(item => {
      const row = number(item.row), column = number(item.column);
      return row > 0 && column > 0 ? [sheetColumn(column) + row] : [];
    });
    property(['拆分窗格起点', 'Split pane origins'], positions.join(' · '),worksheetGroup);
  }

  return { render, remember };
}
