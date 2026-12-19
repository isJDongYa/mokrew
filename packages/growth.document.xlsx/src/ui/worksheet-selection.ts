import { records as list, stringValue as text, type Fields } from '@mokrew/workbench/ui/values';
import type { SheetViewAnchor } from '@mokrew/growth.web/ui/web';

export function newWorksheetSelection(mutation: Fields, sheets: Fields[]): SheetViewAnchor | undefined {
  const [create, write, ...more] = mutation.kind === 'document.batch' ? list(mutation.commands) : [mutation];
  if (!create || !['workbook.createChartDashboard', 'workbook.addSheet', 'workbook.copySheet'].includes(text(create.kind))) return;
  const sheet = text(sheets.find(item => item.name === text(create.name).trim())?.id);
  if (!sheet) return;
  if (mutation.kind === 'document.batch' && (create.kind !== 'workbook.addSheet' ||
    more.some(step=>!['sheet.addChart','sheet.setColumnProperties'].includes(text(step.kind))||step.sheetId!==sheet)
    || write?.kind !== 'sheet.setRange' || write.sheet !== sheet || write.startCell !== 'A1')) return;
  const origin = { row: 1, column: 1 };
  return { sheet, active: origin, origin, extent: origin, additional: [] };
}
