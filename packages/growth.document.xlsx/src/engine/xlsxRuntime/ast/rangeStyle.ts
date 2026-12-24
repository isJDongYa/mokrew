import { isList } from '../spreadsheet/array.js';
// A format operation selects exactly one input. A null patch clears formatting.
export function checkRangeStyleInput(edit: Record<string, unknown>, fail: (field: string) => never): void {
  const { source, style } = edit;
  if (source === undefined) {
    if (style !== null && (!style || typeof style !== 'object' || isList(style))) fail('style');
    return;
  }
  if (style !== undefined) fail('style');
  if (!source || typeof source !== 'object' || isList(source)) return fail('source');
  const fields = source as Record<string, unknown>;
  for (const name of ['cell', 'sheetId', 'range']) {
    const value = fields[name];
    if ((name === 'cell' || value !== undefined) && (typeof value !== 'string' || !value)) fail('source.' + name);
  }
}
