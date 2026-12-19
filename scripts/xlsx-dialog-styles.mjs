import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

// Use the same installed styles and cascade as the mounted editor. Standalone
// Chromium tests do not run the workbench that normally attaches this sheet.
export async function sheetDialogStyles(picker = false) {
  const root = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree', 'node_modules/@mokrew');
  const asset = name => readFileSync(resolve(root, 'growth.web/assets', name + '.css'), 'utf8');
  const { default: controls } = await import(pathToFileURL(resolve(root, 'growth.document.xlsx/dist/ui/controls.css.js')));
  return [asset('workbench'), asset('panels'), controls, ...(picker ? [asset('path-picker')] : [])].join('\n');
}
