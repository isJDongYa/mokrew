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
