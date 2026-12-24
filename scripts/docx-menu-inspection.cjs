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
// Observe Electron's actual application menu in the isolated DOCX regression.
// Reading menu descriptors never dispatches a native menu action.
const { app, Menu } = require('electron');
const assert = require('node:assert/strict');
const { writeFileSync } = require('node:fs');
const { join } = require('node:path');
assert.equal(process.env.MOKREW_DOCX_SCENARIO_ONLY, '1');
assert.equal(process.env.MOKREW_DOCX_SCENARIO, 'localScope');
function describe(menu) {
  return menu?.items.map(({ label, type, role, accelerator, visible, enabled, submenu }) =>
    ({ label, type, role, accelerator, visible, enabled, children: describe(submenu) })) ?? [];
}
app.on('web-contents-created', (_event, contents) => {
  contents.on('did-finish-load', () => {
    const items = describe(Menu.getApplicationMenu());
    writeFileSync(join(process.env.MOKREW_CHECKLIST_SAVED, 'docx-native-menu.json'), JSON.stringify(items, null, 2));
  });
});
import(process.env.MOKREW_TEST_CAPTURE_ENTRY).catch(error => { console.error(error); app.exit(1); });
