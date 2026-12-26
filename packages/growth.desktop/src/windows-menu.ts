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
import type { Menu, MenuItem, MenuItemConstructorOptions } from 'electron';

const labels = new Map([
  ['filemenu', '文件(&F)'], ['quit', '退出(&X)'],
  ['editmenu', '编辑(&E)'], ['undo', '撤销'], ['redo', '重做'], ['cut', '剪切'], ['copy', '复制'],
  ['paste', '粘贴'], ['pasteandmatchstyle', '粘贴并匹配样式'], ['delete', '删除'], ['selectall', '全选'],
  ['viewmenu', '视图(&V)'], ['reload', '重新加载'], ['forcereload', '强制重新加载'],
  ['toggledevtools', '切换开发者工具'], ['resetzoom', '实际大小'], ['zoomin', '放大'],
  ['zoomout', '缩小'], ['togglefullscreen', '切换全屏'],
  ['windowmenu', '窗口(&W)'], ['minimize', '最小化'], ['zoom', '缩放'], ['close', '关闭窗口'],
  ['help', '帮助(&H)'], ['about', '关于 Mokrew'],
]);

// Electron snapshots the native captions when it inserts items. Keep the
// original menu for English and construct the translated one only once.
export function windowsMenuLanguage(api: Pick<typeof Menu, 'getApplicationMenu' | 'buildFromTemplate' | 'setApplicationMenu'>) {
  const original = api.getApplicationMenu();
  let translated: Menu | undefined;
  let chinese = false;
  function translate(item: MenuItem): MenuItemConstructorOptions | MenuItem {
    if (item.type === 'separator') return { type: 'separator' };
    const role = item.role;
    if (!role) return item;
    const label = labels.get(role.toLowerCase());
    return {
      type: item.type, label: label ?? item.label, enabled: item.enabled, visible: item.visible,
      registerAccelerator: item.registerAccelerator,
      ...(item.accelerator && { accelerator: item.accelerator }),
      ...(item.submenu ? { submenu: api.buildFromTemplate(item.submenu.items.map(translate)) } : { role }),
    };
  }
  return (next: boolean) => {
    if (!original || next === chinese) return;
    if (next) translated ??= api.buildFromTemplate(original.items.map(translate));
    api.setApplicationMenu(next && translated ? translated : original);
    chinese = next;
  };
}
