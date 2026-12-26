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
import type { Menu, MenuItem } from 'electron';

const labels = new Map([
  ['filemenu', '文件(&F)'], ['quit', '退出(&X)'],
  ['editmenu', '编辑(&E)'], ['undo', '撤销'], ['redo', '重做'], ['cut', '剪切'], ['copy', '复制'],
  ['paste', '粘贴'], ['pasteandmatchstyle', '粘贴并匹配样式'], ['delete', '删除'], ['selectall', '全选'],
  ['viewmenu', '视图(&V)'], ['reload', '重新加载'], ['forcereload', '强制重新加载'],
  ['toggledevtools', '切换开发者工具'], ['resetzoom', '实际大小'], ['zoomin', '放大'],
  ['zoomout', '缩小'], ['togglefullscreen', '切换全屏'],
  ['windowmenu', '窗口(&W)'], ['minimize', '最小化'], ['close', '关闭窗口'],
  ['help', '帮助(&H)'], ['about', '关于 Mokrew'],
]);

// Electron normalizes roles to lower case. Change only the displayed text so
// shortcuts, native commands and any platform-specific items remain intact.
export function windowsMenuLanguage(menu: Menu | null) {
  const items: { item: MenuItem; original: string; translated: string }[] = [];
  function collect(menu: Menu) {
    for (const item of menu.items) {
      const translated = item.role && labels.get(item.role.toLowerCase());
      if (translated) items.push({ item, original: item.label, translated });
      if (item.submenu) collect(item.submenu);
    }
  }
  if (menu) collect(menu);
  return (chinese: boolean) => {
    for (const { item, original, translated } of items) item.label = chinese ? translated : original;
  };
}
