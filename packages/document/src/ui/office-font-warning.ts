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
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';

type FontStatus = {
  missing: string[];
  failed?: readonly string[];
  replacement?(name: string): { label: string; reveal(): void } | undefined;
};

export function officeFontWarning(app: Workbench, read: () => FontStatus) {
  const local = (caption: Caption) => officeLabel(app, caption);
  const warning = button(local(['缺失字体', 'Missing fonts']), () => {
    const { missing, replacement } = read();
    app.popups.menu(warning, missing.map(name => {
      const match = replacement?.(name);
      return { label: match ? name + ' → ' + match.label : name, disabled: !match, run: () => match?.reveal() };
    }), { caption: local(['缺失字体可能改变版式', 'Missing fonts can change the layout']) });
  }, undefined, 'office-font-warning office-status-action');
  warning.hidden = true;
  return {
    button: warning,
    sync() {
      const { missing, failed = [] } = read();
      warning.hidden = !missing.length && !failed.length;
      warning.title = failed.length
        ? local(['未能载入嵌入字体，已使用替代字体', 'Embedded font failed to load. Using a fallback']) + ' ' + failed.join(', ') : '';
      warning.textContent = missing.length
        ? local(['缺失字体', 'Missing fonts']) + ' ' + missing.length
        : local(['嵌入字体载入失败', 'Embedded font failed to load']) + ' ' + failed.length;
    },
  };
}
